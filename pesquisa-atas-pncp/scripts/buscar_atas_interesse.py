"""Localiza atas de interesse em seis grupos prioritários.

Lê a base já filtrada dados/atas_classificacao.json.
Não consulta a API PNCP e não altera a base original.
Saídas:
  dados/atas_interesse.json
  dados/atas_interesse.csv
"""
from __future__ import annotations

import csv
import json
import re
import sys
import unicodedata
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
ENTRADA = ROOT / "dados" / "atas_classificacao.json"
SAIDA_JSON = ROOT / "dados" / "atas_interesse.json"
SAIDA_CSV = ROOT / "dados" / "atas_interesse.csv"

def normalizar(texto: str) -> str:
    texto = unicodedata.normalize("NFKD", texto.casefold())
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", texto).strip()

# Critérios iniciais focados em localizar atas, não em classificar todos os objetos.
# Uma mesma ata pode aparecer em mais de um grupo.
GRUPOS: dict[str, dict[str, Any]] = {
    "gerenciamento_frotas": {
        "nome": "Gerenciamento de frotas",
        "padroes": [
            r"\bgerenciamento de frotas?\b", r"\bgestao de frotas?\b",
            r"\badministracao de frotas?\b", r"\bcontrole de frotas?\b",
            r"\b gerenciamento de veiculos\b", r"\bgestao de veiculos\b",
            r"\bsistema de gerenciamento de frotas?\b",
            r"\bcartao(?: magn[eé]tico)? de abastecimento\b",
            r"\bcartao combustivel\b", r"\bgerenciamento de abastecimento\b",
        ],
    },
    "combustiveis": {
        "nome": "Combustíveis",
        "padroes": [
            r"\bcombustiveis?\b", r"\bgasolina\b", r"\betanol\b",
            r"\bdiesel(?: s10| s500)?\b", r"\boleo diesel\b",
            r"\babastecimento de veiculos\b", r"\bfornecimento de combustiveis\b",
            r"\bcartao combustivel\b", r"\bcartao de abastecimento\b",
            r"\bgestao de abastecimento\b",
        ],
    },
    "aquisicao_veiculos": {
        "nome": "Aquisição de veículos",
        "padroes": [
            r"\baquisicao\b.{0,100}\bveiculos?\b",
            r"\bcompra\b.{0,100}\bveiculos?\b",
            r"\bfornecimento\b.{0,100}\bveiculos?\b",
            r"\bveiculos?\b.{0,100}\b(?:novos|zero quilometro|0 km)\b",
            r"\bautomoveis?\b", r"\bveiculos? automotores?\b",
            r"\bcaminhoes?\b", r"\bonibus\b", r"\bmicro.onibus\b",
            r"\bveiculos? utilitarios?\b", r"\bambulancias?\b",
        ],
    },
    "informatica": {
        "nome": "Informática",
        "padroes": [
            r"\bcomputadores?\b", r"\bnotebooks?\b", r"\bdesktops?\b",
            r"\bestacoes? de trabalho\b", r"\bequipamentos? de informatica\b",
            r"\bmaterial de informatica\b", r"\bperifericos? de informatica\b",
            r"\btecnologia da informacao\b", r"\bsolucoes? de ti\b",
            r"\bsoftwares?\b", r"\blicencas? de software\b",
            r"\bservidores? de rede\b", r"\binfraestrutura de ti\b",
            r"\bimpressoras?\b", r"\bscanners?\b",
            r"\btablets?\b", r"\bmonitores? de computador\b",
        ],
    },
    "mobiliario": {
        "nome": "Mobiliário",
        "padroes": [
            r"\bmobiliarios?\b", r"\bmoveis? (?:de escritorio|escolares?|corporativos?|administrativos?)\b",
            r"\bmesas? (?:de escritorio|de trabalho|escolares?)\b",
            r"\bcadeiras?\b", r"\bpoltronas?\b", r"\bsofas?\b",
            r"\barmarios?\b", r"\bestantes?\b", r"\bgaveteiros?\b",
            r"\bconjuntos? escolares?\b", r"\bcarteiras? escolares?\b",
            r"\bmobiliario hospitalar\b",
        ],
    },
    "material_expediente": {
        "nome": "Material de expediente",
        "padroes": [
            r"\bmaterial(?:is)? de expediente\b", r"\bmateriais? de escritorio\b",
            r"\bpapelaria\b", r"\bpapel(?: sulfite| a4| oficio)?\b",
            r"\bcanetas?\b", r"\blapis(?:es)?\b", r"\bborrachas?\b",
            r"\bmarcadores? de texto\b", r"\bgrampeadores?\b",
            r"\bgrampos? para papel\b", r"\bclips?\b",
            r"\bpastas? (?:arquivo|suspensas?|classificadoras?)\b",
            r"\benvelopes?\b", r"\bblocos? (?:de notas?|adesivos?)\b",
            r"\bfita adesiva\b",
        ],
    },
}

# Exclusões pontuais identificadas na primeira revisão dos 786 resultados.
# Aplicadas apenas ao grupo correspondente; não excluem a ata da base.
EXCLUSOES: dict[str, list[str]] = {
    "combustiveis": [
        r"\bmotorizacao diesel\b",
        r"\bmanutencao de motores?\b",
        r"\bveiculos?\b.{0,100}\b(?:diesel|gasolina|etanol)\b",
        r"\bcaminhonetes?\b.{0,100}\b(?:diesel|gasolina|etanol)\b",
    ],
    "aquisicao_veiculos": [
        r"\b(?:manutencao|troca de pneus?|pneus?)\b",
        r"\bfretamento\b",
        r"\btransporte de passageiros\b",
        r"\blocacao de veiculos?\b",
        r"\bprograma nacional de maquinas,? equipamentos e veiculos\b",
    ],
    "mobiliario": [
        r"\bmateriais? para a confeccao de armarios\b",
        r"\bservicos? de locacao de mobiliario\b",
        r"\blocacao de mobiliario\b",
        r"\blocacao diaria de cadeiras\b",
        r"\bmanutencao corretiva de carteiras escolares\b",
        r"\bservicos? de buffet\b.{0,120}\blocacao de mobiliario\b",
    ],
    "material_expediente": [
        r"\bbrindes? personalizados?\b",
        r"\bfragmentadora de papel\b",
        r"\btelevisor\b.{0,100}\bfragmentadora de papel\b",
        r"\bpasta institucional confeccionada\b",
    ],
}

def compilar() -> dict[str, list[tuple[str, re.Pattern[str]]]]:
    return {
        gid: [(p, re.compile(p)) for p in dados["padroes"]]
        for gid, dados in GRUPOS.items()
    }

def carregar() -> list[dict[str, Any]]:
    if not ENTRADA.is_file():
        raise FileNotFoundError(f"Base não encontrada: {ENTRADA}")
    documento = json.loads(ENTRADA.read_text(encoding="utf-8"))
    if not isinstance(documento, dict) or not isinstance(documento.get("registros"), list):
        raise ValueError("Estrutura inválida: esperado objeto com lista 'registros'.")
    return documento["registros"]

def executar() -> int:
    registros = carregar()
    regras = compilar()
    resultados: list[dict[str, Any]] = []
    contagem: Counter[str] = Counter()
    sem_descricao = 0
    excluidas_por_grupo: Counter[str] = Counter()

    for registro in registros:
        if not isinstance(registro, dict):
            continue
        original = registro.get("objetoContratacao")
        if not isinstance(original, str) or not original.strip():
            sem_descricao += 1
            continue
        texto = normalizar(original)
        grupos: list[dict[str, str]] = []
        for gid, padroes in regras.items():
            evidencias = [p for p, regex in padroes if regex.search(texto)]
            if evidencias and any(re.search(p, texto) for p in EXCLUSOES.get(gid, [])):
                excluidas_por_grupo[gid] += 1
                evidencias = []
            if evidencias:
                grupos.append({
                    "id": gid,
                    "nome": GRUPOS[gid]["nome"],
                    "evidencias": evidencias,
                })
                contagem[gid] += 1
        if grupos:
            resultados.append({
                "numeroControlePNCPAta": registro.get("numeroControlePNCPAta"),
                "objetoContratacao": original,
                "gruposIdentificados": grupos,
                "registroOriginal": registro,
            })

    agora = datetime.now().astimezone().isoformat(timespec="seconds")
    saida = {
        "metadados": {
            "versao": 1,
            "geradoEm": agora,
            "fonte": ENTRADA.name,
            "atasAnalisadas": len(registros),
            "atasComCorrespondencia": len(resultados),
            "atasSemCorrespondencia": len(registros) - len(resultados),
            "registrosSemDescricao": sem_descricao,
            "criterio": "Busca lexical em seis grupos prioritários, com exclusões pontuais para falsos positivos observados; uma ata pode pertencer a mais de um grupo.",
            "exclusoesAplicadasPorGrupo": dict(excluidas_por_grupo),
            "naoConsultaApi": True,
            "naoAlteraBaseOriginal": True,
        },
        "resumoPorGrupo": [
            {"id": gid, "grupo": GRUPOS[gid]["nome"], "quantidadeAtas": contagem[gid]}
            for gid in GRUPOS
        ],
        "resultados": resultados,
    }

    SAIDA_JSON.parent.mkdir(parents=True, exist_ok=True)
    temporario = SAIDA_JSON.with_suffix(".tmp")
    temporario.write_text(json.dumps(saida, ensure_ascii=False, indent=2) + "\n",
                          encoding="utf-8")
    temporario.replace(SAIDA_JSON)

    with SAIDA_CSV.open("w", encoding="utf-8-sig", newline="") as arquivo:
        campos = ["numeroControlePNCPAta", "grupo", "objetoContratacao", "evidencias"]
        escritor = csv.DictWriter(arquivo, fieldnames=campos, delimiter=";")
        escritor.writeheader()
        for item in resultados:
            for grupo in item["gruposIdentificados"]:
                escritor.writerow({
                    "numeroControlePNCPAta": item.get("numeroControlePNCPAta", ""),
                    "grupo": grupo["nome"],
                    "objetoContratacao": item["objetoContratacao"],
                    "evidencias": " | ".join(grupo["evidencias"]),
                })

    print("BUSCA DE ATAS DE INTERESSE CONCLUÍDA")
    print("------------------------------------")
    print(f"Atas analisadas: {len(registros):,}")
    print(f"Atas com correspondência: {len(resultados):,}")
    print(f"Atas sem correspondência: {len(registros) - len(resultados):,}")
    print("Resultados por grupo:")
    for gid, dados in GRUPOS.items():
        print(f"  {dados['nome']}: {contagem[gid]:,}")
    if excluidas_por_grupo:
        print("Correspondências removidas por exclusão pontual:")
        for gid, qtd in excluidas_por_grupo.items():
            print(f"  {GRUPOS[gid]['nome']}: {qtd:,}")
    print(f"\nJSON: {SAIDA_JSON}")
    print(f"CSV:  {SAIDA_CSV}")
    print("A mesma ata pode aparecer em mais de um grupo.")
    print("Nenhuma ata ou dado original foi alterado.")
    return 0

if __name__ == "__main__":
    try:
        raise SystemExit(executar())
    except (OSError, ValueError, TypeError, json.JSONDecodeError) as exc:
        print(f"ERRO: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
