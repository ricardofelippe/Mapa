"""Classifica a compatibilidade temática das atas com os seis grupos de interesse.

Entrada: dados/diagnostico_vigencia_saldo_amostra.json
Saídas: dados/atas_priorizadas.json e dados/atas_priorizadas.csv

A classificação é conservadora e explicável. Não estima probabilidade de adesão,
não altera dados de origem e não calcula quantidade ou saldo.
"""
from __future__ import annotations

import argparse
import csv
import json
import re
import sys
import unicodedata
from collections import Counter
from datetime import date
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
ENTRADA = ROOT / "dados" / "diagnostico_vigencia_saldo_amostra.json"
SAIDA_JSON = ROOT / "dados" / "atas_priorizadas.json"
SAIDA_CSV = ROOT / "dados" / "atas_priorizadas.csv"

# Expressões específicas indicam correspondência direta; expressões amplas
# apenas justificam revisão. Exclusões impedem prioridade alta naquele grupo.
REGRAS: dict[str, dict[str, list[str]]] = {
    "Gerenciamento de frotas": {
        "diretas": [
            r"gerenciamento de frotas?", r"gestao de frotas?",
            r"administracao de frotas?", r"controle de frotas?",
            r"sistema(?: informatizado)? de gerenciamento de frotas?",
            r"solucao(?: tecnologica)? para gerenciamento de frotas?",
        ],
        "parciais": [
            r"gestao de veiculos?", r"controle de abastecimento",
            r"cartao (?:magnetico )?(?:de )?abastecimento",
            r"gerenciamento de abastecimento", r"abastecimento de veiculos?",
        ],
        "exclusoes": [
            r"somente fornecimento de combustiveis?",
            r"aquisicao de veiculos?", r"locacao de veiculos?",
            r"manutencao de veiculos?",
        ],
    },
    "Combustíveis": {
        "diretas": [
            r"(?:aquisicao|compra|fornecimento|registro de precos para aquisicao|contratacao de fornecimento) de combustiveis?",
            r"combustiveis? (?:automotivos|para abastecimento)",
            r"gasolina (?:comum|aditivada)?", r"etanol(?: hidratado)?",
            r"oleo diesel", r"diesel s?10", r"diesel s?500",
            r"abastecimento de veiculos?",
        ],
        "parciais": [r"combustivel", r"lubrificantes?", r"oleos combustiveis?"],
        "exclusoes": [
            r"manutencao de motores?", r"pecas (?:e acessorios )?para veiculos?",
            r"aquisicao de veiculos?", r"locacao de veiculos?",
            r"motores? (?:a|diesel)", r"gerenciamento de frotas?",
        ],
    },
    "Aquisição de veículos": {
        "diretas": [
            r"(?:aquisicao|compra|fornecimento) de (?:veiculos?|automoveis?|caminhoes?|onibus|ambulancias?)",
            r"veiculos? novos", r"veiculos? zero quilometro", r"veiculos? 0 km",
            r"renovacao da frota institucional",
        ],
        "parciais": [
            r"veiculos? automotores?", r"automoveis?", r"caminhoes?",
            r"onibus", r"ambulancias?", r"frota institucional",
        ],
        "exclusoes": [
            r"pecas", r"pneus?", r"manutencao", r"reparos?",
            r"locacao de veiculos?", r"fretamento", r"transporte de passageiros",
            r"lavagem", r"limpeza de veiculos?", r"servicos? de transporte",
        ],
    },
    "Informática": {
        "diretas": [
            r"(?:aquisicao|compra|fornecimento) de (?:equipamentos? de informatica|computadores?|notebooks?|desktops?|servidores?)",
            r"aquisicao de (?:microcomputadores?|workstations?|estacoes? de trabalho)",
            r"(?:aquisicao|fornecimento) (?:eventual )?de licencas? de software",
            r"registro de precos para aquisicao de (?:equipamentos? de informatica|computadores?|notebooks?)",
            r"aquisicao de impressoras?", r"aquisicao de scanners?",
            r"aquisicao de monitores? (?:de computador|para computador)",
            r"(?:aquisicao|fornecimento) de equipamentos? de (?:rede|tic)",
            r"aquisicao de (?:roteadores?|switches?|nobreaks?|access points?)",
            r"infraestrutura de ti",
        ],
        "parciais": [
            r"tecnologia da informacao", r"equipamentos? eletronicos?",
            r"tablets?", r"impressoras?", r"scanners?", r"perifericos? de informatica",
            r"softwares?", r"licencas? de software",
        ],
        "exclusoes": [
            r"eletrodomesticos?", r"refrigeradores?", r"geladeiras?",
            r"fogoes?", r"microondas", r"televisores?",
            r"servicos? de limpeza", r"manutencao predial",
            r"manutencao de impressoras?", r"reparo de impressoras?",
            r"locacao de equipamentos?",
        ],
    },
    "Mobiliário": {
        "diretas": [
            r"(?:aquisicao|compra|fornecimento) de mobiliarios?",
            r"registro de precos para (?:eventual|futura)?\s*aquisicao de mobiliarios?",
            r"aquisicao de moveis? (?:de escritorio|escolares?|corporativos?|administrativos?)",
            r"mobiliario (?:administrativo|escolar|institucional|corporativo)",
            r"aquisicao (?:centralizada )?de (?:itens? de )?mobiliario",
            r"aquisicao de mobiliario",
        ],
        "parciais": [
            r"mobiliarios?", r"moveis?", r"mesas?", r"cadeiras?",
            r"armarios?", r"poltronas?", r"estantes?", r"gaveteiros?",
        ],
        "exclusoes": [
            r"locacao de mobiliario", r"servicos? de buffet",
            r"materiais? para confeccao", r"manutencao de mobiliario",
            r"pecas para moveis?", r"transporte de mudancas?",
            r"servicos? de mudanca", r"eletrodomesticos?",
            r"materiais? de limpeza", r"utensilios? de cozinha",
        ],
    },
    "Material de expediente": {
        "diretas": [
            r"(?:aquisicao|compra|fornecimento) (?:eventual |futura )?de (?:itens? de )?materiais? de expediente",
            r"material de expediente", r"materiais? de escritorio",
            r"material de papelaria", r"itens? de papelaria",
            r"papel sulfite", r"papel a4", r"papel oficio",
        ],
        "parciais": [
            r"papelaria", r"canetas?", r"lapis(?:es)?", r"borrachas?",
            r"grampeadores?", r"grampos? para papel", r"clips?",
            r"envelopes?", r"pastas?", r"marcadores? de texto",
            r"fita adesiva", r"materiais? de consumo",
        ],
        "exclusoes": [
            r"materiais? (?:medicos|hospitalares|odontologicos|laboratoriais)",
            r"\bmedicamentos?\b", r"materiais? de limpeza", r"produtos? de limpeza",
            r"materiais? de construcao", r"\bcimento\b", r"\btintas?\b",
            r"brindes? personalizados?", r"fragmentadoras? de papel",
            r"servicos? de impressao", r"servicos? de processamento de dados",
            r"transporte de mudancas?",
        ],
    },
}

def normalizar(valor: Any) -> str:
    texto = unicodedata.normalize("NFKD", str(valor or "").casefold())
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", texto).strip()

def compilar() -> dict[str, dict[str, list[re.Pattern[str]]]]:
    return {
        grupo: {tipo: [re.compile(p) for p in padroes]
                for tipo, padroes in regras.items()}
        for grupo, regras in REGRAS.items()
    }

def avaliar(
    texto: str,
    regras: dict[str, list[re.Pattern[str]]],
    grupo: str,
) -> dict[str, Any]:
    exclusoes = [p.pattern for p in regras["exclusoes"] if p.search(texto)]
    diretas = [p.pattern for p in regras["diretas"] if p.search(texto)]
    parciais = [p.pattern for p in regras["parciais"] if p.search(texto)]

    # Detecta serviços acessórios ou autônomos; gerenciamento de frota é,
    # por si, o objeto de interesse do grupo correspondente.
    termos_servico = re.search(
        r"\b(?:contratacao|prestacao) de servicos? (?:continuados? )?"
        r"(?:integrados? |especializados? |de natureza continuada )?"
        r"(?:de )?(?:manutencao|reparo|conserto|locacao|aluguel|transporte|"
        r"lavagem|limpeza|gerenciamento|abastecimento)\b", texto
    )
    servico_integrado_com_fornecimento = (
        grupo == "Combustíveis"
        and re.search(r"\bprestacao de servicos?\b", texto)
        and re.search(r"\bfornecimento de combustiveis?\b", texto)
    )
    servico_incompativel = (
        (bool(termos_servico) or servico_integrado_com_fornecimento)
        and grupo != "Gerenciamento de frotas"
    )

    familias = {
        "Combustíveis": r"\b(?:combustivel|gasolina|etanol|diesel)\b",
        "Aquisição de veículos": r"\b(?:veiculos?|automoveis?|caminhoes?|onibus|ambulancias?)\b",
        "Informática": r"\b(?:computadores?|notebooks?|informatica|softwares?|impressoras?|servidores?|tecnologia da informacao)\b",
        "Mobiliário": r"\b(?:mobiliario|moveis?|mesas?|cadeiras?|armarios?|poltronas?)\b",
        "Material de expediente": r"\b(?:expediente|papelaria|canetas?|envelopes?|papel sulfite)\b",
        "Gerenciamento de frotas": r"\b(?:gerenciamento de frotas?|gestao de frotas?|controle de frotas?)\b",
    }
    outras_familias = [
        nome for nome, padrao in familias.items()
        if nome != grupo and re.search(padrao, texto)
    ]

    if diretas and (exclusoes or servico_incompativel):
        return {
            "compatibilidade": "Objeto misto / serviço / revisar",
            "prioridade": "Média",
            "motivos": [
                "Há expressão direta do grupo, mas também exclusão ou serviço que exige conferência.",
                "Revisar o objeto e, quando disponível, os itens da ata.",
            ],
            "evidencias": diretas + exclusoes,
        }
    if exclusoes or servico_incompativel:
        return {
            "compatibilidade": "Incompatível ou serviço não confirmado",
            "prioridade": "Baixa",
            "motivos": [
                "O objeto indica exclusão ou serviço sem comprovar aquisição/fornecimento do grupo-alvo."
            ],
            "evidencias": exclusoes + parciais,
        }
    if diretas and outras_familias and grupo != "Gerenciamento de frotas":
        return {
            "compatibilidade": "Objeto com múltiplas famílias / revisar",
            "prioridade": "Média",
            "motivos": [
                "O objeto contém evidência direta do grupo e menção a outra família de interesse.",
                "A descrição geral não permite confirmar a predominância do grupo; conferir os itens."
            ],
            "evidencias": diretas + outras_familias,
        }
    if diretas:
        return {
            "compatibilidade": "Direta",
            "prioridade": "Alta",
            "motivos": [
                "Há descrição explícita compatível com o grupo, sem exclusão ou sinal de objeto misto nas regras atuais."
            ],
            "evidencias": diretas,
        }
    if parciais:
        return {
            "compatibilidade": "Parcial / revisar",
            "prioridade": "Média",
            "motivos": [
                "Há termos relacionados, mas não há confirmação suficiente do objeto específico."
            ],
            "evidencias": parciais,
        }
    return {
        "compatibilidade": "Não confirmada",
        "prioridade": "Revisar",
        "motivos": ["As regras atuais não encontraram evidência suficiente; exige revisão humana."],
        "evidencias": [],
    }

def carregar() -> dict[str, Any]:
    if not ENTRADA.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {ENTRADA}")
    doc = json.loads(ENTRADA.read_text(encoding="utf-8"))
    if not isinstance(doc, dict) or not isinstance(doc.get("resultados"), list):
        raise ValueError("Estrutura inválida: esperado objeto com lista 'resultados'.")
    return doc

def dias_restantes(valor: Any) -> int | None:
    if not valor:
        return None
    try:
        return (date.fromisoformat(str(valor)[:10]) - date.today()).days
    except ValueError:
        return None

def executar() -> int:
    parser = argparse.ArgumentParser(description="Classifica compatibilidade das atas por grupo de interesse.")
    parser.add_argument("--substituir", action="store_true", help="Autoriza substituir as saídas existentes.")
    args = parser.parse_args()
    if not args.substituir and (SAIDA_JSON.exists() or SAIDA_CSV.exists()):
        raise FileExistsError("As saídas já existem. Use --substituir para refazer.")

    origem = carregar()
    regras = compilar()
    resultados: list[dict[str, Any]] = []
    contagem: Counter[str] = Counter()
    hoje = date.today()

    for ata in origem["resultados"]:
        if not isinstance(ata, dict):
            continue
        objeto = ata.get("objeto") or ""
        texto = normalizar(objeto)
        grupos = ata.get("grupos") or []
        avaliacoes = []
        for grupo in grupos:
            nome = str(grupo)
            regra = regras.get(nome)
            if regra is None:
                avaliacao = {
                    "compatibilidade": "Não confirmada", "prioridade": "Revisar",
                    "motivos": ["Grupo sem regra específica cadastrada."], "evidencias": [],
                }
            else:
                avaliacao = avaliar(texto, regra, nome)
            avaliacoes.append({
                "grupo": nome,
                **avaliacao,
            })

        adesao = ata.get("possibilidadeAdesao")
        validade = ata.get("validade")
        fim = ata.get("dataVigenciaFim")
        dias = dias_restantes(fim)
        urgencia = (
            "Vencida" if dias is not None and dias < 0 else
            "Até 7 dias" if dias is not None and dias <= 7 else
            "Até 30 dias" if dias is not None and dias <= 30 else
            "Até 60 dias" if dias is not None and dias <= 60 else
            "Mais de 60 dias" if dias is not None else
            "Não determinada"
        )

        for av in avaliacoes:
            # A classificação temática não substitui o filtro oficial de adesão/validade.
            if adesao != "Sim" or validade != "Válida":
                av["prioridade"] = "Baixa"
                av["motivos"].append("Ata não atende aos critérios atuais de adesão e validade.")
            elif av["prioridade"] == "Alta":
                av["motivos"].append("Adesão permitida e validade confirmada na data da consulta.")
            contagem[av["prioridade"]] += 1
        resultados.append({
            "numeroControlePNCPAta": ata.get("numeroControlePNCPAta"),
            "numeroAtaRegistroPreco": ata.get("numeroAtaRegistroPreco"),
            "orgao": ata.get("orgao"),
            "objeto": objeto,
            "grupoOriginal": grupos,
            "avaliacoesGrupo": avaliacoes,
            "possibilidadeAdesao": adesao,
            "validadeNaConsulta": validade,
            "dataVigenciaInicio": ata.get("dataVigenciaInicio"),
            "dataVigenciaFim": fim,
            "diasRestantesNaExecucao": dias,
            "urgenciaNaExecucao": urgencia,
            "quantidadeRegistrada": ata.get("quantidadeRegistrada"),
            "dataConsulta": ata.get("dataConsulta"),
        })

    resultados.sort(key=lambda x: (
        min(({"Alta": 0, "Média": 1, "Revisar": 2, "Baixa": 3}.get(a["prioridade"], 2)
             for a in x["avaliacoesGrupo"]), default=4),
        x["diasRestantesNaExecucao"] if x["diasRestantesNaExecucao"] is not None else 10**9,
        normalizar(x["objeto"]),
    ))

    documento = {
        "metadados": {
            "geradoEm": __import__("datetime").datetime.now().astimezone().isoformat(timespec="seconds"),
            "arquivoOrigem": ENTRADA.name,
            "atasAnalisadas": len(resultados),
            "vinculosGrupoAnalisados": sum(len(x["avaliacoesGrupo"]) for x in resultados),
            "contagemPrioridadePorVinculo": dict(contagem),
            "regras": "Heurísticas explícitas e conservadoras; prioridade não representa probabilidade de sucesso.",
            "dataReferenciaUrgencia": hoje.isoformat(),
            "observacao": "Dias restantes e urgência são calculados na execução; atualizar a consulta PNCP antes de decidir.",
            "naoAlteraOrigem": True,
            "naoCalculaSaldo": True,
        },
        "resultados": resultados,
    }
    SAIDA_JSON.parent.mkdir(parents=True, exist_ok=True)
    SAIDA_JSON.write_text(json.dumps(documento, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    campos = [
        "numeroControlePNCPAta", "numeroAtaRegistroPreco", "orgao", "grupo",
        "prioridade", "compatibilidade", "motivos", "objeto", "possibilidadeAdesao",
        "validadeNaConsulta", "dataVigenciaFim", "diasRestantesNaExecucao",
        "urgenciaNaExecucao", "quantidadeRegistrada",
    ]
    with SAIDA_CSV.open("w", encoding="utf-8-sig", newline="") as arquivo:
        escritor = csv.DictWriter(arquivo, fieldnames=campos, delimiter=";")
        escritor.writeheader()
        for ata in resultados:
            for av in ata["avaliacoesGrupo"]:
                escritor.writerow({
                    "numeroControlePNCPAta": ata["numeroControlePNCPAta"],
                    "numeroAtaRegistroPreco": ata["numeroAtaRegistroPreco"],
                    "orgao": ata["orgao"],
                    "grupo": av["grupo"],
                    "prioridade": av["prioridade"],
                    "compatibilidade": av["compatibilidade"],
                    "motivos": " | ".join(av["motivos"]),
                    "objeto": ata["objeto"],
                    "possibilidadeAdesao": ata["possibilidadeAdesao"],
                    "validadeNaConsulta": ata["validadeNaConsulta"],
                    "dataVigenciaFim": ata["dataVigenciaFim"],
                    "diasRestantesNaExecucao": ata["diasRestantesNaExecucao"],
                    "urgenciaNaExecucao": ata["urgenciaNaExecucao"],
                    "quantidadeRegistrada": ata["quantidadeRegistrada"],
                })

    print("CLASSIFICAÇÃO DE COMPATIBILIDADE CONCLUÍDA")
    print(f"Atas analisadas: {len(resultados)}")
    print(f"Vínculos grupo-ata: {sum(len(x['avaliacoesGrupo']) for x in resultados)}")
    print(f"Prioridades por vínculo: {dict(contagem)}")
    print(f"JSON: {SAIDA_JSON}")
    print(f"CSV: {SAIDA_CSV}")
    print("Nenhum dado de origem foi alterado.")
    return 0

if __name__ == "__main__":
    try:
        raise SystemExit(executar())
    except (OSError, ValueError, json.JSONDecodeError) as exc:
        print(f"ERRO: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
