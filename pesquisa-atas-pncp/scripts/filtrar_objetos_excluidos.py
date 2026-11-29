"""Aplica exclusões de escopo à base de consulta do PNCP, sem alterar a fonte.

Entrada: dados/atas_consulta.json
Saídas:
  dados/atas_classificacao.json
  dados/relatorio_exclusoes_objetos.json

Exclui a ata inteira quando o objeto for medicamento ou gênero alimentício.
Menções meramente contextuais (laboratórios, processamento, serviços etc.)
não bastam para excluir. A base original permanece intacta.
"""
from __future__ import annotations

import json
import re
import sys
import tempfile
import os
import unicodedata
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any

PASTA_DADOS = Path(__file__).resolve().parents[1] / "dados"
ENTRADA = PASTA_DADOS / "atas_consulta.json"
SAIDA_ATAS = PASTA_DADOS / "atas_classificacao.json"
SAIDA_RELATORIO = PASTA_DADOS / "relatorio_exclusoes_objetos.json"

MEDICAMENTOS = re.compile(r"\b(medicamentos?|farmacos?|remedios?)\b")
ALIMENTOS = re.compile(
    r"\b(generos? alimenticios?|generos? de alimentacao|"
    r"generos? de alimentos|alimentos?|viveres|hortifrutigranjeiros)\b"
)

# Só exclui saúde/odontologia quando a descrição nomeia um bem ou serviço
# de saúde como objeto. Instituições, destinatários e referências contextuais
# (ex.: Conselho de Odontologia; resíduos de serviços de saúde) não bastam.
SAUDE_ODONTOLOGIA = re.compile(
    r"\b("
    # Bens médico-hospitalares, clínicos e odontológicos
    r"(?:materiais?|insumos?|equipamentos?|instrumentais?|produtos?)"
    r"\s+(?:medico(?:s)?[- ]hospitalar(?:es)?|hospitalar(?:es)?|"
    r"medico(?:s)?|odontologicos?|clinicos?|de uso em saude)"
    r"|material(?:is)?\s+(?:de consumo\s+)?odontologico(?:s)?"
    r"|luvas? hospitalares?|cateteres?|sondas?|canulas?|curativos?|"
    r"bolsas? de colostomia|proteses? odontologicas?|orteses? e proteses?"
    r"|produtos? para saude"
    # Serviços e procedimentos cujo próprio objeto é assistencial
    r"|servicos? (?:medicos?|odontologicos?|hospitalares?|de saude|veterinari[oa]s?)"
    r"|consultas? (?:medicas?|odontologicas?|veterinarias?)"
    r"|exames? (?:clinicos?|medicos?|laboratoriais? clinicos?|veterinari[oa]s?)"
    r"|procedimentos? (?:medicos?|odontologicos?|veterinari[oa]s?)"
    r"|atendimento (?:medico|odontologico|veterinario)"
    r"|assistencia (?:medica|odontologica|a saude|veterinaria)"
    r"|analises? clinicas?|diagnosticos? por imagem"
    # Saúde animal: exigir associação explícita com bem ou serviço veterinário
    r"|(?:materiais?|insumos?|equipamentos?|instrumentais?|produtos?)\s+veterinari[oa]s?"
    r"|material(?:is)?\s+(?:de consumo\s+)?(?:de uso\s+)?veterinario"
    r"|(?:clinicas?|hospitais?)\s+veterinari[oa]s?"
    r"|medicina veterinaria|saude animal|servicos? veterinari[oa]s?"
    r"|fisioterapia|fonoaudiologia|radiologia|hemoterapia"
    r"|cirurgias?|vacinas?|imunizacoes?"
    # Ambulância só é objeto quando a contratação é do próprio serviço/bem
    r"|servicos? de ambulancia|locacao de ambulancias?|contratacao de ambulancias?"
    r")\b"
)

# A palavra aparece como contexto, não como objeto adquirido.
CONTEXTO_MEDICAMENTO = re.compile(
    r"\b(identificacao|etiquetas?|rotulos?)\b.{0,100}\bmedicamentos?\b"
    r"|\bmedicamentos?\b.{0,100}\b(identificacao|etiquetas?|rotulos?)\b"
    r"|\btransporte\b.{0,180}\b(medicamentos?|farmacos?|remedios?)\b"
)
CONTEXTO_ALIMENTO_ANIMAL = re.compile(
    r"\b(?:generos? alimenticios?|alimentos?|nutricao|alimentacao|racao|"
    r"suplementacao)\b.{0,180}\b(animais?|equinos?|bovinos?|ovinos?|caprinos?|"
    r"suinos?|aves|rebanho|zoologico|plantel)\b"
    r"|\b(animais?|equinos?|bovinos?|ovinos?|caprinos?|suinos?|aves|rebanho|"
    r"zoologico|plantel)\b.{0,180}\b(?:generos? alimenticios?|alimentos?|"
    r"nutricao|alimentacao|racao|suplementacao)\b"
)

CONTEXTO_ALIMENTO = re.compile(
    r"\b(processamento|laboratorio|laboratorial|microbiologia|"
    r"engenharia|identidade|qualidade|auditoria|seguranca)\b.{0,100}\balimentos?\b"
    r"|\balimentos?\b.{0,100}\b(laboratorio|microbiologia|engenharia)\b"
    r"|\bservicos? de alimentacao\b"
    r"|\btransporte\b.{0,180}\b(alimentos?|viveres)\b"
    r"|\bequipamentos?\b.{0,100}\b(alimentos?|generos? alimenticios?)\b"
)

def normalizar(texto: str) -> str:
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    texto = texto.casefold()
    return re.sub(r"\s+", " ", texto).strip()

def classificar_exclusao(descricao: Any) -> list[str]:
    if not isinstance(descricao, str) or not descricao.strip():
        return []
    texto = normalizar(descricao)
    motivos: list[str] = []
    if MEDICAMENTOS.search(texto) and not CONTEXTO_MEDICAMENTO.search(texto):
        motivos.append("medicamentos")
    if (
        ALIMENTOS.search(texto)
        and not CONTEXTO_ALIMENTO.search(texto)
        and not CONTEXTO_ALIMENTO_ANIMAL.search(texto)
        and not contexto_alimento_animal
    ):
        motivos.append("generos_alimenticios")
    # Exceções de contexto são avaliadas sobre a descrição original normalizada.
    # A menção acessória a resíduos de saúde, ambulância ou equipamento médico
    # não muda a finalidade principal de logística, transporte, evento ou gás.
    contexto_saude = re.search(
        r"\b(?:logistica portuaria|facilidades portuarias|apoio logistico|"
        r"transporte aereo|transporte de cargas|movimentacao de cargas|"
        r"apoio a realizacao de eventos(?: esportivos)?)\b.{0,450}\b"
        r"(?:residuos?[^.]{0,100}servicos? de saude|ambulancias?|"
        r"equipamentos? medicos?)\b|"
        r"\b(?:aquisicao|fornecimento|compra)\b.{0,100}\bgas helio\b"
        r".{0,250}\b(?:ressonancia magnetica|equipamentos? medicos?)\b",
        texto,
    )
    contexto_alimento_animal = re.search(
        r"\b(?:alimentos?|generos? alimenticios?|nutricao|alimentacao|"
        r"racao|suplementacao)\b.{0,180}\b(?:animal|animais|equinos?|"
        r"bovinos?|ovinos?|caprinos?|suinos?|aves|rebanho|zoologico|plantel)\b"
        r"|\b(?:animal|animais|equinos?|bovinos?|ovinos?|caprinos?|suinos?|"
        r"aves|rebanho|zoologico|plantel)\b.{0,180}\b(?:alimentos?|"
        r"generos? alimenticios?|nutricao|alimentacao|racao|suplementacao)\b",
        texto,
    )
    if SAUDE_ODONTOLOGIA.search(texto) and not contexto_saude:
        motivos.append("saude_odontologia")
    return motivos

def salvar_atomico(caminho: Path, documento: dict[str, Any]) -> None:
    caminho.parent.mkdir(parents=True, exist_ok=True)
    conteudo = json.dumps(documento, ensure_ascii=False, indent=2) + "\n"
    fd, nome_temp = tempfile.mkstemp(
        prefix=f".{caminho.stem}_", suffix=".tmp", dir=caminho.parent
    )
    temporario = Path(nome_temp)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as arquivo:
            arquivo.write(conteudo)
            arquivo.flush()
            os.fsync(arquivo.fileno())
        os.replace(temporario, caminho)
    finally:
        temporario.unlink(missing_ok=True)

def main() -> int:
    if not ENTRADA.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {ENTRADA}")
    documento = json.loads(ENTRADA.read_text(encoding="utf-8"))
    if not isinstance(documento, dict) or not isinstance(documento.get("registros"), list):
        raise ValueError("Estrutura inválida: esperado objeto com lista 'registros'.")
    registros = documento["registros"]
    if not all(isinstance(x, dict) for x in registros):
        raise ValueError("Há registros em formato inválido.")

    ids = [x.get("numeroControlePNCPAta") for x in registros]
    if any(not isinstance(x, str) or not x.strip() for x in ids):
        raise ValueError("Há ata sem numeroControlePNCPAta válido.")
    if len(ids) != len(set(ids)):
        raise ValueError("A base contém numeroControlePNCPAta duplicado.")

    incluidos = []
    excluidos = []
    contagem = Counter()
    descricoes_excluidas: dict[str, dict[str, Any]] = {}

    for registro in registros:
        descricao = registro.get("objetoContratacao")
        motivos = classificar_exclusao(descricao)
        if not motivos:
            incluidos.append(registro)
            continue

        excluidos.append(registro)
        for motivo in motivos:
            contagem[motivo] += 1
        chave = descricao.strip() if isinstance(descricao, str) else "(sem descrição)"
        item = descricoes_excluidas.setdefault(
            chave, {"descricaoOriginal": chave, "quantidadeAtas": 0, "motivos": motivos}
        )
        item["quantidadeAtas"] += 1

    agora = datetime.now().astimezone().isoformat(timespec="seconds")
    saida = {
        "metadados": {
            "versao": 1,
            "geradoEm": agora,
            "fonte": ENTRADA.name,
            "quantidadeOrigem": len(registros),
            "quantidadeIncluida": len(incluidos),
            "quantidadeExcluida": len(excluidos),
            "criterios": [
                "Excluir a ata inteira quando o objeto indicar medicamentos/fármacos/remédios.",
                "Excluir a ata inteira quando o objeto indicar gêneros alimentícios/alimentos/víveres/hortifrutigranjeiros.",
                "Não excluir menções meramente contextuais a medicamentos ou alimentos.",
                "Excluir a ata inteira quando o objeto efetivo envolver materiais, insumos, equipamentos ou serviços de saúde humana, odontologia ou saúde veterinária.",
                "Não confundir alimentos destinados a animais com gêneros alimentícios para consumo humano.",
                "Não excluir menções contextuais a ambulâncias, logística, transporte de cargas ou fornecimento de gases industriais.",
                "Não excluir apenas por menção contextual a hospital, unidade de saúde, laboratório ou atendimento.",
                "Preservar integralmente a base original.",
            ],
            "exclusoesPorMotivo": dict(sorted(contagem.items())),
        },
        "registros": incluidos,
    }
    relatorio = {
        "metadados": saida["metadados"],
        "observacao": "Uma ata que corresponda a mais de um motivo é contada uma vez em quantidadeExcluida e em cada motivo correspondente.",
        "descricoesExcluidas": sorted(
            descricoes_excluidas.values(),
            key=lambda x: (-x["quantidadeAtas"], x["descricaoOriginal"].casefold())
        ),
    }
    salvar_atomico(SAIDA_ATAS, saida)
    salvar_atomico(SAIDA_RELATORIO, relatorio)

    print("FILTRO DE ESCOPO — PNCP")
    print("-----------------------")
    print(f"Atas na origem: {len(registros):,}")
    print(f"Atas excluídas: {len(excluidos):,}")
    print(f"Atas mantidas: {len(incluidos):,}")
    print("Exclusões por motivo (podem se sobrepor):")
    for motivo, quantidade in sorted(contagem.items()):
        print(f"  {motivo}: {quantidade:,}")
    print(f"Base filtrada: {SAIDA_ATAS}")
    print(f"Relatório: {SAIDA_RELATORIO}")
    print("\nFILTRO APLICADO COM SUCESSO.")
    return 0

if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, json.JSONDecodeError) as erro:
        print(f"ERRO: {type(erro).__name__}: {erro}", file=sys.stderr)
        raise SystemExit(1)
