"""Prepara a base de consulta de Atas de Registro de Preços do PNCP.

Entradas locais (não versionadas): dados/atas.json e dados/cadastro_orgaos.json
Saída local (não versionada): dados/atas_consulta.json

Critérios: possibilidadeAdesao=True; esferaId=F; unidade identificada no
cadastro oficial; cancelado=False; vigenciaInicio <= hoje <= vigenciaFim.
Os arquivos de entrada não são modificados.
"""
from __future__ import annotations

import json
import os
import sys
import tempfile
from collections import Counter
from datetime import date, datetime
from pathlib import Path
from typing import Any

PASTA_PROJETO = Path(__file__).resolve().parents[1]
PASTA_DADOS = PASTA_PROJETO / "dados"
ARQUIVO_ATAS = PASTA_DADOS / "atas.json"
ARQUIVO_CADASTRO = PASTA_DADOS / "cadastro_orgaos.json"
ARQUIVO_SAIDA = PASTA_DADOS / "atas_consulta.json"
ESFERAS_RECONHECIDAS = {"F", "E", "M", "D", "N"}


def carregar_json(caminho: Path) -> dict[str, Any]:
    if not caminho.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")
    documento = json.loads(caminho.read_text(encoding="utf-8"))
    if not isinstance(documento, dict):
        raise ValueError(f"JSON inválido: {caminho}")
    return documento


def validar_registros(documento: dict[str, Any], caminho: Path) -> list[dict[str, Any]]:
    registros = documento.get("registros")
    if not isinstance(registros, list) or not all(isinstance(x, dict) for x in registros):
        raise ValueError(f"A chave 'registros' é inválida em {caminho}.")
    return registros


def criar_indice_orgaos(cadastro: dict[str, Any]) -> dict[str, dict[str, Any]]:
    orgaos = cadastro.get("orgaos")
    if not isinstance(orgaos, list):
        raise ValueError("Cadastro sem lista válida em 'orgaos'.")

    indice: dict[str, dict[str, Any]] = {}
    for orgao in orgaos:
        if not isinstance(orgao, dict):
            raise ValueError("Órgão em formato inválido no cadastro.")
        cnpj = orgao.get("cnpj")
        esfera = orgao.get("esferaId")
        unidades = orgao.get("unidades")

        if not isinstance(cnpj, str) or not cnpj.strip():
            raise ValueError("Órgão cadastrado sem CNPJ válido.")
        cnpj = cnpj.strip()
        if esfera not in ESFERAS_RECONHECIDAS:
            raise ValueError(f"Esfera inválida para {cnpj}: {esfera!r}.")
        if cnpj in indice:
            raise ValueError(f"CNPJ duplicado no cadastro: {cnpj}.")
        if not isinstance(unidades, list):
            raise ValueError(f"Lista de unidades inválida para {cnpj}.")

        codigos: set[str] = set()
        # A identificação por codigoUnidade é exigida somente para órgãos
        # federais, que são o único universo elegível para oportunidades.
        # Unidades de outras esferas podem ter código ausente no cadastro PNCP.
        if esfera == "F":
            for unidade in unidades:
                if not isinstance(unidade, dict):
                    raise ValueError(f"Unidade inválida no cadastro do CNPJ {cnpj}.")
                codigo = unidade.get("codigoUnidade")
                if not isinstance(codigo, str) or not codigo.strip():
                    raise ValueError(
                        f"Unidade federal sem codigoUnidade válido no CNPJ {cnpj}."
                    )
                codigos.add(codigo.strip())

        indice[cnpj] = {
            "esferaId": esfera,
            "razaoSocial": orgao.get("razaoSocial"),
            "codigosUnidades": codigos,
        }
    return indice


def ler_data(valor: Any, campo: str, identificador: str) -> date:
    if not isinstance(valor, str) or not valor.strip():
        raise ValueError(f"Ata {identificador}: campo {campo} ausente ou inválido.")
    try:
        return date.fromisoformat(valor[:10])
    except ValueError as erro:
        raise ValueError(
            f"Ata {identificador}: data inválida em {campo}: {valor!r}."
        ) from erro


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


def preparar_base() -> dict[str, Any]:
    print("PREPARAÇÃO DA BASE DE CONSULTA — PNCP")
    print("--------------------------------------")

    doc_at = carregar_json(ARQUIVO_ATAS)
    doc_cadastro = carregar_json(ARQUIVO_CADASTRO)
    registros = validar_registros(doc_at, ARQUIVO_ATAS)
    indice = criar_indice_orgaos(doc_cadastro)
    hoje = date.today()

    ids = []
    for registro in registros:
        identificador = registro.get("numeroControlePNCPAta")
        if not isinstance(identificador, str) or not identificador.strip():
            raise ValueError("Há ata sem numeroControlePNCPAta válido.")
        ids.append(identificador)
    if len(ids) != len(set(ids)):
        raise ValueError("atas.json contém identificadores duplicados.")

    motivos = Counter()
    incluidos: list[dict[str, Any]] = []

    for registro in registros:
        identificador = registro["numeroControlePNCPAta"]

        if registro.get("possibilidadeAdesao") is not True:
            motivos["sem_possibilidade_adesao"] += 1
            continue

        cnpj = registro.get("cnpjOrgao")
        if not isinstance(cnpj, str) or not cnpj.strip():
            motivos["cnpj_ausente_ou_invalido"] += 1
            continue
        cnpj = cnpj.strip()

        orgao = indice.get(cnpj)
        if orgao is None:
            motivos["orgao_sem_cadastro_ou_pendente"] += 1
            continue

        if orgao["esferaId"] != "F":
            motivos["orgao_nao_federal"] += 1
            continue

        codigo_unidade = registro.get("codigoUnidadeOrgao")
        if not isinstance(codigo_unidade, str) or not codigo_unidade.strip():
            motivos["unidade_ausente_ou_invalida"] += 1
            continue
        if codigo_unidade.strip() not in orgao["codigosUnidades"]:
            motivos["unidade_nao_encontrada_no_cadastro"] += 1
            continue

        cancelado = registro.get("cancelado")
        if cancelado is not False:
            if cancelado is True:
                motivos["ata_cancelada"] += 1
                continue
            raise ValueError(
                f"Ata {identificador}: campo 'cancelado' ausente ou inválido "
                f"({cancelado!r})."
            )

        inicio = ler_data(registro.get("vigenciaInicio"), "vigenciaInicio", identificador)
        fim = ler_data(registro.get("vigenciaFim"), "vigenciaFim", identificador)
        if inicio > fim:
            raise ValueError(f"Ata {identificador}: início da vigência posterior ao fim.")
        if hoje < inicio:
            motivos["vigencia_ainda_nao_iniciada"] += 1
            continue
        if hoje > fim:
            motivos["vigencia_encerrada"] += 1
            continue

        incluidos.append(registro)

    saida = {
        "metadados": {
            "versao": 1,
            "geradoEm": datetime.now().astimezone().isoformat(timespec="seconds"),
            "dataReferencia": hoje.isoformat(),
            "fonteAtas": ARQUIVO_ATAS.name,
            "fonteCadastroOrgaos": ARQUIVO_CADASTRO.name,
            "quantidadeOrigem": len(registros),
            "quantidadeIncluida": len(incluidos),
            "quantidadeExcluida": len(registros) - len(incluidos),
            "criterios": [
                "possibilidadeAdesao == true",
                "esferaId do órgão == F",
                "codigoUnidadeOrgao consta no cadastro oficial do CNPJ",
                "cancelado == false",
                "vigenciaInicio <= dataReferencia <= vigenciaFim",
            ],
            "exclusoesPorMotivo": dict(sorted(motivos.items())),
        },
        "registros": incluidos,
    }

    salvar_atomico(ARQUIVO_SAIDA, saida)
    print(f"Data de referência: {hoje.isoformat()}")
    print(f"Atas na origem: {len(registros):,}")
    print(f"Atas incluídas: {len(incluidos):,}")
    print(f"Atas excluídas: {len(registros) - len(incluidos):,}")
    print("Exclusões por motivo:")
    for motivo, quantidade in sorted(motivos.items()):
        print(f"  {motivo}: {quantidade:,}")
    print(f"Arquivo gerado: {ARQUIVO_SAIDA}")
    return saida


def main() -> int:
    try:
        preparar_base()
        print("\nBASE DE CONSULTA PREPARADA COM SUCESSO.")
        return 0
    except (OSError, ValueError, json.JSONDecodeError) as erro:
        print(f"\nERRO: {type(erro).__name__}: {erro}", file=sys.stderr)
        print("Nenhuma base de consulta nova foi confirmada.", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
