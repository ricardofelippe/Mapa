"""
Enriquece a base de atas com o cadastro oficial de órgãos e unidades do PNCP.

Execução:
    py scripts\enriquecer_orgaos.py

O script:
- lê os CNPJs distintos de dados/atas.json;
- consulta uma vez o endpoint de unidades para cada CNPJ;
- valida CNPJ e esfera retornados;
- preserva os dados retornados das unidades;
- grava o progresso após cada CNPJ;
- retoma automaticamente, repetindo CNPJs que falharam.

Saída local:
    dados/cadastro_orgaos.json

Os arquivos de dados estão cobertos pelo .gitignore do projeto.
"""
from __future__ import annotations

import json
import os
import sys
import tempfile
import time
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any

import requests

ENDPOINT = "https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj}/unidades"
TIMEOUT = (15, 45)
TENTATIVAS = 3
INTERVALO_ENTRE_CNPJS = 0.25
ESFERAS_RECONHECIDAS = {"F", "E", "M", "D", "N"}

PASTA_PROJETO = Path(__file__).resolve().parents[1]
PASTA_DADOS = PASTA_PROJETO / "dados"
ARQUIVO_ATAS = PASTA_DADOS / "atas.json"
ARQUIVO_CADASTRO = PASTA_DADOS / "cadastro_orgaos.json"


def carregar_json(caminho: Path) -> dict[str, Any]:
    if not caminho.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")
    documento = json.loads(caminho.read_text(encoding="utf-8"))
    if not isinstance(documento, dict):
        raise ValueError(f"O arquivo não contém um objeto JSON: {caminho}")
    return documento


def salvar_atomico(caminho: Path, documento: dict[str, Any]) -> None:
    caminho.parent.mkdir(parents=True, exist_ok=True)
    conteudo = json.dumps(documento, ensure_ascii=False, indent=2) + "\n"
    descritor, nome_temporario = tempfile.mkstemp(
        prefix=f".{caminho.stem}_", suffix=".tmp", dir=caminho.parent
    )
    temporario = Path(nome_temporario)
    try:
        with os.fdopen(descritor, "w", encoding="utf-8", newline="\n") as arquivo:
            arquivo.write(conteudo)
            arquivo.flush()
            os.fsync(arquivo.fileno())
        os.replace(temporario, caminho)
    finally:
        temporario.unlink(missing_ok=True)


def carregar_cnpjs() -> list[str]:
    documento = carregar_json(ARQUIVO_ATAS)
    registros = documento.get("registros")
    if not isinstance(registros, list):
        raise ValueError("A chave 'registros' de atas.json não contém uma lista.")

    cnpjs = set()
    for registro in registros:
        if not isinstance(registro, dict):
            raise ValueError("A base contém um registro que não é objeto JSON.")
        cnpj = registro.get("cnpjOrgao")
        if not isinstance(cnpj, str) or not cnpj.strip():
            raise ValueError("Há ata sem cnpjOrgao; enriquecimento interrompido.")
        cnpjs.add(cnpj.strip())

    return sorted(cnpjs)


def carregar_cadastro() -> dict[str, Any]:
    if not ARQUIVO_CADASTRO.exists():
        return {
            "versao": 1,
            "criadoEm": datetime.now().astimezone().isoformat(timespec="seconds"),
            "atualizadoEm": None,
            "endpoint": ENDPOINT,
            "totalCnpjsNaOrigem": 0,
            "cnpjsProcessados": [],
            "orgaos": [],
            "falhas": {},
        }

    documento = carregar_json(ARQUIVO_CADASTRO)
    for campo, tipo in (
        ("cnpjsProcessados", list),
        ("orgaos", list),
        ("falhas", dict),
    ):
        if not isinstance(documento.get(campo), tipo):
            raise ValueError(
                f"Formato inválido em cadastro_orgaos.json: campo {campo}."
            )
    return documento


def consultar_unidades(sessao: requests.Session, cnpj: str) -> list[dict[str, Any]]:
    url = ENDPOINT.format(cnpj=cnpj)
    ultimo_erro: Exception | None = None

    for tentativa in range(1, TENTATIVAS + 1):
        try:
            resposta = sessao.get(
                url,
                headers={"Accept": "application/json"},
                timeout=TIMEOUT,
            )
            resposta.raise_for_status()

            if "json" not in resposta.headers.get("Content-Type", "").lower():
                raise ValueError("PNCP retornou conteúdo que não foi identificado como JSON.")

            dados = resposta.json()
            if not isinstance(dados, list):
                raise ValueError("Resposta do endpoint de unidades não é uma lista.")
            if not all(isinstance(unidade, dict) for unidade in dados):
                raise ValueError("Resposta contém unidade em formato inválido.")
            return dados

        except (requests.RequestException, ValueError) as erro:
            ultimo_erro = erro
            if tentativa == TENTATIVAS:
                break
            espera = 2 ** tentativa
            print(
                f"  Falha {type(erro).__name__}; nova tentativa em {espera}s."
            )
            time.sleep(espera)

    assert ultimo_erro is not None
    raise ultimo_erro


def validar_e_organizar(cnpj_consultado: str, unidades: list[dict[str, Any]]) -> dict[str, Any]:
    if not unidades:
        raise ValueError(
            "O endpoint retornou lista vazia; não é possível classificar o órgão. "
            "O CNPJ permanecerá pendente para nova tentativa ou análise."
        )

    identificacoes = set()
    cnpjs_retornados = set()

    for unidade in unidades:
        orgao = unidade.get("orgao")
        if not isinstance(orgao, dict):
            raise ValueError("Unidade sem objeto 'orgao' na resposta.")

        cnpj_retorno = orgao.get("cnpj")
        if cnpj_retorno != cnpj_consultado:
            raise ValueError(
                f"CNPJ divergente: consultado {cnpj_consultado}, "
                f"retornado {cnpj_retorno!r}."
            )

        esfera = orgao.get("esferaId")
        razao_social = orgao.get("razaoSocial")
        if esfera not in ESFERAS_RECONHECIDAS:
            raise ValueError(f"Esfera ausente ou inválida: {esfera!r}.")
        if not isinstance(razao_social, str) or not razao_social.strip():
            raise ValueError("Órgão sem razão social válida.")

        identificacoes.add((cnpj_retorno, razao_social, esfera))
        cnpjs_retornados.add(cnpj_retorno)

        # O pipeline de oportunidades considera exclusivamente órgãos federais.
        # Para esferas não federais, o código da unidade não participa do filtro;
        # portanto, uma unidade municipal/estadual sem código não invalida o CNPJ.
        # Para órgãos federais, o código continua sendo obrigatório.
        codigo_unidade = unidade.get("codigoUnidade")
        if esfera == "F" and (
            not isinstance(codigo_unidade, str) or not codigo_unidade.strip()
        ):
            raise ValueError("Unidade federal sem codigoUnidade válido.")

    if len(identificacoes) != 1 or len(cnpjs_retornados) != 1:
        raise ValueError(
            "As unidades retornaram identificações ou esferas divergentes "
            "para o mesmo CNPJ."
        )

    cnpj, razao_social, esfera = next(iter(identificacoes))

    return {
        "cnpj": cnpj,
        "razaoSocial": razao_social,
        "esferaId": esfera,
        "quantidadeUnidades": len(unidades),
        "unidades": unidades,
    }


def main() -> int:
    try:
        cnpjs = carregar_cnpjs()
        cadastro = carregar_cadastro()
        cadastro["totalCnpjsNaOrigem"] = len(cnpjs)

        processados = set(cadastro["cnpjsProcessados"])
        orgaos_por_cnpj = {
            item.get("cnpj"): item
            for item in cadastro["orgaos"]
            if isinstance(item, dict) and item.get("cnpj")
        }

        # Remove do controle qualquer CNPJ que não exista mais na base de origem.
        processados.intersection_update(cnpjs)
        orgaos_por_cnpj = {
            cnpj: item for cnpj, item in orgaos_por_cnpj.items() if cnpj in cnpjs
        }

        cadastro["cnpjsProcessados"] = sorted(processados)
        cadastro["orgaos"] = sorted(
            orgaos_por_cnpj.values(), key=lambda item: item["cnpj"]
        )

        pendentes = [cnpj for cnpj in cnpjs if cnpj not in processados]

        print("ENRIQUECIMENTO CADASTRAL DE ÓRGÃOS — PNCP")
        print(f"CNPJs distintos na base principal: {len(cnpjs)}")
        print(f"Já processados: {len(processados)}")
        print(f"Pendentes ou com falha anterior: {len(pendentes)}")
        print(f"Arquivo de saída: {ARQUIVO_CADASTRO}")

        if not pendentes:
            print("\nTodos os CNPJs já constam como processados.")
            return 0

        with requests.Session() as sessao:
            for indice, cnpj in enumerate(pendentes, start=1):
                print(f"\n[{indice}/{len(pendentes)}] Consultando CNPJ {cnpj}...")
                try:
                    unidades = consultar_unidades(sessao, cnpj)
                    orgao = validar_e_organizar(cnpj, unidades)

                    orgaos_por_cnpj[cnpj] = orgao
                    processados.add(cnpj)
                    cadastro["falhas"].pop(cnpj, None)

                    print(
                        f"  OK: {orgao['razaoSocial'] or 'sem unidades'} | "
                        f"esfera={orgao['esferaId']} | "
                        f"unidades={orgao['quantidadeUnidades']}"
                    )

                except Exception as erro:
                    cadastro["falhas"][cnpj] = {
                        "tipo": type(erro).__name__,
                        "mensagem": str(erro),
                        "registradoEm": datetime.now().astimezone().isoformat(
                            timespec="seconds"
                        ),
                    }
                    print(f"  FALHA: {type(erro).__name__}: {erro}")

                cadastro["cnpjsProcessados"] = sorted(processados)
                cadastro["orgaos"] = sorted(
                    orgaos_por_cnpj.values(), key=lambda item: item["cnpj"]
                )
                cadastro["atualizadoEm"] = datetime.now().astimezone().isoformat(
                    timespec="seconds"
                )
                salvar_atomico(ARQUIVO_CADASTRO, cadastro)

                if indice < len(pendentes):
                    time.sleep(INTERVALO_ENTRE_CNPJS)

        contagem_esferas = Counter(
            item.get("esferaId")
            for item in cadastro["orgaos"]
            if item.get("esferaId") in ESFERAS_RECONHECIDAS
        )

        print("\nRESUMO DO ENRIQUECIMENTO")
        print(f"CNPJs na origem: {len(cnpjs)}")
        print(f"CNPJs processados com sucesso: {len(processados)}")
        print(f"Órgãos cadastrados com unidades: {len(cadastro['orgaos'])}")
        print(f"CNPJs com falha: {len(cadastro['falhas'])}")
        print(f"Distribuição por esfera: {dict(contagem_esferas)}")
        print(f"Arquivo salvo: {ARQUIVO_CADASTRO}")

        if cadastro["falhas"]:
            print(
                "\nATENÇÃO: há CNPJs com falha. Execute novamente o script "
                "para tentar consultá-los outra vez."
            )
            return 1

        if len(processados) != len(cnpjs):
            print("\nATENÇÃO: a quantidade processada não corresponde à origem.")
            return 1

        print("\nENRIQUECIMENTO CONCLUÍDO E VALIDADO.")
        return 0

    except (
        OSError,
        ValueError,
        json.JSONDecodeError,
        requests.RequestException,
    ) as erro:
        print(f"\nERRO: {type(erro).__name__}: {erro}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
