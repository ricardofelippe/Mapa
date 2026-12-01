"""
Coletor incremental de Atas de Registro de Preços do PNCP.

Primeira execução:
    py coletar_atas.py --data-inicial AAAAMMDD

Execuções seguintes (usam o checkpoint e uma sobreposição de dias):
    py coletar_atas.py

Os arquivos de saída são gravados em pesquisa-atas-pncp/dados/.
A coleta só substitui os arquivos anteriores depois de concluir e validar
todas as páginas e preparar os três arquivos de saída.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import tempfile
import time
import unicodedata
from collections import Counter
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

import requests

ENDPOINT = "https://pncp.gov.br/api/consulta/v1/atas/atualizacao"
TIMEOUT = (15, 75)
TENTATIVAS = 3
SOBREPOSICAO_DIAS = 3
INTERVALO_PAGINAS_SEGUNDOS = 0.15
TENTATIVAS_COLETA_PAGINADA = 3
INTERVALO_REINICIO_COLETA_SEGUNDOS = 5

PASTA_PROJETO = Path(__file__).resolve().parents[1]
PASTA_DADOS = PASTA_PROJETO / "dados"
ARQUIVO_BRUTO = PASTA_DADOS / "atas_brutas.json"
ARQUIVO_PRINCIPAL = PASTA_DADOS / "atas.json"
ARQUIVO_ESTADO = PASTA_DADOS / "estado_coleta.json"


def validar_data(valor: str) -> str:
    try:
        datetime.strptime(valor, "%Y%m%d")
    except ValueError as exc:
        raise argparse.ArgumentTypeError(
            "Informe uma data válida no formato AAAAMMDD."
        ) from exc
    return valor


def data_iso(valor: str) -> date:
    return datetime.strptime(valor, "%Y%m%d").date()


def normalizar_texto(valor: Any) -> str:
    if not isinstance(valor, str):
        return ""
    texto = unicodedata.normalize("NFKD", valor)
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", texto).strip().casefold()


def requisitar_pagina(
    data_inicial: str, data_final: str, pagina: int
) -> dict[str, Any]:
    parametros = {
        "dataInicial": data_inicial,
        "dataFinal": data_final,
        "pagina": pagina,
    }
    ultimo_erro: Exception | None = None

    for tentativa in range(1, TENTATIVAS + 1):
        try:
            resposta = requests.get(
                ENDPOINT,
                params=parametros,
                headers={"Accept": "application/json"},
                timeout=TIMEOUT,
            )
            resposta.raise_for_status()

            if "json" not in resposta.headers.get("Content-Type", "").lower():
                raise ValueError(
                    "A API retornou conteúdo que não foi identificado como JSON."
                )

            payload = resposta.json()
            if not isinstance(payload, dict) or not isinstance(
                payload.get("data"), list
            ):
                raise ValueError("Estrutura inesperada na resposta da API.")

            return payload

        except (requests.Timeout, requests.ConnectionError, requests.HTTPError) as exc:
            ultimo_erro = exc
            if tentativa == TENTATIVAS:
                break
            espera = 2 ** tentativa
            print(
                f"Falha temporária ({type(exc).__name__}); "
                f"nova tentativa em {espera}s."
            )
            time.sleep(espera)

    assert ultimo_erro is not None
    raise ultimo_erro


class MetadadosPaginacaoAlterados(ValueError):
    """Sinaliza que a consulta mudou durante a leitura das páginas."""


def _coletar_intervalo_uma_tentativa(
    data_inicial: str, data_final: str
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    print(f"\nConsulta PNCP: {data_inicial} a {data_final}")
    primeira = requisitar_pagina(data_inicial, data_final, 1)

    total_paginas = primeira.get("totalPaginas")
    total_registros = primeira.get("totalRegistros")

    if not isinstance(total_paginas, int) or total_paginas < 0:
        raise ValueError(f"totalPaginas inválido: {total_paginas!r}")
    if not isinstance(total_registros, int) or total_registros < 0:
        raise ValueError(f"totalRegistros inválido: {total_registros!r}")
    if total_registros == 0 and total_paginas == 0:
        return [], {
            "totalRegistrosInformado": 0,
            "totalPaginasInformado": 0,
            "paginasRecebidas": 0,
        }
    if total_paginas < 1:
        raise ValueError("A API informou registros, mas nenhuma página.")

    registros: list[dict[str, Any]] = []
    ids_por_pagina: list[str] = []

    for pagina in range(1, total_paginas + 1):
        payload = (
            primeira
            if pagina == 1
            else requisitar_pagina(data_inicial, data_final, pagina)
        )

        if (
            payload.get("totalPaginas") != total_paginas
            or payload.get("totalRegistros") != total_registros
        ):
            raise MetadadosPaginacaoAlterados(
                "Os metadados de paginação mudaram durante a coleta. "
                "A leitura desta tentativa será descartada e reiniciada desde a página 1."
            )

        lote = payload["data"]
        if not all(isinstance(item, dict) for item in lote):
            raise ValueError(f"A página {pagina} contém registro inválido.")

        for registro in lote:
            identificador = registro.get("numeroControlePNCPAta")
            if not isinstance(identificador, str) or not identificador.strip():
                raise ValueError(
                    f"Registro sem numeroControlePNCPAta na página {pagina}."
                )

        registros.extend(lote)
        ids_por_pagina.extend(
            registro["numeroControlePNCPAta"] for registro in lote
        )
        print(f"Página {pagina}/{total_paginas}: {len(lote)} registros")
        if pagina < total_paginas:
            time.sleep(INTERVALO_PAGINAS_SEGUNDOS)

    if len(registros) != total_registros:
        raise ValueError(
            f"Coleta incompleta: API informou {total_registros}, "
            f"mas foram recebidos {len(registros)} registros."
        )

    duplicados = [
        identificador
        for identificador, quantidade in Counter(ids_por_pagina).items()
        if quantidade > 1
    ]
    if duplicados:
        print(
            f"Aviso: {len(duplicados)} identificador(es) repetido(s) "
            "na resposta. Serão consolidados pela versão mais atual."
        )

    return registros, {
        "totalRegistrosInformado": total_registros,
        "totalPaginasInformado": total_paginas,
        "paginasRecebidas": total_paginas,
        "idsRecebidos": len(ids_por_pagina),
        "idsUnicosRecebidos": len(set(ids_por_pagina)),
        "duplicidadesNaResposta": len(duplicados),
    }


def coletar_intervalo(
    data_inicial: str, data_final: str
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Coleta sem misturar páginas e reduz intervalos instáveis automaticamente.

    Primeiro tenta o intervalo completo. Se a API alterar os metadados em todas
    as tentativas, divide o período em duas partes contíguas e repete o processo.
    Um intervalo de um único dia que continue instável falha de forma segura.
    """
    def executar(inicio: str, fim: str) -> tuple[list[dict[str, Any]], dict[str, Any]]:
        for tentativa in range(1, TENTATIVAS_COLETA_PAGINADA + 1):
            try:
                registros, auditoria = _coletar_intervalo_uma_tentativa(inicio, fim)
                auditoria["tentativasColetaPaginada"] = tentativa
                auditoria["intervalosConsultados"] = 1
                auditoria["intervalosSubdivididos"] = 0
                return registros, auditoria
            except MetadadosPaginacaoAlterados as exc:
                if tentativa < TENTATIVAS_COLETA_PAGINADA:
                    espera = INTERVALO_REINICIO_COLETA_SEGUNDOS * tentativa
                    print(
                        f"{exc} Nova leitura integral em {espera}s "
                        f"(tentativa {tentativa + 1}/{TENTATIVAS_COLETA_PAGINADA}).",
                        flush=True,
                    )
                    time.sleep(espera)
                    continue

                primeiro = data_iso(inicio)
                ultimo = data_iso(fim)
                if primeiro >= ultimo:
                    raise ValueError(
                        f"{exc} A paginação permaneceu instável no dia {inicio}; "
                        "nenhum arquivo anterior será substituído."
                    ) from exc

                meio = primeiro + (ultimo - primeiro) // 2
                limite_esquerdo = meio.strftime("%Y%m%d")
                inicio_direito = (meio + timedelta(days=1)).strftime("%Y%m%d")
                print(
                    f"Metadados instáveis em {inicio}–{fim}. "
                    f"Subdividindo em {inicio}–{limite_esquerdo} e "
                    f"{inicio_direito}–{fim}.",
                    flush=True,
                )
                regs_a, aud_a = executar(inicio, limite_esquerdo)
                regs_b, aud_b = executar(inicio_direito, fim)
                combinada = dict(aud_a)
                for chave in (
                    "totalRegistrosInformado", "totalPaginasInformado",
                    "paginasRecebidas", "idsRecebidos", "idsUnicosRecebidos",
                    "duplicidadesNaResposta", "tentativasColetaPaginada",
                    "intervalosConsultados", "intervalosSubdivididos",
                ):
                    combinada[chave] = aud_a.get(chave, 0) + aud_b.get(chave, 0)
                combinada["intervalosSubdivididos"] += 1
                combinada["estrategia"] = "subdivisao_adaptativa"
                return regs_a + regs_b, combinada

        raise AssertionError("Fluxo de tentativas da coleta terminou inesperadamente.")

    return executar(data_inicial, data_final)


def chave_atualizacao(registro: dict[str, Any]) -> tuple[str, str]:
    global_ = registro.get("dataAtualizacaoGlobal")
    local = registro.get("dataAtualizacao")
    return (
        global_ if isinstance(global_, str) else "",
        local if isinstance(local, str) else "",
    )


def consolidar(
    anteriores: list[dict[str, Any]], novos: list[dict[str, Any]]
) -> list[dict[str, Any]]:
    por_id: dict[str, dict[str, Any]] = {}

    for registro in anteriores + novos:
        identificador = registro.get("numeroControlePNCPAta")
        if not isinstance(identificador, str) or not identificador.strip():
            raise ValueError("A base existente contém registro sem identificador.")

        atual = por_id.get(identificador)
        if atual is None or chave_atualizacao(registro) >= chave_atualizacao(atual):
            por_id[identificador] = registro

    return sorted(
        por_id.values(),
        key=lambda registro: (
            normalizar_texto(registro.get("objetoContratacao")),
            registro["numeroControlePNCPAta"],
        ),
    )


def ler_registros_existentes(caminho: Path) -> list[dict[str, Any]]:
    if not caminho.exists():
        return []
    documento = json.loads(caminho.read_text(encoding="utf-8"))
    registros = documento.get("registros") if isinstance(documento, dict) else None
    if not isinstance(registros, list) or not all(
        isinstance(item, dict) for item in registros
    ):
        raise ValueError(f"Formato inválido no arquivo existente: {caminho}")
    return registros


def ler_estado() -> dict[str, Any] | None:
    if not ARQUIVO_ESTADO.exists():
        return None
    estado = json.loads(ARQUIVO_ESTADO.read_text(encoding="utf-8"))
    if not isinstance(estado, dict):
        raise ValueError("O arquivo de checkpoint não contém um objeto JSON.")
    ultima_data = estado.get("ultimaDataFinalColetada")
    if not isinstance(ultima_data, str):
        raise ValueError("Checkpoint sem ultimaDataFinalColetada válida.")
    data_iso(ultima_data)
    return estado


def gravar_temporario(caminho: Path, conteudo: str) -> Path:
    caminho.parent.mkdir(parents=True, exist_ok=True)
    descritor, nome = tempfile.mkstemp(
        prefix=f".{caminho.stem}_", suffix=".tmp", dir=caminho.parent
    )
    temporario = Path(nome)
    try:
        with os.fdopen(descritor, "w", encoding="utf-8", newline="\n") as arquivo:
            arquivo.write(conteudo)
            arquivo.flush()
            os.fsync(arquivo.fileno())
    except Exception:
        temporario.unlink(missing_ok=True)
        raise
    return temporario


def gravar_conjunto_atomico(documentos: list[tuple[Path, str]]) -> None:
    temporarios: list[tuple[Path, Path]] = []
    try:
        for destino, conteudo in documentos:
            temporarios.append((gravar_temporario(destino, conteudo), destino))
        for temporario, destino in temporarios:
            os.replace(temporario, destino)
    finally:
        for temporario, _ in temporarios:
            temporario.unlink(missing_ok=True)


def salvar_resultados(
    brutos: list[dict[str, Any]],
    principais: list[dict[str, Any]],
    estado: dict[str, Any],
) -> None:
    agora = datetime.now().astimezone().isoformat(timespec="seconds")
    metadados = {
        "atualizadoEm": agora,
        "endpoint": ENDPOINT,
        "quantidadeRegistros": len(brutos),
    }
    documento_bruto = {
        "metadados": metadados,
        "registros": brutos,
    }
    documento_principal = {
        "metadados": {
            **metadados,
            "regraInclusao": "possibilidadeAdesao is True",
            "quantidadeRegistros": len(principais),
        },
        "registros": [
            {
                **registro,
                "objetoContratacaoChave": normalizar_texto(
                    registro.get("objetoContratacao")
                ),
            }
            for registro in principais
        ],
    }

    conteudos = [
        (
            ARQUIVO_BRUTO,
            json.dumps(documento_bruto, ensure_ascii=False, indent=2) + "\n",
        ),
        (
            ARQUIVO_PRINCIPAL,
            json.dumps(documento_principal, ensure_ascii=False, indent=2) + "\n",
        ),
        (
            ARQUIVO_ESTADO,
            json.dumps(estado, ensure_ascii=False, indent=2) + "\n",
        ),
    ]
    gravar_conjunto_atomico(conteudos)


def definir_intervalo(args: argparse.Namespace) -> tuple[str, str, dict[str, Any] | None]:
    estado = ler_estado()
    hoje = date.today()

    if estado is None:
        if not args.data_inicial:
            raise ValueError(
                "Primeira execução: informe --data-inicial AAAAMMDD. "
                "A carga histórica não será iniciada automaticamente."
            )
        inicio = data_iso(args.data_inicial)
    else:
        if args.data_inicial:
            raise ValueError(
                "Já existe checkpoint. Para uma nova execução incremental, "
                "não informe --data-inicial."
            )
        ultima = data_iso(estado["ultimaDataFinalColetada"])
        inicio = ultima - timedelta(days=SOBREPOSICAO_DIAS)

    fim = data_iso(args.data_final) if args.data_final else hoje

    if inicio > fim:
        raise ValueError("A data inicial calculada é posterior à data final.")
    return inicio.strftime("%Y%m%d"), fim.strftime("%Y%m%d"), estado


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Coleta incremental de Atas de Registro de Preços do PNCP."
    )
    parser.add_argument(
        "--data-inicial",
        type=validar_data,
        help="Obrigatória na primeira execução; formato AAAAMMDD.",
    )
    parser.add_argument(
        "--data-final",
        type=validar_data,
        help="Data final opcional; por padrão, a data local de execução.",
    )
    args = parser.parse_args()

    try:
        inicio, fim, estado_anterior = definir_intervalo(args)
        print("COLETOR INCREMENTAL DE ATAS — PNCP")
        print(f"Período consultado: {inicio} a {fim}")
        print(f"Sobreposição: {SOBREPOSICAO_DIAS} dias")
        print("Filtro da consulta principal: possibilidadeAdesao is True")
        print("A base bruta preservará também registros false, null ou ausentes.")

        novos, auditoria = coletar_intervalo(inicio, fim)
        anteriores_brutos = ler_registros_existentes(ARQUIVO_BRUTO)
        base_bruta = consolidar(anteriores_brutos, novos)
        base_principal = [
            registro
            for registro in base_bruta
            if registro.get("possibilidadeAdesao") is True
        ]

        ids_brutos = [r["numeroControlePNCPAta"] for r in base_bruta]
        if len(ids_brutos) != len(set(ids_brutos)):
            raise ValueError("A base bruta consolidada contém IDs duplicados.")

        distribuicao = Counter(
            "true" if r.get("possibilidadeAdesao") is True
            else "false" if r.get("possibilidadeAdesao") is False
            else "null" if "possibilidadeAdesao" in r and r["possibilidadeAdesao"] is None
            else "ausente/inválido"
            for r in base_bruta
        )

        agora = datetime.now().astimezone().isoformat(timespec="seconds")
        estado = {
            "versao": 1,
            "ultimaDataInicialConsultada": inicio,
            "ultimaDataFinalColetada": fim,
            "ultimaColetaBemSucedidaEm": agora,
            "sobreposicaoDias": SOBREPOSICAO_DIAS,
            "endpoint": ENDPOINT,
            "auditoriaUltimaExecucao": auditoria,
            "quantidadeTotalBaseBruta": len(base_bruta),
            "quantidadeBasePrincipalAdesaoTrue": len(base_principal),
            "distribuicaoPossibilidadeAdesao": dict(distribuicao),
        }

        salvar_resultados(base_bruta, base_principal, estado)

        print("\nCOLETA CONCLUÍDA")
        print(f"Registros recebidos nesta execução: {len(novos)}")
        print(f"Total consolidado bruto: {len(base_bruta)}")
        print(f"Total com possibilidadeAdesao=true: {len(base_principal)}")
        print(f"Distribuição de adesão: {dict(distribuicao)}")
        print(f"Checkpoint atualizado até: {fim}")
        print(f"Arquivos gravados em: {PASTA_DADOS}")
        return 0

    except (
        requests.RequestException,
        ValueError,
        OSError,
        json.JSONDecodeError,
    ) as exc:
        print(f"\nERRO: {type(exc).__name__}: {exc}", file=sys.stderr)
        print(
            "A coleta não foi considerada bem-sucedida. "
            "Verifique os arquivos antes de uma nova execução.",
            file=sys.stderr,
        )
        return 1


if __name__ == "__main__":
    sys.exit(main())
