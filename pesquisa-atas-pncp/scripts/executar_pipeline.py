"""Executa a cadeia completa de atualização das oportunidades PNCP.

Uso inicial:
    python scripts/executar_pipeline.py --data-inicial AAAAMMDD

Execuções seguintes:
    python scripts/executar_pipeline.py

O coordenador interrompe a cadeia diante de qualquer falha e só considera
o resultado novo válido quando todas as consultas individuais terminam sem
erro e a quantidade consultada coincide com a base de interesse.
"""
from __future__ import annotations

import argparse
import json
import subprocess
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
DADOS = ROOT / "dados"

ETAPAS = [
    ("coleta incremental", "coletar_atas.py"),
    ("enriquecimento cadastral", "enriquecer_orgaos.py"),
    ("preparação da base federal", "preparar_base_consulta.py"),
    ("exclusões de escopo", "filtrar_objetos_excluidos.py"),
    ("identificação dos seis grupos", "buscar_atas_interesse.py"),
]


def ler_json(nome: str) -> dict[str, Any]:
    caminho = DADOS / nome
    if not caminho.is_file():
        raise FileNotFoundError(f"Saída esperada não encontrada: {caminho}")
    documento = json.loads(caminho.read_text(encoding="utf-8"))
    if not isinstance(documento, dict):
        raise ValueError(f"Formato JSON inválido em {caminho.name}.")
    return documento


def executar_etapa(nome: str, script: str, argumentos: list[str] | None = None) -> None:
    caminho = SCRIPTS / script
    if not caminho.is_file():
        raise FileNotFoundError(f"Script da etapa não encontrado: {caminho}")
    comando = [sys.executable, str(caminho), *(argumentos or [])]
    print(f"\n{'=' * 72}\nETAPA: {nome}\nCOMANDO: {' '.join(comando)}\n{'=' * 72}", flush=True)
    resultado = subprocess.run(comando, cwd=ROOT, check=False)
    if resultado.returncode != 0:
        raise RuntimeError(
            f"A etapa '{nome}' terminou com código {resultado.returncode}. "
            "As etapas seguintes não serão executadas."
        )


def validar_estrutura(nome: str, chave: str) -> list[dict[str, Any]]:
    documento = ler_json(nome)
    registros = documento.get(chave)
    if not isinstance(registros, list) or not all(isinstance(x, dict) for x in registros):
        raise ValueError(f"{nome}: esperado lista válida em '{chave}'.")
    return registros


def validar_consulta_completa() -> tuple[int, int]:
    esperadas = validar_estrutura("atas_interesse.json", "resultados")
    consulta = ler_json("diagnostico_vigencia_saldo_amostra.json")
    resultados = consulta.get("resultados")
    erros = consulta.get("erros")
    if not isinstance(resultados, list) or not isinstance(erros, list):
        raise ValueError("Diagnóstico de vigência com estrutura inválida.")
    ids_esperados = {
        x.get("numeroControlePNCPAta") for x in esperadas
        if isinstance(x.get("numeroControlePNCPAta"), str)
    }
    ids_consultados = {
        x.get("numeroControlePNCPAta") for x in resultados
        if isinstance(x.get("numeroControlePNCPAta"), str)
    }
    if len(ids_esperados) != len(esperadas):
        raise ValueError("Há atas sem identificador válido na base de interesse.")
    if erros:
        amostra = "; ".join(
            f"{x.get('numeroControlePNCPAta')}: {x.get('erro')}" for x in erros[:5]
        )
        raise RuntimeError(
            f"Consulta incompleta: {len(erros)} erro(s) em {len(esperadas)} atas. "
            f"Exemplos: {amostra}. O resultado não será classificado."
        )
    if len(resultados) != len(esperadas) or ids_consultados != ids_esperados:
        raise RuntimeError(
            "Consulta incompleta ou divergente: "
            f"{len(resultados)} retornos para {len(esperadas)} atas distintas. "
            "O resultado não será classificado."
        )
    return len(esperadas), len(resultados)


def validar_priorizacao() -> tuple[int, int]:
    resultados = validar_estrutura("atas_priorizadas.json", "resultados")
    origem = validar_estrutura("atas_interesse.json", "resultados")
    ids_origem = {x["numeroControlePNCPAta"] for x in origem}
    ids_lista = [x.get("numeroControlePNCPAta") for x in resultados]
    ids_saida = set(ids_lista)
    if len(ids_lista) != len(ids_saida) or ids_saida != ids_origem:
        raise ValueError(
            "A priorização contém identificadores duplicados ou não corresponde "
            "integralmente à base consultada."
        )
    if not resultados:
        raise ValueError("A pesquisa não encontrou atas nos grupos; publicação interrompida.")

    vinculos = 0
    for ata in resultados:
        avaliacoes = ata.get("avaliacoesGrupo")
        if not isinstance(avaliacoes, list) or not avaliacoes:
            raise ValueError(
                f"Ata {ata['numeroControlePNCPAta']} sem avaliações de grupo válidas."
            )
        if not all(
            isinstance(av, dict)
            and isinstance(av.get("grupo"), str)
            and av["grupo"].strip()
            and isinstance(av.get("prioridade"), str)
            and av["prioridade"].strip()
            for av in avaliacoes
        ):
            raise ValueError(
                f"Ata {ata['numeroControlePNCPAta']} contém avaliação de grupo incompleta."
            )
        vinculos += len(avaliacoes)

    if vinculos == 0:
        raise ValueError("A priorização não contém vínculos de grupo.")
    return len(resultados), vinculos


def main() -> int:
    parser = argparse.ArgumentParser(description="Executa a atualização integral das oportunidades PNCP.")
    parser.add_argument(
        "--data-inicial",
        help="Obrigatória apenas na primeira coleta; formato AAAAMMDD.",
    )
    args = parser.parse_args()

    inicio = datetime.now().astimezone().isoformat(timespec="seconds")
    try:
        if args.data_inicial:
            executar_etapa("coleta incremental", "coletar_atas.py", ["--data-inicial", args.data_inicial])
            for nome, script in ETAPAS[1:]:
                executar_etapa(nome, script)
        else:
            for nome, script in ETAPAS:
                executar_etapa(nome, script)

        executar_etapa(
            "consulta individual de vigência e adesão",
            "consultar_vigencia_saldo_amostra.py",
            ["--limite", "0", "--substituir"],
        )
        total_consulta, _ = validar_consulta_completa()
        executar_etapa(
            "classificação de compatibilidade e priorização",
            "classificar_compatibilidade_atas.py",
            ["--substituir"],
        )
        total_priorizadas, vinculos = validar_priorizacao()

        relatorio = {
            "status": "sucesso",
            "iniciadoEm": inicio,
            "concluidoEm": datetime.now().astimezone().isoformat(timespec="seconds"),
            "atasConsultadas": total_consulta,
            "atasPriorizadas": total_priorizadas,
            "vinculosGrupo": vinculos,
            "publicacaoAutomatica": False,
            "observacao": "Processamento local validado. Publicação no painel ainda depende da etapa de integração e persistência.",
        }
        DADOS.mkdir(parents=True, exist_ok=True)
        (DADOS / "relatorio_ultima_execucao.json").write_text(
            json.dumps(relatorio, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        print("\nPIPELINE CONCLUÍDO E VALIDADO")
        print(json.dumps(relatorio, ensure_ascii=False, indent=2))
        return 0
    except Exception as erro:
        falha = {
            "status": "falha",
            "iniciadoEm": inicio,
            "falhouEm": datetime.now().astimezone().isoformat(timespec="seconds"),
            "erro": f"{type(erro).__name__}: {erro}",
            "publicacaoAutomatica": False,
        }
        try:
            DADOS.mkdir(parents=True, exist_ok=True)
            (DADOS / "relatorio_ultima_execucao.json").write_text(
                json.dumps(falha, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8",
            )
        except OSError:
            pass
        print(f"\nPIPELINE INTERROMPIDO: {type(erro).__name__}: {erro}", file=sys.stderr)
        print("Não prossiga para publicação. Corrija a etapa indicada e execute novamente.", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
