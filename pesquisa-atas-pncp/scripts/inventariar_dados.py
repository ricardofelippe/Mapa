"""Inventaria os arquivos locais de dados/ sem exibir seu conteúdo.

Uso, na pasta pesquisa-atas-pncp:
    python scripts/inventariar_dados.py

O relatório mostra nomes, tamanhos, SHA-256, validade do JSON e contagens
de listas no nível superior. Nenhum dado é enviado à internet.
"""
from __future__ import annotations

import hashlib
import json
import sys
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
PASTA_DADOS = ROOT / "dados"

ARQUIVOS_PIPELINE = (
    "atas_brutas.json",
    "atas.json",
    "estado_coleta.json",
    "cadastro_orgaos.json",
    "atas_consulta.json",
    "atas_classificacao.json",
    "relatorio_exclusoes_objetos.json",
    "atas_interesse.json",
    "atas_interesse.csv",
    "diagnostico_vigencia_saldo_amostra.json",
    "diagnostico_vigencia_saldo_amostra.csv",
    "atas_priorizadas.json",
    "atas_priorizadas.csv",
)


def contar_registros(documento: Any) -> dict[str, int]:
    """Conta listas e mapas relevantes sem imprimir seus valores."""
    contagens: dict[str, int] = {}
    if isinstance(documento, list):
        contagens["raiz"] = len(documento)
    elif isinstance(documento, dict):
        for chave, valor in documento.items():
            if isinstance(valor, list):
                contagens[chave] = len(valor)
            elif isinstance(valor, dict) and chave in {"falhas"}:
                contagens[chave] = len(valor)
    return contagens


def tamanho_legivel(tamanho: int) -> str:
    valor = float(tamanho)
    for unidade in ("B", "KB", "MB", "GB"):
        if valor < 1024 or unidade == "GB":
            return f"{valor:.1f} {unidade}"
        valor /= 1024
    return f"{valor:.1f} GB"


def main() -> int:
    print("INVENTÁRIO LOCAL DA PASTA dados/")
    print("Nenhum conteúdo dos arquivos será exibido ou transmitido.")
    print(f"Pasta analisada: {PASTA_DADOS}")
    print()

    if not PASTA_DADOS.is_dir():
        print("ERRO: pasta dados/ não encontrada.")
        print("Confirme se está executando o comando na cópia local correta do projeto.")
        return 1

    arquivos = sorted(p for p in PASTA_DADOS.iterdir() if p.is_file())
    if not arquivos:
        print("A pasta dados/ existe, mas não contém arquivos.")
        return 1

    encontrados = {p.name for p in arquivos}
    total_bytes = 0
    erros_json: list[tuple[str, str]] = []
    tamanhos: list[tuple[int, str]] = []

    print(f"Arquivos encontrados: {len(arquivos)}")
    print("-" * 100)
    for caminho in arquivos:
        bruto = caminho.read_bytes()
        tamanho = len(bruto)
        total_bytes += tamanho
        tamanhos.append((tamanho, caminho.name))
        sha = hashlib.sha256(bruto).hexdigest()
        tipo = caminho.suffix.lower()
        situacao = "não se aplica"
        contagens: dict[str, int] = {}

        if tipo == ".json":
            try:
                documento = json.loads(bruto.decode("utf-8-sig"))
                contagens = contar_registros(documento)
                situacao = "JSON válido"
            except (UnicodeDecodeError, json.JSONDecodeError) as erro:
                detalhe = f"{type(erro).__name__}"
                if isinstance(erro, json.JSONDecodeError):
                    detalhe += f" na linha {erro.lineno}, coluna {erro.colno}"
                situacao = f"JSON INVÁLIDO ({detalhe})"
                erros_json.append((caminho.name, detalhe))

        print(f"ARQUIVO: {caminho.name}")
        print(f"TAMANHO: {tamanho_legivel(tamanho)} ({tamanho:,} bytes)")
        print(f"SHA256:  {sha}")
        print(f"FORMATO: {situacao}")
        if contagens:
            resumo = ", ".join(f"{chave}={qtd:,}" for chave, qtd in contagens.items())
            print(f"REGISTROS: {resumo}")
        print("-" * 100)

    ausentes = [nome for nome in ARQUIVOS_PIPELINE if nome not in encontrados]
    print(f"TOTAL: {tamanho_legivel(total_bytes)} ({total_bytes:,} bytes)")
    print(f"JSONs inválidos: {len(erros_json)}")
    if erros_json:
        print("Identificação dos JSONs inválidos (sem exibir conteúdo):")
        for nome, detalhe in erros_json:
            print(f"  - {nome}: {detalhe}")
    print("\\n10 maiores arquivos:")
    for tamanho, nome in sorted(tamanhos, reverse=True)[:10]:
        print(f"  - {nome}: {tamanho_legivel(tamanho)} ({tamanho:,} bytes)")
    print("\\nArquivos-base esperados pelo pipeline que não foram encontrados:")
    if ausentes:
        for nome in ausentes:
            print(f"  - {nome}")
    else:
        print("  Nenhum.")

    print()
    print("Nota: relatorio_ultima_execucao.json é produzido pelo coordenador; sua ausência antes da execução é normal.")
    print("O relatório contém apenas metadados técnicos; não contém o conteúdo das atas.")
    return 2 if erros_json else 0


if __name__ == "__main__":
    raise SystemExit(main())
