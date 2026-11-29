"""
Analisa em conjunto as páginas JSON exportadas do endpoint /v1/atas/atualizacao.

Execute no diretório scripts:
    py analisar_exportacao_atas.py
    py analisar_exportacao_atas.py --diretorio dados_pncp
"""
from __future__ import annotations

import argparse
import json
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any


def carregar_pagina(caminho: Path) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    try:
        documento = json.loads(caminho.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise ValueError(f"Não foi possível ler {caminho}: {exc}") from exc

    if not isinstance(documento, dict):
        raise ValueError(f"{caminho}: o conteúdo principal não é um objeto JSON.")

    metadados = documento.get("metadados")
    registros = documento.get("registros")
    if not isinstance(metadados, dict) or not isinstance(registros, list):
        raise ValueError(
            f"{caminho}: estrutura esperada não encontrada "
            "(metadados e registros)."
        )

    invalidos = [i for i, registro in enumerate(registros, start=1)
                 if not isinstance(registro, dict)]
    if invalidos:
        raise ValueError(
            f"{caminho}: há registros que não são objetos JSON; "
            f"posições: {invalidos[:10]}"
        )
    return metadados, registros


def classificar_adesao(registro: dict[str, Any]) -> str:
    if "possibilidadeAdesao" not in registro:
        return "ausente"
    valor = registro["possibilidadeAdesao"]
    if valor is True:
        return "true"
    if valor is False:
        return "false"
    if valor is None:
        return "null"
    return f"inválido ({type(valor).__name__}: {valor})"


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Verifica integridade, identificadores e adesão nas cinco páginas exportadas."
    )
    parser.add_argument(
        "--diretorio", type=Path, default=Path("dados_pncp"),
        help="Pasta que contém pagina_1.json até pagina_5.json (padrão: dados_pncp)."
    )
    args = parser.parse_args()

    arquivos = [args.diretorio / f"pagina_{numero}.json" for numero in range(1, 6)]
    ausentes = [str(caminho) for caminho in arquivos if not caminho.is_file()]
    if ausentes:
        print("ERRO: não foram encontrados todos os cinco arquivos:")
        for caminho in ausentes:
            print(f"  - {caminho}")
        return 2

    paginas: list[tuple[int, dict[str, Any], list[dict[str, Any]]]] = []
    erros: list[str] = []
    for numero, caminho in enumerate(arquivos, start=1):
        try:
            metadados, registros = carregar_pagina(caminho)
        except ValueError as exc:
            erros.append(str(exc))
            continue
        paginas.append((numero, metadados, registros))

    if erros:
        print("ERROS DE LEITURA/ESTRUTURA:")
        for erro in erros:
            print(f"  - {erro}")
        return 3

    todos: list[tuple[int, dict[str, Any]]] = []
    ids_por_pagina: dict[int, list[str]] = {}
    ocorrencias: dict[str, list[int]] = defaultdict(list)
    adesao_total: Counter[str] = Counter()
    datas_global: Counter[str] = Counter()
    total_metadados: set[Any] = set()
    paginas_metadados: set[Any] = set()

    print("ANÁLISE CONJUNTA DA EXPORTAÇÃO DE ATAS — PNCP")
    print(f"Diretório: {args.diretorio}")
    print("\n1. CONFERÊNCIA DOS ARQUIVOS")
    for numero, metadados, registros in paginas:
        quantidade = len(registros)
        total_metadados.add(metadados.get("totalRegistros"))
        paginas_metadados.add(metadados.get("totalPaginas"))
        ids = []
        for registro in registros:
            identificador = registro.get("numeroControlePNCPAta")
            if identificador not in (None, ""):
                ids.append(str(identificador))
                ocorrencias[str(identificador)].append(numero)
            adesao_total[classificar_adesao(registro)] += 1
            data_global = registro.get("dataAtualizacaoGlobal")
            datas_global[str(data_global)] += 1
            todos.append((numero, registro))
        ids_por_pagina[numero] = ids
        duplicados_locais = len(ids) - len(set(ids))
        print(
            f"  Página {numero}: registros={quantidade}; "
            f"IDs preenchidos={len(ids)}; duplicados na própria página={duplicados_locais}; "
            f"metadados totalRegistros={metadados.get('totalRegistros')}; "
            f"totalPaginas={metadados.get('totalPaginas')}"
        )

    total = len(todos)
    ids_conjunto = [identificador for ids in ids_por_pagina.values() for identificador in ids]
    ids_unicos = set(ids_conjunto)
    ids_repetidos = {identificador: paginas_id for identificador, paginas_id in ocorrencias.items()
                     if len(paginas_id) > 1}
    repeticoes_excedentes = len(ids_conjunto) - len(ids_unicos)

    print("\n2. INTEGRIDADE E DUPLICIDADES")
    print(f"  Total de registros carregados: {total}")
    print(f"  TotalRegistros informado nos arquivos: {sorted(str(v) for v in total_metadados)}")
    print(f"  TotalPaginas informado nos arquivos: {sorted(str(v) for v in paginas_metadados)}")
    print(f"  Identificadores preenchidos: {len(ids_conjunto)}")
    print(f"  Identificadores únicos no conjunto: {len(ids_unicos)}")
    print(f"  Ocorrências excedentes por repetição: {repeticoes_excedentes}")
    print(f"  Identificadores repetidos entre/ nas páginas: {len(ids_repetidos)}")
    if ids_repetidos:
        print("  Exemplos de identificadores repetidos (até 20):")
        for identificador, paginas_id in list(sorted(ids_repetidos.items()))[:20]:
            print(f"    {identificador} — páginas {paginas_id}")
    else:
        print("  Nenhuma repetição de numeroControlePNCPAta encontrada.")

    print("\n3. POSSIBILIDADE DE ADESÃO (valores preservados)")
    for categoria in ("true", "false", "null", "ausente"):
        print(f"  {categoria}: {adesao_total[categoria]}")
    invalidos = {chave: valor for chave, valor in adesao_total.items()
                 if chave not in {"true", "false", "null", "ausente"}}
    for categoria, quantidade in sorted(invalidos.items()):
        print(f"  {categoria}: {quantidade}")
    elegiveis = adesao_total["true"]
    percentual = (elegiveis / total * 100) if total else 0
    print(f"  Elegíveis para consulta principal (true explícito): {elegiveis} ({percentual:.2f}%)")

    print("\n4. DATA DE ATUALIZAÇÃO GLOBAL")
    for data, quantidade in sorted(datas_global.items()):
        print(f"  {data}: {quantidade}")

    print("\n5. VERIFICAÇÕES AUTOMÁTICAS")
    verificacoes = {
        "Quantidade total igual a 2.115": total == 2115,
        "Metadados indicam 2.115 registros": total_metadados == {2115},
        "Metadados indicam 5 páginas": paginas_metadados == {5},
        "Quantidade por página esperada (500, 500, 500, 500, 115)": [
            len(registros) for _, _, registros in paginas
        ] == [500, 500, 500, 500, 115],
        "Todos os registros têm numeroControlePNCPAta": len(ids_conjunto) == total,
        "Não há identificadores repetidos": repeticoes_excedentes == 0,
        "possibilidadeAdesao está preservada sem conversão": (
            sum(adesao_total.values()) == total
        ),
    }
    for descricao, resultado in verificacoes.items():
        print(f"  [{'OK' if resultado else 'ATENÇÃO'}] {descricao}")

    if not all(verificacoes.values()):
        print("\nRESULTADO: há pontos que precisam ser examinados antes de considerar "
              "a exportação íntegra.")
        return 1

    print("\nRESULTADO: os arquivos passaram nas verificações estruturais acima. "
          "Isso valida esta exportação específica, não a cobertura histórica completa "
          "do PNCP nem a semântica temporal do endpoint.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
