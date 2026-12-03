"""Diagnóstico leve da estrutura da base local de itens de contratações PNCP.

Lê o JSON em streaming (sem carregar a base inteira na memória), não altera
nenhum dado operacional e gera um relatório pequeno, adequado para compartilhar.

Execução, na pasta pesquisa-atas-pncp:
    python scripts/diagnosticar_estrutura_itens.py

Opções:
    --arquivo CAMINHO   Base JSON (padrão: dados/itens_contratacoes_completo.json)
    --saida CAMINHO     Relatório (padrão: dados/diagnostico_estrutura_itens.json)
    --amostras N        Quantidade máxima de exemplos (padrão: 3)
"""
from __future__ import annotations

import argparse
import json
import sys
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
ENTRADA_PADRAO = ROOT / "dados" / "itens_contratacoes_completo.json"
SAIDA_PADRAO = ROOT / "dados" / "diagnostico_estrutura_itens.json"

CAMPOS_AMOSTRA = (
    "numeroItem", "numero", "descricao", "descricaoItem", "quantidade",
    "unidadeMedida", "unidadeMedidaNome", "situacaoCompraItemNome",
    "situacaoCompraItem", "materialOuServico", "tipoBeneficio",
)


def valor_curto(valor: Any, limite: int = 180) -> Any:
    """Retorna apenas valores escalares curtos; nunca expõe objetos aninhados."""
    if valor is None or isinstance(valor, (bool, int, float)):
        return valor
    if isinstance(valor, str):
        texto = " ".join(valor.split())
        return texto if len(texto) <= limite else texto[:limite] + "…"
    if isinstance(valor, list):
        return f"<lista com {len(valor)} elemento(s)>"
    if isinstance(valor, dict):
        return "<objeto>"
    return f"<{type(valor).__name__}>"


def analisar_arquivo(caminho: Path, limite_amostras: int = 3) -> dict[str, Any]:
    try:
        import ijson
    except ImportError as exc:
        raise RuntimeError(
            "Dependência ijson ausente. Execute: python -m pip install -r requirements.txt"
        ) from exc

    if not caminho.is_file():
        raise FileNotFoundError(f"Base não encontrada: {caminho}")

    tamanho = caminho.stat().st_size
    contratos = 0
    itens_total = 0
    contratos_com_itens = 0
    contratos_sem_itens = 0
    contratos_com_erro = 0
    campos_contratacao: Counter[str] = Counter()
    campos_item: Counter[str] = Counter()
    amostras: list[dict[str, Any]] = []

    # ijson percorre somente a lista de contratações, sem materializar o JSON inteiro.
    with caminho.open("rb") as arquivo:
        try:
            for contrato in ijson.items(arquivo, "contratacoes.item"):
                if not isinstance(contrato, dict):
                    continue
                contratos += 1
                campos_contratacao.update(contrato.keys())
                if contrato.get("statusConsulta") not in (None, "sucesso"):
                    contratos_com_erro += 1

                itens = contrato.get("itens")
                if not isinstance(itens, list) or not itens:
                    contratos_sem_itens += 1
                    continue

                contratos_com_itens += 1
                itens_total += len(itens)
                for item in itens:
                    if not isinstance(item, dict):
                        continue
                    campos_item.update(item.keys())
                    if len(amostras) < limite_amostras:
                        exemplo = {
                            campo: valor_curto(item[campo])
                            for campo in CAMPOS_AMOSTRA
                            if campo in item
                        }
                        amostras.append({
                            "contratacaoAmostra": contratos,
                            "camposDisponiveis": sorted(item.keys()),
                            "valoresExemplo": exemplo,
                        })
        except Exception as exc:
            raise ValueError(
                "Não foi possível percorrer 'contratacoes' como uma lista JSON. "
                "A base original não foi modificada. Detalhe: " + str(exc)
            ) from exc

    if contratos == 0:
        raise ValueError(
            "Nenhuma contratação foi lida em 'contratacoes'. "
            "Confirme se o arquivo corresponde à saída do coletor."
        )

    return {
        "metadados": {
            "versao": 1,
            "geradoEm": datetime.now().astimezone().isoformat(timespec="seconds"),
            "arquivoAnalisado": caminho.name,
            "tamanhoBytes": tamanho,
            "tamanhoMiB": round(tamanho / (1024 * 1024), 2),
            "metodo": "leitura JSON em streaming com ijson",
            "baseAlterada": False,
        },
        "resumo": {
            "contratacoesLidas": contratos,
            "contratacoesComItens": contratos_com_itens,
            "contratacoesSemItens": contratos_sem_itens,
            "contratacoesComStatusDiferenteDeSucesso": contratos_com_erro,
            "itensLidos": itens_total,
        },
        "campos": {
            "contratacao": [
                {"nome": nome, "ocorrencias": quantidade}
                for nome, quantidade in campos_contratacao.most_common()
            ],
            "item": [
                {"nome": nome, "ocorrencias": quantidade}
                for nome, quantidade in campos_item.most_common()
            ],
        },
        "amostrasItens": amostras,
    }


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Inspeciona a estrutura da base de itens PNCP sem carregá-la inteira."
    )
    parser.add_argument("--arquivo", type=Path, default=ENTRADA_PADRAO)
    parser.add_argument("--saida", type=Path, default=SAIDA_PADRAO)
    parser.add_argument("--amostras", type=int, default=3)
    args = parser.parse_args()

    if args.amostras < 1 or args.amostras > 10:
        raise ValueError("--amostras deve estar entre 1 e 10.")

    relatorio = analisar_arquivo(args.arquivo, args.amostras)
    args.saida.parent.mkdir(parents=True, exist_ok=True)
    temporario = args.saida.with_suffix(args.saida.suffix + ".tmp")
    temporario.write_text(
        json.dumps(relatorio, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    temporario.replace(args.saida)

    print("DIAGNÓSTICO CONCLUÍDO")
    print(json.dumps(relatorio, ensure_ascii=False, indent=2))
    print(f"\nRelatório salvo em: {args.saida}")
    print("A base original não foi alterada.")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, RuntimeError) as exc:
        print(f"ERRO: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
