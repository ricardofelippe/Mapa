"""Sugere classificações por item de contratação, sem alterar as atas.
Usa as regras lexicais já existentes em sugerir_classificacoes.py.
Saída local: dados/sugestoes_itens_classificacao.json
"""
from __future__ import annotations
import argparse
import json
import re
import sys
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
BASE_ATAS = ROOT / "dados" / "atas_classificacao.json"
ITENS = ROOT / "dados" / "itens_contratacoes_completo.json"
TAXONOMIA = ROOT / "configuracao" / "taxonomia.json"
SAIDA = ROOT / "dados" / "sugestoes_itens_classificacao.json"

sys.path.insert(0, str(ROOT / "scripts"))
from sugerir_classificacoes import REGRAS, normalizar  # reutiliza as regras existentes

CAMPOS_DESCRICAO = (
    "descricao", "descricaoItem", "descricaoDetalhada", "descricaoResumida",
    "objeto", "nome", "especificacao", "especificacaoTecnica",
)

def ler_json(caminho: Path) -> Any:
    if not caminho.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")
    return json.loads(caminho.read_text(encoding="utf-8"))

def descricao_item(item: dict[str, Any]) -> str:
    for campo in CAMPOS_DESCRICAO:
        valor = item.get(campo)
        if isinstance(valor, str) and valor.strip():
            return valor.strip()
    # Alguns retornos da API podem aninhar a descrição em objeto de material/serviço.
    for chave, valor in item.items():
        if any(t in chave.lower() for t in ("descricao", "especificacao")) and isinstance(valor, str) and valor.strip():
            return valor.strip()
    return ""

def main() -> int:
    parser = argparse.ArgumentParser(description="Gera sugestões conservadoras de classificação no nível dos itens.")
    parser.add_argument("--limite", type=int, default=0, help="Limita a quantidade de itens para teste; 0 processa todos.")
    parser.add_argument("--substituir", action="store_true", help="Autoriza substituir relatório anterior.")
    args = parser.parse_args()
    if args.limite < 0:
        raise ValueError("--limite não pode ser negativo.")
    if SAIDA.exists() and not args.substituir:
        raise FileExistsError(f"{SAIDA.name} já existe. Use --substituir para gerar novamente.")

    base = ler_json(BASE_ATAS)
    coleta = ler_json(ITENS)
    tax = ler_json(TAXONOMIA)
    if not isinstance(base, dict) or not isinstance(base.get("registros"), list):
        raise ValueError("atas_classificacao.json deve conter a lista 'registros'.")
    if not isinstance(coleta, dict) or not isinstance(coleta.get("contratacoes"), list):
        raise ValueError("itens_contratacoes_completo.json deve conter a lista 'contratacoes'.")
    classificacoes = {c.get("id"): c for c in tax.get("classificacoes", []) if isinstance(c, dict)}
    regras = {cid: pats for cid, pats in REGRAS.items() if cid in classificacoes}

    atas_por_compra: dict[str, list[str]] = {}
    for ata in base["registros"]:
        if not isinstance(ata, dict):
            continue
        compra = ata.get("numeroControlePNCPCompra")
        ata_id = ata.get("numeroControlePNCPAta")
        if isinstance(compra, str) and compra.strip() and isinstance(ata_id, str) and ata_id.strip():
            atas_por_compra.setdefault(compra.strip(), []).append(ata_id.strip())

    sugestoes, pendencias = [], []
    contagem = Counter()
    total = 0
    contratos_sem_ata = 0
    for contrato in coleta["contratacoes"]:
        if not isinstance(contrato, dict):
            continue
        compra_id = contrato.get("numeroControlePNCPCompra", "")
        atas = atas_por_compra.get(compra_id, [])
        if not atas:
            contratos_sem_ata += 1
        itens = contrato.get("itens", [])
        if not isinstance(itens, list):
            continue
        for item in itens:
            if not isinstance(item, dict):
                continue
            if args.limite and total >= args.limite:
                break
            total += 1
            desc = descricao_item(item)
            item_num = item.get("numeroItem", item.get("numero", item.get("id")))
            chave_item = f"{compra_id}#{item_num if item_num is not None else total}"
            texto = normalizar(desc)
            encontradas = [cid for cid, padroes in regras.items() if any(re.search(p, texto) for p in padroes)] if texto else []
            evidencia = {
                "chaveItem": chave_item,
                "numeroControlePNCPCompra": compra_id,
                "numerosControlePNCPAta": atas,
                "numeroItem": item_num,
                "descricaoOriginal": desc,
            }
            if len(encontradas) == 1 and atas:
                cid = encontradas[0]
                sugestoes.append({
                    **evidencia,
                    "classificacaoId": cid,
                    "classificacaoNome": classificacoes[cid].get("nome"),
                    "familiaId": classificacoes[cid].get("familiaId"),
                    "origem": "regra_lexical_item",
                    "confianca": "media",
                    "status": "sugerido",
                    "observacao": "Sugestão automática; classificação proposta e não validada."
                })
                contagem[cid] += 1
            else:
                motivo = ("descricao_ausente" if not desc else
                          "contratacao_sem_ata_vinculada" if not atas else
                          "sem_correspondencia" if not encontradas else "multiplas_correspondencias")
                pendencias.append({**evidencia, "motivo": motivo,
                                   "classificacoesCandidatas": encontradas, "status": "aberta"})
        if args.limite and total >= args.limite:
            break

    resultado = {
        "metadados": {
            "versao": 1,
            "geradoEm": datetime.now().astimezone().isoformat(timespec="seconds"),
            "fonte": "itens_contratacoes_completo.json",
            "itensAnalisados": total,
            "contratacoesSemAtaVinculada": contratos_sem_ata,
            "naoAplicadoAsAtas": True,
            "naoAlteraDadosOriginais": True,
            "limiteAplicado": args.limite or None,
            "nota": "Sugestões pendentes de validação humana; nenhuma classificação foi aplicada."
        },
        "resumo": {
            "itensComSugestao": len(sugestoes),
            "itensPendentes": len(pendencias),
            "sugestoesPorClassificacao": [
                {"classificacaoId": cid, "nome": classificacoes[cid].get("nome"), "quantidadeItens": qtd}
                for cid, qtd in contagem.most_common()
            ]
        },
        "sugestoes": sugestoes,
        "pendencias": pendencias
    }
    SAIDA.parent.mkdir(parents=True, exist_ok=True)
    temporario = SAIDA.with_suffix(".tmp")
    temporario.write_text(json.dumps(resultado, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    temporario.replace(SAIDA)
    print("ANÁLISE DE ITENS CONCLUÍDA")
    print(f"Itens analisados: {total}")
    print(f"Com sugestão: {len(sugestoes)}")
    print(f"Pendentes: {len(pendencias)}")
    print(f"Contratações sem ata vinculada: {contratos_sem_ata}")
    print(f"Saída: {SAIDA}")
    print("Nenhuma classificação foi aplicada às atas.")
    return 0

if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, KeyError, TypeError, json.JSONDecodeError) as exc:
        print(f"ERRO: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
