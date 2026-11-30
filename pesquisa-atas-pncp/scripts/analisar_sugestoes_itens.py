"""Resume e prioriza sugestões de classificação no nível dos itens."""
import argparse
import json
from collections import Counter, defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
ARQUIVO = ROOT / "dados" / "sugestoes_itens_classificacao.json"

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--top", type=int, default=30, help="Quantidade de descrições pendentes a exibir")
    args = parser.parse_args()
    if not ARQUIVO.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {ARQUIVO}")
    dados = json.loads(ARQUIVO.read_text(encoding="utf-8"))
    sugestoes = dados.get("sugestoes", [])
    pendencias = dados.get("pendencias", [])
    por_classe = Counter()
    nomes = {}
    for s in sugestoes:
        cid = s.get("classificacaoId", "SEM_ID")
        por_classe[cid] += 1
        nomes[cid] = s.get("classificacaoNome", cid)
    motivos = Counter(p.get("motivo", "não informado") for p in pendencias)
    descricoes = defaultdict(lambda: {"quantidade": 0, "motivos": Counter()})
    for p in pendencias:
        desc = " ".join((p.get("descricaoOriginal") or "").split()) or "[sem descrição]"
        descricoes[desc]["quantidade"] += 1
        descricoes[desc]["motivos"][p.get("motivo", "não informado")] += 1

    print("\nRESUMO DA CLASSIFICAÇÃO DOS ITENS — PNCP")
    print("=" * 48)
    print(f"Itens analisados: {len(sugestoes) + len(pendencias)}")
    print(f"Com sugestão: {len(sugestoes)}")
    print(f"Pendentes: {len(pendencias)}")
    print("\nSUGESTÕES POR CLASSIFICAÇÃO")
    for cid, qtd in por_classe.most_common():
        print(f"{cid} | {nomes[cid]} | {qtd} itens")
    print("\nPENDÊNCIAS POR MOTIVO")
    for motivo, qtd in motivos.most_common():
        print(f"{motivo}: {qtd}")
    print(f"\n{args.top} DESCRIÇÕES PENDENTES MAIS RECORRENTES")
    ranking = sorted(descricoes.items(), key=lambda x: (-x[1]["quantidade"], x[0]))
    for i, (desc, info) in enumerate(ranking[:args.top], 1):
        print(f"{i:02d}. [{info['quantidade']} itens] {desc[:260]}")
    print(f"\nDescrições pendentes distintas: {len(descricoes)}")
    print("Relatório apenas analítico. Nenhuma classificação foi aplicada.")

if __name__ == "__main__":
    main()
