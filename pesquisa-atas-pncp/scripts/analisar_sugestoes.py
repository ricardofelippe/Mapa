"""Resume sugestões e prioriza pendências pelo número de atas."""
import json
from pathlib import Path
from collections import Counter

ROOT = Path(__file__).resolve().parents[1]
ARQ = ROOT / "dados" / "sugestoes_classificacao.json"
TAX = ROOT / "configuracao" / "taxonomia.json"

def main():
    if not ARQ.exists():
        raise FileNotFoundError("Execute primeiro scripts/sugerir_classificacoes.py")
    dados = json.loads(ARQ.read_text(encoding="utf-8"))
    tax = json.loads(TAX.read_text(encoding="utf-8"))
    nomes = {c["id"]: c["nome"] for c in tax.get("classificacoes", [])}

    sugestoes = dados.get("sugestoes", [])
    pendencias = dados.get("pendencias", [])
    por_classe = Counter()
    atas_por_classe = Counter()
    por_motivo = Counter()
    for item in sugestoes:
        cid = item.get("classificacaoId", "")
        por_classe[cid] += 1
        atas_por_classe[cid] += int(item.get("quantidadeAtas", 0))
    for item in pendencias:
        por_motivo[item.get("motivo", "não informado")] += 1

    print("\\nRESUMO DA TRIAGEM — PNCP")
    print("=" * 48)
    print(f"Descrições com sugestão: {len(sugestoes)}")
    print(f"Descrições pendentes:    {len(pendencias)}")
    print("\\nSUGESTÕES POR CLASSIFICAÇÃO")
    for cid, total in por_classe.most_common():
        print(f"{cid} | {nomes.get(cid, 'Classificação não localizada')} | {total} descrições | {atas_por_classe[cid]} atas")

    print("\\nPENDÊNCIAS POR MOTIVO")
    for motivo, total in por_motivo.most_common():
        print(f"{motivo}: {total}")

    print("\\n30 PENDÊNCIAS COM MAIOR QUANTIDADE DE ATAS")
    ordenadas = sorted(pendencias, key=lambda x: int(x.get("quantidadeAtas", 0)), reverse=True)
    for i, item in enumerate(ordenadas[:30], 1):
        desc = " ".join(str(item.get("descricaoOriginal", "")).split())
        if len(desc) > 180:
            desc = desc[:177] + "..."
        print(f"{i:02d}. [{item.get('quantidadeAtas', 0)} atas] {desc}")

    print("\\nNenhuma classificação foi aplicada. Relatório apenas analítico.")

if __name__ == "__main__":
    main()
