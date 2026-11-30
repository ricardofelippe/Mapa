"""Gera sugestões conservadoras de classificação a partir do catálogo local.

Não altera atas_classificacao.json, catálogo ou arquivos operacionais existentes.
Saída: dados/sugestoes_classificacao.json
"""
from __future__ import annotations
import argparse
import json
import re
import sys
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
TAXONOMIA = ROOT / "configuracao" / "taxonomia.json"
CATALOGO = ROOT / "dados" / "catalogo_objetos.json"
SAIDA = ROOT / "dados" / "sugestoes_classificacao.json"

# Regras deliberadamente específicas. Um único grupo compatível gera sugestão;
# múltiplos grupos ou ausência de correspondência geram pendência.
REGRAS = {
    "C000001": [r"\bcomputadores?\b", r"\bnotebooks?\b", r"\bestacoes? de trabalho\b"],
    "C000002": [r"\bimpressoras?\b", r"\bscanners?\b"],
    "C000003": [r"\bmonitores?\b", r"\bteclados?\b", r"\bmouses?\b", r"\bmemorias? ram\b", r"\bperifericos? de informatica\b"],
    "C000004": [r"\blicencas? de software\b", r"\bsoftwares?\b", r"\bsistemas? informatizados?\b", r"\bplataformas? digitais?\b", r"\badobe\b", r"\bautodesk\b"],
    "C000005": [r"\broteadores?\b", r"\bswitch(?:es)?\b", r"\bservidores?\b", r"\bredes? de computadores\b", r"\bcabeamento estruturado\b"],
    "C000006": [r"\bmaquinas? industriais?\b", r"\bequipamentos? industriais?\b"],
    "C000007": [r"\bequipamentos? de oficina\b", r"\bmaquinas? de solda\b", r"\bcompressores? de ar\b"],
    "C000008": [r"\bferramentas? (?:manuais?|eletricas?)\b", r"\bfuradeiras?\b", r"\besmerilhadeiras?\b", r"\bparafusadeiras?\b", r"\bbrocas? de alta rotacao\b"],
    "C000009": [r"\bar condicionado\b", r"\bar-condicionado\b", r"\bclimatizacao\b", r"\brefrigeracao\b", r"\bventiladores?\b", r"\bbebedouros?\b"],
    "C000010": [r"\bgeladeiras?\b", r"\bfreezers?\b", r"\bfrigobares?\b", r"\bmaquinas? de lavar\b"],
    "C000011": [r"\bveiculos?\b", r"\bautomoveis?\b", r"\bcaminhoes?\b", r"\bonibus\b", r"\bempilhadeiras?\b"],
    "C000012": [r"\bpneus?\b", r"\bpecas? automotivas?\b", r"\bcomponentes? para veiculos\b"],
    "C000013": [r"\bmobiliario\b", r"\bmoveis? (?:administrativos?|de escritorio)\b", r"\bmesas? (?:de )?escritorio\b", r"\bcadeiras? (?:de )?escritorio\b", r"\barmarios?\b", r"\bsofas?\b"],
    "C000014": [r"\bmobiliario escolar\b", r"\bcarteiras? escolares?\b", r"\bconjunto aluno\b"],
    "C000015": [r"\butensilios? de copa\b", r"\butensilios? de cozinha\b", r"\btalheres\b", r"\bpanelas?\b", r"\bpratos? de mesa\b"],
    "C000016": [r"\bequipamentos? de cozinha\b", r"\bfornos? industriais?\b", r"\bfogoes? industriais?\b", r"\bcozinhas? industriais?\b"],
    "C000017": [r"\bmaterial de expediente\b", r"\bpapelaria\b", r"\bcanetas?\b", r"\bpapel sulfite\b", r"\bpastas?(?: de)? arquivo\b", r"\bfita adesiva\b"],
    "C000018": [r"\bembalagens?\b", r"\bacondicionamento\b", r"\bcaixas? de papelao\b", r"\bdescartaveis?\b"],
    "C000019": [r"\bmaterial de limpeza\b", r"\bprodutos? de limpeza\b", r"\bhigienizacao de ambientes\b"],
    "C000020": [r"\bmaterial de construcao\b", r"\bcimento\b", r"\bareia\b", r"\bblocos? de concreto\b", r"\balvenaria\b", r"\bargamassas?\b", r"\bpregos?(?: com cabeca)?\b"],
    "C000021": [r"\bmaterial eletrico\b", r"\bfios? e cabos eletricos\b", r"\bdisjuntor(?:es)?\b", r"\binterruptor(?:es)?\b", r"\btomadas?\b", r"\blampadas?\b"],
    "C000022": [r"\bmaterial hidraulico\b", r"\btubulacoes?\b", r"\bconex(?:ao|oes) hidraulic(?:a|as)\b", r"\bvalvulas?\b", r"\btorneiras?\b"],
    "C000023": [r"\btintas?\b", r"\bmaterial de pintura\b", r"\bvernizes?\b", r"\blixas?\b"],
    "C000024": [r"\bvidrarias? de laboratorio\b", r"\bbéqueres?\b", r"\bpipetas?\b", r"\bbalões volumetricos\b"],
    "C000025": [r"\breagentes?\b", r"\bprodutos quimicos laboratoriais\b", r"\bsolucoes padrao\b"],
    "C000026": [r"\bequipamentos? de laboratorio\b", r"\bequipamentos? cientificos?\b", r"\binstrumentos? de medicao\b"],
    "C000027": [r"\bsementes?\b", r"\bfertilizantes?\b", r"\badubos?\b", r"\binsumos agricolas\b"],
    "C000028": [r"\bracoes?\b", r"\bnutricao animal\b", r"\balimentacao animal\b"],
    "C000029": [r"\btratores? agricolas?\b", r"\bimplementos? agricolas?\b", r"\brocadeiras? agricolas?\b"],
    "C000030": [r"\bmaterial grafico\b", r"\bimpressos?\b", r"\bcomunicacao visual\b", r"\bbanners?\b"],
    "C000031": [r"\bequipamentos? de audio\b", r"\bequipamentos? de video\b", r"\btelevisor(?:es)?\b", r"\btvs?\b", r"\bcameras? fotograficas?\b", r"\bmicrofones?\b", r"\bcaixas? de som\b"],
    "C000032": [r"\bequipamentos? de protecao individual\b", r"\bepis\b", r"\bdetectores? de metais\b", r"\bcftv\b", r"\bcontrole de acesso\b", r"\bcadeados?\b"],
    "C000033": [r"\buniformes?\b", r"\bvestuario profissional\b", r"\broupas? profissionais\b"],
    "C000034": [r"\bcama mesa e banho\b", r"\broupas? de cama\b", r"\btoalhas?\b", r"\btecidos?\b", r"\bcortinas?\b"],
    "C000035": [r"\bmaterial esportivo\b", r"\bequipamentos? esportivos?\b", r"\bartigos? esportivos?\b"],
    "C000036": [r"\bacervo bibliografico\b", r"\blivros?\b", r"\bperiodicos?\b"],
    "C000037": [r"\bagenciamento de passagens\b", r"\bagenciamento de viagens\b"],
    "C000038": [r"\bapoio tecnico administrativo\b", r"\bservicos? de apoio administrativo\b"],
}

def normalizar(texto: str) -> str:
    import unicodedata
    texto = unicodedata.normalize("NFKD", texto.lower())
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", texto).strip()

def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--substituir", action="store_true",
                        help="autoriza substituir uma saída anterior deste mesmo gerador")
    args = parser.parse_args()
    for p in (TAXONOMIA, CATALOGO):
        if not p.is_file():
            raise FileNotFoundError(f"Arquivo necessário não encontrado: {p}")
    if SAIDA.exists() and not args.substituir:
        raise FileExistsError(f"{SAIDA.name} já existe. Preserve-o ou use --substituir conscientemente.")

    tax = json.loads(TAXONOMIA.read_text(encoding="utf-8"))
    catalogo = json.loads(CATALOGO.read_text(encoding="utf-8"))
    ids = {c["id"] for c in tax.get("classificacoes", [])}
    regras_validas = {cid: pats for cid, pats in REGRAS.items() if cid in ids}

    sugestoes, pendencias = [], []
    for obj in catalogo.get("objetos", []):
        original = obj.get("objetoContratacao", "")
        chave = normalizar(original)
        qtd = int(obj.get("quantidadeAtas", 0))
        encontrados = [
            cid for cid, padroes in regras_validas.items()
            if any(re.search(p, chave) for p in padroes)
        ]
        base = {
            "descricaoOriginal": original,
            "quantidadeAtas": qtd,
        }
        if len(encontrados) == 1:
            sugestoes.append({
                **base,
                "classificacaoId": encontrados[0],
                "origem": "regra_lexical",
                "confianca": "media",
                "status": "sugerido",
            })
        else:
            pendencias.append({
                **base,
                "motivo": "sem_correspondencia" if not encontrados else "multiplas_correspondencias",
                "classificacoesCandidatas": encontrados,
                "status": "aberta",
            })

    resultado = {
        "metadados": {
            "versao": 1,
            "geradoEm": datetime.now().astimezone().isoformat(timespec="seconds"),
            "catalogoAtas": catalogo.get("metadados", {}).get("quantidadeAtasAnalisadas"),
            "descricoesAnalisadas": len(catalogo.get("objetos", [])),
            "regra": "Sugestões lexicais não validadas; múltiplas correspondências e ausência de correspondência ficam pendentes.",
            "naoAplicadoAsAtas": True,
        },
        "resumo": {
            "descricoesComSugestao": len(sugestoes),
            "descricoesPendentes": len(pendencias),
            "atasNasDescricoesSugeridas": sum(x["quantidadeAtas"] for x in sugestoes),
            "atasNasDescricoesPendentes": sum(x["quantidadeAtas"] for x in pendencias),
        },
        "sugestoes": sugestoes,
        "pendencias": pendencias,
    }
    SAIDA.parent.mkdir(parents=True, exist_ok=True)
    tmp = SAIDA.with_suffix(".tmp")
    tmp.write_text(json.dumps(resultado, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    tmp.replace(SAIDA)
    print("SUGESTÕES GERADAS")
    print(f"Descrições analisadas: {len(catalogo.get('objetos', []))}")
    print(f"Com sugestão: {len(sugestoes)}")
    print(f"Pendentes: {len(pendencias)}")
    print(f"Saída: {SAIDA}")
    print("Nenhuma sugestão foi aplicada às atas.")
    return 0

if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, KeyError, TypeError) as exc:
        print(f"ERRO: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
