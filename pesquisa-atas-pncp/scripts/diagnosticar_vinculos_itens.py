"""Audita o vínculo entre itens de contratações e atas e a qualidade dos campos da síntese.

Execução na pasta pesquisa-atas-pncp:
    python scripts/diagnosticar_vinculos_itens.py

O relatório é agregado: não exporta identificadores, descrições nem valores individuais.
A base operacional é somente lida; nenhum arquivo de origem é alterado.
"""
from __future__ import annotations

import argparse
import json
import sys
from collections import Counter
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Iterator

ROOT = Path(__file__).resolve().parents[1]
ATAS_PADRAO = ROOT / "dados" / "atas_classificacao.json"
ITENS_PADRAO = ROOT / "dados" / "itens_contratacoes_completo.json"
SAIDA_PADRAO = ROOT / "dados" / "diagnostico_vinculos_itens.json"

CAMPOS_SINTESE = (
    "descricao", "quantidade", "unidadeMedida",
    "valorUnitarioEstimado", "valorTotal", "orcamentoSigiloso",
)


def carregar_atas(caminho: Path) -> tuple[dict[str, set[str]], dict[str, int], dict[str, int]]:
    if not caminho.is_file():
        raise FileNotFoundError(f"Cadastro de atas não encontrado: {caminho}")
    doc = json.loads(caminho.read_text(encoding="utf-8"))
    registros = doc.get("registros") if isinstance(doc, dict) else None
    if not isinstance(registros, list):
        raise ValueError("atas_classificacao.json deve conter a lista 'registros'.")

    atas_por_compra: dict[str, set[str]] = {}
    ocorrencias_compra: Counter[str] = Counter()
    ocorrencias_ata: Counter[str] = Counter()
    registros_validos = 0
    sem_compra = 0
    sem_ata = 0
    for ata in registros:
        if not isinstance(ata, dict):
            continue
        registros_validos += 1
        compra = ata.get("numeroControlePNCPCompra")
        ata_id = ata.get("numeroControlePNCPAta")
        compra = compra.strip() if isinstance(compra, str) else ""
        ata_id = ata_id.strip() if isinstance(ata_id, str) else ""
        if not compra:
            sem_compra += 1
        if not ata_id:
            sem_ata += 1
        if compra:
            ocorrencias_compra[compra] += 1
            if ata_id:
                atas_por_compra.setdefault(compra, set()).add(ata_id)
        if ata_id:
            ocorrencias_ata[ata_id] += 1

    estatisticas = {
        "registrosValidos": registros_validos,
        "registrosSemNumeroControlePNCPCompra": sem_compra,
        "registrosSemNumeroControlePNCPAta": sem_ata,
        "comprasComMaisDeUmRegistroDeAta": sum(v > 1 for v in ocorrencias_compra.values()),
        "identificadoresDeAtaDuplicados": sum(v > 1 for v in ocorrencias_ata.values()),
    }
    return atas_por_compra, dict(ocorrencias_compra), estatisticas


def classificar_valor(valor: Any) -> str:
    """Classifica um valor sem arredondar nem converter ausência em zero."""
    if valor is None:
        return "nulo"
    if isinstance(valor, bool):
        return "invalido"
    try:
        numero = Decimal(str(valor).strip())
    except (InvalidOperation, ValueError, TypeError, AttributeError):
        return "invalido"
    if not numero.is_finite():
        return "invalido"
    if numero == 0:
        return "zero"
    if numero < 0:
        return "negativo"
    return "positivo"


def campo_texto(item: dict[str, Any], campo: str) -> str:
    if campo not in item:
        return "ausente"
    valor = item[campo]
    if valor is None:
        return "nulo"
    return "presente" if isinstance(valor, str) and bool(valor.strip()) else "invalido"


def campo_quantidade(item: dict[str, Any]) -> str:
    if "quantidade" not in item:
        return "ausente"
    valor = item["quantidade"]
    if valor is None:
        return "nulo"
    if isinstance(valor, bool):
        return "invalido"
    try:
        numero = Decimal(str(valor).strip())
    except (InvalidOperation, ValueError, TypeError, AttributeError):
        return "invalido"
    if not numero.is_finite():
        return "invalido"
    if numero == 0:
        return "zero"
    if numero < 0:
        return "negativo"
    return "positivo"


def iterar_contratacoes(caminho: Path) -> Iterator[dict[str, Any]]:
    try:
        import ijson
    except ImportError as exc:
        raise RuntimeError(
            "Dependência ijson ausente. Execute: python -m pip install -r requirements.txt"
        ) from exc
    if not caminho.is_file():
        raise FileNotFoundError(f"Base de itens não encontrada: {caminho}")
    with caminho.open("rb") as arquivo:
        for registro in ijson.items(arquivo, "contratacoes.item"):
            if isinstance(registro, dict):
                yield registro


def auditar(arquivo_atas: Path, arquivo_itens: Path) -> dict[str, Any]:
    atas_por_compra, ocorrencias_compra, estat_atas = carregar_atas(arquivo_atas)
    compras_vistas: set[str] = set()
    compras_com_ata: set[str] = set()
    compras_sem_ata: set[str] = set()
    compras_com_multiplas_atas: set[str] = set()
    compras_duplicadas_na_coleta: set[str] = set()
    itens_total = 0
    itens_sem_chave_compra = 0
    itens_com_compra_sem_ata = 0
    itens_com_compra_com_ata = 0
    status_contratacao: Counter[str] = Counter()
    campos: dict[str, Counter[str]] = {
        nome: Counter() for nome in CAMPOS_SINTESE
    }
    sigilo: Counter[str] = Counter()
    valores_sigilosos: dict[str, Counter[str]] = {\n        "valorUnitarioEstimado": Counter(), "valorTotal": Counter()\n    }

    for contrato in iterar_contratacoes(arquivo_itens):
        chave = contrato.get("numeroControlePNCPCompra")
        chave = chave.strip() if isinstance(chave, str) else ""
        status_contratacao[str(contrato.get("statusConsulta", "não informado"))] += 1
        if not chave:
            pass
        else:
            if chave in compras_vistas:
                compras_duplicadas_na_coleta.add(chave)
            compras_vistas.add(chave)
            vinculadas = atas_por_compra.get(chave, set())
            if len(vinculadas) == 0:
                compras_sem_ata.add(chave)
            elif len(vinculadas) == 1:
                compras_com_ata.add(chave)
            else:
                compras_com_multiplas_atas.add(chave)

        itens = contrato.get("itens")
        if not isinstance(itens, list):
            continue
        for item in itens:
            if not isinstance(item, dict):
                continue
            itens_total += 1
            if not chave:
                itens_sem_chave_compra += 1
            elif atas_por_compra.get(chave):
                itens_com_compra_com_ata += 1
            else:
                itens_com_compra_sem_ata += 1

            for campo in ("descricao", "unidadeMedida"):
                campos[campo][campo_texto(item, campo)] += 1
            campos["quantidade"][campo_quantidade(item)] += 1

            sigilo_valor = item.get("orcamentoSigiloso")
            if "orcamentoSigiloso" not in item:
                sigilo["ausente"] += 1
            elif sigilo_valor is True:
                sigilo["sigiloso"] += 1
            elif sigilo_valor is False:
                sigilo["nao_sigiloso"] += 1
            elif sigilo_valor is None:
                sigilo["nulo"] += 1
            else:
                sigilo["invalido"] += 1

            for campo in ("valorUnitarioEstimado", "valorTotal"):
                valor = item.get(campo)
                if sigilo_valor is True:
                    # Não examina nem classifica conteúdo de valor protegido.
                    valores_sigilosos[campo]["presente" if campo in item else "ausente"] += 1
                    continue
                campos[campo][
                    "ausente" if campo not in item else classificar_valor(valor)
                ] += 1

    total_compras = len(compras_vistas)
    total_com_ata = len(compras_com_ata) + len(compras_com_multiplas_atas)
    return {
        "metadados": {
            "versao": 1,
            "geradoEm": datetime.now().astimezone().isoformat(timespec="seconds"),
            "arquivoAtas": arquivo_atas.name,
            "arquivoItens": arquivo_itens.name,
            "metodo": "leitura em streaming da base de itens; cadastro de atas carregado para indexação",
            "baseOriginalAlterada": False,
            "escopoCampos": list(CAMPOS_SINTESE),
            "observacao": "Relatório agregado, sem identificadores, descrições ou valores individuais.",
        },
        "vinculo": {
            **estat_atas,
            "contratacoesUnicasNaBaseDeItens": total_compras,
            "contratacoesComUmaAtaVinculada": len(compras_com_ata),
            "contratacoesComMultiplasAtasVinculadas": len(compras_com_multiplas_atas),
            "contratacoesSemAtaVinculada": len(compras_sem_ata),
            "contratacoesComNumeroControleDuplicadoNaColeta": len(compras_duplicadas_na_coleta),
            "contratacoesComAlgumaAtaVinculada": total_com_ata,
            "percentualContratacoesComAtaVinculada": round(total_com_ata / total_compras * 100, 2) if total_compras else 0,
            "itensComCompraSemChave": itens_sem_chave_compra,
            "itensComCompraVinculadaAAlgumaAta": itens_com_compra_com_ata,
            "itensComCompraSemAtaVinculada": itens_com_compra_sem_ata,
        },
        "itens": {
            "total": itens_total,
            "campos": {
                nome: dict(contagem)
                for nome, contagem in campos.items()
            },
            "orcamentoSigiloso": dict(sigilo),
            "camposValorSobSigilo": {nome: dict(contagem) for nome, contagem in valores_sigilosos.items()},
        },
        "statusConsultaContratacoes": dict(status_contratacao),
    }


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Audita vínculo compra-ata e qualidade dos campos da síntese de itens."
    )
    parser.add_argument("--atas", type=Path, default=ATAS_PADRAO)
    parser.add_argument("--itens", type=Path, default=ITENS_PADRAO)
    parser.add_argument("--saida", type=Path, default=SAIDA_PADRAO)
    args = parser.parse_args()

    relatorio = auditar(args.atas, args.itens)
    args.saida.parent.mkdir(parents=True, exist_ok=True)
    temporario = args.saida.with_suffix(args.saida.suffix + ".tmp")
    temporario.write_text(
        json.dumps(relatorio, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    temporario.replace(args.saida)

    print("AUDITORIA DE VÍNCULOS E CAMPOS CONCLUÍDA")
    print(json.dumps(relatorio, ensure_ascii=False, indent=2))
    print(f"\nRelatório salvo em: {args.saida}")
    print("As bases originais não foram alteradas.")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, RuntimeError, json.JSONDecodeError) as exc:
        print(f"ERRO: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
