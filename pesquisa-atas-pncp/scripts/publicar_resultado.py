"""Prepara o resultado local validado para publicação no GitHub Pages.

Execute depois de concluir com sucesso executar_pipeline.py:
    python scripts/publicar_resultado.py

O script não coleta nem classifica dados. Apenas valida o relatório e o
JSON final e copia o resultado para publicacao/ usando gravação atômica.
"""
from __future__ import annotations

import json
import os
import tempfile
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
DADOS = ROOT / "dados"
PUBLICACAO = ROOT / "publicacao"
ARQUIVO_RESULTADO = DADOS / "atas_priorizadas.json"
ARQUIVO_RELATORIO = DADOS / "relatorio_ultima_execucao.json"
DESTINO = PUBLICACAO / "atas_priorizadas.json"


def carregar_json(caminho: Path) -> dict[str, Any]:
    if not caminho.is_file() or caminho.stat().st_size == 0:
        raise FileNotFoundError(f"Arquivo ausente ou vazio: {caminho}")
    documento = json.loads(caminho.read_text(encoding="utf-8"))
    if not isinstance(documento, dict):
        raise ValueError(f"Esperado objeto JSON em {caminho.name}.")
    return documento


def validar_publicacao() -> dict[str, Any]:
    relatorio = carregar_json(ARQUIVO_RELATORIO)
    if relatorio.get("status") != "sucesso":
        raise RuntimeError(
            "A última execução não está marcada como sucesso. "
            "Nenhum resultado será preparado para publicação."
        )

    documento = carregar_json(ARQUIVO_RESULTADO)
    resultados = documento.get("resultados")
    if not isinstance(resultados, list) or not resultados:
        raise ValueError("O resultado não contém uma lista 'resultados' válida e não vazia.")

    ids: list[str] = []
    for indice, ata in enumerate(resultados, start=1):
        if not isinstance(ata, dict):
            raise ValueError(f"Registro {indice} não é um objeto JSON.")
        identificador = ata.get("numeroControlePNCPAta")
        if not isinstance(identificador, str) or not identificador.strip():
            raise ValueError(f"Registro {indice} não possui numeroControlePNCPAta válido.")
        ids.append(identificador)
        avaliacoes = ata.get("avaliacoesGrupo")
        if not isinstance(avaliacoes, list) or not avaliacoes:
            raise ValueError(f"Ata {identificador} não possui avaliações de grupo.")
        for avaliacao in avaliacoes:
            if (
                not isinstance(avaliacao, dict)
                or not isinstance(avaliacao.get("grupo"), str)
                or not avaliacao["grupo"].strip()
                or not isinstance(avaliacao.get("prioridade"), str)
                or not avaliacao["prioridade"].strip()
            ):
                raise ValueError(f"Ata {identificador} possui avaliação incompleta.")

    if len(ids) != len(set(ids)):
        raise ValueError("O resultado contém identificadores de atas duplicados.")

    quantidade = relatorio.get("atasPriorizadas")
    if quantidade != len(resultados):
        raise ValueError(
            "A quantidade do relatório não corresponde ao JSON priorizado: "
            f"{quantidade!r} != {len(resultados)}."
        )
    return documento


def gravar_atomico(destino: Path, conteudo: str) -> None:
    destino.parent.mkdir(parents=True, exist_ok=True)
    descritor, nome = tempfile.mkstemp(
        prefix=f".{destino.stem}_", suffix=".tmp", dir=destino.parent
    )
    temporario = Path(nome)
    try:
        with os.fdopen(descritor, "w", encoding="utf-8", newline="\n") as arquivo:
            arquivo.write(conteudo)
            arquivo.flush()
            os.fsync(arquivo.fileno())
        os.replace(temporario, destino)
    finally:
        temporario.unlink(missing_ok=True)


def main() -> int:
    documento = validar_publicacao()
    conteudo = json.dumps(documento, ensure_ascii=False, indent=2) + "\n"
    gravar_atomico(DESTINO, conteudo)
    print(f"Resultado validado preparado para publicação: {DESTINO}")
    print(f"Atas publicáveis: {len(documento['resultados'])}")
    print("Próximo passo: revisar o arquivo, fazer commit e push pelo GitHub Desktop.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
