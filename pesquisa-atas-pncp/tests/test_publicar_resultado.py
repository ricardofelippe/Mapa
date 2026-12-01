from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import publicar_resultado as publicador


class PublicacaoLocalTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.dados = self.root / "dados"
        self.publicacao = self.root / "publicacao"
        self.dados.mkdir()
        self.documento = {
            "resultados": [{
                "numeroControlePNCPAta": "ata-1",
                "avaliacoesGrupo": [{"grupo": "Informática", "prioridade": "Alta"}],
            }]
        }
        self.relatorio = {
            "status": "sucesso",
            "atasPriorizadas": 1,
        }
        (self.dados / "atas_priorizadas.json").write_text(
            json.dumps(self.documento), encoding="utf-8"
        )
        (self.dados / "relatorio_ultima_execucao.json").write_text(
            json.dumps(self.relatorio), encoding="utf-8"
        )
        self.patchers = [
            patch.object(publicador, "DADOS", self.dados),
            patch.object(publicador, "PUBLICACAO", self.publicacao),
            patch.object(publicador, "ARQUIVO_RESULTADO", self.dados / "atas_priorizadas.json"),
            patch.object(publicador, "ARQUIVO_RELATORIO", self.dados / "relatorio_ultima_execucao.json"),
            patch.object(publicador, "DESTINO", self.publicacao / "atas_priorizadas.json"),
        ]
        for item in self.patchers:
            item.start()
            self.addCleanup(item.stop)

    def test_aceita_resultado_validado(self) -> None:
        resultado = publicador.validar_publicacao()
        self.assertEqual(len(resultado["resultados"]), 1)

    def test_recusa_relatorio_com_falha(self) -> None:
        self.relatorio["status"] = "falha"
        (self.dados / "relatorio_ultima_execucao.json").write_text(
            json.dumps(self.relatorio), encoding="utf-8"
        )
        with self.assertRaises(RuntimeError):
            publicador.validar_publicacao()

    def test_recusa_ata_sem_avaliacao(self) -> None:
        self.documento["resultados"][0]["avaliacoesGrupo"] = []
        (self.dados / "atas_priorizadas.json").write_text(
            json.dumps(self.documento), encoding="utf-8"
        )
        with self.assertRaises(ValueError):
            publicador.validar_publicacao()

    def test_recusa_identificadores_duplicados(self) -> None:
        self.documento["resultados"].append(dict(self.documento["resultados"][0]))
        self.relatorio["atasPriorizadas"] = 2
        (self.dados / "atas_priorizadas.json").write_text(
            json.dumps(self.documento), encoding="utf-8"
        )
        (self.dados / "relatorio_ultima_execucao.json").write_text(
            json.dumps(self.relatorio), encoding="utf-8"
        )
        with self.assertRaises(ValueError):
            publicador.validar_publicacao()

    def test_publica_com_gravacao_atomica(self) -> None:
        resultado = publicador.validar_publicacao()
        publicador.gravar_atomico(
            publicador.DESTINO,
            json.dumps(resultado, ensure_ascii=False) + "\\n",
        )
        publicado = json.loads(publicador.DESTINO.read_text(encoding="utf-8"))
        self.assertEqual(publicado["resultados"][0]["numeroControlePNCPAta"], "ata-1")


if __name__ == "__main__":
    unittest.main()
