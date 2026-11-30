from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import executar_pipeline as pipeline


class ValidacaoPipelineTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.dados = Path(self.temp.name)

    def gravar(self, nome: str, documento: dict) -> None:
        (self.dados / nome).write_text(
            json.dumps(documento, ensure_ascii=False), encoding="utf-8"
        )

    def validar_consulta(self, esperado: list[dict], consultado: dict) -> tuple[int, int]:
        self.gravar("atas_interesse.json", {"resultados": esperado})
        self.gravar("diagnostico_vigencia_saldo_amostra.json", consultado)
        with patch.object(pipeline, "DADOS", self.dados):
            return pipeline.validar_consulta_completa()

    def validar_saida(self, origem: list[dict], priorizadas: list[dict]) -> tuple[int, int]:
        self.gravar("atas_interesse.json", {"resultados": origem})
        self.gravar("atas_priorizadas.json", {"resultados": priorizadas})
        with patch.object(pipeline, "DADOS", self.dados):
            return pipeline.validar_priorizacao()

    def test_consulta_completa_aceita_conjunto_integral(self) -> None:
        registros = [
            {"numeroControlePNCPAta": "ata-1"},
            {"numeroControlePNCPAta": "ata-2"},
        ]
        consulta = {
            "resultados": [
                {"numeroControlePNCPAta": "ata-2"},
                {"numeroControlePNCPAta": "ata-1"},
            ],
            "erros": [],
        }
        self.assertEqual(self.validar_consulta(registros, consulta), (2, 2))

    def test_consulta_rejeita_identificador_duplicado(self) -> None:
        registros = [{"numeroControlePNCPAta": "ata-1"}]
        consulta = {
            "resultados": [
                {"numeroControlePNCPAta": "ata-1"},
                {"numeroControlePNCPAta": "ata-1"},
            ],
            "erros": [],
        }
        with self.assertRaises(RuntimeError):
            self.validar_consulta(registros, consulta)

    def test_consulta_rejeita_erros_de_api(self) -> None:
        registros = [{"numeroControlePNCPAta": "ata-1"}]
        consulta = {
            "resultados": [{"numeroControlePNCPAta": "ata-1"}],
            "erros": [{"numeroControlePNCPAta": "ata-1", "erro": "falha simulada"}],
        }
        with self.assertRaises(RuntimeError):
            self.validar_consulta(registros, consulta)

    def test_priorizacao_aceita_ata_com_avaliacao(self) -> None:
        origem = [{"numeroControlePNCPAta": "ata-1"}]
        saida = [{
            "numeroControlePNCPAta": "ata-1",
            "avaliacoesGrupo": [{"grupo": "Informática", "prioridade": "Alta"}],
        }]
        self.assertEqual(self.validar_saida(origem, saida), (1, 1))

    def test_priorizacao_rejeita_duplicidade(self) -> None:
        origem = [{"numeroControlePNCPAta": "ata-1"}]
        avaliacao = {"grupo": "Informática", "prioridade": "Alta"}
        saida = [
            {"numeroControlePNCPAta": "ata-1", "avaliacoesGrupo": [avaliacao]},
            {"numeroControlePNCPAta": "ata-1", "avaliacoesGrupo": [avaliacao]},
        ]
        with self.assertRaises(ValueError):
            self.validar_saida(origem, saida)

    def test_priorizacao_rejeita_ata_sem_avaliacao(self) -> None:
        origem = [{"numeroControlePNCPAta": "ata-1"}]
        saida = [{"numeroControlePNCPAta": "ata-1", "avaliacoesGrupo": []}]
        with self.assertRaises(ValueError):
            self.validar_saida(origem, saida)

    def test_priorizacao_rejeita_avaliacao_incompleta(self) -> None:
        origem = [{"numeroControlePNCPAta": "ata-1"}]
        saida = [{
            "numeroControlePNCPAta": "ata-1",
            "avaliacoesGrupo": [{"grupo": "Informática"}],
        }]
        with self.assertRaises(ValueError):
            self.validar_saida(origem, saida)


if __name__ == "__main__":
    unittest.main()
