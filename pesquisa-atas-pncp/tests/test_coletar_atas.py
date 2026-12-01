from __future__ import annotations

import sys
import unittest
from unittest.mock import patch

ROOT = __import__("pathlib").Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import coletar_atas as coletor


class ColetaPaginadaTests(unittest.TestCase):
    def test_metadados_alterados_interrompem_tentativa_atual(self) -> None:
        primeira = {
            "totalPaginas": 2,
            "totalRegistros": 2,
            "data": [{"numeroControlePNCPAta": "ata-1"}],
        }
        segunda = {
            "totalPaginas": 3,
            "totalRegistros": 3,
            "data": [{"numeroControlePNCPAta": "ata-2"}],
        }
        with patch.object(
            coletor, "requisitar_pagina", side_effect=[primeira, segunda]
        ):
            with self.assertRaises(coletor.MetadadosPaginacaoAlterados):
                coletor._coletar_intervalo_uma_tentativa("20261125", "20261201")

    def test_coleta_reinicia_integralmente_e_registra_tentativa(self) -> None:
        resultado = ([{"numeroControlePNCPAta": "ata-1"}], {"paginasRecebidas": 1})
        with patch.object(
            coletor,
            "_coletar_intervalo_uma_tentativa",
            side_effect=[coletor.MetadadosPaginacaoAlterados("mudou"), resultado],
        ) as executar, patch.object(coletor.time, "sleep") as dormir:
            registros, auditoria = coletor.coletar_intervalo("20261125", "20261201")

        self.assertEqual(registros, resultado[0])
        self.assertEqual(auditoria["tentativasColetaPaginada"], 2)
        self.assertEqual(executar.call_count, 2)
        dormir.assert_called_once_with(coletor.INTERVALO_REINICIO_COLETA_SEGUNDOS)

    def test_coleta_subdivide_intervalo_instavel(self) -> None:
        falha = coletor.MetadadosPaginacaoAlterados("mudou")
        sucesso_a = ([{"numeroControlePNCPAta": "ata-a"}], {"paginasRecebidas": 1})
        sucesso_b = ([{"numeroControlePNCPAta": "ata-b"}], {"paginasRecebidas": 1})
        with patch.object(
            coletor,
            "_coletar_intervalo_uma_tentativa",
            side_effect=[falha, falha, falha, sucesso_a, sucesso_b],
        ) as executar, patch.object(coletor.time, "sleep"):
            registros, auditoria = coletor.coletar_intervalo("20261125", "20261126")

        self.assertEqual([r["numeroControlePNCPAta"] for r in registros], ["ata-a", "ata-b"])
        self.assertEqual(auditoria["intervalosSubdivididos"], 1)
        self.assertEqual(auditoria["intervalosConsultados"], 2)
        self.assertEqual(executar.call_count, 5)
        self.assertEqual(executar.call_args_list[3].args, ("20261125", "20261125"))
        self.assertEqual(executar.call_args_list[4].args, ("20261126", "20261126"))

    def test_coleta_falha_apos_limite_em_intervalo_de_um_dia(self) -> None:
        falha = coletor.MetadadosPaginacaoAlterados("mudou")
        with patch.object(
            coletor, "_coletar_intervalo_uma_tentativa", side_effect=[falha, falha, falha]
        ) as executar, patch.object(coletor.time, "sleep"):
            with self.assertRaisesRegex(ValueError, "nenhum arquivo anterior será substituído"):
                coletor.coletar_intervalo("20261125", "20261125")

        self.assertEqual(executar.call_count, coletor.TENTATIVAS_COLETA_PAGINADA)


if __name__ == "__main__":
    unittest.main()
