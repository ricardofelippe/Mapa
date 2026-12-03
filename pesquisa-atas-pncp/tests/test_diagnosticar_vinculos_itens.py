"""Testes da auditoria de vínculo e qualidade dos campos dos itens PNCP."""
import json
import tempfile
import unittest
from pathlib import Path

from scripts.diagnosticar_vinculos_itens import auditar, classificar_valor


class TestDiagnosticarVinculosItens(unittest.TestCase):
    def test_classifica_valores_sem_transformar_ausencia_em_zero(self):
        self.assertEqual(classificar_valor(None), "nulo")
        self.assertEqual(classificar_valor(0), "zero")
        self.assertEqual(classificar_valor("0.00"), "zero")
        self.assertEqual(classificar_valor("12,50"), "invalido")
        self.assertEqual(classificar_valor("NaN"), "invalido")
        self.assertEqual(classificar_valor("-2"), "negativo")
        self.assertEqual(classificar_valor("12.50"), "positivo")

    def test_associa_compra_a_mais_de_uma_ata_e_respeita_sigilo(self):
        atas = {
            "registros": [
                {"numeroControlePNCPCompra": "COMPRA-1", "numeroControlePNCPAta": "ATA-1"},
                {"numeroControlePNCPCompra": "COMPRA-1", "numeroControlePNCPAta": "ATA-2"},
                {"numeroControlePNCPCompra": "COMPRA-2", "numeroControlePNCPAta": "ATA-3"},
            ]
        }
        itens = {
            "contratacoes": [
                {
                    "numeroControlePNCPCompra": "COMPRA-1",
                    "statusConsulta": "sucesso",
                    "itens": [
                        {
                            "descricao": "Item A",
                            "quantidade": 2,
                            "unidadeMedida": "unidade",
                            "valorUnitarioEstimado": 10,
                            "valorTotal": 20,
                            "orcamentoSigiloso": False,
                        },
                        {
                            "descricao": "Item B",
                            "quantidade": 1,
                            "unidadeMedida": "unidade",
                            "valorUnitarioEstimado": 999,
                            "valorTotal": 999,
                            "orcamentoSigiloso": True,
                        },
                    ],
                },
                {
                    "numeroControlePNCPCompra": "COMPRA-SEM-ATA",
                    "statusConsulta": "sucesso",
                    "itens": [{"descricao": "", "quantidade": None, "unidadeMedida": None}],
                },
            ]
        }
        with tempfile.TemporaryDirectory() as pasta:
            pasta = Path(pasta)
            arquivo_atas = pasta / "atas.json"
            arquivo_itens = pasta / "itens.json"
            arquivo_atas.write_text(json.dumps(atas), encoding="utf-8")
            arquivo_itens.write_text(json.dumps(itens), encoding="utf-8")
            resultado = auditar(arquivo_atas, arquivo_itens)

        vinculo = resultado["vinculo"]
        self.assertEqual(vinculo["contratacoesComMultiplasAtasVinculadas"], 1)
        self.assertEqual(vinculo["contratacoesSemAtaVinculada"], 1)
        self.assertEqual(vinculo["itensComCompraVinculadaAAlgumaAta"], 2)
        self.assertEqual(vinculo["itensComCompraSemAtaVinculada"], 1)
        self.assertEqual(resultado["itens"]["camposValorSobSigilo"]["valorTotal"]["presente"], 1)
        self.assertNotIn("999", json.dumps(resultado))
        self.assertNotIn("COMPRA-1", json.dumps(resultado))


if __name__ == "__main__":
    unittest.main()
