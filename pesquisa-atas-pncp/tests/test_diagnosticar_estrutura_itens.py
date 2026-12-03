"""Testes do diagnóstico estrutural da base de itens."""
# A dependência ijson é instalada pelo requirements.txt antes da suíte no CI.
import json
import tempfile
import unittest
from pathlib import Path

from scripts.diagnosticar_estrutura_itens import analisar_arquivo


class TestDiagnosticarEstruturaItens(unittest.TestCase):
    def test_analisa_contratacoes_e_itens_sem_expor_dados_aninhados(self):
        documento = {
            "metadados": {"versao": 1},
            "contratacoes": [
                {
                    "numeroControlePNCPCompra": "identificador-nao-deve-ser-exposto",
                    "statusConsulta": "sucesso",
                    "itens": [
                        {
                            "numeroItem": 1,
                            "descricao": "Computador portátil",
                            "quantidade": 10,
                            "fornecedor": {"cnpj": "00000000000000"},
                        }
                    ],
                },
                {"statusConsulta": "sucesso", "itens": []},
            ],
            "erros": [],
        }
        with tempfile.TemporaryDirectory() as pasta:
            arquivo = Path(pasta) / "base.json"
            arquivo.write_text(json.dumps(documento), encoding="utf-8")
            resultado = analisar_arquivo(arquivo)

        self.assertEqual(resultado["resumo"]["contratacoesLidas"], 2)
        self.assertEqual(resultado["resumo"]["contratacoesComItens"], 1)
        self.assertEqual(resultado["resumo"]["contratacoesSemItens"], 1)
        self.assertEqual(resultado["resumo"]["itensLidos"], 1)
        self.assertEqual(resultado["amostrasItens"][0]["valoresExemplo"]["descricao"], "Computador portátil")
        self.assertNotIn("fornecedor", resultado["amostrasItens"][0]["valoresExemplo"])
        self.assertNotIn("identificador-nao-deve-ser-exposto", json.dumps(resultado))


if __name__ == "__main__":
    unittest.main()
