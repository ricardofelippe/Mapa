from __future__ import annotations

import sys
import types
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

# O módulo é testado sem chamadas HTTP; o stub evita depender da instalação
# de requests no ambiente de testes.
requests_stub = types.ModuleType("requests")
requests_stub.Session = object
requests_stub.RequestException = Exception
sys.modules.setdefault("requests", requests_stub)

import enriquecer_orgaos
import preparar_base_consulta


class ValidacaoCadastroOrgaosTests(unittest.TestCase):
    def unidade(self, esfera: str, codigo: str = "") -> dict:
        return {
            "codigoUnidade": codigo,
            "orgao": {
                "cnpj": "00000000000000",
                "razaoSocial": "Órgão de teste",
                "esferaId": esfera,
            },
        }

    def test_orgao_municipal_aceita_unidade_sem_codigo(self) -> None:
        resultado = enriquecer_orgaos.validar_e_organizar(
            "00000000000000",
            [self.unidade("M"), self.unidade("M", "123")],
        )
        self.assertEqual(resultado["esferaId"], "M")
        self.assertEqual(resultado["quantidadeUnidades"], 2)

    def test_orgao_federal_rejeita_unidade_sem_codigo(self) -> None:
        with self.assertRaisesRegex(ValueError, "Unidade federal sem codigoUnidade"):
            enriquecer_orgaos.validar_e_organizar(
                "00000000000000",
                [self.unidade("F"), self.unidade("F", "123")],
            )

    def test_indice_aceita_unidade_sem_codigo_para_nao_federal(self) -> None:
        indice = preparar_base_consulta.criar_indice_orgaos({
            "orgaos": [{
                "cnpj": "00000000000000",
                "esferaId": "M",
                "razaoSocial": "Órgão municipal",
                "unidades": [{"codigoUnidade": ""}],
            }]
        })
        self.assertEqual(indice["00000000000000"]["esferaId"], "M")
        self.assertEqual(indice["00000000000000"]["codigosUnidades"], set())

    def test_indice_rejeita_unidade_federal_sem_codigo(self) -> None:
        with self.assertRaisesRegex(ValueError, "Unidade federal sem codigoUnidade"):
            preparar_base_consulta.criar_indice_orgaos({
                "orgaos": [{
                    "cnpj": "00000000000000",
                    "esferaId": "F",
                    "razaoSocial": "Órgão federal",
                    "unidades": [{"codigoUnidade": ""}],
                }]
            })


if __name__ == "__main__":
    unittest.main()
