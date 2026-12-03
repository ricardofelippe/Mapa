"""Testes da auditoria detalhada de vínculos compra–ata e itens PNCP."""
import json
import tempfile
import unittest
from pathlib import Path

from scripts.auditar_detalhadamente_vinculos import auditar, normalizar_chave


class TestAuditoriaDetalhadaVinculos(unittest.TestCase):
    def test_normaliza_apenas_espacos_externos(self):
        self.assertEqual(normalizar_chave("  ABC-001  "), "ABC-001")
        self.assertEqual(normalizar_chave("00.123"), "00.123")
        self.assertEqual(normalizar_chave(None), "")

    def test_distingue_registros_de_atas_distintas_e_valida_numero_item(self):
        atas = {"registros": [
            {"numeroControlePNCPCompra": " C1 ", "numeroControlePNCPAta": "A1"},
            {"numeroControlePNCPCompra": "C1", "numeroControlePNCPAta": "A2"},
            {"numeroControlePNCPCompra": "C2", "numeroControlePNCPAta": "A3"},
            {"numeroControlePNCPCompra": "C2", "numeroControlePNCPAta": "A3"},
        ]}
        itens = {"contratacoes": [
            {"numeroControlePNCPCompra": "C1", "itens": [
                {"numeroItem": 1}, {"numeroItem": 2}]},
            {"numeroControlePNCPCompra": "C2", "itens": [
                {"numeroItem": 1}, {"numeroItem": 2}]},
            {"numeroControlePNCPCompra": "C3", "itens": [
                {"numeroItem": 1}]},
        ]}
        with tempfile.TemporaryDirectory() as pasta:
            pasta = Path(pasta)
            a = pasta / "atas.json"
            i = pasta / "itens.json"
            a.write_text(json.dumps(atas), encoding="utf-8")
            i.write_text(json.dumps(itens), encoding="utf-8")
            resultado = auditar(a, i)

        resumo = resultado["resumo"]
        self.assertEqual(resumo["comprasComMaisDeUmRegistro"], 2)
        self.assertEqual(resumo["comprasComMaisDeUmaAtaDistinta"], 1)
        self.assertEqual(resumo["comprasComRegistroRepetidoDaMesmaAta"], 1)
        self.assertEqual(resumo["identificadoresAtaRepetidosGlobalmente"], 1)
        self.assertEqual(resumo["diferencaRegistrosMultiplosMenosAtasDistintas"], 1)
        self.assertEqual(resumo["comprasComAtaUnicaNaBaseItens"], 0)
        self.assertEqual(resumo["comprasComMultiplasAtasNaBaseItens"], 1)
        self.assertEqual(resumo["comprasSemAtaNaBaseItens"], 1)
        self.assertEqual(resumo["itensComNumeroItem"], 5)
        self.assertEqual(resumo["itensSemNumeroItem"], 0)

    def test_candidata_unica_so_e_validada_com_chaves_de_item_unicas(self):
        atas = {"registros": [
            {"numeroControlePNCPCompra": "C1", "numeroControlePNCPAta": "A1"},
        ]}
        itens = {"contratacoes": [
            {"numeroControlePNCPCompra": "C1", "itens": [
                {"numeroItem": 1}, {"numeroItem": 1}, {"descricao": "sem numero"}]},
        ]}
        with tempfile.TemporaryDirectory() as pasta:
            pasta = Path(pasta)
            a = pasta / "atas.json"
            i = pasta / "itens.json"
            a.write_text(json.dumps(atas), encoding="utf-8")
            i.write_text(json.dumps(itens), encoding="utf-8")
            resultado = auditar(a, i)

        candidata = resultado["candidatasAtaUnica"][0]
        self.assertFalse(candidata["chaveItemValidada"])
        self.assertEqual(candidata["quantidadeNumerosItemDistintos"], 1)
        self.assertEqual(candidata["itensSemNumeroItem"], 1)


if __name__ == "__main__":
    unittest.main()
