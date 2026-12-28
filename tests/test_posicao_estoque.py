"""Testes do relatorio de posicao de estoque - rodam sem banco.

Uso (na raiz do projeto): python3 -m unittest discover -s tests -v
"""
import os
import sys
import unittest
from unittest import mock

os.environ.setdefault("APP_SECRET_KEY", "chave-de-teste")
os.environ["APP_SEM_MIGRACAO_INICIO"] = "1"
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

import app as modulo  # noqa: E402

ARMAZEM = "ALMOXARIFADO CENTRAL"


class TestFiltrosEstoque(unittest.TestCase):
    def filtros(self, data_posicao=None):
        with modulo.app.test_request_context("/"), \
                mock.patch.object(modulo, "_usuario_para_filtro_armazem", return_value=None):
            return modulo._filtros_estoque({"armazem": ARMAZEM, "nome_produto": "luva"}, data_posicao)

    def test_posicao_atual_usa_quantidade_do_estoque(self):
        sql, params = self.filtros()
        self.assertNotIn("public.diario", sql)
        self.assertIn("SUM(e.quantidade)", sql)
        self.assertEqual(params, [ARMAZEM, "%luva%"])

    def test_posicao_passada_aplica_mesmo_filtro_de_armazem(self):
        # antes a data passada tinha consulta propria (regressao por entradaitem/saidaitem) que
        # listava produto que ja tinha saido do armazem
        sql, params = self.filtros("2026-11-30")
        self.assertIn("public.diario", sql)
        self.assertIn("SUM(saldo.quantidade)", sql)
        self.assertIn("ea.armazem IN", sql)
        # parametros na ordem em que os %s aparecem: 2x data (saldo), armazem, demais filtros
        self.assertEqual(params, ["2026-11-30", "2026-11-30", ARMAZEM, "%luva%"])
        self.assertEqual(sql.count("%s"), len(params))


class TestPdfRelatorio(unittest.TestCase):
    def test_bloco_vira_uma_tabela_so_que_enche_a_pagina(self):
        # antes cada 40 linhas comecavam pagina nova - com descricao curta sobrava meia pagina
        linhas = [[str(i), "item curto"] for i in range(200)]
        bloco = {"cabecalho_tabela": ["Cód.", "Produto"], "linhas_tabela": linhas, "largura_colunas": [80, 200]}
        with mock.patch.object(modulo, "PageBreak") as quebra_pagina:
            pdf = modulo._montar_pdf_relatorio("Teste", [], [bloco])
        quebra_pagina.assert_not_called()
        self.assertTrue(pdf.startswith(b"%PDF"))


if __name__ == "__main__":
    unittest.main()
