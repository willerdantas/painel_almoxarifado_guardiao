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


class TestBlocosCdHospital(unittest.TestCase):
    def test_bloco_cd_sem_itens_nao_sai_no_relatorio(self):
        self.assertEqual(modulo._blocos_cd_hospital([], "cd", "hospital"), ["hospital"])

    def test_bloco_cd_com_itens_vem_antes_do_hospital(self):
        self.assertEqual(modulo._blocos_cd_hospital([{"cod_produto": 1}], "cd", "hospital"), ["cd", "hospital"])


class TestMovimentacaoEstoque(unittest.TestCase):
    def test_periodo_obrigatorio_e_coerente(self):
        validar = modulo._validar_periodo_movimentacao
        self.assertEqual(validar({"data_inicio": "2026-12-01"})[2], "Informe Data Início e Data Fim.")
        self.assertEqual(validar({"data_inicio": "2026-12-10", "data_fim": "2026-12-01"})[2],
                         "A Data Início não pode ser depois da Data Fim.")
        self.assertEqual(validar({"data_inicio": "2026-12-01", "data_fim": "2999-01-01"})[2],
                         "A Data Fim não pode ser no futuro.")
        self.assertEqual(validar({"data_inicio": "x", "data_fim": "2026-12-01"})[2], "Data inválida.")
        inicio, fim, erro = validar({"data_inicio": "2026-12-01", "data_fim": "2026-12-01"})
        self.assertIsNone(erro)

    def test_estoque_inicial_eh_saldo_do_dia_anterior(self):
        import datetime
        with modulo.app.test_request_context("/"), \
                mock.patch.object(modulo, "_usuario_para_filtro_armazem", return_value=None):
            sql, params = modulo._filtros_movimentacao_estoque(
                {"armazem": ARMAZEM, "nome_produto": "luva"}, datetime.date(2026, 12, 1), datetime.date(2026, 12, 27)
            )
        # saldo inicial = fim do dia 30/11 (2x), periodo dos movimentos, custo medio vigente no
        # inicio (ultima saida no ano antes de 01/12), armazem, filtro de produto
        self.assertEqual(params, ["2026-11-30", "2026-11-30", "2026-12-01", "2026-12-27", "2026-12-01", "2026-12-01", ARMAZEM, "%luva%"])
        self.assertEqual(sql.count("%s"), len(params))
        self.assertIn("ea.armazem IN", sql)

    def test_api_devolve_erro_de_periodo(self):
        cliente = modulo.app.test_client()
        with cliente.session_transaction() as sessao:
            sessao["identificacao"] = "joao"
        with mock.patch.object(modulo, "_erro_conexao_banco", return_value=None), \
                mock.patch.object(modulo, "_paginas_do_perfil", return_value=["estoque"]):
            resposta = cliente.get("/api/movimentacao_estoque?data_inicio=2026-12-01")
        self.assertEqual(resposta.status_code, 400)


if __name__ == "__main__":
    unittest.main()
