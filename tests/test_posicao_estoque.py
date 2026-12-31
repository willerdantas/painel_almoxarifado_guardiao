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

    def test_lista_da_tela_inclui_zerados_com_movimento_recente(self):
        with modulo.app.test_request_context("/"), \
                mock.patch.object(modulo, "_usuario_para_filtro_armazem", return_value=None):
            sql, params = modulo._filtros_estoque({"armazem": ARMAZEM}, incluir_zerados_recentes=True)
        self.assertIn("INTERVAL '6 months'", sql)
        self.assertIn("SUM(e.quantidade) > 0 OR MAX(mov_recente.ultima) IS NOT NULL", sql)
        self.assertEqual(params, [ARMAZEM])

    def test_posicao_e_valor_total_continuam_so_com_estoque(self):
        sql, _params = self.filtros()
        self.assertNotIn("mov_recente", sql)
        self.assertIn("HAVING SUM(e.quantidade) > 0\n", sql)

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


class TestBancoIndisponivel(unittest.TestCase):
    def test_api_responde_json_quando_banco_recusa_conexao(self):
        import psycopg2
        cliente = modulo.app.test_client()
        with cliente.session_transaction() as sessao:
            sessao["identificacao"] = "joao"
        erro = psycopg2.OperationalError("FATAL:  sorry, too many clients already")
        with mock.patch.object(modulo, "_erro_conexao_banco", return_value=None), \
                mock.patch.object(modulo, "_paginas_do_perfil", return_value=["estoque"]), \
                mock.patch.object(modulo, "_usuario_para_filtro_armazem", side_effect=erro):
            resposta = cliente.get("/api/estoque?origem=cd")
        self.assertEqual(resposta.status_code, 503)
        self.assertEqual(resposta.get_json()["erro"], modulo.MSG_BANCO_INDISPONIVEL)


class TestFiltroSemCodigos(unittest.TestCase):
    def test_sem_seplag(self):
        self.assertEqual(modulo._condicoes_produto_estoque({"sem_seplag": "1"}),
                         (["COALESCE(TRIM(p.codigoreferencia), '') = ''"], []))

    def test_sem_almox(self):
        self.assertEqual(modulo._condicoes_produto_estoque({"sem_almox": "1"}),
                         (["COALESCE(TRIM(p.codigo), '') = ''"], []))

    def test_os_dois_ligados_somam_as_condicoes(self):
        condicoes, _params = modulo._condicoes_produto_estoque({"sem_seplag": "1", "sem_almox": "1"})
        self.assertEqual(len(condicoes), 2)

    def test_sem_os_parametros_nao_filtra(self):
        self.assertEqual(modulo._condicoes_produto_estoque({}), ([], []))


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


class TestMovimentacaoAnalitica(unittest.TestCase):
    def dados(self, movimentos, resumo, args=None):
        args = args or {"data_inicio": "2026-12-01", "data_fim": "2026-12-27"}
        with modulo.app.test_request_context("/"), \
                mock.patch.object(modulo, "_usuario_para_filtro_armazem", return_value=None), \
                mock.patch.object(modulo, "run_query", side_effect=[movimentos, resumo]):
            return modulo._dados_movimentacao_analitica(args)

    def test_aceita_periodo_longo(self):
        por_origem, erro = self.dados([], [], {"data_inicio": "2025-01-01", "data_fim": "2026-12-27"})
        self.assertIsNone(erro)
        self.assertEqual(por_origem, {"cd": [], "hospital": []})

    def test_saldo_corre_a_partir_da_qtde_inicial(self):
        movimentos = [
            {"origem": "hospital", "cod_produto": 7, "tipo": "E", "quantidade": 10},
            {"origem": "hospital", "cod_produto": 7, "tipo": "S", "quantidade": 4},
        ]
        resumo = [
            {"origem": "hospital", "cod_produto": 7, "nome_produto": "LUVA", "quantidade_inicial": 5},
            # sem movimento no periodo: nao entra no analitico
            {"origem": "cd", "cod_produto": 8, "nome_produto": "SERINGA", "quantidade_inicial": 3},
        ]
        por_origem, erro = self.dados(movimentos, resumo)
        self.assertIsNone(erro)
        self.assertEqual(por_origem["cd"], [])
        self.assertEqual([m["saldo"] for m in por_origem["hospital"][0]["movimentos"]], [15, 11])

    def test_pdf_com_titulo_e_subtotal_por_produto_em_varias_paginas(self):
        movimento = {"tipo": "S", "data_movimentacao": "01/12/26 08:00", "tipo_movimentacao": "SAIDA",
                     "documento": "123", "origem_destino": "UTI & CIA", "armazem": "CENTRAL", "lote": "L1",
                     "quantidade": 1, "custounitario": 2, "valor": 2, "saldo": 9}
        produtos = [
            {"cod_produto": i, "cod_seplag": "1", "cod_almox": "2", "nome_produto": "LUVA <P> & CIA",
             "quantidade_inicial": 10, "valor_inicial": 20, "quantidade_entrada": 0, "valor_entrada": 0,
             "quantidade_saida": 30, "valor_saida": 60, "quantidade_final": 7, "valor_final": 14,
             "movimentos": [movimento] * 30}
            for i in range(20)
        ]
        bloco = modulo._bloco_pdf_movimentacao_analitica("Produtos do Hospital", produtos)
        # titulo + 30 movimentos + subtotal por produto, mais o total geral
        self.assertEqual(len(bloco["linhas_tabela"]), 20 * 32 + 1)
        pdf = modulo._montar_pdf_relatorio("Teste", [], [bloco])
        self.assertTrue(pdf.startswith(b"%PDF"))


class TestMovimentosDoItem(unittest.TestCase):
    def get(self, query, movimentos=()):
        cliente = modulo.app.test_client()
        with cliente.session_transaction() as sessao:
            sessao["identificacao"] = "joao"
        with mock.patch.object(modulo, "_erro_conexao_banco", return_value=None), \
                mock.patch.object(modulo, "_paginas_do_perfil", return_value=["estoque"]), \
                mock.patch.object(modulo, "_usuario_para_filtro_armazem", return_value=None), \
                mock.patch.object(modulo, "run_query", return_value=list(movimentos)) as consulta:
            return cliente.get(f"/api/movimentacao_estoque_item?data_inicio=2026-12-01&data_fim=2026-12-27&{query}"), consulta

    def test_produto_e_origem_validados(self):
        self.assertEqual(self.get("produto=abc&origem=cd")[0].status_code, 400)
        self.assertEqual(self.get("produto=1&origem=outra")[0].status_code, 400)

    def test_filtra_pelo_codigo_exato_e_pela_origem(self):
        resposta, consulta = self.get("produto=126187&origem=cd", [{"origem": "cd", "cod_produto": 126187, "tipo": "E"}])
        self.assertEqual(resposta.status_code, 200)
        self.assertEqual(resposta.get_json(), {"movimentos": [{"tipo": "E"}]})
        sql, params = consulta.call_args[0]
        self.assertIn("lt.produto = %s", sql)
        self.assertIn("lt.fornecedor = 13276609", sql)
        self.assertIn(126187, params)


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
        # inicio (ultima saida antes de 01/12), saldo final = fim do dia 27/12, custo medio no fim
        # (ultima saida antes de 28/12), armazem, filtro de produto
        self.assertEqual(params, [
            "2026-11-30", "2026-11-30", "2026-12-01", "2026-12-27", "2026-12-01", "2026-12-01",
            "2026-12-27", "2026-12-27", "2026-12-28", "2026-12-28", ARMAZEM, "%luva%",
        ])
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
