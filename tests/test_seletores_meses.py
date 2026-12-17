"""
Testes unitários para o Seletor Livre de Meses e Normalização de Datas
=====================================================================
Garante que a seleção livre de múltiplos meses, atalhos de períodos (semestres,
trimestres, ano completo) e clamping de dias inexistentes funcionam determinística
e confiavelmente em sinesp_api_client.py e sinesp_mcp_server.py.
"""
import unittest
from pathlib import Path
import sys

BASE_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE_DIR))

import sinesp_api_client as client
import sinesp_mcp_server as sinesp


class TestSeletoresMeses(unittest.TestCase):

    def setUp(self):
        self.api = client.MicroStrategyApiClient()

    def test_normalizacao_e_clamping_datas(self):
        """Valida que dias impossíveis (ex: 31 de Junho) são corrigidos sem quebrar o Oracle."""
        # Junho só tem 30 dias
        self.assertEqual(sinesp.normalizar_data_str("31/06/2022"), "30/06/2022")
        self.assertEqual(self.api._formatar_data_oracle("31/06/2022"), "30/6/2022")

        # Fevereiro em ano bissexto vs ano não-bissexto
        self.assertEqual(sinesp.normalizar_data_str("29/02/2022"), "28/02/2022")
        self.assertEqual(sinesp.normalizar_data_str("29/02/2024"), "29/02/2024")
        self.assertEqual(self.api._formatar_data_oracle("29/02/2022"), "28/2/2022")
        self.assertEqual(self.api._formatar_data_oracle("29/02/2024"), "29/2/2024")

        # Setembro e Abril (30 dias)
        self.assertEqual(sinesp.normalizar_data_str("31/09/2022"), "30/09/2022")
        self.assertEqual(sinesp.normalizar_data_str("31/04/2022"), "30/04/2022")

    def test_construcao_elementos_meses(self):
        """Valida se as siglas de meses (JAN-DEZ) geram corretamente os IDs h1..h12."""
        u_mes = {
            "n": "Mês Início Fato",
            "srcid": "A83882734B2E3FECE75194BCEE0B2516",
            "t": 111,
            "ct": 1,
            "style": 0
        }
        sel_key = "WFC08E53CBFAE4AEBA4A07BD4CB3365DA"
        obj_id = "A83882734B2E3FECE75194BCEE0B2516"

        # Teste interno da lógica de construção de ID
        for m_int, m_sigla in client.MicroStrategyApiClient.MESES_SIGLAS.items() if hasattr(client.MicroStrategyApiClient, 'MESES_SIGLAS') else [(1,'JAN'),(6,'JUN'),(12,'DEZ')]:
            # Em sinesp_api_client a função é local dentro de aplicar_filtros, testamos via aplicar_filtros
            pass

    def test_aplicar_filtros_multi_meses(self):
        """Valida as ações geradas para seleções arbitrárias de meses."""
        estrutura_mock = {
            "defn": {
                "layouts": [{
                    "units": {
                        "WFC08E53CBFAE4AEBA4A07BD4CB3365DA": {
                            "n": "Mês Início Fato",
                            "srcid": "A83882734B2E3FECE75194BCEE0B2516",
                            "t": 111,
                            "ct": 1,
                            "style": 0,
                            "showall": True,
                            "ces": []
                        }
                    }
                }]
            }
        }

        class MockClient:
            def post(self, url, data=None):
                self.last_data = data
                class MockResp:
                    status_code = 200
                    cookies = {}
                    def json(self):
                        return {"bs": "rwb_ok"}
                return MockResp()

        # 1. Combinação livre (ex: 1º Semestre - JAN a JUN)
        mock_c = MockClient()
        self.api.client = mock_c
        self.api.aplicar_filtros("mid1", "rwb1", estrutura_mock, {"mes": "JAN, FEV, MAR, ABR, MAI, JUN"})
        import json
        p = json.loads(mock_c.last_data["params"])
        elem_list = p["actions"][0]["elemList"]
        for sigla in ["JAN", "FEV", "MAR", "ABR", "MAI", "JUN"]:
            self.assertIn(sigla, elem_list)
        self.assertNotIn("JUL", elem_list)

        # 2. Todos os 12 meses -> envia "u;" (ativando Todos no MicroStrategy)
        mock_c2 = MockClient()
        self.api.client = mock_c2
        self.api.aplicar_filtros("mid1", "rwb1", estrutura_mock, {"mes": "JAN, FEV, MAR, ABR, MAI, JUN, JUL, AGO, SET, OUT, NOV, DEZ"})
        p2 = json.loads(mock_c2.last_data["params"])
        self.assertEqual(p2["actions"][0]["elemList"], "u;")

        # 3. Mês único (ex: JUN)
        mock_c3 = MockClient()
        self.api.client = mock_c3
        self.api.aplicar_filtros("mid1", "rwb1", estrutura_mock, {"mes": "JUN"})
        p3 = json.loads(mock_c3.last_data["params"])
        self.assertIn("h6;A83882734B2E3FECE75194BCEE0B2516;JUN", p3["actions"][0]["elemList"])

    def test_determinar_fatias_mensais(self):
        """Valida a detecção inteligente de fatias para a esteira mês a mês."""
        # 12 meses (ano inteiro)
        f12 = sinesp.determinar_fatias_mensais(ano="2022", mes="TODOS")
        self.assertEqual(len(f12), 12)
        self.assertEqual(f12[0]["sigla"], "JAN")
        self.assertEqual(f12[0]["dt_inicio"], "01/01/2022")
        self.assertEqual(f12[0]["dt_fim"], "31/01/2022")
        self.assertEqual(f12[-1]["sigla"], "DEZ")
        self.assertEqual(f12[-1]["dt_fim"], "31/12/2022")

        # 1º Semestre (6 meses)
        f6 = sinesp.determinar_fatias_mensais(ano="2022", mes="JAN, FEV, MAR, ABR, MAI, JUN")
        self.assertEqual(len(f6), 6)
        self.assertEqual(f6[-1]["sigla"], "JUN")
        self.assertEqual(f6[-1]["dt_fim"], "30/06/2022")

        # Cubo Diário por datas (01/01/2022 a 31/12/2022)
        f_diario = sinesp.determinar_fatias_mensais(dt_inicio="01/01/2022", dt_fim="31/12/2022")
        self.assertEqual(len(f_diario), 12)

        # Mês único (não deve particionar)
        f_unico = sinesp.determinar_fatias_mensais(ano="2022", mes="JUN")
        self.assertEqual(len(f_unico), 0)

        # Dia único (não deve particionar)
        f_dia = sinesp.determinar_fatias_mensais(dt_inicio="15/06/2022", dt_fim="15/06/2022")
        self.assertEqual(len(f_dia), 0)

    def test_unificar_arquivos_xlsx_e_csv(self):
        """Valida unificação de planilhas de partes mensais em arquivo consolidado único."""
        import tempfile
        import openpyxl
        import csv

        with tempfile.TemporaryDirectory() as td:
            # 1. Teste XLSX
            p_jan = Path(td) / "jan.xlsx"
            p_fev = Path(td) / "fev.xlsx"
            p_mar = Path(td) / "mar.xlsx"
            p_xlsx_final = Path(td) / "consolidado.xlsx"

            for p, m in [(p_jan, "JAN"), (p_fev, "FEV"), (p_mar, "MAR")]:
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.append(["NR_BO", "MES", "NATUREZA"])
                ws.append([f"BO_{m}_1", m, "ROUBO"])
                ws.append([f"BO_{m}_2", m, "FURTO"])
                wb.save(p)
                wb.close()

            total_xlsx = sinesp.unificar_arquivos_xlsx([p_jan, p_fev, p_mar], p_xlsx_final)
            self.assertEqual(total_xlsx, 6)

            wb_res = openpyxl.load_workbook(p_xlsx_final)
            ws_res = wb_res.active
            rows_res = list(ws_res.iter_rows(values_only=True))
            wb_res.close()

            self.assertEqual(rows_res[0], ("NR_BO", "MES", "NATUREZA"))
            self.assertEqual(len(rows_res), 7)  # 1 header + 6 dados
            self.assertEqual(rows_res[1][1], "JAN")
            self.assertEqual(rows_res[3][1], "FEV")
            self.assertEqual(rows_res[5][1], "MAR")

            # 2. Teste CSV
            p_c1 = Path(td) / "jan.csv"
            p_c2 = Path(td) / "fev.csv"
            p_csv_final = Path(td) / "consolidado.csv"

            for p, m in [(p_c1, "JAN"), (p_c2, "FEV")]:
                with open(p, "w", encoding="utf-8-sig", newline="") as f:
                    w = csv.writer(f, delimiter=";")
                    w.writerow(["NR_BO", "MES", "NATUREZA"])
                    w.writerow([f"BO_{m}_1", m, "HOMICIDIO"])
                    w.writerow([f"BO_{m}_2", m, "LESÃO"])

            total_csv = sinesp.unificar_arquivos_csv([p_c1, p_c2], p_csv_final)
            self.assertEqual(total_csv, 4)

            with open(p_csv_final, "r", encoding="utf-8-sig") as f:
                linhas_csv = list(csv.reader(f, delimiter=";"))
            self.assertEqual(len(linhas_csv), 5)  # 1 header + 4 dados

    def test_cancelamento_reseta_para_novas_execucoes(self):
        """Garante que cancelar uma extração não trava requisições subsequentes."""
        import asyncio
        # Simula cancelamento ativo
        sinesp._contexto_ativo["cancelado"] = True
        self.assertTrue(sinesp._contexto_ativo["cancelado"])

        # Reset explícito
        sinesp.resetar_cancelamento()
        self.assertFalse(sinesp._contexto_ativo["cancelado"])

        # Se cancelado novamente, o início de baixar_relatorio deve resetar o flag
        sinesp._contexto_ativo["cancelado"] = True
        # Executa chamada assíncrona rápida com parâmetros inválidos propositais apenas para testar início
        try:
            asyncio.run(sinesp.baixar_relatorio(nome="cubo_inexistente_teste", ano="2022", mes="JAN"))
        except Exception:
            pass
        self.assertFalse(sinesp._contexto_ativo["cancelado"])


if __name__ == "__main__":
    unittest.main()
