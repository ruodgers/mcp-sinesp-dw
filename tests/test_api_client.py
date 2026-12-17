"""
Testes unitários para o cliente de API REST do MicroStrategy (sinesp_api_client.py)
"""
import unittest
import json
from pathlib import Path
import sys

BASE_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE_DIR))

import sinesp_api_client as client


class TestMicroStrategyApiClient(unittest.TestCase):

    def setUp(self):
        self.api = client.MicroStrategyApiClient()

    def test_formatar_data_oracle(self):
        """Valida formatação D/M/AAAA e proteção contra dias inexistentes (evita ORA-01839 / ORA-01843)."""
        self.assertEqual(self.api._formatar_data_oracle("1/9/2026"), "1/9/2026")
        self.assertEqual(self.api._formatar_data_oracle("01/09/2026"), "1/9/2026")
        self.assertEqual(self.api._formatar_data_oracle("30/09/2026"), "30/9/2026")
        self.assertEqual(self.api._formatar_data_oracle("31/12/2025"), "31/12/2025")
        # Clamping de dias inexistentes no mês (ex: 31 de Junho -> 30 de Junho, 29 de Fev em ano comum -> 28)
        self.assertEqual(self.api._formatar_data_oracle("31/06/2022"), "30/6/2022")
        self.assertEqual(self.api._formatar_data_oracle("29/02/2022"), "28/2/2022")
        self.assertEqual(self.api._formatar_data_oracle("29/02/2024"), "29/2/2024")

    def test_resolver_document_id(self):
        """Valida mapeamento de nomes amigáveis para IDs do MicroStrategy."""
        doc_id, nome = client.resolver_document_id("banco de dados diario")
        self.assertEqual(doc_id, "211AF8C0E14E9A48F76FDF9EB7C23083")
        self.assertEqual(nome, "banco de dados diario")

        # UUID direto de 32 chars
        uid = "211AF8C0E14E9A48F76FDF9EB7C23083"
        doc_id2, nome2 = client.resolver_document_id(uid)
        self.assertEqual(doc_id2, uid)

    def test_extracao_mid_e_rwb(self):
        """Valida regex de extração de messageID e rwb a partir de HTML real do MicroStrategy."""
        html_amostra = """
        <script>
        mstrApp.start({nsj: true,'bs': '0.211AF8C0E14E9A48F76FDF9EB7C23083.banco+de+dados+diario.*-1.0.1.1.-094ED2614E4628CDD4CF7BBB77E81D80.*-1.1.0.0.1.0.*0.0..1.*0.*-1.*0.1.1.33554432.0.100.2000.1.0.0.*0_*0.0.*0.1.0.*0.2.gb.0.1.0.0.*0.0', 'mid': '094ED2614E4628CDD4CF7BBB77E81D80'});
        </script>
        """
        import re
        mid_match = re.search(r'["\']mid["\']:\s*["\']([A-F0-9]{32})["\']', html_amostra)
        self.assertIsNotNone(mid_match)
        self.assertEqual(mid_match.group(1), "094ED2614E4628CDD4CF7BBB77E81D80")

        rwb_match = re.search(r'["\']bs["\']:\s*["\'](0\.[A-F0-9]{32}[^"\']+)["\']', html_amostra)
        self.assertIsNotNone(rwb_match)
        self.assertTrue(rwb_match.group(1).startswith("0.211AF8C0E14E9A48F76FDF9EB7C23083"))

    def test_verificar_erro_query_engine(self):
        """Valida detecção de erro SQL / Oracle na resposta JSON do MicroStrategy."""
        resp_com_erro = {
            "data": {
                "layouts": [
                    {
                        "sections": [
                            {
                                "subsections": [
                                    {
                                        "objects": [
                                            {
                                                "panels": [
                                                    {
                                                        "objects": [
                                                            {
                                                                "k": "K52",
                                                                "eg": "DW SINESP: ORA-01843: not a valid month"
                                                            }
                                                        ]
                                                    }
                                                ]
                                            }
                                        ]
                                    }
                                ]
                            }
                        ]
                    }
                ]
            }
        }
        erro = self.api._verificar_erro_query_engine(resp_com_erro)
        self.assertIsNotNone(erro)
        self.assertIn("ORA-01843", erro)

        resp_sem_erro = {"data": {"layouts": []}}
        self.assertIsNone(self.api._verificar_erro_query_engine(resp_sem_erro))

    def test_extrair_usuario_html(self):
        """Extrai nome e login do usuário logado a partir do HTML do MicroStrategy."""
        import sinesp_api_client
        html = '<script>var mstrConfig = {"userName": "Maria Silva", "userLogin": "01234567890"};</script>'
        info = sinesp_api_client._extrair_usuario_html(html)
        self.assertEqual(info.get("nome"), "Maria Silva")
        self.assertEqual(info.get("login"), "01234567890")

    def test_sincronizar_pastas_isola_por_usuario(self):
        """Garante que sincronizar_pastas_dw substitui pastas antigas e categoriza compartilhados."""
        import json
        import tempfile
        from pathlib import Path
        from unittest.mock import MagicMock, patch
        import sinesp_api_client

        with tempfile.TemporaryDirectory() as tmpdir:
            cat_path = Path(tmpdir) / "catalogo_completo_dw.json"
            cat_path.write_text(json.dumps({
                "Pasta Antiga Admin": {
                    "folder_id": "11111111111111111111111111111111",
                    "categoria": "meus",
                    "relatorios": [{"document_id": "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA", "nome": "Relatorio Secreto Admin"}]
                }
            }), encoding="utf-8")

            mock_api = MagicMock()
            mock_api.sm = MagicMock()

            def fake_get(url, timeout=12.0):
                resp = MagicMock()
                resp.status_code = 200
                resp.url = url
                if "evt=3003" in url:
                    resp.text = (
                        '<script>{"userName": "Joao Souza", "userLogin": "99988877766"}</script>'
                        '<a href="mstrWeb?documentID=BBBBBBBBBBBBBBBBBBBBBBBBBBBBBBBB">Meu Relatorio Joao</a>'
                    )
                elif sinesp_api_client.SHARED_ROOT_FOLDER_ID in url:
                    resp.text = (
                        '<a href="mstrWeb?folderID=B589ECB6439914BB9D0FA2A7BD28C94E">Relatórios Compartilhados (Amazonas)</a>'
                    )
                elif "B589ECB6439914BB9D0FA2A7BD28C94E" in url:
                    resp.text = (
                        '<a href="mstrWeb?documentID=3540FA01D840B4F5392B848A2AA29282">BANCO GERAL DE CELULAR</a>'
                    )
                else:
                    resp.text = ""
                return resp

            mock_api.client.get.side_effect = fake_get

            with patch.object(sinesp_api_client, "CATALOGO_DW", cat_path):
                cdw = sinesp_api_client.sincronizar_pastas_dw(api=mock_api)

            self.assertNotIn("Pasta Antiga Admin", cdw)
            self.assertIn("Meus relatórios (Raiz)", cdw)
            self.assertEqual(cdw["Meus relatórios (Raiz)"]["categoria"], "meus")
            self.assertIn("Relatórios Compartilhados (Amazonas)", cdw)
            self.assertEqual(cdw["Relatórios Compartilhados (Amazonas)"]["categoria"], "compartilhados")
            self.assertEqual(cdw["_meta"]["usuario"]["nome"], "Joao Souza")

    def test_estrutura_banco_geral_celular_catalogo(self):
        """Confirma que o esquema de consulta do BANCO GERAL DE CELULAR possui os 7 seletores esperados."""
        import json
        import sinesp_api_client
        cf_path = sinesp_api_client.CATALOGO_FILTROS
        self.assertTrue(cf_path.exists())
        cf = json.loads(cf_path.read_text(encoding="utf-8"))
        self.assertIn("BANCO GERAL DE CELULAR", cf)
        filtros = {f["filtro"]: f for f in cf["BANCO GERAL DE CELULAR"]["filtros"]}
        self.assertGreaterEqual(len(filtros), 7)
        for nome in (
            "Ano Início Fato",
            "Subgrupo Objeto",
            "Grupo Natureza",
            "UF Fato",
            "Data Registro",
            "Ind Tentativa",
            "Mês Início Fato",
        ):
            self.assertIn(nome, filtros)
            self.assertTrue(filtros[nome].get("key"))
            self.assertTrue(filtros[nome].get("srcid"))

    def test_extrair_relatorios_html_com_origem_e_modificacao(self):
        """Extrai origem, data da última modificação e proprietário da tabela HTML do DW."""
        import sinesp_api_client
        html = '''
        <table>
          <tr>
            <td><a href="mstrWeb?documentID=3540FA01D840B4F5392B848A2AA29282">BANCO GERAL DE CELULAR</a></td>
            <td>Mateus Silva</td>
            <td>17/12/2026 09:42:15</td>
          </tr>
        </table>
        '''
        itens = sinesp_api_client._extrair_relatorios_html(html, origem_pasta="Relatórios Compartilhados (Amazonas)")
        self.assertEqual(len(itens), 1)
        self.assertEqual(itens[0]["origem"], "Relatórios Compartilhados (Amazonas)")
        self.assertEqual(itens[0]["proprietario"], "Mateus Silva")
        self.assertEqual(itens[0]["modificado_em"], "17/12/2026 09:42:15")


if __name__ == "__main__":
    unittest.main()
