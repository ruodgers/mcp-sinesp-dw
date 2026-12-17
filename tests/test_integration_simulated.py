"""
Teste de integração simulado para o fluxo completo da API REST do MicroStrategy.
Testa todo o pipeline de execução e exportação sem depender de rede externa.
"""
import unittest
import json
from pathlib import Path
import sys
import tempfile
from unittest.mock import patch, MagicMock

BASE_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE_DIR))

import sinesp_api_client as client


class TestSimulatedApiFlow(unittest.TestCase):

    def test_end_to_end_fluxo_simulado(self):
        """Testa o fluxo completo de ponta a ponta com mocks de rede."""
        # 1. Simula respostas HTTP
        mock_response_sso = MagicMock()
        mock_response_sso.status_code = 200
        mock_response_sso.json.return_value = {
            "tipoRetorno": "OK",
            "redirectUrl": "mstrWeb?evt=3010&usrSmgr=1.mocked_session_manager"
        }
        mock_response_sso.cookies = {"MSTR_AUTH": "mock_auth_token_123", "JSESSIONID": "mock_jsession_456"}

        mock_response_init = MagicMock()
        mock_response_init.status_code = 200
        mock_response_init.cookies = {"MSTR_AUTH": "mock_auth_token_123", "JSESSIONID": "mock_jsession_456"}

        mock_response_test = MagicMock()
        mock_response_test.status_code = 200
        mock_response_test.text = "<html>BE8C9A7811E6857005DD0080EFB55B1E</html>"
        mock_response_test.cookies = {"MSTR_AUTH": "mock_auth_token_123", "JSESSIONID": "mock_jsession_456"}

        mock_response_open = MagicMock()
        mock_response_open.status_code = 200
        mock_response_open.url = MagicMock(path="/DWSINESP/servlet/mstrWeb")
        mock_response_open.text = """
        <html>
        <script>
        mstrApp.start({'bs': '0.211AF8C0E14E9A48F76FDF9EB7C23083.banco+de+dados+diario.*-1.0.1.1.-094ED2614E4628CDD4CF7BBB77E81D80', 'mid': '094ED2614E4628CDD4CF7BBB77E81D80'});
        </script>
        </html>
        """
        mock_response_open.cookies = {}

        mock_response_schema = MagicMock()
        mock_response_schema.status_code = 200
        mock_response_schema.json.return_value = {
            "defn": {
                "layouts": [
                    {
                        "units": {
                            "WBB49E44E484F408CA917C10BD5263E4A": {"n": "Data Início Fato", "t": 111},
                            "WD70576C756144C8EA5F246DE3A3C4E4C": {"n": "Data Registro", "t": 111},
                            "K52": {"n": "Grid", "t": 521}
                        }
                    }
                ]
            },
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
                                                                "k": "WBB49E44E484F408CA917C10BD5263E4A",
                                                                "fid": "CCFBE2A5EADB4F50941FB879CCF1721C"
                                                            },
                                                            {
                                                                "k": "WD70576C756144C8EA5F246DE3A3C4E4C",
                                                                "fid": "CCFBE2A5EADB4F50941FB879CCF1721C"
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
        mock_response_schema.cookies = {}

        mock_response_filter = MagicMock()
        mock_response_filter.status_code = 200
        mock_response_filter.json.return_value = {
            "bs": "0.211AF8C0E14E9A48F76FDF9EB7C23083.banco+de+dados+diario.STATE_APOS_FILTRO",
            "mid": "094ED2614E4628CDD4CF7BBB77E81D80"
        }
        mock_response_filter.cookies = {}

        mock_response_rebuild = MagicMock()
        mock_response_rebuild.status_code = 200
        mock_response_rebuild.json.return_value = {
            "bs": "0.211AF8C0E14E9A48F76FDF9EB7C23083.banco+de+dados+diario.STATE_FINAL_PRONTO",
            "data": {"layouts": []}
        }
        mock_response_rebuild.cookies = {}

        mock_response_export = MagicMock()
        mock_response_export.status_code = 200
        # Simula bytes de um arquivo Excel (.xlsx) válido (cabeçalho PK zip > 50 bytes)
        mock_response_export.content = b"PK\x03\x04" + b"X" * 100
        mock_response_export.text = "SimulatedExcelBinaryContent"
        mock_response_export.cookies = {}

        with patch("httpx.Client.get") as mock_get, patch("httpx.Client.post") as mock_post:
            mock_get.side_effect = [mock_response_test, mock_response_sso, mock_response_init]
            mock_post.side_effect = [
                mock_response_open,     # POST mstrWeb (evt=3140)
                mock_response_schema,   # POST taskProc (getServerJSONResults)
                mock_response_filter,   # POST taskProc (mojoRWManipulation - filters)
                mock_response_rebuild,  # POST taskProc (mojoRWManipulation - rebuild)
                mock_response_export    # POST mstrWeb (evt=3132 - export binary)
            ]

            with tempfile.TemporaryDirectory() as tmp_dir:
                arquivo_destino = Path(tmp_dir) / "teste_exportacao.xlsx"

                resultado = client.executar_cubo(
                    cubo="banco de dados diario",
                    filtros={
                        "data_fato_inicio": "1/9/2026",
                        "data_fato_fim": "30/9/2026",
                        "uf": "AM",
                        "ano": "2026"
                    },
                    formato="xlsx",
                    destino=arquivo_destino
                )

                # Asserções
                self.assertTrue(resultado["ok"])
                self.assertEqual(resultado["cubo"], "banco de dados diario")
                self.assertEqual(resultado["formato"], "xlsx")
                self.assertTrue(arquivo_destino.exists())
                self.assertGreater(arquivo_destino.stat().st_size, 0)
                print("\n[OK] Teste simulado de ponta a ponta concluído com sucesso!")
                print(f"     Arquivo gerado: {arquivo_destino} ({arquivo_destino.stat().st_size} bytes)")


if __name__ == "__main__":
    unittest.main()
