"""
Cliente de API REST / Web Tasks do MicroStrategy - SINESP DW
=============================================================
Comunicação direta via HTTP com o MicroStrategy (DWSINESP), sem Playwright,
sem navegadores, sem renderização gráfica e sem automação de cliques.

Fluxo:
1. Validação/Renovação de Sessão via SSO (taskAdmin?taskId=ssoSinesp -> evt=3010);
2. Abertura do Cubo/Documento em modo pausado (mstrWeb?evt=3140);
3. Obtenção do esquema e seletores/filtros em JSON (taskProc?taskId=getServerJSONResults);
4. Aplicação dos filtros com formatação estrita (taskProc?taskId=mojoRWManipulation);
5. Execução/Rebuild da consulta (taskProc?taskId=mojoRWManipulation -> rebuildDocument);
6. Exportação direta do arquivo binário em Excel (.xlsx) ou CSV (mstrWeb?evt=3132).
"""

import argparse
import base64
import hashlib
import hmac
import html as html_lib
import json
import logging
import os
import re
import struct
import sys
import time
import unicodedata
import urllib.parse
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import calendar
import httpx
from dotenv import load_dotenv

# Configuração de diretórios base
BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")

# Variáveis de ambiente configuráveis
DW_BASE_URL = os.getenv("SINESP_DW_URL", "https://dw.sinesp.gov.br/DWSINESP/").rstrip("/") + "/"
STATE_FILE = Path(os.getenv("SINESP_STATE_FILE", str(BASE_DIR / "sinesp_state.json")))
DEFAULT_DOWNLOAD_DIR = Path(os.getenv("SINESP_DOWNLOAD_DIR", str(BASE_DIR / "downloads")))
REQUEST_TIMEOUT = float(os.getenv("SINESP_TIMEOUT", "900.0"))
DEFAULT_UF = os.getenv("SINESP_DEFAULT_UF", "Amazonas")

CATALOGO_FILTROS = BASE_DIR / "catalogo_filtros_completo.json"
CATALOGO_DW = BASE_DIR / "catalogo_completo_dw.json"

MAPA_UFS = {
    "AC": "Acre", "AL": "Alagoas", "AP": "Amapá", "AM": "Amazonas", "BA": "Bahia",
    "CE": "Ceará", "DF": "Distrito Federal", "ES": "Espírito Santo", "GO": "Goiás",
    "MA": "Maranhão", "MT": "Mato Grosso", "MS": "Mato Grosso do Sul", "MG": "Minas Gerais",
    "PA": "Pará", "PB": "Paraíba", "PR": "Paraná", "PE": "Pernambuco", "PI": "Piauí",
    "RJ": "Rio de Janeiro", "RN": "Rio Grande do Norte", "RS": "Rio Grande do Sul",
    "RO": "Rondônia", "RR": "Roraima", "SC": "Santa Catarina", "SP": "São Paulo",
    "SE": "Sergipe", "TO": "Tocantins"
}
MAPA_NOMES_PARA_SIGLA = {v.lower(): k for k, v in MAPA_UFS.items()}


def _ler_varint(buf: bytes, pos: int) -> Tuple[int, int]:
    res, shift = 0, 0
    while pos < len(buf):
        b = buf[pos]
        pos += 1
        res |= (b & 0x7F) << shift
        if not (b & 0x80):
            return res, pos
        shift += 7
    raise ValueError("Varint incompleto")


def extrair_segredo_totp(entrada: str) -> List[Dict[str, str]]:
    """
    Aceita chave Base32 pura, URI 'otpauth://totp/...' ou URI de exportação do
    Google Authenticator 'otpauth-migration://offline?data=...' e retorna
    uma lista de contas [{'nome': ..., 'emissor': ..., 'secret': ...}].
    """
    txt = (entrada or "").strip()
    if not txt:
        raise ValueError("Entrada vazia.")

    if txt.lower().startswith("otpauth://"):
        parsed = urllib.parse.urlparse(txt)
        qs = urllib.parse.parse_qs(parsed.query)
        sec = (qs.get("secret") or [""])[0].strip().upper()
        if not sec:
            raise ValueError("URI otpauth:// sem parâmetro secret.")
        gerar_totp(sec)
        return [{"nome": urllib.parse.unquote(parsed.path.lstrip("/")), "emissor": (qs.get("issuer") or [""])[0], "secret": sec}]

    if txt.lower().startswith("otpauth-migration://"):
        parsed = urllib.parse.urlparse(txt)
        qs = urllib.parse.parse_qs(parsed.query)
        data_b64 = (qs.get("data") or [""])[0]
        if not data_b64:
            raise ValueError("QR Code de exportação sem parâmetro data.")
        raw = base64.b64decode(urllib.parse.unquote(data_b64))
        contas: List[Dict[str, str]] = []
        pos = 0
        while pos < len(raw):
            tag, pos = _ler_varint(raw, pos)
            field_num, wire_type = tag >> 3, tag & 0x07
            if wire_type == 2:
                ln, pos = _ler_varint(raw, pos)
                chunk = raw[pos : pos + ln]
                pos += ln
                if field_num == 1:
                    p2, sec_bytes, nome, emissor = 0, b"", "", ""
                    while p2 < len(chunk):
                        t2, p2 = _ler_varint(chunk, p2)
                        fn2, wt2 = t2 >> 3, t2 & 0x07
                        if wt2 == 2:
                            l2, p2 = _ler_varint(chunk, p2)
                            val2 = chunk[p2 : p2 + l2]
                            p2 += l2
                            if fn2 == 1:
                                sec_bytes = val2
                            elif fn2 == 2:
                                nome = val2.decode("utf-8", errors="ignore")
                            elif fn2 == 3:
                                emissor = val2.decode("utf-8", errors="ignore")
                        elif wt2 == 0:
                            _, p2 = _ler_varint(chunk, p2)
                    if sec_bytes:
                        sec_b32 = base64.b32encode(sec_bytes).decode("ascii").rstrip("=")
                        contas.append({"nome": nome, "emissor": emissor, "secret": sec_b32})
            elif wire_type == 0:
                _, pos = _ler_varint(raw, pos)
            else:
                break
        if not contas:
            raise ValueError("Nenhuma conta encontrada no QR Code de exportação.")
        return contas

    sec = re.sub(r"\s+", "", txt).upper()
    gerar_totp(sec)
    return [{"nome": "", "emissor": "", "secret": sec}]


def gerar_totp(secret_base32: str, interval: int = 30) -> Tuple[str, int]:
    """Gera código TOTP de 6 dígitos (RFC 6238) a partir de chave Base32 local."""
    limpo = re.sub(r"\s+", "", str(secret_base32 or "")).upper()
    if not limpo:
        raise ValueError("Chave TOTP vazia.")
    pad = (-len(limpo)) % 8
    key = base64.b32decode(limpo + ("=" * pad), casefold=True)
    agora = int(time.time())
    counter = agora // interval
    restante = interval - (agora % interval)
    msg = struct.pack(">Q", counter)
    digest = hmac.new(key, msg, hashlib.sha1).digest()
    offset = digest[-1] & 0x0F
    code_int = struct.unpack(">I", digest[offset : offset + 4])[0] & 0x7FFFFFFF
    return f"{code_int % 1_000_000:06d}", restante

def normalizar_uf(valor):
    if not valor:
        return None, None
    limpo = str(valor).strip()
    if not limpo:
        return None, None
    if len(limpo) == 2 and limpo.upper() in MAPA_UFS:
        sigla = limpo.upper()
        return sigla, MAPA_UFS[sigla]
    low = limpo.lower()
    if low in MAPA_NOMES_PARA_SIGLA:
        sigla = MAPA_NOMES_PARA_SIGLA[low]
        return sigla, MAPA_UFS[sigla]
    for k_nome, k_sigla in MAPA_NOMES_PARA_SIGLA.items():
        if low in k_nome or k_nome in low:
            return k_sigla, MAPA_UFS[k_sigla]
    return limpo.upper(), limpo

# Configuração de logs
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
    handlers=[
        logging.StreamHandler(sys.stderr)
    ]
)
logger = logging.getLogger("sinesp.api")


class SessaoExpiradaError(Exception):
    """Exceção levantada quando a sessão do Gov.br / SINESP expirou e precisa ser renovada."""
    pass


class MicroStrategyApiError(Exception):
    """Exceção de falha na comunicação ou execução de tarefas no MicroStrategy."""
    pass


# -----------------------------------------------------------------------------
# 1. Gerenciamento de Sessão e Handshake SSO
# -----------------------------------------------------------------------------
class SinespSessionManager:
    """Gerencia autenticação SSO e cookies da sessão do MicroStrategy DW."""

    def __init__(self, state_path: Path = STATE_FILE):
        self.state_path = state_path
        self.cookies: Dict[str, str] = {}
        self.carregar_cookies()

    def carregar_cookies(self):
        """Carrega os cookies do arquivo de estado sinesp_state.json."""
        if not self.state_path.exists():
            logger.warning(f"Arquivo de sessão não encontrado: {self.state_path}")
            return

        try:
            data = json.loads(self.state_path.read_text(encoding="utf-8"))
            for c in data.get("cookies", []):
                self.cookies[c["name"]] = c["value"]
            logger.debug(f"Cookies carregados: {list(self.cookies.keys())}")
        except Exception as e:
            logger.error(f"Erro ao ler cookies de {self.state_path}: {e}")

    def salvar_cookies(self):
        """Salva os cookies atualizados de volta no arquivo de estado."""
        try:
            cookies_list = []
            for name, val in self.cookies.items():
                domain = "dw.sinesp.gov.br" if name in ["MSTR_AUTH", "JSESSIONID", "bSet", "MSTRDEVICEID", "ss_lbappdwsinesp"] else ".sinesp.gov.br"
                cookies_list.append({
                    "name": name,
                    "value": val,
                    "domain": domain,
                    "path": "/DWSINESP" if "dw" in domain else "/",
                    "httpOnly": True,
                    "secure": True,
                    "sameSite": "Lax",
                    "expires": -1
                })
            
            estado = {"cookies": cookies_list, "origins": []}
            self.state_path.write_text(json.dumps(estado, indent=2, ensure_ascii=False), encoding="utf-8")
            logger.debug("Cookies persistidos com sucesso.")
        except Exception as e:
            logger.warning(f"Falha ao salvar cookies atualizados: {e}")

    def criar_cliente_http(self) -> httpx.Client:
        """Cria uma instância configurada do httpx.Client com headers de browser e cookies atuais."""
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
            "Accept": "application/json, text/plain, */*",
            "Accept-Language": "pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
            "Referer": f"{DW_BASE_URL}servlet/mstrWeb",
            "Origin": "https://dw.sinesp.gov.br",
            "X-Requested-With": "XMLHttpRequest"
        }
        return httpx.Client(
            headers=headers,
            cookies=self.cookies,
            timeout=REQUEST_TIMEOUT,
            verify=False,
            follow_redirects=True
        )

    def sincronizar_cookies_de_resposta(self, response: httpx.Response):
        """Armazena novos cookies recebidos do servidor (incluindo redirecionamentos 302)."""
        for hist in getattr(response, "history", []):
            for name, value in hist.cookies.items():
                self.cookies[name] = value
        for name, value in response.cookies.items():
            self.cookies[name] = value

    def validar_e_autenticar(self, client: Optional[httpx.Client] = None) -> bool:
        """
        Verifica se a sessão MSTR_AUTH atual já está ativa no DW.
        Caso não esteja, executa o handshake SSO do MicroStrategy (taskAdmin?taskId=ssoSinesp -> evt=3010).
        """
        # Se não há arquivo de sessão local, o usuário ainda não logou
        if not self.state_path.exists():
            logger.info(f"[AUTH] Arquivo de sessão não encontrado ({self.state_path}). Login necessário.")
            raise SessaoExpiradaError("Nenhum login ativo encontrado. Clique no botão 'Login Gov.br' para autenticar.")

        cli = client or self.criar_cliente_http()

        def _mstr_auth_ativo() -> bool:
            if "MSTR_AUTH" not in self.cookies:
                return False
            try:
                r_test = cli.get(f"{DW_BASE_URL}servlet/mstrWeb?evt=3010", timeout=8.0)
                self.sincronizar_cookies_de_resposta(r_test)
                url_final = str(r_test.url).lower()
                if (
                    r_test.status_code == 200
                    and "pg=login" not in url_final
                    and "login.jsf" not in url_final
                    and "pg=login" not in r_test.text
                    and "BE8C9A7811E6857005DD0080EFB55B1E" in r_test.text
                ):
                    return True
            except Exception:
                pass
            return False

        # 1. Verifica primeiro se MSTR_AUTH + JSESSIONID já estão ativos sem tocar no taskAdmin SSO
        #    (chamar taskAdmin?taskId=ssoSinesp antes gera novo JSESSIONID e invalida a sessão existente)
        if _mstr_auth_ativo():
            logger.info("[AUTH] Sessão ativa do MicroStrategy (MSTR_AUTH) validada diretamente no DW!")
            self.salvar_cookies()
            return True

        task_url = f"{DW_BASE_URL}servlet/taskAdmin?taskId=ssoSinesp&taskEnv=xhr&taskContentType=json"
        logger.info("[AUTH] Verificando sessão SSO com o servidor MicroStrategy...")
        try:
            r = cli.get(task_url)
            self.sincronizar_cookies_de_resposta(r)
            
            if r.status_code != 200:
                raise MicroStrategyApiError(f"HTTP {r.status_code} ao contatar taskAdmin SSO")

            data = r.json()
            tipo = data.get("tipoRetorno")
            redirect_url = data.get("redirectUrl", "")

            if tipo == "OK":
                if redirect_url:
                    logger.info("[AUTH] Handshake SSO reconhecido! Inicializando contexto mstrWeb...")
                    if not redirect_url.startswith("http"):
                        redirect_url = f"{DW_BASE_URL}servlet/{redirect_url.lstrip('/')}"
                    
                    r_init = cli.get(redirect_url)
                    self.sincronizar_cookies_de_resposta(r_init)
                    url_init = str(r_init.url).lower()
                    
                    if (
                        ("MSTR_AUTH" in self.cookies or "JSESSIONID" in self.cookies)
                        and "pg=login" not in url_init
                        and "pg=login" not in r_init.text
                    ):
                        logger.info("[AUTH] Sessão do MicroStrategy estabelecida com sucesso!")
                        self.salvar_cookies()
                        return True
                    else:
                        logger.warning("[AUTH] Redirecionamento SSO caiu em tela de login.")
                        raise SessaoExpiradaError("Sessão do MicroStrategy expirou. Clique em Login Gov.br para renovar.")

            elif tipo == "NOK":
                logger.info(f"[AUTH] Sessão Gov.br/SINESP inativa ou expirada (retorno: NOK, redirect: {redirect_url}). Login necessário.")
                raise SessaoExpiradaError(
                    "Sessão expirada ou não autenticada. Clique no botão 'Login Gov.br' no topo da tela para realizar o login."
                )
            else:
                raise SessaoExpiradaError(f"Resposta de autenticação do SINESP não reconhecida ({tipo}). Faça login pelo botão 'Login Gov.br'.")

        except httpx.RequestError as e:
            raise MicroStrategyApiError(f"Falha de conexão com dw.sinesp.gov.br: {e}")


# -----------------------------------------------------------------------------
# 2. Cliente Principal da API REST / Web Task do MicroStrategy
# -----------------------------------------------------------------------------
class MicroStrategyApiClient:
    """Implementa as operações de execução, filtragem e exportação via API do MicroStrategy."""

    def __init__(self, session_manager: Optional[SinespSessionManager] = None):
        self.sm = session_manager or SinespSessionManager()
        self.client = self.sm.criar_cliente_http()
        self.catalogo_filtros = self._carregar_catalogo_filtros()

    def _carregar_catalogo_filtros(self) -> Dict[str, Any]:
        if CATALOGO_FILTROS.exists():
            try:
                return json.loads(CATALOGO_FILTROS.read_text(encoding="utf-8"))
            except Exception as e:
                logger.warning(f"Erro ao carregar {CATALOGO_FILTROS}: {e}")
        return {}

    def garantir_sessao(self):
        """Garante que a sessão do MicroStrategy esteja válida antes de qualquer requisição."""
        self.sm.validar_e_autenticar(self.client)

    # -------------------------------------------------------------------------
    # Operação 1: Abertura do Cubo em Modo Pausado (resolveOnly=true)
    # -------------------------------------------------------------------------
    def abrir_cubo_pausado(self, document_id: str) -> Tuple[str, str]:
        """
        Abre o cubo/documento em modo pausado rápido (resolveOnly=true) via evt=3140.
        Retorna (messageID, rwb).
        """
        url = f"{DW_BASE_URL}servlet/mstrWeb"
        data = {
            "evt": "3140",
            "src": "mstrWeb.3140",
            "documentID": document_id,
            "resolveOnly": "true",
            "events": "-5008*.mstrWeb***.my***.5008*.name*.ltH*.value*.880_"
        }

        logger.info(f"[API] Abrindo documento/cubo '{document_id}' em modo pausado...")
        r = self.client.post(url, data=data)
        self.sm.sincronizar_cookies_de_resposta(r)

        if r.status_code != 200:
            raise MicroStrategyApiError(f"Falha ao abrir documento (HTTP {r.status_code})")

        html = r.text
        if "login.jsf" in r.url.path or "pg=login" in str(r.url).lower() or "pg=login" in html:
            logger.info("[API] Contexto mstrWeb redirecionou para login; forçando handshake SSO (usrSmgr)...")
            self.sm.cookies.pop("MSTR_AUTH", None)
            self.client.cookies.pop("MSTR_AUTH", None)
            self.sm.validar_e_autenticar(self.client)
            r = self.client.post(url, data=data)
            self.sm.sincronizar_cookies_de_resposta(r)
            html = r.text
            if "login.jsf" in r.url.path or "pg=login" in str(r.url).lower() or "pg=login" in html:
                raise SessaoExpiradaError("A sessão expirou durante a abertura do documento.")

        # 1. Extrai rwb / bs priorizando o estado canônico completo (0.<docID>.*0....)
        #    para não capturar links parciais de breadcrumb que contêm o nome do relatório truncado
        rwb_match = re.search(r'["\']bs["\']:\s*["\'](0\.[A-Fa-f0-9]{32}[^"\']+)["\']', html)
        if not rwb_match:
            rwb_match = re.search(r'name=["\']rwb["\'][^>]*value=["\'](0\.[A-Fa-f0-9]{32}[^"\']+)["\']', html, re.I)
        if not rwb_match:
            rwb_match = re.search(r'rwb=(0\.[A-Fa-f0-9]{32}\.\*0\.[^"\'&<>]+)', html, re.I)
        if not rwb_match:
            rwb_match = re.search(r'rwb=(0\.[A-Fa-f0-9]{32}[^"\'&<>]+)', html, re.I)
        if not rwb_match:
            rwb_match = re.search(r'rwb%3D(0%2E[A-Fa-f0-9]{32}[^"\'&<>]+)', html, re.I)

        rwb = rwb_match.group(1) if rwb_match else None
        if rwb and "%" in rwb:
            import urllib.parse
            rwb = urllib.parse.unquote(rwb)

        # 2. Extrai mid (messageID) usando regex abrangente e case-insensitive
        mid_match = re.search(r'["\']mid["\']:\s*["\']([A-Fa-f0-9]{32})["\']', html)
        if not mid_match:
            mid_match = re.search(r'messageID[=:][\s"\']*([A-Fa-f0-9]{32})', html, re.I)
        if not mid_match:
            mid_match = re.search(r'msgID[=:][\s"\']*([A-Fa-f0-9]{32})', html, re.I)
        if not mid_match:
            mid_match = re.search(r'["\']messageID["\']:\s*["\']([A-Fa-f0-9]{32})["\']', html, re.I)

        mid = mid_match.group(1).upper() if mid_match else None

        # 3. FALLBACK RESILIENTE: Se rwb foi encontrado mas mid não veio explícito no HTML,
        # extrai o MessageID diretamente de dentro da cadeia rwb (nunca reutiliza o próprio document_id,
        # pois páginas de erro/sem permissão trazem apenas 0.<document_id>.*0 no breadcrumb).
        if not mid and rwb:
            hex_candidates = [
                h.upper() for h in re.findall(r'([A-Fa-f0-9]{32})', rwb)
                if h.upper() != document_id.upper()
            ]
            if hex_candidates:
                mid = hex_candidates[0]
                logger.info(f"[API] MessageID recuperado com sucesso a partir da cadeia rwb: {mid}")

        if not mid or not rwb or (mid == document_id.upper() and f'"dssid":"{document_id.upper()}"' in html):
            erro_mstr = None
            m_err = re.search(r'<div class="mstrAlertTitle"[^>]*>(.*?)</div>', html, re.S)
            if not m_err:
                m_err = re.search(r'<span class="mstrAlertMessage"[^>]*>(.*?)</span>', html, re.S)
            if not m_err:
                m_err = re.search(r'errorMsg["\']:\s*["\']([^"\']+)["\']', html, re.I)
            if m_err:
                erro_mstr = re.sub(r'<[^>]+>', '', m_err.group(1)).strip()

            msg_det = f" (Detalhe retornado pelo servidor: {erro_mstr})" if erro_mstr else ""
            raise MicroStrategyApiError(f"Não foi possível abrir a instância do relatório no MicroStrategy (mid={mid}, rwb_found={bool(rwb)}){msg_det}")

        logger.info(f"[API] Instância iniciada: MessageID={mid}")
        return mid, rwb

    # -------------------------------------------------------------------------
    # Operação 2: Obtenção da Estrutura e Filtros em JSON
    # -------------------------------------------------------------------------
    def obter_estrutura_json(self, mid: str, rwb: str) -> Dict[str, Any]:
        """
        Executa taskId=getServerJSONResults para recuperar a árvore completa de seletores,
        visualizações e filtros do documento.
        """
        url = f"{DW_BASE_URL}servlet/taskProc"
        data = {
            "taskId": "getServerJSONResults",
            "rwb": rwb,
            "messageID": mid,
            "styleName": "ServerJsonRWDStyle",
            "excludeData": "true",
            "compress": "1",
            "taskContentType": "json",
            "taskEnv": "xhr",
            "xts": str(int(time.time() * 1000))
        }

        logger.info("[API] Recuperando esquema do documento (getServerJSONResults)...")
        r = self.client.post(url, data=data)
        self.sm.sincronizar_cookies_de_resposta(r)

        if r.status_code != 200:
            raise MicroStrategyApiError(f"Erro ao obter estrutura JSON (HTTP {r.status_code})")

        try:
            return r.json()
        except Exception as e:
            raise MicroStrategyApiError(f"Falha ao decodificar JSON da estrutura: {e} - Resposta: {r.text[:200]}")

    # -------------------------------------------------------------------------
    # Operação 3: Aplicação dos Filtros via taskId=mojoRWManipulation
    # -------------------------------------------------------------------------
    def aplicar_filtros(self, mid: str, rwb: str, estrutura: Dict[str, Any], filtros_usuario: Dict[str, Any]) -> str:
        """
        Mapeia os parâmetros de filtro do usuário para os seletores reais do MicroStrategy,
        corrige seletores de data salvos com dtp=8 (que causam ORA-01843 no Oracle) e
        dispara setSelectorExpression / setSelectorElements no taskProc.
        Retorna o rwb atualizado.
        """
        filtros_usuario = dict(filtros_usuario or {})
        # Desempacota filtros_customizados se vier aninhado
        custom_nested = filtros_usuario.get("filtros_customizados")
        if isinstance(custom_nested, dict):
            for ck, cv in custom_nested.items():
                if ck not in filtros_usuario:
                    filtros_usuario[ck] = cv

        # 1. Mapeia todos os seletores da estrutura (defn.layouts[0].units)
        seletores = {}
        lista_seletores = []
        layouts = estrutura.get("defn", {}).get("layouts", [])
        if layouts:
            units = layouts[0].get("units", {})
            for k, u in units.items():
                nome = u.get("n", "").strip()
                if nome and u.get("t") == 111:  # Tipo 111 = Seletor
                    if str(u.get("ct")) == "3" or nome.lower().startswith("selector"):
                        continue
                    nome_norm = unicodedata.normalize("NFKD", nome).encode("ASCII", "ignore").decode("ASCII").lower()
                    info = {"key": k, "unit": u, "nome_original": nome, "nome_norm": nome_norm}
                    seletores[nome_norm] = info
                    seletores[nome.lower()] = info
                    lista_seletores.append(info)

        # 2. Busca detalhes dos seletores na seção de dados (fid, dt, f, ft)
        detalhes_seletores = {}
        def _extrair_detalhes_recursivo(obj):
            if isinstance(obj, dict):
                k = obj.get("k")
                if k and ("fid" in obj or "ces" in obj or "elms" in obj):
                    detalhes_seletores[k] = obj
                for v in obj.values():
                    _extrair_detalhes_recursivo(v)
            elif isinstance(obj, list):
                for it in obj:
                    _extrair_detalhes_recursivo(it)

        _extrair_detalhes_recursivo(estrutura.get("data", {}))

        def achar_seletor(*candidatos):
            for cand in candidatos:
                cand_norm = unicodedata.normalize("NFKD", cand).encode("ASCII", "ignore").decode("ASCII").lower().strip()
                if cand_norm in seletores:
                    return seletores[cand_norm]
                for s_info in lista_seletores:
                    s_key = s_info["nome_norm"]
                    if cand_norm == s_key or cand_norm in s_key or s_key in cand_norm:
                        return s_info
            return None

        MESES_SIGLAS = {
            1: "JAN", 2: "FEV", 3: "MAR", 4: "ABR", 5: "MAI", 6: "JUN",
            7: "JUL", 8: "AGO", 9: "SET", 10: "OUT", 11: "NOV", 12: "DEZ"
        }
        INV_MESES = {v: k for k, v in MESES_SIGLAS.items()}

        def _obter_ces_atuais(u: Dict[str, Any], sel_key: str) -> list:
            ces = u.get("ces")
            if ces is None:
                ces = detalhes_seletores.get(sel_key, {}).get("ces", [])
            return ces or []

        def _eh_todos_selecionado(ces: list) -> bool:
            return any(c.get("v") == "u;" or str(c.get("n", "")).strip() in ["(Todos)", "(All)"] for c in ces)

        def _construir_elem_id(item_str: str, obj_id: str, u: Dict[str, Any], sel_key: str) -> Dict[str, Any]:
            item_clean = item_str.strip()
            # 1. Procura em ces ou elms já carregados no seletor
            ces_atuais = _obter_ces_atuais(u, sel_key)
            elms_atuais = u.get("elms") or detalhes_seletores.get(sel_key, {}).get("elms", []) or []
            for e in list(ces_atuais) + list(elms_atuais):
                if str(e.get("n", "")).strip().upper() == item_clean.upper() and e.get("v") and e.get("v") != "u;":
                    return {"v": e["v"], "n": e.get("n", item_clean), "t": e.get("t", 1)}

            # 2. Se for seletor de Mês (ID A83882734B2E3FECE75194BCEE0B2516), converte sigla para número 1..12
            if obj_id == "A83882734B2E3FECE75194BCEE0B2516" or "mes" in unicodedata.normalize("NFKD", u.get("n", "")).encode("ASCII", "ignore").decode("ASCII").lower():
                up = item_clean.upper()
                if up in INV_MESES:
                    m_int = INV_MESES[up]
                    return {"v": f"h{m_int};{obj_id}", "n": up, "t": 1}
                try:
                    m_int = int(item_clean)
                    m_sigla = MESES_SIGLAS.get(m_int, str(m_int))
                    return {"v": f"h{m_int};{obj_id}", "n": m_sigla, "t": 1}
                except ValueError:
                    pass

            # 3. Padrão universal dos demais atributos do DW SINESP: h{Nome};{obj_id}
            return {"v": f"h{item_clean};{obj_id}", "n": item_clean, "t": 1}

        actions = []
        partial_selectors = []

        def _criar_acao_elementos(u: Dict[str, Any], sel_key: str, key_ctx: str, elems: list) -> Dict[str, Any]:
            ct_int = int(u.get("ct", 1))
            style_int = int(u.get("style", 0))
            partes_eid = []
            for e in elems:
                v_str = str(e.get("v", ""))
                n_str = str(e.get("n", "")).replace(";", "\\;")
                if (ct_int == 1 or style_int == 9) and v_str != "u;":
                    partes_eid.append(f"{v_str};{n_str}")
                else:
                    partes_eid.append(v_str)
            acao = {
                "act": "setSelectorElements",
                "keyContext": key_ctx,
                "ctlKey": sel_key,
                "elemList": "\u001e".join(partes_eid),
                "isVisualization": False,
                "include": True,
                "partialUpdate": {"selectors": [sel_key]}
            }
            if u.get("tks"):
                acao["tks"] = u.get("tks")
            return acao

        def _criar_acao_todos(u: Dict[str, Any], sel_key: str, key_ctx: str) -> Dict[str, Any]:
            if u.get("showall", True):
                acao = {
                    "act": "setSelectorElements",
                    "keyContext": key_ctx,
                    "ctlKey": sel_key,
                    "elemList": "u;",
                    "isVisualization": False,
                    "include": True,
                    "partialUpdate": {"selectors": [sel_key]}
                }
                if u.get("tks"):
                    acao["tks"] = u.get("tks")
                return acao
            return {
                "act": "unsetSelector",
                "keyContext": key_ctx,
                "ctlKey": sel_key,
                "partialUpdate": {"selectors": [sel_key]}
            }

        # Helper para configurar um seletor de intervalo de data
        def _processar_seletor_data(sel_info: Dict[str, Any], dt_de: Optional[str], dt_para: Optional[str]):
            if not sel_info or not dt_de or not dt_para:
                return
            u = sel_info["unit"]
            sel_key = sel_info["key"]
            if sel_key in partial_selectors:
                return
            detalhe = detalhes_seletores.get(sel_key, {})
            exp_salva = u.get("exp", {})
            nds = exp_salva.get("nds", [])
            cs_salvo = nds[0].get("cs", []) if nds else []
            tem_dtp_invalido = any(c.get("dtp") == 8 for c in cs_salvo)

            dt_de_fmt = self._formatar_data_oracle(dt_de)
            dt_para_fmt = self._formatar_data_oracle(dt_para)

            # Se as datas informadas já são idênticas às salvas no cubo (e sem dtp=8), mantém sem reenviar ação
            if len(cs_salvo) >= 2 and not tem_dtp_invalido:
                v0 = self._formatar_data_oracle(str(cs_salvo[0].get("v", "")))
                v1 = self._formatar_data_oracle(str(cs_salvo[1].get("v", "")))
                if v0 == dt_de_fmt and v1 == dt_para_fmt:
                    logger.info(f"[API] Filtro '{sel_info['nome_original']}' já está em {dt_de_fmt} a {dt_para_fmt}. Mantendo.")
                    return

            key_ctx = u.get("ck") or f"1\u001e{u.get('pnk', '')}\u001e{sel_key}"
            obj_id = u.get("srcid") or detalhe.get("objId", "") or (nds[0].get("a", {}).get("did") if nds else "")
            obj_type = u.get("srct", 12)
            ctl_type = int(u.get("ct", 1))
            fid = (nds[0].get("fm", {}).get("did") if nds else None) or detalhe.get("fid") or "CCFBE2A5EADB4F50941FB879CCF1721C"
            exp_func = (nds[0].get("fn") if nds else None) or detalhe.get("f", 17)
            exp_func_type = detalhe.get("ft", 1)

            # O formulário Data Formatada (CCFBE2A5EADB4F50941FB879CCF1721C) exige dataType=14 para evitar ORA-01843 no Oracle
            actions.append({
                "act": "setSelectorExpression",
                "keyContext": key_ctx,
                "ctlType": ctl_type,
                "objId": obj_id,
                "objType": obj_type,
                "expFunction": exp_func,
                "expFunctionType": exp_func_type,
                "include": True,
                "unset": False,
                "expConstants": f"{dt_de_fmt}\u001e{dt_para_fmt}",
                "dataType": 14,
                "fid": fid
            })
            partial_selectors.append(sel_key)
            logger.info(f"[API] Filtro '{sel_info['nome_original']}' configurado (dataType=14): {dt_de_fmt} até {dt_para_fmt}")

        # 1. Filtro: Data Início Fato e Data Registro
        dt_fato_de = filtros_usuario.get("data_fato_inicio") or filtros_usuario.get("periodo_inicio")
        dt_fato_para = filtros_usuario.get("data_fato_fim") or filtros_usuario.get("periodo_fim")
        dt_reg_de = filtros_usuario.get("data_registro_inicio") or filtros_usuario.get("periodo_inicio")
        dt_reg_para = filtros_usuario.get("data_registro_fim") or filtros_usuario.get("periodo_fim")

        sel_data_fato = achar_seletor("data inicio fato", "data fato", "fato inicio", "inicio do fato")
        sel_data_reg = achar_seletor("data registro", "data de registro", "registro (bo)", "data do registro")

        # Se o cubo possui AMBOS os seletores e o usuário só informou um intervalo, sincroniza
        # para evitar colisão lógica (ex: Registro em Junho e Fato travado em Outubro -> 0 registros)
        if sel_data_reg and sel_data_fato:
            if (dt_reg_de and dt_reg_para) and (not dt_fato_de or not dt_fato_para):
                dt_fato_de, dt_fato_para = dt_reg_de, dt_reg_para
            elif (dt_fato_de and dt_fato_para) and (not dt_reg_de or not dt_reg_para):
                dt_reg_de, dt_reg_para = dt_fato_de, dt_fato_para

        if sel_data_fato:
            _processar_seletor_data(sel_data_fato, dt_fato_de, dt_fato_para)
        if sel_data_reg:
            _processar_seletor_data(sel_data_reg, dt_reg_de, dt_reg_para)

        # 2. Sanitiza qualquer seletor de data restante que esteja salvo com dtp=8 no cubo (evita ORA-01843)
        for s_info in lista_seletores:
            if s_info["key"] in partial_selectors:
                continue
            u = s_info["unit"]
            nds = u.get("exp", {}).get("nds", [])
            if nds and nds[0].get("et") == 204:
                cs_salvo = nds[0].get("cs", [])
                if len(cs_salvo) >= 2 and any(c.get("dtp") == 8 for c in cs_salvo):
                    v0 = str(cs_salvo[0].get("v", ""))
                    v1 = str(cs_salvo[1].get("v", ""))
                    if v0 and v1:
                        _processar_seletor_data(s_info, v0, v1)

        # 3. Filtro: UF Fato / UF
        uf_raw = filtros_usuario.get("uf")
        if uf_raw:
            _, uf_nome = normalizar_uf(str(uf_raw).strip())
            uf_alvo = uf_nome or str(uf_raw).strip()
            sel_uf = achar_seletor("uf fato", "uf", "estado")
            if sel_uf:
                u = sel_uf["unit"]
                sel_key = sel_uf["key"]
                key_ctx = u.get("ck") or f"1\u001e{u.get('pnk', '')}\u001e{sel_key}"
                obj_id = u.get("srcid", "")
                ces_atuais = _obter_ces_atuais(u, sel_key)
                if uf_alvo.upper() in ["TODOS", "ALL", "*"]:
                    if not _eh_todos_selecionado(ces_atuais):
                        actions.append(_criar_acao_todos(u, sel_key, key_ctx))
                        partial_selectors.append(sel_key)
                        logger.info(f"[API] Filtro '{sel_uf['nome_original']}' liberado para (Todos)")
                else:
                    padrao_ces = [str(e.get("n", "")).strip().lower() for e in ces_atuais if e.get("v") != "u;"]
                    if set(padrao_ces) != {uf_alvo.lower()}:
                        elem = _construir_elem_id(uf_alvo, obj_id, u, sel_key)
                        actions.append(_criar_acao_elementos(u, sel_key, key_ctx, [elem]))
                        partial_selectors.append(sel_key)
                        logger.info(f"[API] Filtro '{sel_uf['nome_original']}' ajustado para UF: {uf_alvo}")

        # 4. Filtro: Ano Início Fato / Ano Fato
        # NOTA CRÍTICA: Nunca definir Ano como '(Todos)' a menos que o cubo já esteja em (Todos).
        # Se o usuário não informar ano, mas informar uma data customizada diferente da salva no cubo,
        # ajustamos o ano para abranger o(s) ano(s) da data informada.
        sel_ano = achar_seletor("ano inicio fato", "ano fato", "ano do fato")
        ano_val = filtros_usuario.get("ano")
        if sel_ano:
            u = sel_ano["unit"]
            sel_key = sel_ano["key"]
            ces_atuais = _obter_ces_atuais(u, sel_key)
            padrao_anos = [str(e.get("n", "")).strip() for e in ces_atuais if e.get("v") != "u;" and str(e.get("n", "")).strip() not in ["(Todos)", "(All)"]]

            anos_desejados = []
            if ano_val and str(ano_val).strip().upper() not in ["TODOS", "ALL", "*", ""]:
                anos_desejados = [a.strip() for a in str(ano_val).split(",") if a.strip()]
            elif str(ano_val).strip().upper() in ["TODOS", "ALL", "*"] and not _eh_todos_selecionado(ces_atuais):
                key_ctx = u.get("ck") or f"1\u001e{u.get('pnk', '')}\u001e{sel_key}"
                actions.append(_criar_acao_todos(u, sel_key, key_ctx))
                partial_selectors.append(sel_key)
                logger.info(f"[API] Filtro '{sel_ano['nome_original']}' liberado para (Todos)")
            elif not ano_val and (dt_fato_de or dt_fato_para or dt_reg_de or dt_reg_para):
                # Extrai anos se o usuário solicitou datas customizadas
                anos_extraidos = []
                for dt_k in [dt_fato_de, dt_fato_para, dt_reg_de, dt_reg_para]:
                    if dt_k:
                        m = re.search(r"(\d{4})", str(dt_k))
                        if m and m.group(1) not in anos_extraidos:
                            anos_extraidos.append(m.group(1))
                if anos_extraidos and set(padrao_anos) != set(anos_extraidos):
                    anos_desejados = anos_extraidos
                    logger.info(f"[API] Sincronizando Ano com o período de datas informado: {anos_desejados}")

            if anos_desejados and set(padrao_anos) != set(anos_desejados):
                key_ctx = u.get("ck") or f"1\u001e{u.get('pnk', '')}\u001e{sel_key}"
                obj_id = u.get("srcid", "")
                elems = [_construir_elem_id(a, obj_id, u, sel_key) for a in anos_desejados]
                actions.append(_criar_acao_elementos(u, sel_key, key_ctx, elems))
                partial_selectors.append(sel_key)
                logger.info(f"[API] Filtro '{sel_ano['nome_original']}' ajustado para: {anos_desejados}")

        # 5. Filtro: Mês Início Fato / Mês Fato
        # IMPORTANTE: Só alteramos Mês Início Fato se o usuário pediu um mês específico (ou TODOS explícito),
        # OU se o usuário alterou o intervalo de datas para um mês que não está incluído no Mês Início Fato salvo!
        sel_mes = achar_seletor("mes inicio fato", "mes fato", "mes do fato")
        if sel_mes:
            u = sel_mes["unit"]
            sel_key = sel_mes["key"]
            key_ctx = u.get("ck") or f"1\u001e{u.get('pnk', '')}\u001e{sel_key}"
            obj_id = u.get("srcid", "")
            ces_atuais = _obter_ces_atuais(u, sel_key)
            padrao_meses = [str(e.get("n", "")).strip().upper() for e in ces_atuais if e.get("v") != "u;" and str(e.get("n", "")).strip() not in ["(Todos)", "(All)"]]

            mes_raw = str(filtros_usuario.get("mes") or "").strip()
            if mes_raw:
                if mes_raw.upper() in ["TODOS", "ALL", "*"]:
                    if not _eh_todos_selecionado(ces_atuais):
                        actions.append(_criar_acao_todos(u, sel_key, key_ctx))
                        partial_selectors.append(sel_key)
                        logger.info(f"[API] Filtro '{sel_mes['nome_original']}' liberado para (Todos).")
                else:
                    itens_mes = [m.strip().upper() for m in mes_raw.split(",") if m.strip()]
                    meses_todos = {"JAN","FEV","MAR","ABR","MAI","JUN","JUL","AGO","SET","OUT","NOV","DEZ"}
                    if set(itens_mes) == meses_todos:
                        if not _eh_todos_selecionado(ces_atuais):
                            actions.append(_criar_acao_todos(u, sel_key, key_ctx))
                            partial_selectors.append(sel_key)
                            logger.info(f"[API] Filtro '{sel_mes['nome_original']}' liberado para (Todos) (12 meses selecionados).")
                    else:
                        elems_mes = [_construir_elem_id(m, obj_id, u, sel_key) for m in itens_mes]
                        nomes_mes_alvo = [e["n"].upper() for e in elems_mes]
                        if set(padrao_meses) != set(nomes_mes_alvo) or _eh_todos_selecionado(ces_atuais):
                            actions.append(_criar_acao_elementos(u, sel_key, key_ctx, elems_mes))
                            partial_selectors.append(sel_key)
                            logger.info(f"[API] Filtro '{sel_mes['nome_original']}' ajustado para: {nomes_mes_alvo}")
            elif not mes_raw and (dt_reg_de or dt_fato_de):
                # Se o usuário especificou datas mas não especificou mês, e o cubo tem um mês salvo
                # que conflita com as datas informadas, libera o seletor para (Todos)
                dt_ref = dt_fato_de or dt_reg_de
                m_match = re.search(r"/(\d{1,2})/", str(dt_ref))
                if m_match and padrao_meses:
                    m_num = int(m_match.group(1))
                    m_sigla = MESES_SIGLAS.get(m_num, "")
                    if m_sigla and m_sigla not in padrao_meses:
                        if not _eh_todos_selecionado(ces_atuais):
                            actions.append(_criar_acao_todos(u, sel_key, key_ctx))
                            partial_selectors.append(sel_key)
                            logger.info(f"[API] Filtro '{sel_mes['nome_original']}' liberado para (Todos) para abranger período das datas ({dt_ref}).")

        # 6. Processa qualquer outro filtro customizado fornecido pelo usuário/painel web (TODOS os cubos)
        chaves_padrao = {
            "data_registro_inicio", "data_registro_fim", "data_fato_inicio", "data_fato_fim",
            "periodo_inicio", "periodo_fim", "ano", "mes", "uf", "formato", "headless",
            "nome_relatorio", "pasta", "filtros_customizados"
        }
        for chave_raw, valor_raw in filtros_usuario.items():
            if chave_raw in chaves_padrao or valor_raw is None:
                continue

            valor_str = str(valor_raw).strip()
            if not valor_str or valor_str.startswith("(Filtro de exclusão") or valor_str.startswith("Exceto:"):
                continue

            sel_info = achar_seletor(chave_raw)
            if not sel_info or sel_info["key"] in partial_selectors:
                continue

            u = sel_info["unit"]
            sel_key = sel_info["key"]
            # Não aplica setSelectorElements em seletores de expressão de condição (et=5, fn=57)
            nds_exp = u.get("exp", {}).get("nds", [])
            if nds_exp and nds_exp[0].get("et") == 5:
                continue

            key_ctx = u.get("ck") or f"1\u001e{u.get('pnk', '')}\u001e{sel_key}"
            obj_id = u.get("srcid", "")
            ces_atuais = _obter_ces_atuais(u, sel_key)
            nomes_atuais = [str(e.get("n", "")).strip() for e in ces_atuais if e.get("v") != "u;" and str(e.get("n", "")).strip() not in ["(Todos)", "(All)"]]

            if valor_str.upper() in ["TODOS", "ALL", "*"]:
                if not _eh_todos_selecionado(ces_atuais) and len(nomes_atuais) > 0:
                    actions.append(_criar_acao_todos(u, sel_key, key_ctx))
                    partial_selectors.append(sel_key)
                    logger.info(f"[API] Filtro '{sel_info['nome_original']}' liberado para (Todos)")
            else:
                itens = [it.strip() for it in valor_str.split(",") if it.strip()]
                if itens:
                    # Verifica se os itens solicitados já coincidem exatamente com o que está salvo no cubo (ces)
                    if {i.lower() for i in itens} == {n.lower() for n in nomes_atuais}:
                        logger.info(f"[API] Filtro '{sel_info['nome_original']}' já possui os valores padrão {nomes_atuais}. Mantendo sem reenviar.")
                        continue
                    elems = [_construir_elem_id(it, obj_id, u, sel_key) for it in itens]
                    actions.append(_criar_acao_elementos(u, sel_key, key_ctx, elems))
                    partial_selectors.append(sel_key)
                    logger.info(f"[API] Filtro '{sel_info['nome_original']}' configurado ({len(elems)} itens): {itens}")

        # Se houver ações de manipulação de filtro, envia ao servidor
        if actions:
            payload = {
                "actions": actions,
                "partialUpdate": {"selectors": partial_selectors},
                "style": {"params": {"treesToRender": 3}, "name": "RWIVEMojoStyle"}
            }

            url = f"{DW_BASE_URL}servlet/taskProc"
            data = {
                "taskId": "mojoRWManipulation",
                "rwb": rwb,
                "messageID": mid,
                "stateID": "-1",
                "params": json.dumps(payload, ensure_ascii=False),
                "resolveOnly": "true",
                "excludeData": "true",
                "styleName": "RWIVEMojoStyle",
                "taskContentType": "json",
                "taskEnv": "xhr",
                "xts": str(int(time.time() * 1000))
            }

            logger.info(f"[API] Enviando {len(actions)} expressões de filtro ao MicroStrategy...")
            r = self.client.post(url, data=data)
            self.sm.sincronizar_cookies_de_resposta(r)

            if r.status_code != 200:
                raise MicroStrategyApiError(f"Falha ao aplicar filtros (HTTP {r.status_code})")

            resp_json = r.json()
            novo_rwb = resp_json.get("bs")
            if novo_rwb:
                rwb = novo_rwb
        else:
            logger.info("[API] Nenhuma alteração de seletor necessária (filtros idênticos aos salvos no cubo).")

        return rwb

    def _formatar_data_oracle(self, data_str: str) -> str:
        """
        Formata datas no padrão aceito pelos seletores do MicroStrategy (D/M/AAAA)
        e ajusta dias fora do limite do mês (ex: 31/06 -> 30/6) para evitar ORA-01839 / ORA-01843.
        """
        limpa = data_str.strip()
        m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", limpa)
        if m:
            dia, mes, ano = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if 1 <= mes <= 12 and 1900 <= ano <= 2100:
                max_dias = calendar.monthrange(ano, mes)[1]
                dia = min(max(1, dia), max_dias)
            return f"{dia}/{mes}/{ano}"
        m_iso = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})$", limpa)
        if m_iso:
            ano, mes, dia = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
            if 1 <= mes <= 12 and 1900 <= ano <= 2100:
                max_dias = calendar.monthrange(ano, mes)[1]
                dia = min(max(1, dia), max_dias)
            return f"{dia}/{mes}/{ano}"
        return limpa

    # -------------------------------------------------------------------------
    # Operação 4: Execução e Atualização dos Dados (rebuildDocument)
    # -------------------------------------------------------------------------
    def executar_consulta_dados(self, mid: str, rwb: str) -> Tuple[str, Dict[str, Any]]:
        """
        Dispara o rebuildDocument para que o MicroStrategy execute a consulta SQL no banco
        de dados e monte o grid com os dados filtrados.
        Retorna (rwb_final, resposta_json).
        """
        url = f"{DW_BASE_URL}servlet/taskProc"
        payload = {
            "actions": [{"act": "rebuildDocument"}],
            "style": {"params": {"treesToRender": 3}, "name": "RWIVEMojoStyle"}
        }

        data = {
            "taskId": "mojoRWManipulation",
            "rwb": rwb,
            "messageID": mid,
            "stateID": "-1",
            "params": json.dumps(payload, ensure_ascii=False),
            "resolveOnly": "false",
            "excludeData": "false",
            "zoomFactor": "1",
            "styleName": "RWIVEMojoStyle",
            "taskContentType": "json",
            "taskEnv": "xhr",
            "xts": str(int(time.time() * 1000))
        }

        logger.info("[API] Disparando execução da consulta e processamento dos dados (rebuildDocument)...")
        r = self.client.post(url, data=data)
        self.sm.sincronizar_cookies_de_resposta(r)

        if r.status_code >= 500:
            logger.warning(f"[API] HTTP {r.status_code} transitório no rebuildDocument. Repetindo em 5s...")
            time.sleep(5)
            data["xts"] = str(int(time.time() * 1000))
            r = self.client.post(url, data=data)
            self.sm.sincronizar_cookies_de_resposta(r)

        if r.status_code != 200:
            logger.error(f"[API] Erro HTTP {r.status_code} no rebuildDocument: {r.text[:500]}")
            raise MicroStrategyApiError(f"Falha ao executar consulta (HTTP {r.status_code}): {r.text[:300]}")

        resp_json = r.json()
        
        # Verifica se ocorreu erro do QueryEngine ou Oracle em qualquer nível da árvore JSON
        erro_query = self._verificar_erro_query_engine(resp_json)
        if erro_query:
            logger.warning(f"[API] Aviso/Mensagem na visualização após rebuildDocument: {erro_query}")
            # Se for erro fatal de banco de dados (ODBC / ORA-), levanta exceção explícita
            if "Odbc error" in erro_query or "ORA-" in erro_query or "QueryEngine" in erro_query:
                raise MicroStrategyApiError(f"Erro na execução da consulta SQL no DW: {erro_query}")

        novo_rwb = resp_json.get("bs") or rwb
        logger.info("[API] Dados processados com sucesso pelo MicroStrategy!")
        return novo_rwb, resp_json

    def _verificar_erro_query_engine(self, resp_json: Dict[str, Any]) -> Optional[str]:
        """Inspeciona recursivamente se a resposta JSON contém mensagem de erro de execução (eg) em qualquer painel/grid."""
        def _buscar_eg(obj: Any) -> Optional[str]:
            if isinstance(obj, dict):
                eg = obj.get("eg")
                if eg and isinstance(eg, str) and eg.strip():
                    return eg.strip()
                for v in obj.values():
                    achado = _buscar_eg(v)
                    if achado:
                        return achado
            elif isinstance(obj, list):
                for item in obj:
                    achado = _buscar_eg(item)
                    if achado:
                        return achado
            return None

        try:
            return _buscar_eg(resp_json.get("data", {}))
        except Exception:
            return None

    # -------------------------------------------------------------------------
    # Operação 5: Exportação Direta do Arquivo Binário (.xlsx ou .csv)
    # -------------------------------------------------------------------------
    @staticmethod
    def _is_payload_valido(content: bytes) -> bool:
        """Verifica se o conteúdo recebido é um arquivo de dados e não um frame HTML de espera ou erro."""
        if len(content) < 50:
            return False
        if (
            b"report_dhtml_variables" in content
            or b'class="mstrWait"' in content
            or b'name="pageStateForm"' in content
            or b'name="appErrBox"' in content
            or b'class="mstrAlert"' in content
            or b'<div name="appErrBox"' in content
            or b'<div class="mstrAlertTitle"' in content
            or b'<div class="mstrAlertMessage"' in content
        ):
            return False
        return True

    def exportar_arquivo_binario(
        self,
        rwb: str,
        formato: str = "xlsx",
        grid_key: Optional[str] = None,
        destino: Optional[Union[str, Path]] = None,
        nome_base: str = "relatorio_sinesp"
    ) -> Path:
        """
        Executa a exportação determinística de dados do MicroStrategy Web:
        1. Dispara POST /DWSINESP/servlet/mstrWeb com evt=3132;
        2. Detecta o formulário de entrega printForm (evt=3103) ou realiza polling com evt=5005;
        3. Valida a integridade binária (magic bytes PK para Excel ou stream para CSV);
        4. Salva o arquivo no destino e retorna o Path final.
        """
        fmt_clean = formato.lower().strip()
        if fmt_clean in ["csv", "txt"]:
            modo_execucao = "10"
            extensao = ".csv"
        elif fmt_clean == "pdf":
            modo_execucao = "3"
            extensao = ".pdf"
        else:
            modo_execucao = "4"
            extensao = ".xlsx"

        url = f"{DW_BASE_URL}servlet/mstrWeb"
        data = {
            "evt": "3132",
            "src": "mstrWeb.3132",
            "executionMode": modo_execucao,
            "rwb": rwb,
            "name": str(int(time.time() * 1000))
        }

        if grid_key:
            data["gridKey"] = grid_key

        logger.info(f"[API] Disparando exportação em formato '{extensao}' (executionMode={modo_execucao}, gridKey={grid_key})...")
        r = self.client.post(url, data=data)
        self.sm.sincronizar_cookies_de_resposta(r)

        if r.status_code != 200:
            raise MicroStrategyApiError(f"Falha na exportação binária (HTTP {r.status_code})")

        content = self._resolver_download_binario(r, modo_execucao)

        # Fallback automático: alguns cubos (ex: Geral - Mensal) retornam < 50 bytes no executionMode=10 (CSV).
        # Nesses casos, exportamos via executionMode=4 (.xlsx) e convertemos para CSV preservando os dados.
        converter_xlsx_para_csv = False
        if len(content) < 50 and modo_execucao == "10":
            logger.info(f"[API] Exportação CSV direta retornou {len(content)} bytes; obtendo via XLSX (executionMode=4) para conversão CSV...")
            data["executionMode"] = "4"
            data["name"] = str(int(time.time() * 1000))
            r_xlsx = self.client.post(url, data=data)
            self.sm.sincronizar_cookies_de_resposta(r_xlsx)
            content = self._resolver_download_binario(r_xlsx, "4")
            converter_xlsx_para_csv = True

        # Validação estrita
        if len(content) < 50:
            raise MicroStrategyApiError(f"Conteúdo exportado muito pequeno ({len(content)} bytes)")

        if b"report_dhtml_variables" in content or b'class="mstrWait"' in content:
            raise MicroStrategyApiError("O servidor retornou uma página de espera em vez do arquivo esperado.")

        if converter_xlsx_para_csv and content.startswith(b"PK\x03\x04"):
            import csv
            import io
            import openpyxl
            import warnings
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                wb = openpyxl.load_workbook(io.BytesIO(content), read_only=True, data_only=True)
                ws = wb.active
                buf = io.StringIO()
                writer = csv.writer(buf, delimiter=";")
                for row in ws.iter_rows(values_only=True):
                    writer.writerow(["" if v is None else str(v) for v in row])
                wb.close()
                content = buf.getvalue().encode("utf-8-sig")
            extensao = ".csv"
        elif content.startswith(b"PK\x03\x04"):
            extensao = ".xlsx"
        elif (
            content.startswith(b"\xd0\xcf\x11\xe0")
            or b"urn:schemas-microsoft-com:office:excel" in content
            or b"mso-number-format" in content
            or (b"<table" in content.lower() and b"<tr" in content.lower())
        ):
            extensao = ".xls"
        elif content.startswith(b"%PDF"):
            extensao = ".pdf"
        elif modo_execucao == "10":
            extensao = ".csv"
        else:
            extensao = ".xlsx" if modo_execucao == "4" else ".csv"

        # Define caminho de destino do arquivo
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        nome_arquivo = f"{nome_base}_{ts}{extensao}"

        if destino:
            dest_path = Path(destino)
            if dest_path.is_dir() or str(destino).endswith(("/", "\\")):
                dest_path.mkdir(parents=True, exist_ok=True)
                caminho_final = dest_path / nome_arquivo
            else:
                dest_path.parent.mkdir(parents=True, exist_ok=True)
                caminho_final = dest_path
        else:
            DEFAULT_DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)
            caminho_final = DEFAULT_DOWNLOAD_DIR / nome_arquivo

        caminho_final.write_bytes(content)
        tamanho_kb = len(content) / 1024
        logger.info(f"[SUCESSO] Arquivo exportado e validado: {caminho_final} ({tamanho_kb:.2f} KB)")
        return caminho_final

    def _resolver_download_binario(self, r: httpx.Response, modo_execucao: str) -> bytes:
        """
        Resolve o download do arquivo a partir da resposta do mstrWeb.
        Trata entrega direta (attachment/magic bytes), formulário 'printForm' (evt=3103),
        iframes de entrega e polling de estado completo com evt=5005 + pageStateForm.
        """
        # 1. Se já veio binário/arquivo direto
        if self._is_payload_valido(r.content) and (
            r.content.startswith(b"PK\x03\x04")
            or r.content.startswith(b"\xd0\xcf\x11\xe0")
            or "attachment" in str(r.headers.get("content-disposition", "")).lower()
            or (not r.headers.get("content-type", "").startswith("text/html") and not r.content.startswith(b"<div"))
        ):
            return r.content

        # 2. Se veio página HTML (rwFastExport ou RWD), busca printForm, iframes ou faz polling
        page_state_acumulado = {}
        for tentativa in range(1, 240):
            html = r.text

            # Verifica expiração de sessão durante o polling
            if r.status_code in [301, 302] or "pg=login" in str(r.url).lower() or "login.jsf" in str(r.url).lower() or (
                "pg=login" in html and "mstrWait" not in html
            ):
                raise SessaoExpiradaError("A sessão expirou durante a geração do arquivo pelo MicroStrategy.")

            # Verifica erro explícito do servidor
            if '<div class="mstrAlertMessage">' in html or '<div name="appErrBox"' in html or 'id="appErrBox"' in html:
                alert = re.findall(r'<div[^>]*class="mstrAlertMessage"[^>]*>(.*?)</div>', html, re.DOTALL)
                err_box = re.findall(r'<div[^>]*class="mstrAlertTitle"[^>]*>(.*?)</div>', html, re.DOTALL)
                msg_parts = []
                if err_box:
                    msg_parts.append(err_box[0].strip())
                if alert and alert[0].strip():
                    msg_parts.append(alert[0].strip())
                msg = " - ".join(msg_parts) if msg_parts else "Ocorreu um erro no servidor ao gerar o relatório."
                raise MicroStrategyApiError(f"Erro no servidor MicroStrategy: {msg}")

            # 1. Procura formulário printForm (evt=3103)
            m_form = re.search(r'<FORM[^>]*printForm[^>]*ACTION=[\'"]([^\'"]+)[\'"][^>]*>([\s\S]*?)</FORM>', html, re.IGNORECASE)
            if not m_form:
                m_form = re.search(r'<FORM[^>]*ACTION=[\'"]([^\'"]+)[\'"][^>]*printForm[^>]*>([\s\S]*?)</FORM>', html, re.IGNORECASE)
            if m_form:
                action = m_form.group(1)
                body = m_form.group(2)
                form_pairs = [
                    (name, html_lib.unescape(val))
                    for name, val in re.findall(r'<input[^>]*name=[\'"]([^\'"]+)[\'"][^>]*value=[\'"]([^\'"]*)[\'"]', body)
                ]

                # Resolve URL de destino do formulário
                if action.startswith("../"):
                    action_clean = action.replace("../", "")
                    submit_url = f"{DW_BASE_URL}{action_clean}"
                elif action.startswith("http"):
                    submit_url = action
                else:
                    submit_url = f"{DW_BASE_URL}servlet/{action.lstrip('/')}"

                logger.info(f"[API] Formulário printForm detectado (evt=3103). Baixando de {submit_url}...")
                r_dl = self.client.post(
                    submit_url,
                    content=urllib.parse.urlencode(form_pairs).encode("utf-8"),
                    headers={"Content-Type": "application/x-www-form-urlencoded"},
                )
                self.sm.sincronizar_cookies_de_resposta(r_dl)

                if r_dl.status_code == 200 and self._is_payload_valido(r_dl.content):
                    logger.info(f"[API] Arquivo recebido com sucesso de {submit_url} ({len(r_dl.content)} bytes)!")
                    return r_dl.content

                logger.info("[API] Servidor retornou frame intermediário. Continuando polling...")
                time.sleep(2)
                r = r_dl
                continue

            # 2. Procura iframe de download direto (/export/ ou taskProc?taskId=export)
            m_ifr = re.search(r'<iframe[^>]+src=[\'"]([^\'"]*(?:/export/|taskId=export)[^\'"]*)[\'"]', html, re.IGNORECASE)
            if m_ifr:
                action = m_ifr.group(1)
                submit_url = f"{DW_BASE_URL}{action.replace('../', '')}" if action.startswith("../") else (action if action.startswith("http") else f"{DW_BASE_URL}servlet/{action.lstrip('/')}")
                logger.info(f"[API] Iframe de download detectado: {submit_url}...")
                r_dl = self.client.get(submit_url)
                self.sm.sincronizar_cookies_de_resposta(r_dl)
                if self._is_payload_valido(r_dl.content):
                    logger.info(f"[API] Arquivo baixado via iframe com sucesso ({len(r_dl.content)} bytes)!")
                    return r_dl.content

            # 3. Extrai inputs de pageStateForm (preserva estado do documento/sessão)
            m_ps = re.search(r'<FORM[^>]*pageStateForm[^>]*>([\s\S]*?)</FORM>', html, re.IGNORECASE)
            if m_ps:
                for name, val in re.findall(r'<input[^>]*name=[\'"]([^\'"]+)[\'"][^>]*value=[\'"]([^\'"]*)[\'"]', m_ps.group(1), re.IGNORECASE):
                    page_state_acumulado[name] = val

            # 4. Procura formulário específico de polling (evt=5005 / Checar status)
            #    Prioriza o form que contém o botão "5005" (Checar o status novamente).
            forms = re.findall(r'<FORM\s+([^>]+)>([\s\S]*?)</FORM>', html, re.IGNORECASE)
            form_5005_body = None
            form_action = "mstrWeb"
            candidatos = [(a, b) for a, b in forms if 'name="5005"' in b or 'id="5005"' in b]
            if not candidatos:
                candidatos = [(a, b) for a, b in forms if '5005' in b or 'formrefresh' in a.lower()]
            if candidatos:
                attrs, form_5005_body = candidatos[0]
                m_act = re.search(r'action=[\'"]([^\'"]+)[\'"]', attrs, re.IGNORECASE)
                if m_act:
                    form_action = m_act.group(1)

            # 5. Monta payload de polling.
            #    IMPORTANTE: o form mstrWait contém nomes DUPLICADOS (evt=5005 e evt=3132,
            #    src=...5005 e src=mstrWeb.3132, mstrWeb 2x) com evtorder=5005,3132.
            #    Usar dict colapsava as chaves (sobrava só evt=3132) e o MicroStrategy
            #    respondia "erro desconhecido em tempo de execução". Por isso enviamos
            #    a lista ORDENADA de pares, exatamente como o navegador faz.
            poll_pairs: List[Tuple[str, str]] = []
            if form_5005_body:
                poll_pairs = [
                    (name, html_lib.unescape(val))
                    for name, val in re.findall(r'<input[^>]*name=[\'"]([^\'"]+)[\'"][^>]*value=[\'"]([^\'"]*)[\'"]', form_5005_body, re.IGNORECASE)
                ]
                nomes = {n for n, _ in poll_pairs}
                if "evt" not in nomes:
                    poll_pairs.insert(0, ("evt", "5005"))
                if "src" not in nomes:
                    poll_pairs.insert(1, ("src", "mstrWeb.rwd.5005"))
            elif page_state_acumulado:
                poll_pairs = list(page_state_acumulado.items())

            poll_dict = dict(poll_pairs)

            if not poll_pairs:
                # Se não tem form nem estado, valida se por acaso é CSV
                strip_h = html.lstrip()
                if not strip_h.startswith("<!DOCTYPE") and not strip_h.startswith("<html") and not strip_h.startswith("<!--") and not strip_h.startswith("<div"):
                    if any(sep in html for sep in [";", ",", "\t"]):
                        return r.content
                raise MicroStrategyApiError("Não foi possível identificar o formulário de download na resposta.")

            # 6. Se o documento já terminou de carregar no servidor (sem mstrWaitBox), aciona exportação direta se necessário
            if not form_5005_body and "mstrWait" not in html and poll_dict.get("rwb"):
                logger.info("[API] Documento pronto em memória! Acionando exportação direta (evt=3069)...")
                exp_data = {
                    "evt": "3069",
                    "src": "mstrWeb.3069",
                    "executionMode": modo_execucao,
                    "rwb": poll_dict["rwb"],
                    "rwViewMode": "16"
                }
                r_exp = self.client.post(f"{DW_BASE_URL}servlet/mstrWeb", data=exp_data)
                self.sm.sincronizar_cookies_de_resposta(r_exp)
                if self._is_payload_valido(r_exp.content):
                    return r_exp.content
                r = r_exp
                continue

            # 7. Executa polling periódico aguardando a finalização do job no Intelligence Server
            logger.info(f"[API] Aguardando geração do arquivo (poll #{tentativa})...")
            time.sleep(2.5)
            encoded_body = urllib.parse.urlencode(poll_pairs)
            headers = {"Content-Type": "application/x-www-form-urlencoded"}
            dest_url = form_action if form_action.startswith("http") else f"{DW_BASE_URL}servlet/{form_action.lstrip('/')}"
            r_poll = self.client.post(dest_url, content=encoded_body.encode("utf-8"), headers=headers)
            self.sm.sincronizar_cookies_de_resposta(r_poll)
            r = r_poll

            if self._is_payload_valido(r.content) and (
                r.content.startswith(b"PK\x03\x04")
                or r.content.startswith(b"\xd0\xcf\x11\xe0")
                or "attachment" in str(r.headers.get("content-disposition", "")).lower()
                or (not r.headers.get("content-type", "").startswith("text/html") and not r.content.startswith(b"<div"))
            ):
                return r.content

        raise MicroStrategyApiError("Tempo limite excedido aguardando geração do arquivo pelo MicroStrategy.")


# -----------------------------------------------------------------------------
# 3. Função de Alto Nível: executar_cubo
# -----------------------------------------------------------------------------
def executar_cubo(
    cubo: str,
    filtros: Optional[Dict[str, Any]] = None,
    formato: str = "xlsx",
    destino: Optional[Union[str, Path]] = None,
    client: Optional[MicroStrategyApiClient] = None
) -> Dict[str, Any]:
    """
    Função principal e determinística de extração de cubos/relatórios do MicroStrategy:
    
    Exemplo:
        resultado = executar_cubo(
            cubo="banco de dados diario",
            filtros={
                "data_fato_inicio": "01/09/2026",
                "data_fato_fim": "30/09/2026",
                "uf": "Amazonas",
                "ano": "2026"
            },
            formato="xlsx",
            destino="downloads/meu_relatorio.xlsx"
        )
    """
    inicio = time.time()
    api = client or MicroStrategyApiClient()

    # 1. Resolve identificador do cubo/documento
    doc_id, nome_oficial = resolver_document_id(cubo)
    if not doc_id:
        raise ValueError(f"Cubo ou relatório '{cubo}' não encontrado nos catálogos mapeados.")

    filtros = filtros or {}
    logger.info(f"=== INICIANDO EXTRAÇÃO VIA API: '{nome_oficial}' (ID: {doc_id}) ===")

    # 2. Garante autenticação ativa
    api.garantir_sessao()

    # 3. Abre o documento em modo rápido (resolveOnly=true), com fallback automático para cópias
    #    em Relatórios Compartilhados caso a conta logada não tenha permissão na pasta pessoal original
    doc_id, mid, rwb = abrir_cubo_com_fallback(api, doc_id, nome_oficial)

    # 4. Obtém estrutura para identificar seletores
    estrutura = api.obter_estrutura_json(mid, rwb)

    # 5. Aplica filtros customizados (se informados)
    rwb_filtrado = api.aplicar_filtros(mid, rwb, estrutura, filtros)

    # 6. Executa a consulta no banco de dados e monta os dados
    rwb_executado, dados_json = api.executar_consulta_dados(mid, rwb_filtrado)

    # Detecta grid_key dinamicamente da estrutura do documento para exportar a visualização principal de dados
    detected_grid = None
    try:
        units = estrutura.get("defn", {}).get("layouts", [{}])[0].get("units", {})
        # 1. Prioridade: unidade com botão explícito de exportação
        for uk, uv in units.items():
            btn_flds = uv.get("btn_flds", {})
            if isinstance(btn_flds, dict):
                for bk, bv in btn_flds.items():
                    if bv.get("n") == "export":
                        detected_grid = uk
                        break
            elif isinstance(btn_flds, list):
                for bv in btn_flds:
                    if bv.get("n") == "export":
                        detected_grid = uk
                        break
            if detected_grid:
                break

        # 2. Segunda prioridade: visualização principal ("Visualization 1" de tipo 521, ex: K52 ou K156)
        if not detected_grid:
            for uk, uv in units.items():
                if uv.get("t") == 521 and uv.get("n") == "Visualization 1":
                    detected_grid = uk
                    break

        # 3. Terceira prioridade: K52 se existir como tipo 521, ou primeira unidade 521 que não seja SourceGrid/Show Data Grid
        if not detected_grid:
            if "K52" in units and units["K52"].get("t") == 521:
                detected_grid = "K52"
            else:
                for uk, uv in units.items():
                    if uv.get("t") == 521 and uv.get("n") not in ("SourceGrid", "Show Data Grid"):
                        detected_grid = uk
                        break
                if not detected_grid:
                    for uk, uv in units.items():
                        if uv.get("t") == 521 and uv.get("n") == "SourceGrid":
                            detected_grid = uk
                            break
    except Exception as e:
        logger.warning(f"Falha ao auto-detectar grid_key: {e}")

    nome_slug = re.sub(r"[^\w\-]", "_", nome_oficial.lower())
    caminho_arquivo = api.exportar_arquivo_binario(
        rwb=rwb_executado,
        formato=formato,
        grid_key=detected_grid,
        destino=destino,
        nome_base=nome_slug
    )

    # Sanitiza a planilha removendo banner de título do MicroStrategy (deixando cabeçalho na linha 1)
    # e limpando tags/entidades HTML e espaços na coluna de relato.
    caminho_arquivo = _sanitizar_planilha_exportada(caminho_arquivo)

    inspecao = _inspecionar_planilha_exportada(caminho_arquivo)
    duracao = time.time() - inicio
    return {
        "ok": True,
        "cubo": nome_oficial,
        "document_id": doc_id,
        "grid_key": detected_grid,
        "formato": formato.lower(),
        "arquivo": str(caminho_arquivo.resolve()),
        "nome_arquivo": caminho_arquivo.name,
        "tamanho_bytes": caminho_arquivo.stat().st_size,
        "bytes": caminho_arquivo.stat().st_size,
        "total_linhas_dados": inspecao.get("total_linhas_dados", 0),
        "total_linhas_planilha": inspecao.get("total_linhas_planilha", 0),
        "colunas": inspecao.get("colunas", []),
        "aviso_dados": inspecao.get("aviso"),
        "filtros_aplicados": filtros,
        "duracao_segundos": round(duracao, 2),
        "concluido_em": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    }


def _sanitizar_cabecalho(txt: Any) -> Any:
    """
    Converte o nome do cabeçalho para MAIÚSCULAS, remove acentos e caracteres especiais
    e substitui espaços/separadores por underscore (_) (padrão SNAKE_CASE para banco de dados).
    """
    if not isinstance(txt, str) or not txt.strip():
        return txt
    sem_acentos = unicodedata.normalize("NFKD", txt.strip()).encode("ASCII", "ignore").decode("ASCII")
    limpo = re.sub(r"[^A-Z0-9]+", "_", sem_acentos.upper()).strip("_")
    return limpo or txt.strip().upper()


def _sanitizar_texto_relato(txt: Any) -> Any:
    """Decodifica entidades HTML, remove tags HTML, normaliza espaços e converte para MAIÚSCULAS."""
    if not isinstance(txt, str) or not txt:
        return txt
    if "<" in txt or "&" in txt or "\xa0" in txt or "  " in txt or "\r" in txt:
        t = html_lib.unescape(txt)
        # Converte quebras de parágrafo e bloco para quebra de linha
        t = re.sub(r'(?i)<br\s*/?>', '\n', t)
        t = re.sub(r'(?i)</(p|div|li|tr|h\d)>', '\n', t)
        # Remove todas as demais tags HTML
        t = re.sub(r'<[^>]+>', '', t)
        t = t.replace('\xa0', ' ').replace('\r\n', '\n').replace('\r', '\n')
        # Limpa espaços excessivos por linha mantendo quebras úteis
        linhas = [re.sub(r'[ \t]+', ' ', l).strip() for l in t.split('\n')]
        linhas_limpas = []
        for l in linhas:
            if l or (linhas_limpas and linhas_limpas[-1] != ''):
                linhas_limpas.append(l)
        return '\n'.join(linhas_limpas).strip().upper()
    return txt.strip().upper()


def _sanitizar_planilha_exportada(caminho_arquivo: Path) -> Path:
    """
    Remove linhas de banner/cabeçalho inútil do MicroStrategy (ex: Linha 1 = 'AUTORES', Linha 2 = vazio),
    garantindo que a Linha 1 seja o cabeçalho real das colunas tabular.
    Sanitiza todas as colunas de texto nas linhas de dados (removendo tags HTML, entidades &nbsp;,
    espaços redundantes e convertendo para MAIÚSCULAS).
    """
    try:
        ext = caminho_arquivo.suffix.lower()
        if ext == ".xlsx":
            import openpyxl
            import warnings
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                wb = openpyxl.load_workbook(caminho_arquivo)
                ws = wb.active
                if ws.max_row < 2:
                    wb.close()
                    return caminho_arquivo

                # 1. Localiza a linha do cabeçalho real
                header_row_idx = None
                for r_idx in range(1, min(15, ws.max_row + 1)):
                    vals = [str(ws.cell(r_idx, c).value or "").strip() for c in range(1, min(ws.max_column + 1, 15))]
                    non_empty = [v for v in vals if v]
                    if any("Nenhum dado retornado" in v or "No data returned" in v for v in non_empty):
                        wb.close()
                        return caminho_arquivo
                    if len(non_empty) >= 2 and any("registro" in v.lower() or "bo" in v.lower() or "natureza" in v.lower() or "fato" in v.lower() for v in non_empty):
                        header_row_idx = r_idx
                        break

                # Remove linhas anteriores se o cabeçalho estiver na linha 2 ou 3
                if header_row_idx and header_row_idx > 1:
                    ws.delete_rows(1, header_row_idx - 1)

                # 2. Sanitiza os cabeçalhos na Linha 1 (MAIÚSCULAS, sem caracteres especiais, espaços por _)
                for col_idx in range(1, ws.max_column + 1):
                    h_cell = ws.cell(1, col_idx)
                    if h_cell.value and isinstance(h_cell.value, str):
                        h_cell.value = _sanitizar_cabecalho(h_cell.value)

                # 3. Sanitiza e converte para MAIÚSCULAS todas as células de texto nas linhas de dados (linha 2 em diante)
                for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ws.max_column):
                    for cell in row:
                        if cell.value and isinstance(cell.value, str):
                            cell.value = _sanitizar_texto_relato(cell.value)

                wb.save(caminho_arquivo)
                wb.close()
                logger.info(f"[SANITIZADOR] Planilha XLSX sanitizada e convertida para MAIÚSCULAS: {caminho_arquivo.name}")

        elif ext == ".csv":
            import csv
            import io
            raw_bytes = caminho_arquivo.read_bytes()
            if raw_bytes.startswith((b"\xff\xfe", b"\xfe\xff")) or b"\x00" in raw_bytes[:200]:
                texto = raw_bytes.decode("utf-16", errors="replace")
            else:
                try:
                    texto = raw_bytes.decode("utf-8-sig")
                except UnicodeDecodeError:
                    texto = raw_bytes.decode("cp1252", errors="replace")

            # Detecta o delimitador original do CSV exportado pelo MicroStrategy (, ou ; ou \t)
            amostra = "\n".join(texto.splitlines()[:15])
            delim = ","
            if amostra.count(";") > amostra.count(",") and amostra.count(";") >= amostra.count("\t"):
                delim = ";"
            elif amostra.count("\t") > amostra.count(","):
                delim = "\t"

            linhas = list(csv.reader(io.StringIO(texto), delimiter=delim))

            if len(linhas) >= 2:
                header_row_idx = None
                for idx, r in enumerate(linhas[:15]):
                    non_empty = [c.strip() for c in r if c.strip()]
                    if any("Nenhum dado retornado" in c or "No data returned" in c for c in non_empty):
                        break
                    if len(non_empty) >= 2 and any("registro" in c.lower() or "bo" in c.lower() or "natureza" in c.lower() or "fato" in c.lower() for c in non_empty):
                        header_row_idx = idx
                        break

                if header_row_idx and header_row_idx > 0:
                    linhas = linhas[header_row_idx:]

                # Sanitiza os cabeçalhos na Linha 1 (MAIÚSCULAS, sem caracteres especiais, espaços por _)
                if linhas:
                    linhas[0] = [_sanitizar_cabecalho(h) if h else h for h in linhas[0]]

                # Sanitiza e converte para MAIÚSCULAS todas as células das linhas de dados (linhas[1:])
                for r in linhas[1:]:
                    for col_idx, val in enumerate(r):
                        if val:
                            r[col_idx] = _sanitizar_texto_relato(val)

            with open(caminho_arquivo, "w", encoding="utf-8-sig", newline="") as f:
                writer = csv.writer(f, delimiter=";")
                writer.writerows(linhas)
            logger.info(f"[SANITIZADOR] Arquivo CSV sanitizado (UTF-8; MAIÚSCULAS): {caminho_arquivo.name}")

    except Exception as e:
        logger.warning(f"[SANITIZADOR] Falha não crítica na sanitização de {caminho_arquivo.name}: {e}")

    return caminho_arquivo


def _inspecionar_planilha_exportada(caminho_arquivo: Path) -> Dict[str, Any]:
    """Inspeciona o arquivo exportado (.xlsx ou .csv) para contar linhas reais de dados e listar colunas."""
    res: Dict[str, Any] = {
        "total_linhas_planilha": 0,
        "total_linhas_dados": 0,
        "colunas": [],
        "aviso": None
    }
    try:
        ext = caminho_arquivo.suffix.lower()
        if ext == ".xlsx":
            import openpyxl
            import warnings
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                wb = openpyxl.load_workbook(caminho_arquivo, read_only=True, data_only=True)
                ws = wb.active
                rows = list(ws.iter_rows(values_only=True))
                wb.close()

            res["total_linhas_planilha"] = len(rows)
            header_idx = None
            for idx, r in enumerate(rows[:15]):
                non_empty = [str(c).strip() for c in r if c is not None and str(c).strip()]
                if any("Nenhum dado retornado" in c or "No data returned" in c for c in non_empty):
                    res["aviso"] = "Nenhum dado retornado para os filtros selecionados no DW."
                    return res
                if len(non_empty) >= 2:
                    header_idx = idx
                    res["colunas"] = non_empty
                    break

            if header_idx is not None:
                dados_rows = 0
                for r in rows[header_idx + 1:]:
                    if any(c is not None and str(c).strip() != "" for c in r):
                        dados_rows += 1
                res["total_linhas_dados"] = dados_rows
            else:
                res["total_linhas_dados"] = max(0, len(rows) - 3)

            if res["total_linhas_dados"] == 0 and not res["aviso"]:
                res["aviso"] = "A consulta executou sem erros, mas retornou 0 registros para os filtros informados."
        elif ext == ".csv":
            import csv
            with open(caminho_arquivo, "r", encoding="utf-8-sig", errors="replace", newline="") as f:
                rows = [r for r in csv.reader(f, delimiter=";") if any(c.strip() for c in r)]
            res["total_linhas_planilha"] = len(rows)
            if rows:
                for idx, r in enumerate(rows[:10]):
                    non_empty = [c.strip() for c in r if c.strip()]
                    if any("Nenhum dado retornado" in c or "No data returned" in c for c in non_empty):
                        res["aviso"] = "Nenhum dado retornado para os filtros selecionados no DW."
                        return res
                    if len(non_empty) >= 2:
                        res["colunas"] = non_empty
                        res["total_linhas_dados"] = max(0, len(rows) - (idx + 1))
                        break
            if res["total_linhas_dados"] == 0 and not res["aviso"]:
                res["aviso"] = "A consulta executou sem erros, mas retornou 0 registros para os filtros informados."
    except Exception as e:
        logger.warning(f"Não foi possível inspecionar detalhes da planilha {caminho_arquivo.name}: {e}")
    return res


MAPA_PASTAS_ID_DW = {
    "RELATORIOS DIARIOS - BA E INDICADORES": "20EE864111EC5456135E0080EF4514F7",
    "RELATÓRIOS MENSAIS": "1B87F09211EC545669620080EF8594F6",
    "RELATÓRIOS DE EXPORTAÇÃO DE DADOS PADRÃO": "3D7682B8964F567AF60AA7A3C8713892",
    "SSP DADOS": "F84D1D51B142C64EACA7709387F4D5E2",
    "Meus relatórios (Raiz)": "63E9E44E11EC521737460080EF459213",
    "Relatórios Compartilhados (Amazonas)": "B589ECB6439914BB9D0FA2A7BD28C94E",
}

# Mapa de fallback entre cubos da pasta pessoal (Meus relatórios) e suas versões equivalentes em
# Relatórios Compartilhados > Amazonas, garantindo funcionamento para qualquer servidor logado
FALLBACK_CUBOS_COMPARTILHADOS: Dict[str, List[str]] = {
    # Banco de Dados Diário
    "211AF8C0E14E9A48F76FDF9EB7C23083": [
        "07448641614E0A4FBA3EE9B9ACBB5898",  # Relatórios Compartilhados / Amazonas -> banco de dados diario
        "6DE2C433904DD446FD64AC89CFDDC570",  # Compartilhados / Exportação Padrão -> Banco de Dados
        "6F8294282A4EADCD3105778AC3ADE306",  # Exportação Padrão -> Banco de Dados
    ],
    # Vítimas (Mensal)
    "1CC3313911EC5456F4E40080EF8594F6": [
        "7B1461F4E643DBDC293E8D878292DFED",  # Relatórios Compartilhados / Amazonas -> Vítimas
        "CE663086A44C9FBC7F83CC9E6CEB7BF9",  # Compartilhados / Exportação Padrão -> Vítimas
        "A8B427611E4085B082BB18BCF36DB4A0",  # Relatórios Compartilhados / Amazonas -> VÍTIMAS NOVO
        "EE36F3A09A458EAFB487079E67B248C6",  # Exportação Padrão -> Vítimas
    ],
    # Autores (Mensal)
    "2A81AD419844D11C65DEF29F1DE55A60": [
        "51D007B8A04213CE85B65B9D41B0CF44",  # Relatórios Compartilhados / Amazonas -> Vítimas/Autor Relacionado
        "18A1EBA662451BCBE54F43B1E5ECF831",  # Compartilhados / Exportação Padrão -> Vítimas/Autor Relacionado
        "FEB60BD4B547639CD72153B0EED47578",  # Exportação Padrão -> Vítimas/Autor Relacionado
        "04AE29FCB44E3E479C05CCB0D31A5316",  # ACUSADOS
    ],
    # Geral - Mensal
    "A7E8585A11EC634369270080EF255755": [
        "5AFA6D04D1450A24B5CC2DA3C7D182A8",  # Compartilhados / Exportação Padrão -> Geral - Mensal
        "40D1604B454CF75E461AC7B2D64B2C76",  # Relatórios Compartilhados / Amazonas -> BANCO GERAL - RELATORIO NOVO
    ],
    # Celulares
    "3540FA01D840B4F5392B848A2AA29282": [
        "76EF2E8CB346666DA1D10C89A9B20663",  # Relatórios Compartilhados / Amazonas -> ROUBO E FURTO DE CELULAR
    ],
    "41A4F2E97C47494AA90DF5ABB9F98F4C": [
        "76EF2E8CB346666DA1D10C89A9B20663",  # Relatórios Compartilhados / Amazonas -> ROUBO E FURTO DE CELULAR
    ],
}


def abrir_cubo_com_fallback(api: MicroStrategyApiClient, doc_id: str, nome_oficial: str = "") -> Tuple[str, str, str]:
    """
    Tenta abrir o doc_id principal. Caso a conta logada não tenha permissão de leitura naquele objeto
    (por pertencer à pasta pessoal 'Meus relatórios' de outro servidor), busca automaticamente uma cópia
    de mesmo nome ou equivalente em 'Relatórios Compartilhados (Amazonas)' ou nas pastas do usuário logado.
    Retorna (doc_id_efetivo, mid, rwb).
    """
    try:
        mid, rwb = api.abrir_cubo_pausado(doc_id)
        return doc_id, mid, rwb
    except MicroStrategyApiError as err_primario:
        logger.warning(f"[API] Falha ao abrir doc_id primário {doc_id} ('{nome_oficial}'): {err_primario}. Buscando versão compartilhada acessível para a conta logada...")

        candidatos: List[str] = []
        nome_norm = re.sub(r"\s+", " ", (nome_oficial or "").strip().lower())

        # 1. Procura nos relatórios já sincronizados se existe outro document_id com o mesmo nome (ex: em Relatórios Compartilhados)
        if CATALOGO_DW.exists() and nome_norm:
            try:
                cdw = json.loads(CATALOGO_DW.read_text(encoding="utf-8"))
                pastas_validas = [k for k in cdw.keys() if not k.startswith("_")]
                # Prioriza pastas de Relatórios Compartilhados
                pastas_ordenadas = sorted(
                    pastas_validas,
                    key=lambda p: (
                        0 if (cdw.get(p, {}).get("categoria") == "compartilhados" or "compartilhado" in p.lower()) else 1
                    )
                )
                for p_nome in pastas_ordenadas:
                    for it in cdw.get(p_nome, {}).get("relatorios", []):
                        it_id = (it.get("document_id") or "").upper()
                        it_nome = re.sub(r"\s+", " ", (it.get("nome") or "").strip().lower())
                        if it_id and it_id != doc_id.upper() and it_nome == nome_norm and it_id not in candidatos:
                            candidatos.append(it_id)
            except Exception:
                pass

        # 2. Adiciona os IDs equivalentes conhecidos de Relatórios Compartilhados > Amazonas
        for fb_id in FALLBACK_CUBOS_COMPARTILHADOS.get(doc_id.upper(), []):
            if fb_id not in candidatos:
                candidatos.append(fb_id)

        for cand_id in candidatos:
            try:
                logger.info(f"[API] Tentando abrir versão compartilhada equivalente (ID: {cand_id}) para '{nome_oficial}'...")
                mid, rwb = api.abrir_cubo_pausado(cand_id)
                logger.info(f"[API] Sucesso ao abrir versão compartilhada (ID: {cand_id}) para a conta logada!")
                return cand_id, mid, rwb
            except Exception as e_cand:
                logger.warning(f"[API] Candidato compartilhado {cand_id} também falhou: {e_cand}")

        raise err_primario


SHARED_ROOT_FOLDER_ID = "D3C7D461F69C4610AA6BAA5EF51F4125"
MY_REPORTS_ROOT_FOLDER_ID = "63E9E44E11EC521737460080EF459213"

PASTAS_SISTEMA_IGNORAR = {
    SHARED_ROOT_FOLDER_ID,
    MY_REPORTS_ROOT_FOLDER_ID,
    "63E9E75011EC521737460080EF459213",
}


def _extrair_usuario_html(html_text: str) -> Dict[str, str]:
    """Extrai o nome/login do usuário logado a partir do HTML do MicroStrategy Web."""
    if not html_text:
        return {}
    padroes_nome = [
        r'["\']userName["\']\s*:\s*["\']([^"\']+)["\']',
        r'["\']usrName["\']\s*:\s*["\']([^"\']+)["\']',
        r'class=["\'][^"\']*mstrUserName[^"\']*["\'][^>]*>([^<]+)<',
        r'id=["\']mstrUserName["\'][^>]*>([^<]+)<',
        r'Bem-vindo(?:a)?,\s*([^<\n\r]+)',
    ]
    nome = ""
    for pat in padroes_nome:
        m = re.search(pat, html_text, re.I)
        if m:
            cand = re.sub(r"\s+", " ", html_lib.unescape(m.group(1))).strip()
            if cand and cand.lower() not in ("guest", "convidado"):
                nome = cand
                break

    padroes_login = [
        r'["\']userLogin["\']\s*:\s*["\']([^"\']+)["\']',
        r'["\']loginName["\']\s*:\s*["\']([^"\']+)["\']',
    ]
    login = ""
    for pat in padroes_login:
        m = re.search(pat, html_text, re.I)
        if m:
            login = re.sub(r"\s+", " ", html_lib.unescape(m.group(1))).strip()
            if login:
                break

    if not nome and not login:
        return {}
    return {"nome": nome or login, "login": login or nome}


def identificar_usuario_logado(api: Optional[MicroStrategyApiClient] = None, html_hint: str = "") -> Dict[str, str]:
    """
    Identifica a conta atualmente autenticada no SINESP DW.
    Usa html_hint se fornecido, ou consulta mstrWeb?evt=3003.
    """
    if html_hint:
        info = _extrair_usuario_html(html_hint)
        if info:
            return info

    try:
        cli_api = api or MicroStrategyApiClient()
        cli_api.garantir_sessao()
        r = cli_api.client.get(f"{DW_BASE_URL}servlet/mstrWeb?evt=3003&src=mstrWeb.3003", timeout=12.0)
        cli_api.sm.sincronizar_cookies_de_resposta(r)
        if r.status_code == 200 and "pg=login" not in str(r.url).lower():
            info = _extrair_usuario_html(r.text)
            if info:
                return info
            # Fallback determinístico por token de sessão SSO para detectar troca de conta mesmo sem display name
            sso_cookie = cli_api.sm.cookies.get("iPlanetDirectoryPro") or cli_api.sm.cookies.get("MSTR_AUTH") or ""
            if sso_cookie:
                sig = hashlib.sha256(sso_cookie.encode("utf-8")).hexdigest()[:10]
                return {"nome": f"Conta ({sig})", "login": sig}
    except Exception:
        pass
    return {"nome": "", "login": ""}


def limpar_catalogo_dw() -> None:
    """Remove o catálogo local em cache ao trocar ou encerrar sessão."""
    try:
        if CATALOGO_DW.exists():
            CATALOGO_DW.unlink()
    except Exception:
        pass


def _extrair_relatorios_html(html_text: str, origem_pasta: str = "") -> List[Dict[str, Any]]:
    """
    Extrai lista deduplicada de relatórios/documentos de uma página HTML do MicroStrategy,
    capturando também origem (pasta), data da última modificação e proprietário quando disponíveis na linha da tabela.
    """
    vistos = set()
    relatorios = []
    acoes_ignorar = {"abrir sem dados", "pdf", "exportar", "editar", "compartilhar", "renomear", "excluir", "executar"}
    padrao_data = re.compile(r'\b(\d{1,2}/\d{1,2}/\d{2,4}(?:\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*[AP]M)?)?|\d{4}-\d{2}-\d{2}(?:\s+\d{2}:\d{2}(?::\d{2})?)?)\b', re.I)

    for m in re.finditer(r'<a\s+[^>]*?(?:documentID|reportID)=([A-F0-9]{32})[^>]*>([\s\S]*?)</a>', html_text, re.I):
        oid = m.group(1).upper()
        txt = re.sub(r"\s+", " ", html_lib.unescape(re.sub(r'<[^>]+>', '', m.group(2)))).strip()
        if not txt or txt in ("Abrir sem dados", "PDF", "Exportar", "Editar") or oid in vistos:
            continue
        vistos.add(oid)

        modificado_em = ""
        proprietario = ""
        # Tenta localizar a linha <tr>...</tr> que contém o link para extrair data de modificação e proprietário
        tr_ini = html_text.rfind("<tr", 0, m.start())
        tr_fim = html_text.find("</tr>", m.end())
        if tr_ini != -1 and tr_fim != -1 and (tr_fim - tr_ini) < 8000:
            linha_html = html_text[tr_ini:tr_fim + 5]
            celulas = [
                re.sub(r"\s+", " ", html_lib.unescape(re.sub(r'<[^>]+>', ' ', td))).strip()
                for td in re.findall(r'<td\b[^>]*>([\s\S]*?)</td>', linha_html, re.I)
            ]
            for cel in celulas:
                if not cel or cel == txt or cel.lower() in acoes_ignorar:
                    continue
                m_dt = padrao_data.search(cel)
                if m_dt and not modificado_em:
                    modificado_em = m_dt.group(1).strip()
                elif not proprietario and len(cel) <= 80 and not cel.isdigit() and not padrao_data.search(cel):
                    # Evita capturar descrições longas ou links de ação combinados
                    if "abrir sem dados" not in cel.lower() and "exportar" not in cel.lower():
                        proprietario = cel

        item: Dict[str, Any] = {
            "document_id": oid,
            "nome": txt,
            "tem_abrir_sem_dados": True,
        }
        if origem_pasta:
            item["origem"] = origem_pasta
        if modificado_em:
            item["modificado_em"] = modificado_em
        if proprietario:
            item["proprietario"] = proprietario
        relatorios.append(item)
    return relatorios


def _extrair_subpastas_html(html_text: str) -> Dict[str, str]:
    """Extrai subpastas {nome: folder_id} de uma página HTML do MicroStrategy."""
    subpastas: Dict[str, str] = {}
    for mf in re.finditer(r'<a\s+[^>]*?folderID=([A-F0-9]{32})[^>]*>([\s\S]*?)</a>', html_text, re.I):
        sf_id = mf.group(1).upper()
        sf_nome = re.sub(r"\s+", " ", html_lib.unescape(re.sub(r'<[^>]+>', '', mf.group(2)))).strip()
        if sf_id not in PASTAS_SISTEMA_IGNORAR and sf_nome and sf_nome not in subpastas:
            subpastas[sf_nome] = sf_id
    return subpastas


def sincronizar_pastas_dw(api: Optional[MicroStrategyApiClient] = None) -> Dict[str, Any]:
    """
    Varre em tempo real as pastas do SINESP DW acessíveis à conta logada (via evt=2001 e evt=3003).
    Reconstrói o catalogo_completo_dw.json do zero para a conta atual, isolando por usuário e
    categorizando em 'meus', 'compartilhados' e 'padrao'.
    """
    cdw_anterior: Dict[str, Any] = {}
    if CATALOGO_DW.exists():
        try:
            cdw_anterior = json.loads(CATALOGO_DW.read_text(encoding="utf-8"))
        except Exception:
            cdw_anterior = {}

    cdw_novo: Dict[str, Any] = {}
    sucesso_rede = False

    try:
        cli_api = api or MicroStrategyApiClient()
        cli_api.garantir_sessao()

        usuario_info = {"nome": "", "login": ""}
        pastas_para_varrer: List[Tuple[str, str, str]] = []  # (nome, folder_id, categoria)
        ids_vistos = set()

        def _agendar_pasta(nome: str, fid: str, categoria: str):
            fid_u = (fid or "").upper()
            if fid_u and fid_u not in ids_vistos:
                ids_vistos.add(fid_u)
                pastas_para_varrer.append((nome, fid_u, categoria))

        # 1. Descobre 'Meus relatórios' da conta logada (evt=3003) e suas subpastas
        try:
            r_my = cli_api.client.get(f"{DW_BASE_URL}servlet/mstrWeb?evt=3003&src=mstrWeb.3003", timeout=12.0)
            cli_api.sm.sincronizar_cookies_de_resposta(r_my)
            if r_my.status_code == 200 and "pg=login" not in str(r_my.url).lower():
                sucesso_rede = True
                usuario_info = identificar_usuario_logado(cli_api, html_hint=r_my.text)
                rels_my = _extrair_relatorios_html(r_my.text, origem_pasta="Meus relatórios (Raiz)")
                if rels_my:
                    cdw_novo["Meus relatórios (Raiz)"] = {
                        "folder_id": MY_REPORTS_ROOT_FOLDER_ID,
                        "categoria": "meus",
                        "relatorios": rels_my,
                    }
                for sf_nome, sf_id in _extrair_subpastas_html(r_my.text).items():
                    _agendar_pasta(sf_nome, sf_id, "meus")
        except Exception:
            pass

        # 2. Descobre dinamicamente a raiz de 'Relatórios Compartilhados' para a conta logada
        try:
            url_shared = f"{DW_BASE_URL}servlet/mstrWeb?evt=2001&src=mstrWeb.shared.fbb.fb.2001&folderID={SHARED_ROOT_FOLDER_ID}"
            r_sh = cli_api.client.get(url_shared, timeout=12.0)
            cli_api.sm.sincronizar_cookies_de_resposta(r_sh)
            if r_sh.status_code == 200 and "pg=login" not in str(r_sh.url).lower():
                sucesso_rede = True
                if not usuario_info.get("nome"):
                    usuario_info = identificar_usuario_logado(cli_api, html_hint=r_sh.text)
                rels_sh = _extrair_relatorios_html(r_sh.text, origem_pasta="Relatórios Compartilhados (Raiz)")
                if rels_sh:
                    cdw_novo["Relatórios Compartilhados (Raiz)"] = {
                        "folder_id": SHARED_ROOT_FOLDER_ID,
                        "categoria": "compartilhados",
                        "relatorios": rels_sh,
                    }
                for sf_nome, sf_id in _extrair_subpastas_html(r_sh.text).items():
                    cat = "padrao" if sf_nome in (
                        "RELATORIOS DIARIOS - BA E INDICADORES",
                        "RELATÓRIOS MENSAIS",
                        "RELATÓRIOS DE EXPORTAÇÃO DE DADOS PADRÃO",
                    ) else "compartilhados"
                    _agendar_pasta(sf_nome, sf_id, cat)
        except Exception:
            pass

        # 3. Garante varredura das pastas conhecidas caso ainda não tenham sido agendadas (somente se acessíveis!)
        for nome_pasta, fid in MAPA_PASTAS_ID_DW.items():
            if fid.upper() == MY_REPORTS_ROOT_FOLDER_ID:
                continue
            cat = "compartilhados" if "compartilhado" in nome_pasta.lower() else "padrao"
            _agendar_pasta(nome_pasta, fid, cat)

        for nome_pasta, fid, categoria in pastas_para_varrer:
            url = f"{DW_BASE_URL}servlet/mstrWeb?evt=2001&src=mstrWeb.shared.fbb.fb.2001&folderID={fid}"
            r = cli_api.client.get(url, timeout=12.0)
            cli_api.sm.sincronizar_cookies_de_resposta(r)
            if r.status_code != 200 or "pg=login" in str(r.url).lower():
                continue
            sucesso_rede = True
            relatorios_pasta = _extrair_relatorios_html(r.text, origem_pasta=nome_pasta)
            if relatorios_pasta:
                cdw_novo[nome_pasta] = {
                    "folder_id": fid,
                    "categoria": categoria,
                    "relatorios": relatorios_pasta,
                }

        if sucesso_rede:
            cdw_novo["_meta"] = {
                "usuario": usuario_info,
                "sincronizado_em": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
            CATALOGO_DW.write_text(json.dumps(cdw_novo, indent=2, ensure_ascii=False), encoding="utf-8")
            logger.info(f"[API] Catálogo sincronizado para conta '{usuario_info.get('nome') or 'desconhecida'}' ({len([k for k in cdw_novo if not k.startswith('_')])} pastas).")
            return cdw_novo
    except Exception as e:
        logger.debug(f"[API] Sincronização de pastas DW ignorada: {e}")

    return cdw_anterior


def resolver_document_id(identificador: str) -> Tuple[Optional[str], str]:
    """
    Mapeia o nome ou ID informado para o document_id correspondente.
    1. Prioriza correspondência EXATA nos catálogos locais;
    2. Se não encontrar correspondência exata, sincroniza ao vivo as pastas do DW (descobrindo relatórios/cópias recém-criados);
    3. Caso ainda não encontre, aplica busca parcial (substring) e fallbacks dos 4 cubos prioritários.
    """
    # Se já for um UUID de 32 caracteres hexadecimais
    if re.fullmatch(r"^[A-F0-9]{32}$", identificador.strip(), re.I):
        return identificador.strip().upper(), identificador

    def _norm_nome(s: str) -> str:
        return re.sub(r"\s+", " ", (s or "").strip().lower())

    ident_clean = _norm_nome(identificador)

    def _buscar_exato() -> Tuple[Optional[str], Optional[str]]:
        if CATALOGO_DW.exists():
            try:
                cdw = json.loads(CATALOGO_DW.read_text(encoding="utf-8"))
                for _pasta, dados in cdw.items():
                    if _pasta.startswith("_") or not isinstance(dados, dict):
                        continue
                    lista = dados.get("relatorios") or dados.get("itens") or []
                    for it in lista:
                        nome_it = re.sub(r"\s+", " ", (it.get("nome") or "").strip())
                        doc_id = it.get("document_id") or it.get("id")
                        if doc_id and ident_clean == _norm_nome(nome_it):
                            return doc_id, nome_it
            except Exception:
                pass
        if CATALOGO_FILTROS.exists():
            try:
                cf = json.loads(CATALOGO_FILTROS.read_text(encoding="utf-8"))
                for nome, item in cf.items():
                    if ident_clean == _norm_nome(nome):
                        doc_id = item.get("document_id")
                        if doc_id:
                            return doc_id, re.sub(r"\s+", " ", nome.strip())
            except Exception:
                pass
        return None, None

    # 1. Busca exata nos catálogos locais
    doc_exato, nome_exato = _buscar_exato()
    if doc_exato and nome_exato:
        return doc_exato, nome_exato

    # 2. Sincroniza pastas ao vivo com o SINESP DW para descobrir relatórios/cópias recém-criados
    sincronizar_pastas_dw()
    doc_exato, nome_exato = _buscar_exato()
    if doc_exato and nome_exato:
        return doc_exato, nome_exato

    # 3. Busca parcial (substring) nos catálogos
    if CATALOGO_DW.exists():
        try:
            cdw = json.loads(CATALOGO_DW.read_text(encoding="utf-8"))
            for _pasta, dados in cdw.items():
                if _pasta.startswith("_") or not isinstance(dados, dict):
                    continue
                lista = dados.get("relatorios") or dados.get("itens") or []
                for it in lista:
                    nome_it = re.sub(r"\s+", " ", (it.get("nome") or "").strip())
                    doc_id = it.get("document_id") or it.get("id")
                    if doc_id and ident_clean in _norm_nome(nome_it):
                        return doc_id, nome_it
        except Exception:
            pass

    if CATALOGO_FILTROS.exists():
        try:
            cf = json.loads(CATALOGO_FILTROS.read_text(encoding="utf-8"))
            for nome, item in cf.items():
                if ident_clean in _norm_nome(nome):
                    doc_id = item.get("document_id")
                    if doc_id:
                        return doc_id, re.sub(r"\s+", " ", nome.strip())
        except Exception:
            pass

    # 4. Fallback especial para relatórios prioritários conhecidos
    if "banco de dados diario" in ident_clean:
        return "211AF8C0E14E9A48F76FDF9EB7C23083", "banco de dados diario"
    if "autor" in ident_clean:
        return "2A81AD419844D11C65DEF29F1DE55A60", "AUTORES"
    if "vitima" in ident_clean or "vítima" in ident_clean:
        return "1CC3313911EC5456F4E40080EF8594F6", "VÍTIMAS"
    if "geral - mensal" in ident_clean or "geral mensal" in ident_clean:
        return "A7E8585A11EC634369270080EF255755", "Geral - Mensal"

    return None, identificador


# -----------------------------------------------------------------------------
# 4. Interface CLI para Execução e Agendamento
# -----------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser(description="Cliente REST API SINESP DW / MicroStrategy")
    parser.add_argument("--cubo", default="banco de dados diario", help="Nome ou ID do cubo/relatório")
    parser.add_argument("--formato", default="xlsx", choices=["xlsx", "csv", "pdf"], help="Formato de exportação")
    parser.add_argument("--de", dest="data_inicio", default=None, help="Data inicial (DD/MM/AAAA)")
    parser.add_argument("--para", dest="data_fim", default=None, help="Data final (DD/MM/AAAA)")
    parser.add_argument("--uf", default=None, help="Sigla ou nome da UF")
    parser.add_argument("--ano", default=None, help="Ano da consulta")
    parser.add_argument("--destino", default=None, help="Diretório ou arquivo final de destino")
    parser.add_argument("--validar-sessao", action="store_true", help="Valida se a sessão SSO está ativa")

    args = parser.parse_args()

    if args.validar_sessao:
        sm = SinespSessionManager()
        try:
            sm.validar_e_autenticar()
            print("[OK] Sessão do MicroStrategy está ativa e pronta para uso!")
            sys.exit(0)
        except SessaoExpiradaError as e:
            print(f"[EXPIRADA] {e}")
            sys.exit(1)
        except Exception as e:
            print(f"[ERRO] {e}")
            sys.exit(2)

    filtros = {}
    if args.data_inicio:
        filtros["data_fato_inicio"] = args.data_inicio
        filtros["data_registro_inicio"] = args.data_inicio
    if args.data_fim:
        filtros["data_fato_fim"] = args.data_fim
        filtros["data_registro_fim"] = args.data_fim
    if args.uf:
        filtros["uf"] = args.uf
    if args.ano:
        filtros["ano"] = args.ano

    try:
        res = executar_cubo(
            cubo=args.cubo,
            filtros=filtros,
            formato=args.formato,
            destino=args.destino
        )
        print("\n" + "=" * 60)
        print("EXTRAÇÃO CONCLUÍDA COM SUCESSO:")
        print(json.dumps(res, indent=2, ensure_ascii=False))
        print("=" * 60)
    except SessaoExpiradaError as e:
        logger.error(f"Sessão expirada: {e}")
        sys.exit(1)
    except Exception as e:
        logger.error(f"Falha na execução: {e}")
        sys.exit(2)


if __name__ == "__main__":
    main()
