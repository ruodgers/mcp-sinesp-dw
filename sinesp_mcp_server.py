"""
MCP SINESP DW - Servidor MCP Baseado na API REST do MicroStrategy
==================================================================
Elimina 100% da automação gráfica com Playwright/Selenium nas consultas e exportações.
Comunicação direta via HTTP com o servlet do MicroStrategy (DWSINESP).

Recursos:
- Navegação por pastas e relatórios mapeados;
- Inspeção dinâmica e instantânea dos filtros;
- Aplicação de filtros via API (datas, ano, mês, UF);
- Execução direta de cubos e relatórios via API REST;
- Exportação determinística de arquivos binários (.xlsx, .csv, .pdf);
- Agendamento de exportações locais e no Windows Task Scheduler;
- Compatibilidade total com o painel web (app_web.py).
"""

import sys
import os

# Isola 100% contra pacotes legados/conflitantes no perfil do usuário (Roaming/AppData)
os.environ["PYTHONNOUSERSITE"] = "1"
sys.path = [p for p in sys.path if not ("site-packages" in p and ("Roaming" in p or "AppData" in p))]

import asyncio
import calendar
import json
import re
import subprocess
import threading
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

# Garante resiliência de metadados para ambientes portáteis
try:
    import importlib.metadata
    _orig_meta_version = importlib.metadata.version

    def _safe_meta_version(distribution_name: str):
        try:
            return _orig_meta_version(distribution_name)
        except Exception:
            if distribution_name == "mcp":
                return "1.30.0"
            return "1.0.0"

    importlib.metadata.version = _safe_meta_version
except Exception:
    pass

from mcp.server.fastmcp import FastMCP

# Módulos locais
BASE_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE_DIR))

from sinesp_api_client import (
    MicroStrategyApiClient,
    MicroStrategyApiError,
    SessaoExpiradaError,
    SinespSessionManager,
    executar_cubo as api_executar_cubo,
    extrair_segredo_totp,
    gerar_totp,
    identificar_usuario_logado,
    limpar_catalogo_dw,
    sincronizar_pastas_dw,
)

# Constantes e caminhos
BASE_URL = "https://seguranca.sinesp.gov.br/sinesp-seguranca/"
LOGIN_URL = BASE_URL + "login.jsf?goto=DWSINESP"
STATE = Path(os.getenv("SINESP_STATE_FILE", str(BASE_DIR / "sinesp_state.json")))
OUT_DIR = Path(os.getenv("SINESP_DOWNLOAD_DIR", str(BASE_DIR / "downloads")))
SCHEDULES_FILE = BASE_DIR / "agendamentos.json"
VERSION = "2.0.0 (Pure REST API Engine)"

mcp = FastMCP("sinesp-dw")

_contexto_ativo = {
    "cancelado": False,
}


def log(*args):
    """Grava logs exclusivamente em stderr para não corromper o protocolo MCP stdio."""
    print(*args, file=sys.stderr, flush=True)


def resetar_cancelamento():
    """Reseta o sinal de cancelamento para novas extrações."""
    _contexto_ativo["cancelado"] = False


async def cancelar_operacao_ativa():
    """Cancela a operação de extração em andamento."""
    _contexto_ativo["cancelado"] = True
    log("[API] Sinal de cancelamento recebido.")


# --------------------------------------------------------------------------
# Catálogo Estrutural Mapeado do SINESP DW
# --------------------------------------------------------------------------
ESTRUTURA_SINESP = {
    "RELATORIOS DIARIOS - BA E INDICADORES": [
        "banco de dados diario",
        "banco de dados diario tipico",
        "ARMAS_RELATÓRIO",
        "DROGAS_RELATORIO",
        "ESTUPRO_RELATORIO",
        "EXTORSÃO_SEQ_RELATORIO",
        "LESAO CORPORAL_RELATORIO",
        "LOCALIZACAO DE VEICULOS_RELATORIO",
        "ROUBO E FURTO_INDICADORES_RELATORIO",
        "TENTATIVA DE HOMICIDIO_RELATORIO",
    ],
    "RELATÓRIOS MENSAIS": [
        "ACUSADOS",
        "ARMAS MENSAL",
        "CRIMES AMBIENTAIS",
        "INTERIOR",
        "INTERIOR MENSAL",
        "PAINEL TESTE ROGER",
        "VÍTIMAS",
    ],
    "RELATÓRIOS DE EXPORTAÇÃO DE DADOS PADRÃO": [
        "Armas Diário - BO",
        "Banco de Dados",
        "banco de objetos",
        "Desaparecimento de Pessoas DW",
        "Geral - Extra",
        "Geral - Mensal",
        "Geral - Mensal SEM MÉTRICA",
        "Geral - Policia Militar",
        "Indicadores - Roubo e Furto",
        "Interior",
        "Localização de Veículos",
        "Vítimas",
        "Vítimas/Autor Relacionado",
    ],
    "SSP DADOS": [
        "BANCO GERAL DE CELULAR",
        "CHASSIS ROUBO E FURTO",
        "COMPARATIVO GERAL 2023 E 2024",
        "Crimes Ambientais",
        "CRIMES CONTRA IDOSOS",
        "ECA",
    ],
    "Meus relatórios (Raiz)": [
        "ROUBO E FURTO DE CELULAR",
        "VÍTIMAS NOVO COM RELATO",
        "LOCALIZACAO DE VEICULOS_RELATORIO NOVO",
        "INTERIOR MENSAL PARA BI GEOPROCESSAMNETO",
        "BANCO GERAL - MEMO",
        "armas apreendida",
        "Armas - Análise",
        "INCENDIO CRIMINOSO- MEMO",
        "Maquinario_pesado",
        "Dados_Publico_CIESP",
        "Gerador de Relatórios",
        "Treinamento Detran",
    ],
}

MAPA_PASTAS_ID = {
    "RELATORIOS DIARIOS - BA E INDICADORES": "20EE864111EC5456135E0080EF4514F7",
    "RELATÓRIOS MENSAIS": "1B87F09211EC545669620080EF8594F6",
    "RELATÓRIOS DE EXPORTAÇÃO DE DADOS PADRÃO": "3D7682B8964F567AF60AA7A3C8713892",
    "SSP DADOS": "F84D1D51B142C64EACA7709387F4D5E2",
    "Meus relatórios (Raiz)": "63E9E44E11EC521737460080EF459213",
}


def obter_estrutura_detalhada(sincronizar: bool = False) -> Dict[str, Any]:
    """
    Retorna a estrutura detalhada do catálogo para a conta logada:
    {
      "usuario": {"nome": ..., "login": ...},
      "sincronizado_em": ...,
      "pastas": { nome_pasta: {"folder_id": ..., "categoria": ..., "relatorios": [...]} }
    }
    """
    if sincronizar and STATE.exists():
        try:
            sincronizar_pastas_dw()
        except Exception as e:
            log(f"[AVISO] Sincronização de pastas DW ignorada: {e}")

    cat_dw = BASE_DIR / "catalogo_completo_dw.json"
    if cat_dw.exists():
        try:
            dados = json.loads(cat_dw.read_text(encoding="utf-8"))
            meta = dados.get("_meta") or {}
            pastas: Dict[str, Any] = {}
            for pasta, info in dados.items():
                if pasta.startswith("_") or not isinstance(info, dict):
                    continue
                lista = info.get("relatorios") or info.get("itens") or []
                detalhes = []
                nomes = []
                for it in lista:
                    nome_limpo = re.sub(r"\s+", " ", (it.get("nome") or "").strip())
                    if not nome_limpo:
                        continue
                    nomes.append(nome_limpo)
                    detalhes.append({
                        "nome": nome_limpo,
                        "document_id": it.get("document_id") or it.get("id") or "",
                        "origem": it.get("origem") or pasta,
                        "modificado_em": it.get("modificado_em") or "",
                        "proprietario": it.get("proprietario") or "",
                    })
                if nomes:
                    cat = info.get("categoria") or (
                        "compartilhados" if "compartilhado" in pasta.lower()
                        else ("meus" if "meus relat" in pasta.lower() else "padrao")
                    )
                    pastas[pasta] = {
                        "folder_id": info.get("folder_id") or MAPA_PASTAS_ID.get(pasta),
                        "categoria": cat,
                        "relatorios": nomes,
                        "detalhes": detalhes,
                    }
            if pastas:
                return {
                    "usuario": meta.get("usuario") or {},
                    "sincronizado_em": meta.get("sincronizado_em"),
                    "pastas": pastas,
                }
        except Exception:
            pass

    # Sem catálogo sincronizado para a conta atual: não expõe cubos de outras contas antes do login
    return {"usuario": {}, "sincronizado_em": None, "pastas": {}}


def obter_estrutura_sinesp(sincronizar: bool = False) -> Dict[str, List[str]]:
    """
    Carrega e retorna a estrutura de pastas e relatórios do SINESP DW apenas para a conta logada.
    Substitui ESTRUTURA_SINESP pelo catálogo sincronizado em vez de mesclar com contas anteriores.
    """
    det = obter_estrutura_detalhada(sincronizar=sincronizar)
    pastas = det.get("pastas") or {}
    if pastas:
        ESTRUTURA_SINESP.clear()
        for pasta, info in pastas.items():
            ESTRUTURA_SINESP[pasta] = info.get("relatorios", [])
    return ESTRUTURA_SINESP


# Inicializa ESTRUTURA_SINESP com o catálogo completo local ao subir o módulo
obter_estrutura_sinesp(sincronizar=False)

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


def normalizar_uf(valor: Optional[str]) -> Tuple[Optional[str], Optional[str]]:
    """Retorna (sigla, nome_extenso) para o valor de UF informado."""
    if not valor:
        return None, None
    limpo = valor.strip()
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


def normalizar_data_str(data_str: Optional[str]) -> Optional[str]:
    """Valida e corrige dias inexistentes no mês (ex: 31/06 -> 30/06) retornando DD/MM/AAAA."""
    if not data_str:
        return data_str
    limpa = data_str.strip()
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", limpa)
    if m:
        dia, mes, ano = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mes <= 12 and 1900 <= ano <= 2100:
            max_dias = calendar.monthrange(ano, mes)[1]
            dia_correto = min(max(1, dia), max_dias)
            return f"{dia_correto:02d}/{mes:02d}/{ano}"
    return limpa


def validar_datas(*datas: Optional[str]) -> Tuple[bool, Optional[str]]:
    """Valida o formato DD/MM/AAAA e integridade de datas informadas."""
    padrao_data = r"^\d{1,2}/\d{1,2}/\d{4}$"
    for d in datas:
        if d:
            limpo = d.strip()
            if not re.fullmatch(padrao_data, limpo):
                return False, f"Formato de data inválido: '{d}'. Utilize DD/MM/AAAA."
            partes = limpo.split("/")
            dia, mes, ano = int(partes[0]), int(partes[1]), int(partes[2])
            if mes < 1 or mes > 12 or ano < 1900 or ano > 2100:
                return False, f"Data com valores fora da faixa: '{d}'."
    return True, None


# --------------------------------------------------------------------------
# Tools MCP - Infraestrutura e Sessão
# --------------------------------------------------------------------------
@mcp.tool()
def obter_versao() -> str:
    """Retorna a versão e recursos ativos do servidor SINESP DW."""
    return json.dumps({
        "versao": VERSION,
        "motor": "Pure MicroStrategy REST/Task API Engine (Sem Playwright)",
        "recursos": [
            "Comunicação direta via HTTP REST e servlets taskProc/mstrWeb",
            "Eliminação total de navegadores e dependências de clique/DOM",
            "Exportação determinística em Excel (.xlsx), CSV e PDF",
            "Tratamento automático de formato de datas para Oracle (evita ORA-01843)",
            "Suporte a agendamentos do Windows Task Scheduler",
            "Tempo médio de extração reduzido de minutos para segundos"
        ]
    }, ensure_ascii=False)


@mcp.tool()
async def verificar_sessao() -> str:
    """Verifica se a sessão do SINESP/Gov.br está ativa via API direta e identifica o usuário logado."""
    sm = SinespSessionManager()
    try:
        sm.validar_e_autenticar()
        usuario = identificar_usuario_logado()
        return json.dumps({
            "ok": True,
            "status": "Sessão ativa e válida no MicroStrategy",
            "usuario": usuario,
            "cookies": list(sm.cookies.keys())
        }, ensure_ascii=False)
    except SessaoExpiradaError as e:
        return json.dumps({"ok": False, "erro": str(e)}, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"ok": False, "erro": f"{type(e).__name__}: {e}"}, ensure_ascii=False)


@mcp.tool()
async def renovar_sessao_keepalive() -> str:
    """Executa um ping de renovação de sessão via API HTTP rápida."""
    sm = SinespSessionManager()
    try:
        sm.validar_e_autenticar()
        return json.dumps({
            "ok": True,
            "mensagem": "Sessão mantida ativa via API REST com sucesso!",
            "hora": datetime.now().strftime("%H:%M:%S")
        }, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"ok": False, "erro": str(e)}, ensure_ascii=False)


# --------------------------------------------------------------------------
# Tools MCP - Navegação e Catálogo
# --------------------------------------------------------------------------
@mcp.tool()
def listar_pastas(categoria: Optional[str] = None) -> str:
    """
    Retorna a lista de pastas disponíveis para a conta logada no SINESP DW.
    Opcionalmente filtra por categoria: 'compartilhados', 'meus' ou 'padrao'.
    """
    det = obter_estrutura_detalhada(sincronizar=True)
    obter_estrutura_sinesp(sincronizar=False)
    cat_filtro = (categoria or "").strip().lower()
    pastas = []
    for k, info in (det.get("pastas") or {}).items():
        if cat_filtro and cat_filtro != "todas" and info.get("categoria") != cat_filtro:
            continue
        pastas.append({
            "pasta": k,
            "folder_id": info.get("folder_id"),
            "categoria": info.get("categoria"),
            "total_relatorios": len(info.get("relatorios", [])),
        })
    return json.dumps({
        "usuario": det.get("usuario") or {},
        "pastas": pastas,
    }, ensure_ascii=False)


@mcp.tool()
def listar_relatorios(pasta: Optional[str] = None, categoria: Optional[str] = None) -> str:
    """
    Lista os relatórios disponíveis para a conta logada no SINESP DW,
    podendo filtrar por pasta e/ou categoria ('compartilhados', 'meus', 'padrao').
    """
    det = obter_estrutura_detalhada(sincronizar=True)
    obter_estrutura_sinesp(sincronizar=False)
    cat_filtro = (categoria or "").strip().lower()
    est_filtrada = {
        k: info.get("relatorios", [])
        for k, info in (det.get("pastas") or {}).items()
        if not cat_filtro or cat_filtro == "todas" or info.get("categoria") == cat_filtro
    }
    if pasta:
        for k, v in est_filtrada.items():
            if pasta.lower() in k.lower():
                return json.dumps({k: v}, ensure_ascii=False)
        return json.dumps({"erro": f"Pasta '{pasta}' não encontrada para a conta logada. Use listar_pastas."}, ensure_ascii=False)

    return json.dumps(est_filtrada, ensure_ascii=False)


def _extrair_esquema_ao_vivo(nome_relatorio: str, pasta: Optional[str] = None) -> Optional[dict]:
    """Inspeciona em tempo real os seletores de um novo cubo diretamente no MicroStrategy DW."""
    try:
        from sinesp_api_client import MicroStrategyApiClient, abrir_cubo_com_fallback, resolver_document_id
        import unicodedata

        def _norm(s):
            return unicodedata.normalize("NFKD", str(s or "")).encode("ASCII", "ignore").decode("ASCII").lower().strip()

        def _classificar(nome_sel, exp):
            n = _norm(nome_sel)
            if "data" in n or (exp and exp.get("nds") and exp["nds"][0].get("et") in (2, 204)):
                return "intervalo_data"
            if "ano" in n:
                return "selecao_ano"
            if "mes" in n:
                return "selecao_mes"
            if "uf" in n or "estado" in n:
                return "selecao_uf"
            return "selecao_multipla"

        api = MicroStrategyApiClient()
        api.garantir_sessao()
        doc_id, nome_oficial = resolver_document_id(nome_relatorio)
        if not doc_id:
            return None

        doc_id, mid, rwb = abrir_cubo_com_fallback(api, doc_id, nome_oficial)
        est = api.obter_estrutura_json(mid, rwb)
        units = est.get("defn", {}).get("layouts", [{}])[0].get("units", {})

        detalhes_seletores = {}
        def _extrair_detalhes(obj):
            if isinstance(obj, dict):
                k = obj.get("k")
                if k and ("fid" in obj or "ces" in obj or "elms" in obj):
                    detalhes_seletores[k] = obj
                for v in obj.values():
                    _extrair_detalhes(v)
            elif isinstance(obj, list):
                for it in obj:
                    _extrair_detalhes(it)

        _extrair_detalhes(est.get("data", {}))

        novos_filtros = []
        for uk, u in units.items():
            if u.get("t") not in (6, 111):
                continue
            nome_sel = (u.get("n") or "").strip()
            if not nome_sel or str(u.get("ct")) == "3" or nome_sel.lower().startswith("selector"):
                continue

            exp = u.get("exp", {})
            ces = u.get("ces")
            if ces is None:
                ces = detalhes_seletores.get(uk, {}).get("ces", []) or []
            tipo = _classificar(nome_sel, exp)

            if tipo == "intervalo_data":
                de_val, para_val = "", ""
                nds = exp.get("nds", [])
                if nds and nds[0].get("cs"):
                    cs = nds[0]["cs"]
                    if len(cs) >= 1: de_val = str(cs[0].get("v", ""))
                    if len(cs) >= 2: para_val = str(cs[1].get("v", ""))
                valores_padrao = {"de": de_val, "para": para_val}
                raw_titulo = f"{nome_sel} ({de_val} a {para_val})" if de_val else nome_sel
                pesquisavel = False
            else:
                valores_padrao = []
                for c in ces:
                    n_elem = str(c.get("n", "")).strip()
                    v_elem = str(c.get("v", "")).strip()
                    if v_elem != "u;" and n_elem not in ["(Todos)", "(All)"] and n_elem:
                        valores_padrao.append(n_elem)
                qtd = len(valores_padrao)
                raw_titulo = f"{nome_sel} ({qtd} Selecionado{'s' if qtd > 1 else ''})" if qtd > 0 else f"{nome_sel} (Todos)"
                pesquisavel = True

            novos_filtros.append({
                "filtro": nome_sel,
                "raw_titulo": raw_titulo,
                "tipo": tipo,
                "valores_padrao": valores_padrao,
                "pesquisavel": pesquisavel,
                "key": uk,
                "srcid": u.get("srcid")
            })

        # Busca metadados de origem e última modificação no catálogo sincronizado
        origem_pasta = pasta or "Outros"
        modificado_em = ""
        proprietario = ""
        cat_dw_path = BASE_DIR / "catalogo_completo_dw.json"
        if cat_dw_path.exists():
            try:
                cdw = json.loads(cat_dw_path.read_text(encoding="utf-8"))
                for p_nome, p_info in cdw.items():
                    if p_nome.startswith("_") or not isinstance(p_info, dict):
                        continue
                    for it in p_info.get("relatorios") or p_info.get("itens") or []:
                        it_id = (it.get("document_id") or "").upper()
                        if it_id == doc_id.upper():
                            origem_pasta = it.get("origem") or p_nome
                            modificado_em = it.get("modificado_em") or ""
                            proprietario = it.get("proprietario") or ""
                            break
                    if modificado_em or proprietario:
                        break
            except Exception:
                pass

        novo_item = {
            "ok": True,
            "relatorio": nome_oficial or nome_relatorio,
            "document_id": doc_id,
            "pasta": origem_pasta,
            "origem": origem_pasta,
            "modificado_em": modificado_em,
            "proprietario": proprietario,
            "filtros": novos_filtros,
            "total_filtros": len(novos_filtros),
            "fonte": "inspecao_ao_vivo"
        }

        # Atualiza catalogo_filtros_completo.json em disco
        cat_completo = BASE_DIR / "catalogo_filtros_completo.json"
        try:
            dados_cat = json.loads(cat_completo.read_text(encoding="utf-8")) if cat_completo.exists() else {}
            dados_cat[nome_oficial or nome_relatorio] = novo_item
            cat_completo.write_text(json.dumps(dados_cat, indent=2, ensure_ascii=False), encoding="utf-8")
        except Exception as e_cat:
            log(f"[AVISO] Falha ao persistir novo cubo no catálogo: {e_cat}")

        return novo_item
    except Exception as e:
        log(f"[AVISO] Não foi possível inspecionar cubo novo '{nome_relatorio}' ao vivo: {e}")
        return None


@mcp.tool()
def inspecionar_filtros(nome_relatorio: str, pasta: Optional[str] = None) -> str:
    """
    Inspeciona os filtros de um relatório/cubo.
    SEMPRE consulta primeiro a última versão ao vivo diretamente no servidor do SINESP DW
    (garantindo que qualquer modificação feita pela conta principal no relatório seja sincronizada na hora),
    e utiliza o catálogo local apenas como fallback offline.
    """
    def _norm(s: str) -> str:
        return re.sub(r"\s+", " ", (s or "").strip().lower())

    alvo_clean = _norm(nome_relatorio)

    # 1. Consulta SEMPRE a última versão ao vivo diretamente no MicroStrategy DW
    if STATE.exists():
        esquema_vivo = _extrair_esquema_ao_vivo(nome_relatorio, pasta)
        if esquema_vivo:
            return json.dumps(esquema_vivo, ensure_ascii=False)

    # 2. Fallback: busca correspondência exata no catálogo local caso ainda não esteja logado
    cat_completo = BASE_DIR / "catalogo_filtros_completo.json"
    if cat_completo.exists():
        try:
            todos = json.loads(cat_completo.read_text(encoding="utf-8"))
            for nome, item in todos.items():
                if alvo_clean == _norm(nome):
                    item["fonte"] = "catalogo_estrutural"
                    return json.dumps(item, ensure_ascii=False)
            for nome, item in todos.items():
                if alvo_clean in _norm(nome):
                    item["fonte"] = "catalogo_estrutural"
                    return json.dumps(item, ensure_ascii=False)
        except Exception:
            pass

    return json.dumps({
        "ok": True,
        "relatorio": nome_relatorio,
        "filtros": [
            {"filtro": "Data Início Fato", "tipo": "intervalo_data", "valores_padrao": {"de": "", "para": ""}},
            {"filtro": "Data Registro", "tipo": "intervalo_data", "valores_padrao": {"de": "", "para": ""}},
            {"filtro": "UF Fato", "tipo": "selecao_uf", "valores_padrao": ["Amazonas"]},
            {"filtro": "Ano Início Fato", "tipo": "selecao_ano", "valores_padrao": []}
        ],
        "fonte": "esquema_padrao"
    }, ensure_ascii=False)


# --------------------------------------------------------------------------
# Particionamento Temporal e Unificação de Séries Mensais
# --------------------------------------------------------------------------
MESES_SIGLAS_MAP = {
    1: "JAN", 2: "FEV", 3: "MAR", 4: "ABR", 5: "MAI", 6: "JUN",
    7: "JUL", 8: "AGO", 9: "SET", 10: "OUT", 11: "NOV", 12: "DEZ"
}
INV_MESES_MAP = {v: k for k, v in MESES_SIGLAS_MAP.items()}


def determinar_fatias_mensais(
    ano: Optional[str] = None,
    mes: Optional[str] = None,
    dt_inicio: Optional[str] = None,
    dt_fim: Optional[str] = None
) -> List[Dict[str, Any]]:
    """
    Identifica se a requisição envolve múltiplos meses e calcula as fatias mensais
    para download sequencial resiliente (evita limites de memória/timeout do MicroStrategy DW).
    Retorna lista vazia se for período de mês único ou data única.
    """
    ano_int = None
    if ano:
        m_ano = re.search(r"(\d{4})", str(ano))
        if m_ano:
            ano_int = int(m_ano.group(1))

    if not ano_int and dt_inicio:
        m_ano = re.search(r"(\d{4})", str(dt_inicio))
        if m_ano:
            ano_int = int(m_ano.group(1))

    if not ano_int:
        ano_int = datetime.now().year

    mes_str = (mes or "").strip().upper()

    # 1. Se informou múltiplos meses no seletor de mês (ex: "TODOS", "JAN, FEV, MAR")
    if mes_str:
        if mes_str in ["TODOS", "ALL", "*"]:
            meses_alvo = list(range(1, 13))
        else:
            meses_alvo = []
            for item in mes_str.split(","):
                it = item.strip().upper()
                if it in INV_MESES_MAP:
                    meses_alvo.append(INV_MESES_MAP[it])
                elif it.isdigit() and 1 <= int(it) <= 12:
                    meses_alvo.append(int(it))

        if len(meses_alvo) > 1:
            meses_alvo = sorted(list(set(meses_alvo)))
            fatias = []
            for m_num in meses_alvo:
                max_d = calendar.monthrange(ano_int, m_num)[1]
                fatias.append({
                    "sigla": MESES_SIGLAS_MAP[m_num],
                    "mes_num": m_num,
                    "ano": ano_int,
                    "dt_inicio": f"01/{m_num:02d}/{ano_int}",
                    "dt_fim": f"{max_d:02d}/{m_num:02d}/{ano_int}",
                    "descricao": f"{MESES_SIGLAS_MAP[m_num]}/{ano_int}"
                })
            return fatias

    # 2. Se informou intervalo de datas cobrindo múltiplos meses (ex: Banco de Dados Diário)
    if dt_inicio and dt_fim:
        m_ini = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", dt_inicio.strip())
        m_fim = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", dt_fim.strip())
        if m_ini and m_fim:
            d_i, m_i, a_i = int(m_ini.group(1)), int(m_ini.group(2)), int(m_ini.group(3))
            d_f, m_f, a_f = int(m_fim.group(1)), int(m_fim.group(2)), int(m_fim.group(3))

            # Se mesmo ano e mesmo mês, é consulta direta de mês único (sem particionamento)
            if a_i == a_f and m_i == m_f:
                return []

            fatias = []
            cur_a, cur_m = a_i, m_i
            while (cur_a < a_f) or (cur_a == a_f and cur_m <= m_f):
                max_d = calendar.monthrange(cur_a, cur_m)[1]
                d_inicio_fatia = d_i if (cur_a == a_i and cur_m == m_i) else 1
                d_fim_fatia = d_f if (cur_a == a_f and cur_m == m_f) else max_d
                fatias.append({
                    "sigla": MESES_SIGLAS_MAP.get(cur_m, str(cur_m)),
                    "mes_num": cur_m,
                    "ano": cur_a,
                    "dt_inicio": f"{d_inicio_fatia:02d}/{cur_m:02d}/{cur_a}",
                    "dt_fim": f"{d_fim_fatia:02d}/{cur_m:02d}/{cur_a}",
                    "descricao": f"{MESES_SIGLAS_MAP.get(cur_m, str(cur_m))}/{cur_a}"
                })
                cur_m += 1
                if cur_m > 12:
                    cur_m = 1
                    cur_a += 1

            if len(fatias) > 1:
                return fatias

    return []


def unificar_arquivos_xlsx(caminhos_partes: List[Path], caminho_final: Path) -> int:
    """Combina múltiplas planilhas XLSX em um único arquivo final com cabeçalho único na Linha 1."""
    import openpyxl
    import warnings
    total_linhas_dados = 0
    wb_master = None
    ws_master = None

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        for p in caminhos_partes:
            if not p.exists() or p.stat().st_size < 50:
                continue
            try:
                wb_parte = openpyxl.load_workbook(p, data_only=True)
                ws_parte = wb_parte.active
                rows = list(ws_parte.iter_rows(values_only=True))
                wb_parte.close()
            except Exception as e:
                log(f"[UNIFICADOR] Erro ao ler fatia XLSX {p.name}: {e}")
                continue

            if not rows:
                continue

            # Localiza cabeçalho real ignorando linhas de aviso
            header_idx = None
            for idx, r in enumerate(rows[:10]):
                non_empty = [c for c in r if c is not None and str(c).strip()]
                if any("Nenhum dado retornado" in str(c) for c in non_empty):
                    header_idx = None
                    break
                if len(non_empty) >= 2:
                    header_idx = idx
                    break

            if header_idx is None:
                continue

            if wb_master is None:
                wb_master = openpyxl.Workbook()
                ws_master = wb_master.active
                ws_master.title = "DADOS"
                ws_master.append(rows[header_idx])  # Cabeçalho master
                for r in rows[header_idx + 1:]:
                    if any(c is not None and str(c).strip() != "" for c in r):
                        ws_master.append(r)
                        total_linhas_dados += 1
            else:
                for r in rows[header_idx + 1:]:
                    if any(c is not None and str(c).strip() != "" for c in r):
                        ws_master.append(r)
                        total_linhas_dados += 1

        if wb_master is not None:
            caminho_final.parent.mkdir(parents=True, exist_ok=True)
            wb_master.save(caminho_final)
            wb_master.close()
            log(f"[UNIFICADOR] Planilha XLSX unificada: {caminho_final.name} ({total_linhas_dados} linhas de dados).")
        else:
            wb_vazio = openpyxl.Workbook()
            ws_vazio = wb_vazio.active
            ws_vazio.title = "DADOS"
            ws_vazio.append(["AVISO"])
            ws_vazio.append(["Nenhum registro encontrado para os meses selecionados no DW."])
            wb_vazio.save(caminho_final)
            wb_vazio.close()

    return total_linhas_dados


def unificar_arquivos_csv(caminhos_partes: List[Path], caminho_final: Path) -> int:
    """Combina múltiplos arquivos CSV em um único arquivo final com cabeçalho único na Linha 1."""
    import csv
    total_linhas_dados = 0
    cabecalho_escrito = False
    caminho_final.parent.mkdir(parents=True, exist_ok=True)

    with open(caminho_final, "w", encoding="utf-8-sig", newline="") as f_out:
        writer = csv.writer(f_out, delimiter=";")
        for p in caminhos_partes:
            if not p.exists() or p.stat().st_size < 10:
                continue
            try:
                with open(p, "r", encoding="utf-8-sig", newline="") as f_in:
                    reader = csv.reader(f_in, delimiter=";")
                    linhas = list(reader)
            except Exception as e:
                log(f"[UNIFICADOR] Erro ao ler fatia CSV {p.name}: {e}")
                continue

            if not linhas:
                continue

            if any("Nenhum dado retornado" in str(c) for c in linhas[0]):
                continue

            if not cabecalho_escrito:
                writer.writerow(linhas[0])
                cabecalho_escrito = True

            for r in linhas[1:]:
                if any(c.strip() != "" for c in r):
                    writer.writerow(r)
                    total_linhas_dados += 1

    log(f"[UNIFICADOR] Arquivo CSV unificado: {caminho_final.name} ({total_linhas_dados} linhas de dados).")
    return total_linhas_dados


# --------------------------------------------------------------------------
# Tools MCP - Execução e Extração via API REST
# --------------------------------------------------------------------------
@mcp.tool()
async def executar_cubo(
    cubo: str,
    filtros: Optional[Dict[str, Any]] = None,
    formato: str = "xlsx",
    destino: Optional[str] = None,
) -> str:
    """Executa a consulta direta de um cubo/relatório do MicroStrategy via API REST e exporta os dados.

    Args:
        cubo: nome ou ID do cubo/relatório (ex: 'banco de dados diario', 'ARMAS_RELATÓRIO').
        filtros: dicionário de filtros (ex: {"data_fato_inicio": "01/09/2026", "data_fato_fim": "30/09/2026", "uf": "Amazonas", "ano": "2026"}).
        formato: formato de exportação ('xlsx', 'csv' ou 'pdf'). Padrão: 'xlsx'.
        destino: caminho do arquivo ou diretório de destino onde salvar os dados.
    """
    _contexto_ativo["cancelado"] = False
    filtros = filtros or {}

    try:
        # Executa no threadpool para não bloquear o event loop async
        resultado = await asyncio.to_thread(
            api_executar_cubo,
            cubo=cubo,
            filtros=filtros,
            formato=formato,
            destino=destino
        )
        return json.dumps(resultado, ensure_ascii=False)
    except SessaoExpiradaError as e:
        return json.dumps({"ok": False, "erro": str(e)}, ensure_ascii=False)
    except Exception as e:
        log("Erro na execução do cubo via API:", repr(e))
        return json.dumps({"ok": False, "erro": f"{type(e).__name__}: {e}"}, ensure_ascii=False)


@mcp.tool()
async def baixar_relatorio(
    nome: str,
    pasta: Optional[str] = None,
    data_registro_inicio: Optional[str] = None,
    data_registro_fim: Optional[str] = None,
    data_fato_inicio: Optional[str] = None,
    data_fato_fim: Optional[str] = None,
    periodo_inicio: Optional[str] = None,
    periodo_fim: Optional[str] = None,
    ano: Optional[str] = None,
    mes: Optional[str] = None,
    uf: Optional[str] = None,
    filtros_customizados: Optional[Dict[str, Any]] = None,
    formato: str = "xlsx",
    callback_progresso: Optional[object] = None,
) -> str:
    """Baixa um relatório/cubo do SINESP DW via API REST aplicando os filtros e exporta em Excel (.xlsx) ou CSV.

    Args:
        nome: nome do relatório (ex: 'banco de dados diario', 'ARMAS_RELATÓRIO', 'CHASSIS ROUBO E FURTO').
        pasta: pasta onde o relatório se encontra (opcional, descoberta automaticamente).
        data_registro_inicio: data inicial do REGISTRO do BO no formato DD/MM/AAAA.
        data_registro_fim: data final do REGISTRO do BO no formato DD/MM/AAAA.
        data_fato_inicio: data inicial do FATO ocorrido no formato DD/MM/AAAA.
        data_fato_fim: data final do FATO ocorrido no formato DD/MM/AAAA.
        periodo_inicio: atalho geral para data inicial (aplica em registro/fato se não especificados).
        periodo_fim: atalho geral para data final (aplica em registro/fato se não especificados).
        ano: ano com 4 dígitos (ex: '2026', '2025').
        mes: mês (número '1'-'12' ou sigla 'JAN'-'DEZ').
        uf: sigla ou nome da UF (ex: 'AM', 'Amazonas').
        filtros_customizados: dicionário com filtros adicionais específicos do cubo.
        formato: formato de exportação ('xlsx' ou 'csv').
        callback_progresso: callback opcional de progresso (msg: str, pct: int).
    """
    def progresso(msg: str, pct: int):
        log(f"[API] [{pct}%] {msg}")
        if callback_progresso and callable(callback_progresso):
            try:
                callback_progresso(msg, pct)
            except Exception:
                pass

    resetar_cancelamento()

    # Clampa e normaliza dias fora da faixa (ex: 31/06 -> 30/06) antes da validação e execução
    data_registro_inicio = normalizar_data_str(data_registro_inicio)
    data_registro_fim = normalizar_data_str(data_registro_fim)
    data_fato_inicio = normalizar_data_str(data_fato_inicio)
    data_fato_fim = normalizar_data_str(data_fato_fim)
    periodo_inicio = normalizar_data_str(periodo_inicio)
    periodo_fim = normalizar_data_str(periodo_fim)

    valido, erro_data = validar_datas(
        data_registro_inicio, data_registro_fim,
        data_fato_inicio, data_fato_fim,
        periodo_inicio, periodo_fim
    )
    if not valido:
        return json.dumps({"ok": False, "erro": erro_data}, ensure_ascii=False)

    # Monta filtros para o cliente REST
    filtros = {}
    if data_registro_inicio: filtros["data_registro_inicio"] = data_registro_inicio
    if data_registro_fim: filtros["data_registro_fim"] = data_registro_fim
    if data_fato_inicio: filtros["data_fato_inicio"] = data_fato_inicio
    if data_fato_fim: filtros["data_fato_fim"] = data_fato_fim
    if periodo_inicio: filtros["periodo_inicio"] = periodo_inicio
    if periodo_fim: filtros["periodo_fim"] = periodo_fim
    if ano: filtros["ano"] = str(ano)
    if mes: filtros["mes"] = str(mes)
    if uf:
        _, uf_nome = normalizar_uf(uf)
        filtros["uf"] = uf_nome or uf
    if filtros_customizados:
        filtros.update(filtros_customizados)

    # 1. Verifica se a consulta abrange múltiplos meses para executar esteira particionada mês a mês
    dt_ref_ini = data_registro_inicio or data_fato_inicio or periodo_inicio
    dt_ref_fim = data_registro_fim or data_fato_fim or periodo_fim
    fatias = determinar_fatias_mensais(
        ano=ano,
        mes=mes,
        dt_inicio=dt_ref_ini,
        dt_fim=dt_ref_fim
    )

    if len(fatias) > 1:
        log(f"[ESTEIRA MENSAL] Iniciando extração particionada em {len(fatias)} meses para '{nome}'...")
        progresso(f"Identificada série temporal de {len(fatias)} meses. Iniciando extração mês a mês...", 5)

        partes_arquivos: List[Path] = []
        dir_partes = OUT_DIR / "_partes"
        dir_partes.mkdir(parents=True, exist_ok=True)
        primeira_inspecao = None

        for idx, fatia in enumerate(fatias, 1):
            if _contexto_ativo.get("cancelado"):
                return json.dumps({"ok": False, "erro": "Operação cancelada pelo usuário."}, ensure_ascii=False)

            pct_etapa = int(5 + ((idx - 1) / len(fatias)) * 85)
            progresso(f"[{idx}/{len(fatias)}] Extraindo {fatia['descricao']} no SINESP DW...", pct_etapa)

            filtros_fatia = dict(filtros)
            filtros_fatia["ano"] = str(fatia["ano"])
            filtros_fatia["mes"] = fatia["sigla"]
            filtros_fatia["data_registro_inicio"] = fatia["dt_inicio"]
            filtros_fatia["data_registro_fim"] = fatia["dt_fim"]
            filtros_fatia["data_fato_inicio"] = fatia["dt_inicio"]
            filtros_fatia["data_fato_fim"] = fatia["dt_fim"]
            filtros_fatia["periodo_inicio"] = fatia["dt_inicio"]
            filtros_fatia["periodo_fim"] = fatia["dt_fim"]

            nome_fatia_limpo = f"{re.sub(r'[^a-zA-Z0-9]+', '_', nome.lower())}_{fatia['ano']}_{fatia['mes_num']:02d}_{fatia['sigla']}.{formato}"
            caminho_fatia = dir_partes / nome_fatia_limpo

            try:
                res_fatia = await asyncio.to_thread(
                    api_executar_cubo,
                    cubo=nome,
                    filtros=filtros_fatia,
                    formato=formato,
                    destino=caminho_fatia
                )
                if not primeira_inspecao:
                    primeira_inspecao = res_fatia

                p_arquivo = Path(res_fatia.get("arquivo", ""))
                if p_arquivo.exists() and p_arquivo.stat().st_size > 50:
                    partes_arquivos.append(p_arquivo)
                    log(f"[ESTEIRA MENSAL] [{idx}/{len(fatias)}] {fatia['descricao']} OK: {res_fatia.get('total_linhas_dados', 0)} linhas.")
                else:
                    log(f"[ESTEIRA MENSAL] [{idx}/{len(fatias)}] {fatia['descricao']} sem linhas de dados.")
            except SessaoExpiradaError as e:
                return json.dumps({"ok": False, "erro": str(e)}, ensure_ascii=False)
            except Exception as e:
                log(f"[ESTEIRA MENSAL] Aviso na fatia {fatia['descricao']}: {e}")

        if _contexto_ativo.get("cancelado"):
            return json.dumps({"ok": False, "erro": "Operação cancelada pelo usuário."}, ensure_ascii=False)

        progresso(f"Unificando {len(partes_arquivos)} meses baixados em arquivo consolidado único...", 92)

        sufixo_periodo = f"{fatias[0]['descricao'].replace('/', '_')}_a_{fatias[-1]['descricao'].replace('/', '_')}"
        timestamp_str = datetime.now().strftime("%Y%m%d_%H%M%S")
        nome_final = f"{re.sub(r'[^a-zA-Z0-9]+', '_', nome.lower())}_{sufixo_periodo}_{timestamp_str}.{formato}"
        caminho_final = OUT_DIR / nome_final

        if formato.lower() == "csv":
            total_linhas_unificadas = unificar_arquivos_csv(partes_arquivos, caminho_final)
        else:
            total_linhas_unificadas = unificar_arquivos_xlsx(partes_arquivos, caminho_final)

        # Remove arquivos temporários das fatias
        for p in partes_arquivos:
            try:
                p.unlink(missing_ok=True)
            except Exception:
                pass

        progresso(f"Download e unificação concluídos com sucesso! Total de {total_linhas_unificadas} registros.", 100)

        res_unificado = {
            "ok": True,
            "cubo": nome,
            "arquivo": str(caminho_final.resolve()),
            "nome_arquivo": caminho_final.name,
            "tamanho_bytes": caminho_final.stat().st_size if caminho_final.exists() else 0,
            "bytes": caminho_final.stat().st_size if caminho_final.exists() else 0,
            "total_linhas_dados": total_linhas_unificadas,
            "formato": formato.lower(),
            "fatias_processadas": len(fatias),
            "fatias_com_dados": len(partes_arquivos),
            "periodo_unificado": f"{fatias[0]['descricao']} até {fatias[-1]['descricao']}",
            "concluido_em": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }
        return json.dumps(res_unificado, ensure_ascii=False)

    # 2. Caso contrário (mês único ou data única), executa de forma direta e rápida
    progresso("Validando sessão e contatando API REST do MicroStrategy...", 20)

    try:
        progresso(f"Executando cubo '{nome}' via API...", 50)
        res = await asyncio.to_thread(
            api_executar_cubo,
            cubo=nome,
            filtros=filtros,
            formato=formato
        )
        progresso("Arquivo exportado com sucesso via API!", 100)
        return json.dumps(res, ensure_ascii=False)
    except SessaoExpiradaError as e:
        return json.dumps({"ok": False, "erro": str(e)}, ensure_ascii=False)
    except Exception as e:
        log("Erro ao baixar relatório via API:", repr(e))
        return json.dumps({"ok": False, "erro": f"{type(e).__name__}: {e}"}, ensure_ascii=False)


@mcp.tool()
async def baixar_todos_relatorios(
    pasta: Optional[str] = None,
    periodo_inicio: Optional[str] = None,
    periodo_fim: Optional[str] = None,
    nomes_relatorios: Optional[List[str]] = None,
    formato: str = "xlsx"
) -> str:
    """Executa a exportação em lote de múltiplos relatórios/cubos via API REST."""
    relatorios_alvo = []
    if nomes_relatorios:
        relatorios_alvo = nomes_relatorios
    elif pasta and pasta in ESTRUTURA_SINESP:
        relatorios_alvo = ESTRUTURA_SINESP[pasta]
    else:
        relatorios_alvo = ESTRUTURA_SINESP.get("RELATORIOS DIARIOS - BA E INDICADORES", [])

    resultados = []
    erros = []

    filtros = {}
    if periodo_inicio:
        filtros["periodo_inicio"] = periodo_inicio
    if periodo_fim:
        filtros["periodo_fim"] = periodo_fim

    log(f"[LOTE] Iniciando processamento em lote de {len(relatorios_alvo)} relatórios via API REST...")

    for rel in relatorios_alvo:
        try:
            res = await asyncio.to_thread(
                api_executar_cubo,
                cubo=rel,
                filtros=filtros,
                formato=formato
            )
            resultados.append({"relatorio": rel, "arquivo": res["arquivo"], "bytes": res["tamanho_bytes"]})
            log(f"[LOTE] [OK] {rel} baixado com sucesso.")
        except Exception as e:
            erros.append({"relatorio": rel, "erro": str(e)})
            log(f"[LOTE] [FALHA] {rel}: {e}")

    return json.dumps({
        "ok": len(resultados) > 0 or len(erros) == 0,
        "total_solicitado": len(relatorios_alvo),
        "sucessos": len(resultados),
        "falhas": len(erros),
        "arquivos_baixados": resultados,
        "erros": erros
    }, ensure_ascii=False)


# --------------------------------------------------------------------------
# Tools MCP - Gestão de Agendamentos e Downloads
# --------------------------------------------------------------------------
def carregar_agendamentos() -> list[dict]:
    if SCHEDULES_FILE.exists():
        try:
            return json.loads(SCHEDULES_FILE.read_text(encoding="utf-8"))
        except Exception:
            return []
    return []


def salvar_agendamentos(agendamentos: list[dict]):
    SCHEDULES_FILE.write_text(json.dumps(agendamentos, ensure_ascii=False, indent=2), encoding="utf-8")


@mcp.tool()
def listar_agendamentos() -> str:
    """Lista todas as exportações programadas/agendadas no sistema."""
    agendamentos = carregar_agendamentos()
    return json.dumps(agendamentos, ensure_ascii=False)


@mcp.tool()
def agendar_exportacao(
    identificador: str,
    nome_relatorio: str,
    frequencia: str,
    hora: str = "06:00",
    pasta: Optional[str] = None,
    usar_data_ontem: bool = True,
) -> str:
    """Agenda uma exportação periódica automática via API REST."""
    freq_clean = frequencia.upper()
    if freq_clean not in ("DIARIA", "SEMANAL", "MENSAL", "DAILY", "WEEKLY", "MONTHLY"):
        return json.dumps({"ok": False, "erro": "Frequência inválida. Use 'DIARIA', 'SEMANAL' ou 'MENSAL'."}, ensure_ascii=False)

    if not re.fullmatch(r"^\d{2}:\d{2}$", hora):
        return json.dumps({"ok": False, "erro": "Formato de hora inválido. Use HH:MM."}, ensure_ascii=False)

    python_exe = BASE_DIR / "python_runtime" / "python.exe"
    if not python_exe.exists():
        python_exe = BASE_DIR / ".venv" / "Scripts" / "python.exe"
    if not python_exe.exists():
        python_exe = Path(sys.executable)
    script_exportar = BASE_DIR / "exportar_todos.py"
    pasta_runners = BASE_DIR / "agendamentos"
    pasta_runners.mkdir(parents=True, exist_ok=True)
    
    id_limpo = re.sub(r"[^\w]", "_", identificador)
    nome_tarefa_windows = f"SINESP_MCP_{id_limpo}"
    arquivo_bat = pasta_runners / f"executar_{id_limpo}.bat"
    
    cmd_args = [f'"{python_exe}"', f'"{script_exportar}"', f'--relatorios "{nome_relatorio}"']
    if pasta:
        cmd_args.append(f'--pasta "{pasta}"')
    if usar_data_ontem:
        cmd_args.append("--ontem")

    linha_comando = " ".join(cmd_args)
    conteudo_bat = f"@echo off\r\n{linha_comando}\r\n"
    arquivo_bat.write_text(conteudo_bat, encoding="utf-8")

    mapa_freq = {"DIARIA": "DAILY", "DAILY": "DAILY", "SEMANAL": "WEEKLY", "WEEKLY": "WEEKLY", "MENSAL": "MONTHLY", "MONTHLY": "MONTHLY"}
    freq_win = mapa_freq[freq_clean]

    comando_schtasks = f'schtasks /Create /SC {freq_win} /TN "{nome_tarefa_windows}" /TR "\"{arquivo_bat.resolve()}\"" /ST {hora} /F'
    sucesso_windows = False
    erro_schtasks = None

    try:
        res = subprocess.run(comando_schtasks, capture_output=True, text=True, shell=True)
        if res.returncode == 0:
            sucesso_windows = True
        else:
            erro_schtasks = res.stderr or res.stdout
    except Exception as e:
        erro_schtasks = str(e)

    agendamentos = carregar_agendamentos()
    agendamentos = [a for a in agendamentos if a.get("id") != identificador]
    agendamentos.append({
        "id": identificador,
        "tarefa_windows": nome_tarefa_windows,
        "relatorio": nome_relatorio,
        "pasta": pasta,
        "frequencia": freq_clean,
        "hora": hora,
        "comando": linha_comando,
        "agendado_no_windows": sucesso_windows,
        "criado_em": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    })
    salvar_agendamentos(agendamentos)

    return json.dumps({
        "ok": True,
        "mensagem": f"Agendamento '{identificador}' configurado com sucesso para às {hora} ({freq_clean}).",
        "tarefa_windows": nome_tarefa_windows if sucesso_windows else None,
        "aviso": erro_schtasks if not sucesso_windows else None,
    }, ensure_ascii=False)


@mcp.tool()
def remover_agendamento(identificador: str) -> str:
    """Remove um agendamento existente pelo seu identificador."""
    agendamentos = carregar_agendamentos()
    alvo = next((a for a in agendamentos if a.get("id") == identificador), None)
    if not alvo:
        return json.dumps({"ok": False, "erro": f"Agendamento '{identificador}' não encontrado."}, ensure_ascii=False)

    nome_tarefa_windows = alvo.get("tarefa_windows")
    if nome_tarefa_windows:
        try:
            subprocess.run(f'schtasks /Delete /TN "{nome_tarefa_windows}" /F', capture_output=True, shell=True)
        except Exception:
            pass

    agendamentos = [a for a in agendamentos if a.get("id") != identificador]
    salvar_agendamentos(agendamentos)
    return json.dumps({"ok": True, "mensagem": f"Agendamento '{identificador}' removido com sucesso."}, ensure_ascii=False)


@mcp.tool()
def listar_downloads() -> str:
    """Lista os arquivos já baixados (mais recentes primeiro)."""
    if not OUT_DIR.exists():
        return "[]"
    arquivos = sorted(
        [f for f in OUT_DIR.glob("*") if f.is_file() and not f.name.startswith(".")],
        key=lambda f: f.stat().st_mtime,
        reverse=True,
    )
    return json.dumps(
        [{"arquivo": f.name, "caminho_completo": str(f.resolve()), "bytes": f.stat().st_size} for f in arquivos],
        ensure_ascii=False,
    )


def _encontrar_msedge() -> Optional[str]:
    candidatos = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\Edge\Application\msedge.exe"),
    ]
    for c in candidatos:
        if os.path.exists(c):
            return c
    return None


def _porta_livre() -> int:
    import socket
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def _listar_abas_cdp(port: int) -> list:
    import urllib.request
    with urllib.request.urlopen(f"http://127.0.0.1:{port}/json/list", timeout=1.5) as resp:
        return json.loads(resp.read().decode("utf-8"))


async def _obter_totp_seguro(totp_secret: str, min_restante: int = 6) -> str:
    """Gera TOTP garantindo janela mínima de validade; aguarda a próxima janela se estiver prestes a expirar."""
    codigo, restante = gerar_totp(totp_secret)
    if restante < min_restante:
        log(f"[INFO] Código OTP com apenas {restante}s restantes; aguardando nova janela de 30s...")
        await asyncio.sleep(restante + 0.4)
        codigo, _ = gerar_totp(totp_secret)
    return codigo


async def _preencher_credenciais_cdp(
    port: int,
    login_user: str,
    totp_secret: str,
    cpf_preenchido_hosts: set,
    otp_preenchido_em: float,
) -> float:
    """Conecta brevemente via CDP para preencher CPF/OTP e desconecta em seguida."""
    from playwright.async_api import async_playwright

    async with async_playwright() as p:
        browser = await p.chromium.connect_over_cdp(f"http://127.0.0.1:{port}")
        try:
            ctx = browser.contexts[0]
            for pg in ctx.pages:
                if pg.is_closed():
                    continue
                url = pg.url.lower()
                host_key = "gov" if "acesso.gov.br" in url else ("sinesp" if "sinesp.gov.br" in url else "")
                if login_user and host_key and host_key not in cpf_preenchido_hosts:
                    user_input = pg.locator(
                        'input[id="formLogin:identificacao"], input[name="formLogin:identificacao"], '
                        'input.inputCpf, input#accountId, input[name="accountId"], '
                        'input[id*="cpf" i], input[name*="username" i]'
                    ).first
                    if await user_input.count() > 0 and await user_input.is_visible():
                        val_u = await user_input.input_value()
                        if not val_u.strip():
                            await user_input.click()
                            cpf_digitos = re.sub(r"\D", "", login_user) or login_user
                            await user_input.press_sequentially(cpf_digitos, delay=15)
                            cpf_preenchido_hosts.add(host_key)
                            log(f"[INFO] Usuário/CPF preenchido automaticamente ({host_key}).")
                if totp_secret and ("sinesp.gov.br" in url or "acesso.gov.br" in url or "otp" in url) and (time.time() - otp_preenchido_em > 25):
                    otp_input = pg.locator(
                        'input[autocomplete="one-time-code"], '
                        'input[id*="otp" i], input[name*="otp" i], '
                        'input[id*="totp" i], input[name*="totp" i], '
                        'input[id*="token" i], input[name*="token" i], '
                        'input[id*="codigo" i]:not([type="hidden"]), input[name*="codigo" i]:not([type="hidden"]), '
                        'input[id*="2fa" i], input[name*="2fa" i], '
                        'input[id*="mfa" i], input[name*="mfa" i], '
                        'input[placeholder*="código" i], input[placeholder*="codigo" i], input[placeholder*="token" i]'
                    ).first
                    if await otp_input.count() > 0 and await otp_input.is_visible():
                        val_atual = await otp_input.input_value()
                        if not val_atual.strip():
                            codigo = await _obter_totp_seguro(totp_secret)
                            await otp_input.click()
                            await otp_input.fill(codigo)
                            otp_preenchido_em = time.time()
                            log("[INFO] Código OTP preenchido automaticamente via SINESP_TOTP_SECRET local.")
                    else:
                        digitos_inputs = pg.locator('input[maxlength="1"]:visible')
                        if await digitos_inputs.count() == 6:
                            v0 = await digitos_inputs.nth(0).input_value()
                            if not v0.strip():
                                codigo = await _obter_totp_seguro(totp_secret)
                                for idx, ch in enumerate(codigo):
                                    await digitos_inputs.nth(idx).fill(ch)
                                otp_preenchido_em = time.time()
                                log("[INFO] Código OTP (6 dígitos) preenchido automaticamente.")
        except Exception:
            pass
        finally:
            await browser.close()
    return otp_preenchido_em


# --------------------------------------------------------------------------
# CLI: Login manual interativo do Gov.br (apenas quando expira)
# --------------------------------------------------------------------------
async def login_manual():
    """Abre o Microsoft Edge real (com preenchimento automático de CPF/OTP quando configurado) e salva a sessão."""
    import shutil
    from dotenv import load_dotenv
    from playwright.async_api import async_playwright

    load_dotenv(BASE_DIR / ".env", override=True)
    log("Iniciando navegador para autenticação no SINESP DW...")

    profile_dir = BASE_DIR / ".edge_profile"
    force_fresh_file = BASE_DIR / ".force_fresh_login"
    usar_inprivate = False
    if force_fresh_file.exists() or not STATE.exists():
        try:
            force_fresh_file.unlink(missing_ok=True)
        except Exception:
            pass
        shutil.rmtree(profile_dir, ignore_errors=True)
        if profile_dir.exists() and any(profile_dir.iterdir()):
            usar_inprivate = True
    profile_dir.mkdir(parents=True, exist_ok=True)
    login_user = os.getenv("SINESP_LOGIN_USER", "").strip()
    totp_secret = os.getenv("SINESP_TOTP_SECRET", "").strip()
    limite_seg = int(os.getenv("SINESP_LOGIN_TIMEOUT", "900"))
    msedge_exe = _encontrar_msedge()

    if msedge_exe:
        port = _porta_livre()
        edge_args = [
            msedge_exe,
            f"--remote-debugging-port={port}",
            f"--user-data-dir={profile_dir}",
            "--no-first-run",
            "--no-default-browser-check",
            "--start-maximized",
        ]
        if usar_inprivate:
            edge_args.append("--inprivate")
        edge_args.append(LOGIN_URL)
        proc = subprocess.Popen(
            edge_args,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        log("\n" + "=" * 60)
        log("[AGUARDANDO LOGIN]: Faça o login no SINESP DW / Gov.br.")
        log("O sistema detectará a conclusão e salvará sinesp_state.json automaticamente.")
        log("=" * 60 + "\n")

        sucesso = False
        fechada = False
        url_sucesso = ""
        cpf_preenchido_hosts = set()
        otp_preenchido_em = 0.0
        for i in range(limite_seg):
            await asyncio.sleep(1)
            if proc.poll() is not None:
                fechada = True
                break
            try:
                abas = _listar_abas_cdp(port)
            except Exception:
                continue
            paginas = [a for a in abas if a.get("type") == "page"]
            if not paginas and i > 3:
                fechada = True
                break

            precisa_preencher = False
            for aba in paginas:
                url = (aba.get("url") or "").lower()
                if "login.jsf" in url or "acesso.gov.br" in url:
                    host_key = "gov" if "acesso.gov.br" in url else "sinesp"
                    if login_user and host_key not in cpf_preenchido_hosts:
                        precisa_preencher = True
                    elif totp_secret and (time.time() - otp_preenchido_em > 25) and (i % 3 == 1):
                        precisa_preencher = True
                    continue
                if "dw.sinesp.gov.br" in url or "welcome.jsf" in url:
                    url_sucesso = aba.get("url") or ""
                    sucesso = True
                    break
                if totp_secret and ("seguranca.sinesp.gov.br" in url or "otp" in url) and (time.time() - otp_preenchido_em > 25) and (i % 3 == 1):
                    precisa_preencher = True
            if sucesso:
                break
            if precisa_preencher:
                otp_preenchido_em = await _preencher_credenciais_cdp(
                    port, login_user, totp_secret, cpf_preenchido_hosts, otp_preenchido_em
                )
            if i and i % 30 == 0:
                log(f"[AGUARDANDO] {i}s | URLs abertas: {[a.get('url') for a in paginas]}")

        if sucesso:
            log(f"[Login no Gov.br validado com sucesso!] ({url_sucesso})")
            await asyncio.sleep(2)
            async with async_playwright() as p:
                browser = await p.chromium.connect_over_cdp(f"http://127.0.0.1:{port}")
                try:
                    ctx = browser.contexts[0]
                    page = next((pg for pg in ctx.pages if "dw.sinesp.gov.br" in pg.url.lower()), ctx.pages[0])
                    if "dw.sinesp.gov.br" not in page.url.lower():
                        try:
                            log("[INFO] Navegando até o DWSINESP para registrar cookies da sessão MicroStrategy...")
                            await page.goto("https://dw.sinesp.gov.br/DWSINESP/", timeout=30000)
                            await asyncio.sleep(3)
                        except Exception as e:
                            log(f"[AVISO] Navegação para DW: {e}")
                    STATE.parent.mkdir(parents=True, exist_ok=True)
                    await ctx.storage_state(path=str(STATE))
                    log(f"\n[SUCESSO] Sessão salva em: {STATE.resolve()}")
                    try:
                        sm = SinespSessionManager()
                        sm.cookies.pop("MSTR_AUTH", None)
                        sm.validar_e_autenticar()
                        log("[SUCESSO] Handshake REST MicroStrategy validado com sucesso!")
                        limpar_catalogo_dw()
                        obter_estrutura_sinesp(sincronizar=True)
                        log("[SUCESSO] Catálogo de pastas e relatórios sincronizado para a conta logada!")
                    except Exception as e:
                        log(f"[AVISO] Handshake REST pós-login: {e}")
                finally:
                    await browser.close()
        elif fechada:
            log("\n[AVISO] Janela fechada antes de concluir a autenticação.")
        else:
            log(f"\n[AVISO] Tempo limite de {limite_seg}s esgotado sem detectar o login concluído.")
        try:
            proc.terminate()
        except Exception:
            pass
        return

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=False, args=["--start-maximized"])
        ctx = await browser.new_context(no_viewport=True)
        page = await ctx.new_page()
        await page.goto(LOGIN_URL)
        log("\n" + "=" * 60)
        log("[AGUARDANDO LOGIN]: Faça o login com seu CPF, senha e 2FA do Gov.br.")
        log("O sistema detectará o sucesso e salvará os cookies automaticamente.")
        log("=" * 60 + "\n")

        sucesso = False
        fechada = False
        for i in range(limite_seg):
            await asyncio.sleep(1)
            paginas = [pg for pg in ctx.pages if not pg.is_closed()]
            if not paginas:
                fechada = True
                break
            for pg in paginas:
                try:
                    url = pg.url.lower()
                    if "login.jsf" in url or "acesso.gov.br" in url:
                        continue
                    tem_sistemas = await pg.locator("text=Sistemas").count() > 0 or await pg.locator("text=SAIR").count() > 0
                    if "welcome.jsf" in url or "dw.sinesp.gov.br" in url or ("seguranca.sinesp.gov.br" in url and tem_sistemas):
                        log(f"[Login no Gov.br validado com sucesso!] ({pg.url})")
                        page = pg
                        sucesso = True
                        break
                except Exception:
                    continue
            if sucesso:
                break
            if i and i % 30 == 0:
                log(f"[AGUARDANDO] {i}s — URLs abertas: {[pg.url for pg in paginas]}")

        if sucesso:
            await asyncio.sleep(2)
            if "dw.sinesp.gov.br" not in page.url.lower():
                try:
                    log("[INFO] Navegando até o DWSINESP para registrar cookies da sessão MicroStrategy...")
                    await page.goto("https://dw.sinesp.gov.br/DWSINESP/", timeout=30000)
                    await asyncio.sleep(3)
                except Exception as e:
                    log(f"[AVISO] Navegação para DW: {e}")
            STATE.parent.mkdir(parents=True, exist_ok=True)
            await ctx.storage_state(path=str(STATE))
            log(f"\n[SUCESSO] Sessão salva em: {STATE.resolve()}")
            try:
                sm = SinespSessionManager()
                sm.cookies.pop("MSTR_AUTH", None)
                sm.validar_e_autenticar()
                log("[SUCESSO] Handshake REST MicroStrategy validado com sucesso!")
                obter_estrutura_sinesp(sincronizar=True)
                log("[SUCESSO] Catálogo de pastas e relatórios sincronizado para a conta logada!")
            except Exception as e:
                log(f"[AVISO] Handshake REST pós-login: {e}")
        elif fechada:
            log("\n[AVISO] Janela fechada antes de concluir a autenticação.")
        else:
            log(f"\n[AVISO] Tempo limite de {limite_seg}s esgotado sem detectar o login concluído.")

        try:
            await browser.close()
        except Exception:
            pass


def iniciar_worker_keepalive_background():
    """Inicia thread daemon em background que renova a sessão a cada 120s automaticamente no MCP."""
    def _loop():
        time.sleep(15)  # aguarda inicialização do FastMCP
        sm = SinespSessionManager()
        while True:
            try:
                if STATE.exists():
                    sm.carregar_cookies()
                    if "MSTR_AUTH" in sm.cookies or "JSESSIONID" in sm.cookies:
                        sm.validar_e_autenticar()
            except Exception:
                pass
            time.sleep(120)  # renova a cada 2 minutos

    t = threading.Thread(target=_loop, daemon=True, name="McpKeepaliveDaemon")
    t.start()


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "login":
        asyncio.run(login_manual())
    else:
        iniciar_worker_keepalive_background()
        mcp.run()
