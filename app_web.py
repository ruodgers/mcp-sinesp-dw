"""
Painel Web v1.2 - SINESP DW Automation
Interface gráfica interativa com visual claro (Light Theme), profissional,
organizada por pastas e relatórios, com suporte a exportação em Excel (.xlsx) e CSV (.csv),
auto-renovação de sessão (Keep-Alive) em background e logotipo oficial do SINESP.
"""
import sys
import os

# Isola 100% contra pacotes legados/conflitantes no perfil do usuário (Roaming/AppData)
os.environ["PYTHONNOUSERSITE"] = "1"
sys.path = [p for p in sys.path if not ("site-packages" in p and ("Roaming" in p or "AppData" in p))]

import asyncio
import json
import re
import subprocess
import webbrowser
from contextlib import asynccontextmanager
from datetime import datetime
from pathlib import Path
from typing import Dict, Optional

import uvicorn
from starlette.applications import Starlette
from starlette.requests import Request
from starlette.responses import FileResponse, HTMLResponse, JSONResponse
from starlette.routing import Route

# Garante path para import do sinesp_mcp_server
BASE_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE_DIR))

import sinesp_mcp_server as sinesp
from sinesp_api_client import extrair_segredo_totp, gerar_totp

LOGIN_PROC: Optional[subprocess.Popen] = None

# Estado global da auto-renovação de sessão (Keep-Alive)
KEEPALIVE_STATE = {
    "ativo": True,
    "ultima_execucao": None,
    "ultimo_status": "Aguardando primeiro ciclo",
    "sucessos": 0,
    "falhas": 0,
    "proxima_execucao": None,
}

# Estado global do download em andamento (com suporte a progresso e cancelamento)
DOWNLOAD_STATE = {
    "ativo": False,
    "relatorio": None,
    "etapa": "Ocioso",
    "porcentagem": 0,
    "segundos": 0,
    "cancelado": False,
    "iniciado_em": None,
}
CURRENT_DOWNLOAD_TASK = None

HTML_PAGE = """<!DOCTYPE html>
<html lang="pt-BR" class="h-full">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>SINESP DW - Painel de Extração</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <script src="https://cdn.jsdelivr.net/npm/jsqr@1.4.0/dist/jsQR.min.js"></script>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Public+Sans:wght@400;500;600;700&display=swap" rel="stylesheet">
  <style>
    :root {
      --bg-page: #f3f5f8;
      --bg-surface: #ffffff;
      --bg-subtle: #f8fafc;
      --border-line: #d6dde6;
      --text-main: #111827;
      --text-muted: #4b5563;
      --accent: #0f2d52;
      --accent-hover: #174073;
    }
    body {
      font-family: 'Public Sans', system-ui, -apple-system, sans-serif;
      background-color: var(--bg-page);
      color: var(--text-main);
      font-size: 14px;
      font-variant-numeric: tabular-nums;
    }
    .dw-btn {
      transition: background-color 160ms cubic-bezier(0.22, 1, 0.36, 1), border-color 160ms cubic-bezier(0.22, 1, 0.36, 1), color 160ms cubic-bezier(0.22, 1, 0.36, 1);
    }
    .dw-progress {
      transition: width 240ms cubic-bezier(0.22, 1, 0.36, 1);
    }
    .dw-toast {
      transition: transform 200ms cubic-bezier(0.22, 1, 0.36, 1), opacity 200ms cubic-bezier(0.22, 1, 0.36, 1);
    }
    @media (prefers-reduced-motion: reduce) {
      .dw-btn, .dw-progress, .dw-toast { transition: none; }
    }
    .format-card.selected { border-color: #0f2d52; background-color: #f8fafc; }
  </style>
</head>
<body class="min-h-full flex flex-col">

  <!-- HEADER -->
  <header class="bg-white border-b border-[#d6dde6] sticky top-0 z-40">
    <div class="max-w-7xl mx-auto px-4 sm:px-6 min-h-14 py-2 flex flex-wrap items-center justify-between gap-2 sm:gap-4">
      <div class="flex items-center gap-3 shrink-0">
        <img src="/logo-sinesp.png" alt="SINESP" class="h-7 sm:h-8 w-auto object-contain" onerror="this.style.display='none'">
        <div class="h-6 w-px bg-[#d6dde6] hidden sm:block"></div>
        <h1 class="text-base font-bold text-[#0f2d52] tracking-tight whitespace-nowrap">SINESP DW</h1>
      </div>

      <div class="flex flex-wrap items-center gap-2 sm:gap-3 text-[13px]">
        <span id="statusSessaoTexto" class="font-medium text-[#4b5563] whitespace-nowrap">Verificando sessão...</span>
        <span class="text-[#d6dde6] hidden sm:inline">|</span>
        <span id="keepaliveStatusTexto" class="hidden text-[#4b5563] whitespace-nowrap">Auto-Keepalive</span>
        <button onclick="forcarKeepalive()" id="btnKeepalive" class="dw-btn hidden text-[#0f2d52] hover:underline font-medium whitespace-nowrap">Renovar</button>
        <button onclick="verificarStatus()" class="dw-btn text-[#0f2d52] hover:underline font-medium whitespace-nowrap">Atualizar</button>
        <button onclick="abrirOtpModal()" id="btnTokenOtp" class="dw-btn hidden text-[#0f2d52] hover:underline font-medium whitespace-nowrap">Token OTP</button>
        <button onclick="abrirPastaDownloads()" id="btnAbrirPasta" class="dw-btn hidden px-3 py-1.5 rounded border border-[#d6dde6] bg-[#f8fafc] hover:bg-[#eef2f6] text-[#111827] font-medium whitespace-nowrap">
          Abrir downloads
        </button>
        <button onclick="iniciarLogin()" id="btnLogin" class="dw-btn px-3.5 py-1.5 rounded bg-[#0f2d52] hover:bg-[#174073] text-white font-semibold whitespace-nowrap">
          Entrar no DW
        </button>
        <button onclick="fazerLogout()" id="btnSair" class="dw-btn hidden px-3 py-1.5 rounded border border-[#d6dde6] bg-white hover:bg-[#f8fafc] text-[#b91c1c] font-semibold whitespace-nowrap">
          Sair
        </button>
      </div>
    </div>
  </header>

  <!-- NAVEGAÇÃO POR ABAS (LIBERADA APÓS LOGIN) -->
  <nav id="nav-principal" class="hidden bg-white border-b border-[#d6dde6]">
    <div class="max-w-7xl mx-auto px-4 sm:px-6 flex flex-wrap gap-6 text-[13px]">
      <button onclick="mudarAba('catalogo')" id="tab-catalogo" class="py-3 px-1 border-b-2 font-semibold text-[#0f2d52] border-[#0f2d52]">
        Catálogo e cubos
      </button>
      <button onclick="mudarAba('compartilhados')" id="tab-compartilhados" class="py-3 px-1 border-b-2 font-medium text-[#4b5563] border-transparent hover:text-[#111827]">
        Relatórios Compartilhados (<span id="badgeCompartilhados">0</span>)
      </button>
      <button onclick="mudarAba('agendamentos')" id="tab-agendamentos" class="py-3 px-1 border-b-2 font-medium text-[#4b5563] border-transparent hover:text-[#111827]">
        Agendamentos (<span id="badgeAgendamentos">0</span>)
      </button>
      <button onclick="mudarAba('historico')" id="tab-historico" class="py-3 px-1 border-b-2 font-medium text-[#4b5563] border-transparent hover:text-[#111827]">
        Arquivos baixados (<span id="badgeDownloads">0</span>)
      </button>
    </div>
  </nav>

  <!-- CONTEÚDO PRINCIPAL -->
  <main class="flex-1 max-w-7xl w-full mx-auto px-4 sm:px-6 py-5 space-y-5">

    <!-- TELA DE LOGIN OBRIGATÓRIO -->
    <div id="tela-login-obrigatorio" class="max-w-md mx-auto my-12 bg-white rounded-md border border-[#d6dde6] p-7 text-center space-y-4">
      <img src="/logo-sinesp.png" alt="SINESP" class="h-10 w-auto mx-auto object-contain" onerror="this.style.display='none'">
      <h2 class="text-base font-bold text-[#0f2d52]">Acesso ao SINESP DW</h2>
      <p id="login-gate-msg" class="text-[13px] text-[#4b5563]">Verificando sessão...</p>
      <div class="flex flex-col gap-2 pt-2">
        <button onclick="iniciarLogin()" id="btn-login-gate" class="dw-btn w-full px-4 py-2.5 rounded text-sm font-semibold bg-[#0f2d52] hover:bg-[#174073] text-white">
          Entrar no DW
        </button>
        <button onclick="abrirOtpModal()" class="dw-btn w-full px-4 py-2 rounded text-[13px] font-medium border border-[#d6dde6] bg-[#f8fafc] hover:bg-[#eef2f6] text-[#111827]">
          Configurar usuário e token OTP
        </button>
        <button onclick="verificarStatus()" class="w-full py-1.5 text-[13px] font-medium text-[#0f2d52] hover:underline">
          Verificar sessão novamente
        </button>
      </div>
    </div>

    <!-- PAINEL PRINCIPAL (LIBERADO APÓS LOGIN) -->
    <div id="painel-principal" class="hidden space-y-5">

    <!-- ABA 1: CATÁLOGO -->
    <section id="aba-catalogo" class="space-y-5">

      <!-- ÁREA PRIORITÁRIA -->
      <div class="bg-white rounded-md border border-[#d6dde6] p-4 space-y-3">
        <div class="flex items-center justify-between border-b border-[#d6dde6] pb-2.5">
          <h2 class="text-base font-bold text-[#0f2d52]">Extrações prioritárias</h2>
        </div>

        <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
          <div class="bg-[#f8fafc] border border-[#d6dde6] rounded p-3.5 flex flex-col justify-between gap-3">
            <div>
              <h3 class="text-sm font-bold text-[#111827]">Banco de Dados Diário</h3>
              <p class="text-[13px] text-[#4b5563] mt-0.5">Relatórios diários</p>
            </div>
            <button onclick="abrirModalExportar('banco de dados diario', 'RELATORIOS DIARIOS - BA E INDICADORES')" class="dw-btn w-full px-3 py-1.5 bg-[#0f2d52] hover:bg-[#174073] text-white font-semibold text-[13px] rounded">
              Extrair
            </button>
          </div>

          <div class="bg-[#f8fafc] border border-[#d6dde6] rounded p-3.5 flex flex-col justify-between gap-3">
            <div>
              <h3 class="text-sm font-bold text-[#111827]">Vítimas (Mensal)</h3>
              <p class="text-[13px] text-[#4b5563] mt-0.5">Relatórios mensais</p>
            </div>
            <button onclick="abrirModalExportar('VÍTIMAS', 'RELATÓRIOS MENSAIS')" class="dw-btn w-full px-3 py-1.5 bg-[#0f2d52] hover:bg-[#174073] text-white font-semibold text-[13px] rounded">
              Extrair
            </button>
          </div>

          <div class="bg-[#f8fafc] border border-[#d6dde6] rounded p-3.5 flex flex-col justify-between gap-3">
            <div>
              <h3 class="text-sm font-bold text-[#111827]">Autores (Mensal)</h3>
              <p class="text-[13px] text-[#4b5563] mt-0.5">Relatórios mensais</p>
            </div>
            <button onclick="abrirModalExportar('AUTORES', 'RELATÓRIOS MENSAIS')" class="dw-btn w-full px-3 py-1.5 bg-[#0f2d52] hover:bg-[#174073] text-white font-semibold text-[13px] rounded">
              Extrair
            </button>
          </div>

          <div class="bg-[#f8fafc] border border-[#d6dde6] rounded p-3.5 flex flex-col justify-between gap-3">
            <div>
              <h3 class="text-sm font-bold text-[#111827]">Geral Mensal</h3>
              <p class="text-[13px] text-[#4b5563] mt-0.5">Exportação padrão</p>
            </div>
            <button onclick="abrirModalExportar('Geral - Mensal', 'RELATÓRIOS DE EXPORTAÇÃO DE DADOS PADRÃO')" class="dw-btn w-full px-3 py-1.5 bg-[#0f2d52] hover:bg-[#174073] text-white font-semibold text-[13px] rounded">
              Extrair
            </button>
          </div>
        </div>
      </div>

      <!-- Layout em Grid: Sidebar de Pastas + Relatórios -->
      <div class="grid grid-cols-1 lg:grid-cols-4 gap-5 items-start">

        <!-- SIDEBAR DE PASTAS -->
        <aside class="lg:col-span-1 bg-white rounded-md border border-[#d6dde6] overflow-hidden lg:sticky lg:top-20">
          <div class="p-3.5 bg-[#f8fafc] border-b border-[#d6dde6] flex items-center justify-between gap-2">
            <h2 class="text-sm font-bold text-[#0f2d52]">Pastas do DW</h2>
            <button type="button" onclick="sincronizarCatalogoDW()" class="dw-btn text-[13px] font-medium text-[#0f2d52] hover:underline">
              Sincronizar
            </button>
          </div>

          <div id="listaPastasSidebar" class="p-2 space-y-1">
            <!-- Gerado dinamicamente via JS -->
          </div>

          <div class="p-3 bg-[#f8fafc] border-t border-[#d6dde6] text-[13px] text-[#4b5563] space-y-1">
            <div class="flex items-center justify-between">
              <span>Total de relatórios</span>
              <span class="font-semibold text-[#111827]" id="statTotalRelatorios">46</span>
            </div>
            <div class="flex items-center justify-between">
              <span>Cubos mapeados</span>
              <span class="font-semibold text-[#111827]" id="statFiltrosMapeados">46</span>
            </div>
            <div class="flex items-center justify-between">
              <span>Formatos</span>
              <span class="font-semibold text-[#111827]">XLSX e CSV</span>
            </div>
          </div>
        </aside>

        <!-- ÁREA PRINCIPAL DOS RELATÓRIOS -->
        <div class="lg:col-span-3 space-y-4">

          <!-- Barra de Pesquisa e Cabeçalho da Pasta Selecionada -->
          <div class="bg-white p-4 rounded-md border border-[#d6dde6] flex flex-wrap items-center justify-between gap-4">
            <div>
              <div class="flex items-center gap-2">
                <h3 class="text-base font-bold text-[#0f2d52]" id="tituloPastaAtiva">Todas as pastas</h3>
                <span class="text-[13px] text-[#4b5563]" id="contadorRelatoriosAtivos">46 relatórios</span>
              </div>
              <p class="text-[13px] text-[#4b5563] mt-0.5" id="descPastaAtiva">Selecione uma pasta na coluna lateral ou filtre pelo nome do relatório</p>
            </div>

            <div class="w-full sm:w-72">
              <input type="text" id="inputBusca" oninput="renderizarRelatorios()" placeholder="Filtrar por nome do relatório..." class="w-full bg-white border border-[#d6dde6] text-[#111827] text-sm rounded px-3 py-2 focus:border-[#0f2d52] outline-none placeholder:text-[#6b7280]">
            </div>
          </div>

          <!-- Grid dos Cards de Relatórios -->
          <div id="gridRelatorios" class="grid grid-cols-1 md:grid-cols-2 gap-3.5">
            <!-- Cards preenchidos dinamicamente via JS -->
          </div>

        </div>

      </div>

    </section>

    <!-- ABA 2: AGENDAMENTOS AUTOMÁTICOS -->
    <section id="aba-agendamentos" class="space-y-4 hidden">
      <div class="bg-white p-4 rounded-md border border-[#d6dde6] flex flex-wrap items-center justify-between gap-4">
        <div>
          <h2 class="text-base font-bold text-[#0f2d52]">Rotinas agendadas no Windows</h2>
          <p class="text-[13px] text-[#4b5563]">Exportações automáticas diárias, semanais ou mensais via Task Scheduler</p>
        </div>
        <button onclick="abrirModalAgendamento()" class="dw-btn px-4 py-2 bg-[#0f2d52] hover:bg-[#174073] text-white text-[13px] font-semibold rounded">
          Novo agendamento
        </button>
      </div>

      <div class="bg-white rounded-md border border-[#d6dde6] overflow-x-auto">
        <table class="w-full text-left text-[13px] text-[#111827]">
          <thead class="bg-[#f8fafc] text-[#4b5563] border-b border-[#d6dde6] font-semibold">
            <tr>
              <th class="py-3 px-4">Identificador</th>
              <th class="py-3 px-4">Relatório / pasta</th>
              <th class="py-3 px-4">Frequência</th>
              <th class="py-3 px-4">Horário</th>
              <th class="py-3 px-4">Status</th>
              <th class="py-3 px-4 text-right">Ações</th>
            </tr>
          </thead>
          <tbody id="tabelaAgendamentos" class="divide-y divide-[#e5e7eb]">
            <tr>
              <td colspan="6" class="py-8 text-center text-[#4b5563]">Nenhum agendamento cadastrado no momento.</td>
            </tr>
          </tbody>
        </table>
      </div>
    </section>

    <!-- ABA 3: HISTÓRICO DE ARQUIVOS BAIXADOS -->
    <section id="aba-historico" class="space-y-4 hidden">
      <div class="bg-white p-4 rounded-md border border-[#d6dde6] flex flex-wrap items-center justify-between gap-4">
        <div>
          <h2 class="text-base font-bold text-[#0f2d52]">Arquivos baixados</h2>
          <p class="text-[13px] text-[#4b5563]">Planilhas Excel (.xlsx) e dados CSV (.csv) salvos na pasta local downloads/</p>
        </div>
        <div class="flex items-center gap-2">
          <button onclick="abrirPastaDownloads()" class="dw-btn px-3 py-1.5 bg-[#f8fafc] hover:bg-[#eef2f6] text-[#111827] text-[13px] font-medium rounded border border-[#d6dde6]">
            Abrir pasta
          </button>
          <button onclick="recarregarDownloads()" class="dw-btn px-3 py-1.5 bg-white hover:bg-[#f8fafc] text-[#0f2d52] text-[13px] font-semibold rounded border border-[#d6dde6]">
            Atualizar lista
          </button>
        </div>
      </div>

      <div class="bg-white rounded-md border border-[#d6dde6] overflow-x-auto">
        <table class="w-full text-left text-[13px] text-[#111827]">
          <thead class="bg-[#f8fafc] text-[#4b5563] border-b border-[#d6dde6] font-semibold">
            <tr>
              <th class="py-3 px-4">Tipo</th>
              <th class="py-3 px-4">Nome do arquivo</th>
              <th class="py-3 px-4">Tamanho</th>
              <th class="py-3 px-4">Data de criação</th>
              <th class="py-3 px-4 text-right">Ação</th>
            </tr>
          </thead>
          <tbody id="tabelaDownloads" class="divide-y divide-[#e5e7eb]">
            <tr>
              <td colspan="5" class="py-8 text-center text-[#4b5563]">Nenhum arquivo baixado ainda.</td>
            </tr>
          </tbody>
        </table>
      </div>
    </section>

    </div><!-- /painel-principal -->

  </main>

  <!-- MODAL: EXPORTAR EXCEL (.xlsx) OU CSV (.csv) -->
  <div id="modalExportar" class="fixed inset-0 bg-black/50 z-50 flex items-center justify-center p-4 hidden">
    <div class="bg-white border border-[#d6dde6] rounded-md w-full max-w-lg shadow-lg overflow-hidden flex flex-col max-h-[92vh]">
      <div class="px-5 py-3.5 bg-[#0f2d52] text-white flex items-center justify-between">
        <div>
          <h3 class="text-base font-bold" id="modalExpNomeRelatorio">Exportar relatório</h3>
          <p class="text-[13px] text-[#d6dde6]" id="modalExpPasta">Pasta</p>
        </div>
        <button onclick="fecharModalExportar()" class="dw-btn px-2 py-0.5 rounded hover:bg-[#174073] text-[13px] font-semibold">Fechar</button>
      </div>

      <form id="formExportar" onsubmit="executarDownload(event)" class="p-5 space-y-4 overflow-y-auto flex-1">
        <input type="hidden" id="expInputNome">
        <input type="hidden" id="expInputPasta">

        <div class="space-y-2">
          <label class="block text-[13px] font-semibold text-[#111827]">Formato de saída</label>
          <div class="grid grid-cols-2 gap-3">
            <label id="cardFormatoXlsx" onclick="selecionarFormato('xlsx')" class="format-card selected cursor-pointer p-3 rounded border-2 border-[#0f2d52] bg-[#f8fafc] flex flex-col gap-1">
              <div class="flex items-center justify-between">
                <span class="text-sm font-bold text-[#111827]">Excel (.xlsx)</span>
                <input type="radio" name="formatoRadio" id="radioXlsx" value="xlsx" checked>
              </div>
              <p class="text-[13px] text-[#4b5563]">Planilha nativa do MicroStrategy.</p>
            </label>

            <label id="cardFormatoCsv" onclick="selecionarFormato('csv')" class="format-card cursor-pointer p-3 rounded border border-[#d6dde6] bg-white hover:border-[#0f2d52] flex flex-col gap-1">
              <div class="flex items-center justify-between">
                <span class="text-sm font-bold text-[#111827]">CSV (.csv)</span>
                <input type="radio" name="formatoRadio" id="radioCsv" value="csv">
              </div>
              <p class="text-[13px] text-[#4b5563]">Delimitado por (;), UTF-8 com BOM.</p>
            </label>
          </div>
        </div>

        <div id="containerFiltrosDinamicos" class="space-y-4 pt-1"></div>

        <div id="expStatusBox" class="p-3.5 rounded bg-[#f8fafc] border border-[#d6dde6] hidden text-[13px] space-y-2">
          <div class="flex items-center justify-between">
            <span class="font-semibold text-[#0f2d52]" id="expStatusTitulo">
              <span id="expStatusTituloTexto">Processando solicitação...</span>
            </span>
            <div class="flex items-center gap-2 text-[13px] text-[#4b5563]">
              <span id="expStatusTimer">0s</span>
              <span id="expStatusPct" class="font-bold text-[#0f2d52]">0%</span>
            </div>
          </div>
          <div class="w-full bg-[#e5e7eb] rounded h-2 overflow-hidden">
            <div id="expProgressBar" class="dw-progress bg-[#0f2d52] h-2" style="width: 5%"></div>
          </div>
          <p class="text-[#4b5563] text-[13px]" id="expStatusMsg">Aguarde a resposta do servidor SINESP DW...</p>
        </div>

        <div class="flex items-center justify-end gap-2.5 pt-3 border-t border-[#d6dde6]">
          <button type="button" id="btnCancelarExportar" onclick="cancelarOuFecharExportar()" class="dw-btn px-4 py-2 bg-white hover:bg-[#f8fafc] text-[#111827] text-[13px] font-medium rounded border border-[#d6dde6]">
            Cancelar
          </button>
          <button type="submit" id="btnConfirmarExportar" class="dw-btn px-5 py-2 bg-[#0f2d52] hover:bg-[#174073] text-white text-[13px] font-semibold rounded">
            <span id="btnExportarTexto">Baixar planilha Excel (.xlsx)</span>
          </button>
        </div>
      </form>
    </div>
  </div>

  <!-- MODAL: INSPECIONAR FILTROS DO CUBO -->
  <div id="modalFiltros" class="fixed inset-0 bg-black/50 z-50 flex items-center justify-center p-4 hidden">
    <div class="bg-white border border-[#d6dde6] rounded-md w-full max-w-lg shadow-lg overflow-hidden flex flex-col max-h-[85vh]">
      <div class="px-5 py-3.5 bg-[#0f2d52] text-white flex items-center justify-between">
        <div>
          <h3 class="text-base font-bold" id="modalFiltrosNome">Filtros do relatório</h3>
          <p class="text-[13px] text-[#d6dde6]" id="modalFiltrosPasta">Estrutura de filtros detectada</p>
        </div>
        <button onclick="fecharModalFiltros()" class="dw-btn px-2 py-0.5 rounded hover:bg-[#174073] text-[13px] font-semibold">Fechar</button>
      </div>

      <div class="p-5 overflow-y-auto flex-1 space-y-4">
        <div id="filtrosLoading" class="py-8 text-center text-[#4b5563] text-[13px]">
          <p>Consultando catálogo de filtros...</p>
        </div>
        <div id="filtrosConteudo" class="hidden space-y-3"></div>
      </div>

      <div class="px-5 py-3 border-t border-[#d6dde6] bg-[#f8fafc] flex items-center justify-between">
        <span class="text-[13px] text-[#4b5563]" id="filtrosFonte">Fonte: catálogo mapeado</span>
        <div class="flex items-center gap-2">
          <button onclick="fecharModalFiltros()" class="dw-btn px-3 py-1.5 bg-white hover:bg-[#f8fafc] text-[#111827] text-[13px] font-medium rounded border border-[#d6dde6]">Fechar</button>
          <button onclick="irParaExportacaoDireto()" class="dw-btn px-3.5 py-1.5 bg-[#0f2d52] hover:bg-[#174073] text-white text-[13px] font-semibold rounded">
            Configurar e exportar
          </button>
        </div>
      </div>
    </div>
  </div>

  <!-- MODAL: CRIAR AGENDAMENTO NO WINDOWS -->
  <div id="modalAgendamento" class="fixed inset-0 bg-black/50 z-50 flex items-center justify-center p-4 hidden">
    <div class="bg-white border border-[#d6dde6] rounded-md w-full max-w-md shadow-lg overflow-hidden flex flex-col">
      <div class="px-5 py-3.5 bg-[#0f2d52] text-white flex items-center justify-between">
        <h3 class="text-base font-bold">Agendar rotina de exportação</h3>
        <button onclick="fecharModalAgendamento()" class="dw-btn px-2 py-0.5 rounded hover:bg-[#174073] text-[13px] font-semibold">Fechar</button>
      </div>

      <form id="formAgendamento" onsubmit="criarAgendamento(event)" class="p-5 space-y-4">
        <div>
          <label class="block text-[13px] font-semibold text-[#4b5563] mb-1">Identificador da tarefa</label>
          <input type="text" id="agendId" required placeholder="Ex: exportar_banco_diario_am" class="w-full bg-white border border-[#d6dde6] rounded px-3 py-2 text-sm text-[#111827] outline-none focus:border-[#0f2d52]">
        </div>

        <div>
          <label class="block text-[13px] font-semibold text-[#4b5563] mb-1">Relatório</label>
          <select id="agendRelatorio" required class="w-full bg-white border border-[#d6dde6] rounded px-3 py-2 text-sm text-[#111827] outline-none focus:border-[#0f2d52]"></select>
        </div>

        <div class="grid grid-cols-2 gap-3">
          <div>
            <label class="block text-[13px] font-semibold text-[#4b5563] mb-1">Frequência</label>
            <select id="agendFreq" class="w-full bg-white border border-[#d6dde6] rounded px-3 py-2 text-sm text-[#111827] outline-none focus:border-[#0f2d52]">
              <option value="DIARIA">Diária</option>
              <option value="SEMANAL">Semanal</option>
              <option value="MENSAL">Mensal</option>
            </select>
          </div>
          <div>
            <label class="block text-[13px] font-semibold text-[#4b5563] mb-1">Horário (HH:MM)</label>
            <input type="text" id="agendHora" value="06:30" required placeholder="06:30" class="w-full bg-white border border-[#d6dde6] rounded px-3 py-2 text-sm text-[#111827] outline-none focus:border-[#0f2d52]">
          </div>
        </div>

        <div>
          <label class="flex items-center gap-2 cursor-pointer text-[13px] text-[#111827]">
            <input type="checkbox" id="agendOntem" checked class="rounded border-[#d6dde6]">
            <span>Usar automaticamente a data de ontem (D-1)</span>
          </label>
        </div>

        <div class="flex items-center justify-end gap-2 pt-3 border-t border-[#d6dde6]">
          <button type="button" onclick="fecharModalAgendamento()" class="dw-btn px-3.5 py-2 bg-white hover:bg-[#f8fafc] text-[#111827] text-[13px] font-medium rounded border border-[#d6dde6]">Cancelar</button>
          <button type="submit" class="dw-btn px-4 py-2 bg-[#0f2d52] hover:bg-[#174073] text-white text-[13px] font-semibold rounded">Registrar tarefa</button>
        </div>
      </form>
    </div>
  </div>

  <!-- MODAL TOKEN OTP / SETUP INICIAL -->
  <div id="modal-otp" class="hidden fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
    <div class="bg-white rounded-md border border-[#d6dde6] shadow-lg w-full max-w-md overflow-hidden">
      <div class="px-5 py-3 bg-[#0f2d52] text-white flex items-center justify-between">
        <h3 id="modal-otp-titulo" class="text-base font-bold">Token OTP</h3>
        <button onclick="fecharOtpModal()" class="dw-btn px-2 py-0.5 rounded hover:bg-[#174073] text-[13px] font-semibold">Fechar</button>
      </div>
      <div class="p-5 space-y-4 text-[13px]">
        <div id="otp-display-box" class="hidden p-4 rounded border border-[#d6dde6] bg-[#f8fafc] text-center space-y-2">
          <div class="text-[13px] font-semibold text-[#4b5563]">Código atual</div>
          <div id="otp-codigo" class="text-3xl font-bold tracking-widest text-[#0f2d52]">------</div>
          <div class="flex items-center justify-center gap-3 text-[13px] text-[#4b5563]">
            <span>Expira em <strong id="otp-restante" class="text-[#0f2d52]">30</strong>s</span>
            <button type="button" onclick="copiarTextoOtp(this, document.getElementById('otp-codigo').textContent)" class="dw-btn px-2.5 py-1 rounded bg-[#0f2d52] hover:bg-[#174073] text-white font-semibold">
              Copiar
            </button>
          </div>
        </div>

        <div class="space-y-3">
          <div>
            <label class="block text-[13px] font-semibold text-[#4b5563] mb-1">Usuário / CPF (Gov.br)</label>
            <input type="text" id="otp-user-input" placeholder="CPF ou usuário" class="w-full rounded border border-[#d6dde6] px-3 py-2 text-sm">
          </div>
          <div>
            <label class="block text-[13px] font-semibold text-[#4b5563] mb-1">Chave OTP ou imagem do QR Code</label>
            <div class="flex gap-2">
              <input type="text" id="otp-secret-input" placeholder="Chave Base32 ou link otpauth://" class="flex-1 min-w-0 rounded border border-[#d6dde6] px-3 py-2 text-sm">
              <label class="dw-btn shrink-0 px-3 py-2 rounded bg-[#f8fafc] hover:bg-[#eef2f6] text-[#0f2d52] border border-[#d6dde6] text-[13px] font-semibold cursor-pointer flex items-center">
                QR Code
                <input type="file" id="otp-qr-file" accept="image/*" class="hidden" onchange="lerQrCodeArquivo(this)">
              </label>
            </div>
            <div id="otp-qr-status" class="text-[13px] text-[#4b5563] mt-1"></div>
            <div id="otp-contas-box" class="hidden mt-2 space-y-1"></div>
          </div>
          <div id="otp-msg" class="text-[13px] text-[#4b5563] min-h-[18px]"></div>
        </div>

        <div class="pt-3 border-t border-[#d6dde6] flex items-center justify-between gap-2">
          <div class="flex items-center gap-3">
            <button id="btn-limpar-otp" onclick="removerOtpSecret()" class="text-[13px] font-medium text-[#b91c1c] hover:underline">
              Limpar dados
            </button>
            <button id="btn-pular-setup" onclick="pularSetup()" class="hidden text-[13px] font-medium text-[#4b5563] hover:underline">
              Pular
            </button>
          </div>
          <button onclick="salvarOtpSecret()" class="dw-btn px-4 py-2 rounded bg-[#0f2d52] hover:bg-[#174073] text-white text-[13px] font-semibold">
            Salvar
          </button>
        </div>
      </div>
    </div>
  </div>

  <!-- TOAST NOTIFICAÇÃO -->
  <div id="toast" class="dw-toast fixed bottom-5 right-5 z-50 transform translate-y-12 opacity-0 pointer-events-none">
    <div id="toastContent" class="px-4 py-3 rounded shadow-md flex items-center gap-2 text-[13px] font-medium border bg-white"></div>
  </div>

  <!-- ==================== JAVASCRIPT PRINCIPAL ==================== -->
  <script>
    let catalogo = {};
    let catalogoCategorias = {};
    let catalogoDetalhes = {};
    let filtroCategoriaAtiva = 'todas';
    let catalogoFiltros = {};
    let agendamentos = [];
    let downloads = [];
    let pastaAtiva = 'TODAS';
    let formatoSelecionado = 'xlsx';

    // Inicialização
    document.addEventListener('DOMContentLoaded', async () => {
      const ativa = await verificarStatus();
      if (ativa) {
        await carregarCatalogo();
        await carregarCatalogoFiltros();
        await carregarAgendamentos();
        await carregarDownloads();
      } else if (!SETUP_VERIFICADO) {
        SETUP_VERIFICADO = true;
        verificarSetupInicial();
      }

      // Configura Keep-Alive periódico no frontend (a cada 10 minutos)
      setInterval(verificarKeepalive, 600000);
      verificarKeepalive();
    });

    let SESSAO_ATIVA = false;
    let SETUP_VERIFICADO = false;
    let LOGIN_POLL_BUSY = false;
    let OTP_TIMER = null;

    function _atualizarBotoesLogin(aguardando, desabilitar = false) {
      const btnLogin = document.getElementById('btnLogin');
      const btnGate = document.getElementById('btn-login-gate');
      const texto = aguardando ? 'Aguardando login...' : 'Entrar no DW';
      if (btnLogin) {
        btnLogin.disabled = desabilitar;
        btnLogin.textContent = texto;
      }
      if (btnGate) {
        btnGate.disabled = desabilitar;
        btnGate.textContent = texto;
      }
    }

    // ----------------------------------------------------
    // Status da Sessão, Gate de Login e Keep-Alive
    // ----------------------------------------------------
    async function verificarStatus() {
      const txt = document.getElementById('statusSessaoTexto');
      const btnLogin = document.getElementById('btnLogin');
      const btnSair = document.getElementById('btnSair');
      const btnOtp = document.getElementById('btnTokenOtp');
      const btnKeepalive = document.getElementById('btnKeepalive');
      const keepaliveTxt = document.getElementById('keepaliveStatusTexto');
      const btnAbrirPasta = document.getElementById('btnAbrirPasta');
      const nav = document.getElementById('nav-principal');
      const gate = document.getElementById('tela-login-obrigatorio');
      const painel = document.getElementById('painel-principal');
      const gateMsg = document.getElementById('login-gate-msg');
      txt.textContent = 'Verificando...';
      try {
        const res = await fetch('/api/status');
        const data = await res.json();
        if (data.ok) {
          SESSAO_ATIVA = true;
          if (loginPollInterval) {
            clearInterval(loginPollInterval);
            loginPollInterval = null;
          }
          const nomeUsu = data.usuario && data.usuario.nome ? ` (${data.usuario.nome})` : '';
          txt.textContent = `Sessão ativa${nomeUsu}`;
          txt.className = 'font-semibold text-[#15803d] whitespace-nowrap';
          _atualizarBotoesLogin(false, true);
          btnLogin.className = 'dw-btn px-3.5 py-1.5 rounded bg-[#0f2d52] text-white font-semibold opacity-45 cursor-not-allowed whitespace-nowrap';
          btnSair.classList.remove('hidden');
          btnOtp.classList.remove('hidden');
          btnKeepalive.classList.remove('hidden');
          keepaliveTxt.classList.remove('hidden');
          btnAbrirPasta.classList.remove('hidden');
          nav.classList.remove('hidden');
          gate.classList.add('hidden');
          painel.classList.remove('hidden');
          if (!SETUP_VERIFICADO) {
            SETUP_VERIFICADO = true;
            verificarSetupInicial();
          }
          return true;
        } else {
          SESSAO_ATIVA = false;
          txt.textContent = 'Sessão expirada';
          txt.className = 'font-semibold text-[#b45309] whitespace-nowrap';
          if (!loginPollInterval) _atualizarBotoesLogin(false, false);
          btnLogin.className = 'dw-btn px-3.5 py-1.5 rounded bg-[#0f2d52] hover:bg-[#174073] text-white font-semibold whitespace-nowrap';
          btnSair.classList.add('hidden');
          btnOtp.classList.add('hidden');
          btnKeepalive.classList.add('hidden');
          keepaliveTxt.classList.add('hidden');
          btnAbrirPasta.classList.add('hidden');
          document.getElementById('otp-display-box').classList.add('hidden');
          nav.classList.add('hidden');
          painel.classList.add('hidden');
          gate.classList.remove('hidden');
          gateMsg.textContent = data.erro || 'Faça login no Gov.br para liberar o painel do SINESP DW.';
          return false;
        }
      } catch (e) {
        SESSAO_ATIVA = false;
        txt.textContent = 'Sem conexão';
        txt.className = 'font-semibold text-[#b91c1c] whitespace-nowrap';
        btnOtp.classList.add('hidden');
        nav.classList.add('hidden');
        painel.classList.add('hidden');
        gate.classList.remove('hidden');
        gateMsg.textContent = 'Erro ao verificar sessão com o servidor.';
        return false;
      }
    }

    async function fazerLogout() {
      await fetch('/api/logout', { method: 'POST' });
      catalogo = {};
      catalogoCategorias = {};
      catalogoDetalhes = {};
      pastaAtiva = 'TODAS';
      await verificarStatus();
    }

    async function verificarKeepalive() {
      try {
        const res = await fetch('/api/keepalive/status');
        const data = await res.json();
        const texto = document.getElementById('keepaliveStatusTexto');
        if (data.ultima_execucao) {
          texto.textContent = `Keep-Alive: ${data.ultima_execucao}`;
        }
      } catch (e) {}
    }

    async function forcarKeepalive() {
      showToast('Renovando sessão no SINESP DW...', 'info');
      try {
        const res = await fetch('/api/keepalive', { method: 'POST' });
        const data = await res.json();
        if (data.ok) {
          showToast('Sessão renovada com sucesso.', 'success');
          await verificarStatus();
          await verificarKeepalive();
        } else {
          showToast(data.erro || 'Falha ao renovar sessão.', 'error');
        }
      } catch (e) {
        showToast('Erro ao comunicar com o servidor: ' + e.message, 'error');
      }
    }

    let loginPollInterval = null;
    async function iniciarLogin() {
      const gateMsg = document.getElementById('login-gate-msg');
      _atualizarBotoesLogin(true, true);
      if (gateMsg) gateMsg.textContent = 'Aguardando conclusão do login no navegador...';
      try {
        const res = await fetch('/api/login', { method: 'POST' });
        const data = await res.json();
        if (data.ok) {
          showToast(data.mensagem || 'Conclua o login na janela aberta.', 'info');
          if (loginPollInterval) clearInterval(loginPollInterval);
          LOGIN_POLL_BUSY = false;
          loginPollInterval = setInterval(async () => {
            if (LOGIN_POLL_BUSY) return;
            LOGIN_POLL_BUSY = true;
            try {
              const st = await (await fetch('/api/login/status')).json();
              const ativa = await verificarStatus();
              if (ativa) {
                if (loginPollInterval) { clearInterval(loginPollInterval); loginPollInterval = null; }
                await carregarCatalogo(true);
                await carregarCatalogoFiltros();
                await carregarAgendamentos();
                await carregarDownloads();
                showToast('Login Gov.br concluído e catálogo sincronizado.', 'success');
                return;
              }
              if (!st.em_andamento) {
                if (loginPollInterval) { clearInterval(loginPollInterval); loginPollInterval = null; }
                for (const espera of [300, 900]) {
                  await new Promise(r => setTimeout(r, espera));
                  if (await verificarStatus()) {
                    await carregarCatalogo(true);
                    await carregarCatalogoFiltros();
                    return;
                  }
                }
                _atualizarBotoesLogin(false, false);
              }
            } catch (_) {
            } finally {
              LOGIN_POLL_BUSY = false;
            }
          }, 1500);
        } else {
          _atualizarBotoesLogin(false, false);
          showToast('Erro no login: ' + data.erro, 'error');
        }
      } catch (e) {
        _atualizarBotoesLogin(false, false);
        showToast('Falha ao abrir navegador: ' + e.message, 'error');
      }
    }

    function abrirOtpModal(isSetup = false) {
      document.getElementById('modal-otp-titulo').textContent = isSetup ? 'Configuração inicial: acesso DW' : 'Token OTP (Autenticador)';
      document.getElementById('btn-pular-setup').classList.toggle('hidden', !isSetup);
      document.getElementById('btn-limpar-otp').classList.remove('hidden');
      document.getElementById('modal-otp').classList.remove('hidden');
      atualizarOtp();
      if (OTP_TIMER) clearInterval(OTP_TIMER);
      OTP_TIMER = setInterval(atualizarOtp, 1000);
    }

    async function pularSetup() {
      await fetch('/api/totp', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ pular: true }),
      });
      fecharOtpModal();
    }

    async function verificarSetupInicial() {
      try {
        const r = await fetch('/api/totp');
        const d = await r.json();
        if (d.setup_pendente) abrirOtpModal(true);
      } catch (e) {}
    }

    function fecharOtpModal() {
      document.getElementById('modal-otp').classList.add('hidden');
      if (OTP_TIMER) clearInterval(OTP_TIMER);
    }

    async function atualizarOtp() {
      try {
        const r = await fetch('/api/totp');
        const d = await r.json();
        const box = document.getElementById('otp-display-box');
        if (d.usuario && !document.getElementById('otp-user-input').value) {
          document.getElementById('otp-user-input').value = d.usuario;
        }
        if (SESSAO_ATIVA && d.configurado && d.codigo) {
          box.classList.remove('hidden');
          document.getElementById('otp-codigo').textContent = d.codigo;
          document.getElementById('otp-restante').textContent = d.restante;
        } else {
          box.classList.add('hidden');
        }
      } catch (e) {}
    }

    function copiarTextoOtp(btn, texto) {
      if (!texto) return;
      navigator.clipboard.writeText(texto).then(() => {
        const orig = btn.textContent;
        btn.textContent = 'Copiado!';
        setTimeout(() => { btn.textContent = orig; }, 1200);
      });
    }

    function lerQrCodeArquivo(input) {
      const file = input.files && input.files[0];
      const st = document.getElementById('otp-qr-status');
      if (!file) return;
      if (typeof jsQR === 'undefined') {
        st.textContent = 'Leitor de QR indisponível offline.';
        return;
      }
      st.textContent = 'Lendo QR Code...';
      const reader = new FileReader();
      reader.onload = ev => {
        const img = new Image();
        img.onload = () => {
          const canvas = document.createElement('canvas');
          canvas.width = img.width;
          canvas.height = img.height;
          const ctx = canvas.getContext('2d');
          ctx.drawImage(img, 0, 0);
          const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
          const code = jsQR(imgData.data, imgData.width, imgData.height);
          if (code && code.data) {
            document.getElementById('otp-secret-input').value = code.data;
            st.textContent = 'QR Code lido. Clique em Salvar.';
          } else {
            st.textContent = 'Não foi possível identificar um QR Code nesta imagem.';
          }
        };
        img.src = ev.target.result;
      };
      reader.readAsDataURL(file);
    }

    async function salvarOtpSecret() {
      const usuario = document.getElementById('otp-user-input').value.trim();
      const secret = document.getElementById('otp-secret-input').value.trim();
      const msg = document.getElementById('otp-msg');
      const contasBox = document.getElementById('otp-contas-box');
      contasBox.classList.add('hidden');
      if (!usuario && !secret) { msg.textContent = 'Informe o usuário e/ou o QR Code / chave.'; return; }
      const r = await fetch('/api/totp', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ usuario, secret }),
      });
      const d = await r.json();
      if (!r.ok) { msg.textContent = d.erro || 'Erro ao salvar.'; return; }
      if (d.escolher_conta && d.contas) {
        contasBox.innerHTML = '<div class="font-semibold text-[#111827]">Selecione a conta do Gov.br/SINESP:</div>' +
          d.contas.map(c => `<button type="button" onclick='selecionarContaQr(${JSON.stringify(c.secret)})' class="w-full text-left px-3 py-1.5 rounded bg-[#f8fafc] hover:bg-[#eef2f6] border border-[#d6dde6] text-[#111827]">${(c.emissor || '')} ${(c.nome || c.secret)}</button>`).join('');
        contasBox.classList.remove('hidden');
        msg.textContent = 'Mais de uma conta encontrada no QR Code.';
        return;
      }
      document.getElementById('otp-secret-input').value = '';
      document.getElementById('otp-qr-status').textContent = '';
      msg.textContent = '';
      fecharOtpModal();
      const gateMsg = document.getElementById('login-gate-msg');
      if (gateMsg && !SESSAO_ATIVA) {
        gateMsg.textContent = 'Configuração salva. Clique em Entrar no DW para autenticar.';
      }
      showToast('Configuração de login e OTP salva.', 'success');
    }

    async function selecionarContaQr(sec) {
      document.getElementById('otp-secret-input').value = sec;
      document.getElementById('otp-contas-box').classList.add('hidden');
      await salvarOtpSecret();
    }

    async function removerOtpSecret() {
      const msg = document.getElementById('otp-msg');
      try {
        const r = await fetch('/api/totp', { method: 'DELETE' });
        if (!r.ok) {
          msg.textContent = 'Erro ao limpar dados locais.';
          return;
        }
        document.getElementById('otp-user-input').value = '';
        document.getElementById('otp-secret-input').value = '';
        document.getElementById('otp-qr-file').value = '';
        document.getElementById('otp-qr-status').textContent = '';
        document.getElementById('otp-contas-box').classList.add('hidden');
        document.getElementById('otp-display-box').classList.add('hidden');
        msg.textContent = 'Dados locais removidos.';
        await atualizarOtp();
      } catch (e) {
        msg.textContent = 'Erro ao comunicar com o servidor.';
      }
    }

    async function abrirPastaDownloads() {
      try {
        await fetch('/api/abrir-pasta', { method: 'POST' });
        showToast('Pasta downloads/ aberta no Windows Explorer!', 'info');
      } catch (e) {
        showToast('Não foi possível abrir a pasta.', 'error');
      }
    }

    // ----------------------------------------------------
    // Seleção de Formato: Excel ou CSV
    // ----------------------------------------------------
    function selecionarFormato(fmt) {
      formatoSelecionado = fmt;
      const cardXlsx = document.getElementById('cardFormatoXlsx');
      const cardCsv = document.getElementById('cardFormatoCsv');
      const radioXlsx = document.getElementById('radioXlsx');
      const radioCsv = document.getElementById('radioCsv');
      const btnTexto = document.getElementById('btnExportarTexto');

      if (fmt === 'xlsx') {
        radioXlsx.checked = true;
        cardXlsx.className = 'format-card selected cursor-pointer p-3 rounded border-2 border-[#0f2d52] bg-[#f8fafc] flex flex-col gap-1';
        cardCsv.className = 'format-card cursor-pointer p-3 rounded border border-[#d6dde6] bg-white hover:border-[#0f2d52] flex flex-col gap-1';
        btnTexto.textContent = 'Baixar planilha Excel (.xlsx)';
      } else {
        radioCsv.checked = true;
        cardCsv.className = 'format-card selected cursor-pointer p-3 rounded border-2 border-[#0f2d52] bg-[#f8fafc] flex flex-col gap-1';
        cardXlsx.className = 'format-card cursor-pointer p-3 rounded border border-[#d6dde6] bg-white hover:border-[#0f2d52] flex flex-col gap-1';
        btnTexto.textContent = 'Baixar arquivo CSV (.csv)';
      }
    }

    // ----------------------------------------------------
    // Catálogo e Sidebar de Pastas
    // ----------------------------------------------------
    function _pastaVisivelNaAba(nomePasta) {
      if (filtroCategoriaAtiva === 'compartilhados') {
        const cat = catalogoCategorias[nomePasta] || '';
        return cat === 'compartilhados' || nomePasta.toLowerCase().includes('compartilhad');
      }
      return true;
    }

    async function carregarCatalogo(forcarSync = false) {
      try {
        const url = forcarSync ? '/api/pastas?sync=1&detalhado=1' : '/api/pastas?detalhado=1';
        const res = await fetch(url);
        const payload = await res.json();
        if (payload && payload.pastas) {
          catalogo = {};
          catalogoCategorias = {};
          catalogoDetalhes = {};
          Object.entries(payload.pastas).forEach(([nomePasta, info]) => {
            catalogo[nomePasta] = info.relatorios || [];
            catalogoCategorias[nomePasta] = info.categoria || 'padrao';
            const detMap = {};
            (info.detalhes || []).forEach(d => {
              if (d && d.nome) detMap[d.nome] = d;
            });
            catalogoDetalhes[nomePasta] = detMap;
          });
        } else {
          catalogo = payload || {};
          catalogoCategorias = {};
          catalogoDetalhes = {};
        }

        let totalComp = 0;
        Object.entries(catalogo).forEach(([p, lista]) => {
          if ((catalogoCategorias[p] === 'compartilhados') || p.toLowerCase().includes('compartilhad')) {
            totalComp += lista.length;
          }
        });
        const badgeComp = document.getElementById('badgeCompartilhados');
        if (badgeComp) badgeComp.textContent = totalComp;

        renderizarSidebarPastas();
        renderizarRelatorios();
        preencherSelectRelatoriosAgendamento();
      } catch (e) {
        console.error('Erro ao carregar catálogo:', e);
      }
    }

    async function sincronizarCatalogoDW() {
      showToast('Sincronizando pastas e relatórios com o SINESP DW...', 'info');
      await carregarCatalogo(true);
      await carregarCatalogoFiltros();
      showToast('Catálogo de relatórios sincronizado com o SINESP DW!', 'success');
    }

    async function carregarCatalogoFiltros() {
      try {
        const res = await fetch('/api/catalogo-filtros');
        catalogoFiltros = await res.json();
        renderizarRelatorios();
      } catch (e) {
        console.error('Erro ao carregar filtros:', e);
        renderizarRelatorios();
      }
    }

    function renderizarSidebarPastas() {
      const container = document.getElementById('listaPastasSidebar');
      container.innerHTML = '';

      let totalRelatorios = 0;
      const entradasVisiveis = Object.entries(catalogo).filter(([nomePasta]) => _pastaVisivelNaAba(nomePasta));
      entradasVisiveis.forEach(([, lista]) => totalRelatorios += lista.length);
      document.getElementById('statTotalRelatorios').textContent = totalRelatorios;

      // Item 1: Todas as Pastas
      const btnTodas = document.createElement('button');
      btnTodas.type = 'button';
      btnTodas.className = `dw-btn w-full text-left px-3 py-2 rounded text-[13px] font-semibold flex items-center justify-between ${pastaAtiva === 'TODAS' ? 'bg-[#f8fafc] text-[#0f2d52] border-l-4 border-[#0f2d52]' : 'text-[#111827] hover:bg-[#f8fafc]'}`;
      btnTodas.innerHTML = `
        <span>${filtroCategoriaAtiva === 'compartilhados' ? 'Todas as pastas compartilhadas' : 'Todas as pastas'}</span>
        <span class="text-[13px] font-semibold ${pastaAtiva === 'TODAS' ? 'text-[#0f2d52]' : 'text-[#4b5563]'}">${totalRelatorios}</span>
      `;
      btnTodas.onclick = () => selecionarPasta('TODAS');
      container.appendChild(btnTodas);

      // Pastas específicas
      entradasVisiveis.forEach(([nomePasta, relatorios]) => {
        const isAtiva = pastaAtiva === nomePasta;
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = `dw-btn w-full text-left px-3 py-2 rounded text-[13px] flex items-center justify-between ${isAtiva ? 'bg-[#f8fafc] text-[#0f2d52] border-l-4 border-[#0f2d52] font-semibold' : 'text-[#4b5563] hover:bg-[#f8fafc] hover:text-[#111827]'}`;
        btn.innerHTML = `
          <span class="truncate pr-2" title="${nomePasta}">${nomePasta}</span>
          <span class="text-[13px] font-semibold shrink-0 ${isAtiva ? 'text-[#0f2d52]' : 'text-[#4b5563]'}">${relatorios.length}</span>
        `;
        btn.onclick = () => selecionarPasta(nomePasta);
        container.appendChild(btn);
      });
    }

    function selecionarPasta(nomePasta) {
      pastaAtiva = nomePasta;
      renderizarSidebarPastas();

      const titulo = document.getElementById('tituloPastaAtiva');
      const desc = document.getElementById('descPastaAtiva');

      if (nomePasta === 'TODAS') {
        titulo.textContent = 'Todas as pastas';
        desc.textContent = 'Mostrando todos os relatórios disponíveis no SINESP DW';
      } else {
        titulo.textContent = nomePasta;
        desc.textContent = `Relatórios pertencentes à pasta ${nomePasta}`;
      }

      renderizarRelatorios();
    }

    function renderizarRelatorios() {
      const normBusca = (s) => (s || '').toString().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim();
      const busca = normBusca(document.getElementById('inputBusca').value);
      const tokensBusca = busca ? busca.split(' ').filter(Boolean) : [];
      const grid = document.getElementById('gridRelatorios');
      grid.innerHTML = '';

      let total = 0;

      Object.entries(catalogo).forEach(([pasta, relatorios]) => {
        if (!_pastaVisivelNaAba(pasta)) return;
        if (pastaAtiva !== 'TODAS' && pastaAtiva !== pasta) return;
        const pastaNorm = normBusca(pasta);

        relatorios.forEach(rel => {
          const relNorm = normBusca(rel);
          if (tokensBusca.length > 0) {
            const matchTokens = tokensBusca.every(t =>
              relNorm.includes(t) ||
              pastaNorm.includes(t) ||
              (t.length > 4 && t.endsWith('es') && relNorm.includes(t.slice(0, -2))) ||
              (t.length > 3 && t.endsWith('s') && relNorm.includes(t.slice(0, -1)))
            );
            if (!matchTokens) return;
          }
          total++;

          const infoFiltros = catalogoFiltros[rel] || {};
          const filtros = infoFiltros.filtros || [];
          const qtdFiltros = filtros.length;

          // Badges inteligentes dos filtros mapeados
          const normStr = (s) => (s || '').toString().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim();
          const temDataReg = filtros.some(f => {
            const fn = normStr(f.filtro);
            return fn.includes('data registro') || fn.includes('registro (bo)') || fn.includes('data de registro');
          });
          const temDataFato = filtros.some(f => {
            const fn = normStr(f.filtro);
            return fn.includes('data inicio fato') || fn.includes('data fato') || fn.includes('fato inicio');
          });
          const temAno = filtros.some(f => {
            const fn = normStr(f.filtro);
            return fn.includes('ano') || f.tipo === 'selecao_ano';
          });
          const temUf = filtros.some(f => {
            const fn = normStr(f.filtro);
            return fn.includes('uf') || fn.includes('estado') || f.tipo === 'selecao_uf';
          });

          const tiposFiltros = [];
          if (temDataReg) tiposFiltros.push('Data de registro');
          if (temDataFato) tiposFiltros.push('Data do fato');
          if (temAno) tiposFiltros.push('Ano');
          if (temUf) tiposFiltros.push('UF');
          const resumoFiltros = tiposFiltros.length ? tiposFiltros.join(' · ') : 'Cubo direto';

          const detRel = (catalogoDetalhes[pasta] && catalogoDetalhes[pasta][rel]) || {};
          const origemTxt = detRel.origem || pasta;
          const modTxt = detRel.modificado_em || '';
          const propTxt = detRel.proprietario || '';
          const metaLinha = [
            `Origem: ${origemTxt}${propTxt ? ` (${propTxt})` : ''}`,
            modTxt ? `Modificado: ${modTxt}` : ''
          ].filter(Boolean).join(' · ');

          const card = document.createElement('div');
          card.className = 'bg-white border border-[#d6dde6] rounded-md p-4 flex flex-col justify-between gap-3';

          card.innerHTML = `
            <div>
              <div class="flex items-center justify-between gap-2 text-[13px] text-[#4b5563] mb-1.5">
                <span class="truncate" title="${pasta}">${pasta}</span>
                <span class="shrink-0 font-medium">${qtdFiltros > 0 ? `${qtdFiltros} filtros` : 'Direto'}</span>
              </div>
              <h4 class="text-sm font-bold text-[#111827] leading-snug mb-1.5">${rel}</h4>
              <p class="text-[13px] text-[#4b5563]">${resumoFiltros}</p>
              <p class="text-[11px] text-[#6b7280] mt-1.5 truncate" title="${metaLinha}">${metaLinha}</p>
            </div>

            <div class="pt-3 border-t border-[#e5e7eb] flex items-center justify-between gap-2">
              <button onclick="abrirInspecaoFiltros('${encodeURIComponent(rel)}', '${encodeURIComponent(pasta)}')" class="dw-btn px-3 py-1.5 text-[13px] text-[#111827] bg-[#f8fafc] hover:bg-[#eef2f6] border border-[#d6dde6] rounded font-medium">
                Inspecionar
              </button>
              <button onclick="abrirModalExportar('${encodeURIComponent(rel)}', '${encodeURIComponent(pasta)}')" class="dw-btn px-3.5 py-1.5 text-[13px] font-semibold text-white bg-[#0f2d52] hover:bg-[#174073] rounded">
                Extrair
              </button>
            </div>
          `;
          grid.appendChild(card);
        });
      });

      document.getElementById('contadorRelatoriosAtivos').textContent = `${total} relatórios`;

      if (total === 0) {
        grid.innerHTML = '<div class="col-span-full py-12 text-center text-[#4b5563] text-[13px] bg-white rounded-md border border-[#d6dde6]">Nenhum relatório encontrado para o critério selecionado.</div>';
      }
    }

    // ----------------------------------------------------
    // Modal de Filtros / Inspeção Detalhada
    // ----------------------------------------------------
    async function abrirInspecaoFiltros(relEncoded, pastaEncoded) {
      const rel = decodeURIComponent(relEncoded);
      const pasta = decodeURIComponent(pastaEncoded);
      
      document.getElementById('modalFiltrosNome').textContent = rel;
      document.getElementById('modalFiltrosPasta').textContent = `Pasta: ${pasta}`;
      document.getElementById('filtrosLoading').classList.remove('hidden');
      const container = document.getElementById('filtrosConteudo');
      container.classList.add('hidden');
      container.innerHTML = '';
      document.getElementById('modalFiltros').classList.remove('hidden');

      // Sempre busca a última versão dos filtros ao vivo no servidor do SINESP DW
      try {
        const resp = await fetch('/api/filtros/inspecionar', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ nome_relatorio: rel, pasta: pasta })
        });
        const infoAoVivo = await resp.json();
        if (infoAoVivo && infoAoVivo.filtros) {
          catalogoFiltros[rel] = infoAoVivo;
        }
      } catch (e) {
        console.warn('[FRONTEND] Usando cache local de filtros:', e);
      }

      document.getElementById('filtrosLoading').classList.add('hidden');
      container.classList.remove('hidden');

      const info = catalogoFiltros[rel] || {};
      const filtros = info.filtros || [];
      const detModal = (catalogoDetalhes[pasta] && catalogoDetalhes[pasta][rel]) || {};
      const origemModal = info.origem || detModal.origem || pasta;
      const modModal = info.modificado_em || detModal.modificado_em || '';
      const propModal = info.proprietario || detModal.proprietario || '';

      document.getElementById('modalFiltrosPasta').textContent =
        `Origem: ${origemModal}${propModal ? ` (${propModal})` : ''}` +
        (modModal ? ` · Última modificação: ${modModal}` : '');
      document.getElementById('filtrosFonte').textContent = `Fonte: ${info.fonte || 'catálogo de filtros mapeados'}`;

      if (filtros.length === 0) {
        container.innerHTML = `
          <div class="p-4 bg-[#f8fafc] border border-[#d6dde6] rounded text-center space-y-1.5">
            <p class="text-[13px] text-[#111827] font-medium">Este cubo não requer campos restritivos de filtro no MicroStrategy.</p>
            <p class="text-[13px] text-[#4b5563]">Ele exporta a totalidade de dados do cubo diretamente.</p>
          </div>
        `;
      } else {
        const resumo = document.createElement('div');
        resumo.className = 'p-3 bg-[#f8fafc] border border-[#d6dde6] rounded flex items-center justify-between text-[13px] text-[#0f2d52]';
        resumo.innerHTML = `<span><strong>${filtros.length}</strong> filtros configuráveis mapeados para este relatório</span>`;
        container.appendChild(resumo);

        filtros.forEach(f => {
          const item = document.createElement('div');
          item.className = 'p-3 bg-[#f8fafc] border border-[#d6dde6] rounded space-y-1.5';

          let tipoTexto = 'Geral';
          if (f.tipo === 'intervalo_data') tipoTexto = 'Intervalo de data';
          else if (f.tipo === 'selecao_ano') tipoTexto = 'Ano';
          else if (f.tipo === 'selecao_mes') tipoTexto = 'Mês';
          else if (f.tipo === 'selecao_uf') tipoTexto = 'UF / Estado';

          let padraoHtml = '';
          if (f.valores_padrao) {
            if (f.tipo === 'intervalo_data') {
              const de = f.valores_padrao.de || 'Padrão do cubo';
              const para = f.valores_padrao.para || 'Padrão do cubo';
              padraoHtml = `<p class="text-[13px] text-[#4b5563]">Padrão: <span class="text-[#111827]">De ${de} até ${para}</span></p>`;
            } else if (Array.isArray(f.valores_padrao) && f.valores_padrao.length > 0) {
              padraoHtml = `<div class="text-[13px] text-[#4b5563]">Padrão selecionado: <span class="text-[#111827] font-medium">${f.valores_padrao.join(', ')}</span></div>`;
            }
          }

          item.innerHTML = `
            <div class="flex items-center justify-between gap-2">
              <span class="text-[13px] font-bold text-[#111827]">${f.filtro}</span>
              <span class="text-[13px] text-[#4b5563] font-medium">${tipoTexto}</span>
            </div>
            ${padraoHtml}
          `;
          container.appendChild(item);
        });
      }
    }

    function fecharModalFiltros() {
      document.getElementById('modalFiltros').classList.add('hidden');
    }

    function irParaExportacaoDireto() {
      const nome = document.getElementById('modalFiltrosNome').textContent;
      const pasta = document.getElementById('modalFiltrosPasta').textContent.replace('Pasta: ', '').trim();
      fecharModalFiltros();
      abrirModalExportar(encodeURIComponent(nome), encodeURIComponent(pasta));
    }

    async function abrirModalExportar(relEncoded, pastaEncoded) {
      const rel = decodeURIComponent(relEncoded);
      const pasta = decodeURIComponent(pastaEncoded);
      
      document.getElementById('expInputNome').value = rel;
      document.getElementById('expInputPasta').value = pasta;
      document.getElementById('modalExpNomeRelatorio').textContent = rel;
      document.getElementById('modalExpPasta').textContent = `Pasta: ${pasta}`;
      
      // Reseta formato para o selecionado e status
      selecionarFormato(formatoSelecionado);
      document.getElementById('expStatusBox').classList.add('hidden');
      document.getElementById('btnConfirmarExportar').disabled = false;
      document.getElementById('btnConfirmarExportar').classList.remove('opacity-50');
      document.getElementById('modalExportar').classList.remove('hidden');

      // Renderiza imediatamente o que houver em memória e em seguida sincroniza a última versão do relatório ao vivo no DW
      renderizarCamposDinamicosExportar(rel);
      try {
        const resp = await fetch('/api/filtros/inspecionar', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ nome_relatorio: rel, pasta: pasta })
        });
        const infoAoVivo = await resp.json();
        if (infoAoVivo && infoAoVivo.filtros) {
          catalogoFiltros[rel] = infoAoVivo;
          renderizarCamposDinamicosExportar(rel);
        }
      } catch (e) {
        console.warn('[FRONTEND] Não foi possível sincronizar filtros ao vivo no DW:', e);
      }
    }

    function renderizarCamposDinamicosExportar(rel) {
      const info = catalogoFiltros[rel] || {};
      const filtros = info.filtros || [];
      const container = document.getElementById('containerFiltrosDinamicos');
      container.innerHTML = '';

      const normStr = (s) => (s || '').toString().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim();

      const temDataReg = filtros.some(f => {
        const fn = normStr(f.filtro);
        return fn.includes('data registro') || fn.includes('registro (bo)') || fn.includes('data de registro');
      });
      const temDataFato = filtros.some(f => {
        const fn = normStr(f.filtro);
        return fn.includes('data inicio fato') || fn.includes('data fato') || fn.includes('fato inicio');
      });
      const filtroAno = filtros.find(f => {
        const fn = normStr(f.filtro);
        return fn.includes('ano') || f.tipo === 'selecao_ano';
      });
      const filtroMes = filtros.find(f => {
        const fn = normStr(f.filtro);
        return fn.includes('mes') || f.tipo === 'selecao_mes';
      });
      const filtroUf = filtros.find(f => {
        const fn = normStr(f.filtro);
        return fn.includes('uf') || fn.includes('estado') || f.tipo === 'selecao_uf';
      });

      // Se tiver qualquer filtro de data, adiciona atalhos de período
      if (temDataReg || temDataFato || filtroAno) {
        const atalhosDiv = document.createElement('div');
        atalhosDiv.innerHTML = `
          <div class="flex items-center justify-between mb-1.5">
            <label class="block text-[13px] font-semibold text-[#111827]">Atalhos de período</label>
            <span class="text-[13px] text-[#4b5563]">Sincroniza datas e ano</span>
          </div>
          <div class="grid grid-cols-5 gap-1.5">
            <button type="button" onclick="setPeriodo('ano2026')" class="dw-btn px-2 py-1.5 bg-[#f8fafc] hover:bg-[#eef2f6] text-[#0f2d52] text-[13px] font-semibold rounded border border-[#d6dde6] text-center">2026</button>
            <button type="button" onclick="setPeriodo('mes_atual')" class="dw-btn px-2 py-1.5 bg-[#f8fafc] hover:bg-[#eef2f6] text-[#111827] text-[13px] font-medium rounded border border-[#d6dde6] text-center">Mês atual</button>
            <button type="button" onclick="setPeriodo('ultimos7')" class="dw-btn px-2 py-1.5 bg-[#f8fafc] hover:bg-[#eef2f6] text-[#111827] text-[13px] font-medium rounded border border-[#d6dde6] text-center">7 dias</button>
            <button type="button" onclick="setPeriodo('ontem')" class="dw-btn px-2 py-1.5 bg-[#f8fafc] hover:bg-[#eef2f6] text-[#111827] text-[13px] font-medium rounded border border-[#d6dde6] text-center">Ontem</button>
            <button type="button" onclick="setPeriodo('padrao_cubo')" class="dw-btn px-2 py-1.5 bg-[#f8fafc] hover:bg-[#eef2f6] text-[#0f2d52] text-[13px] font-medium rounded border border-[#d6dde6] text-center">Padrão</button>
          </div>
        `;
        container.appendChild(atalhosDiv);
      }

      // Bloco Data Registro
      let regIniVal = '';
      let regFimVal = '';
      const fDataRegObj = filtros.find(f => {
        const fn = normStr(f.filtro);
        return fn.includes('data registro') || fn.includes('registro (bo)') || fn.includes('data de registro');
      });
      if (fDataRegObj && fDataRegObj.valores_padrao) {
        if (typeof fDataRegObj.valores_padrao === 'object' && !Array.isArray(fDataRegObj.valores_padrao)) {
          if (fDataRegObj.valores_padrao.de && fDataRegObj.valores_padrao.de !== 'Para:') regIniVal = fDataRegObj.valores_padrao.de;
          if (fDataRegObj.valores_padrao.para) regFimVal = fDataRegObj.valores_padrao.para;
        }
      }

      if (temDataReg) {
        const regDiv = document.createElement('div');
        regDiv.className = 'p-3 bg-[#f8fafc] rounded border border-[#d6dde6] space-y-2';
        regDiv.innerHTML = `
          <div class="flex items-center justify-between">
            <span class="text-[13px] font-bold text-[#111827]">Data de registro (BO)</span>
            <span class="text-[13px] text-[#4b5563]">Filtro MicroStrategy</span>
          </div>
          <div class="grid grid-cols-2 gap-3">
            <div>
              <label class="block text-[13px] font-medium text-[#4b5563] mb-0.5">De</label>
              <input type="text" id="expDataRegInicio" value="${regIniVal}" data-valor-original="${regIniVal}" oninput="onDataAnyChange()" placeholder="Ex: 01/09/2026" class="w-full bg-white border border-[#d6dde6] rounded px-2.5 py-1.5 text-sm text-[#111827] placeholder:text-[#6b7280] focus:border-[#0f2d52] outline-none">
            </div>
            <div>
              <label class="block text-[13px] font-medium text-[#4b5563] mb-0.5">Para</label>
              <input type="text" id="expDataRegFim" value="${regFimVal}" data-valor-original="${regFimVal}" oninput="onDataAnyChange()" placeholder="Ex: 30/09/2026" class="w-full bg-white border border-[#d6dde6] rounded px-2.5 py-1.5 text-sm text-[#111827] placeholder:text-[#6b7280] focus:border-[#0f2d52] outline-none">
            </div>
          </div>
        `;
        container.appendChild(regDiv);
      }

      // Bloco Data do Fato
      let fatoIniVal = '';
      let fatoFimVal = '';
      const fDataFatoObj = filtros.find(f => {
        const fn = normStr(f.filtro);
        return fn.includes('data inicio fato') || fn.includes('data fato') || fn.includes('fato inicio');
      });
      if (fDataFatoObj && fDataFatoObj.valores_padrao) {
        if (typeof fDataFatoObj.valores_padrao === 'object' && !Array.isArray(fDataFatoObj.valores_padrao)) {
          if (fDataFatoObj.valores_padrao.de && fDataFatoObj.valores_padrao.de !== 'Para:') fatoIniVal = fDataFatoObj.valores_padrao.de;
          if (fDataFatoObj.valores_padrao.para) fatoFimVal = fDataFatoObj.valores_padrao.para;
        }
      }

      if (temDataFato) {
        if (temDataReg) {
          const espelharDiv = document.createElement('div');
          espelharDiv.innerHTML = `
            <label class="flex items-center gap-2 cursor-pointer text-xs text-slate-700">
              <input type="checkbox" id="checkEspelharDatas" checked onchange="toggleEspelhar()" class="rounded border-slate-300 text-sky-600 focus:ring-sky-500">
              <span>Usar as mesmas datas para o <b>Período do Fato (Ocorrência)</b></span>
            </label>
          `;
          container.appendChild(espelharDiv);
        }

        const fatoDiv = document.createElement('div');
        fatoDiv.id = 'blocoDataFato';
        fatoDiv.className = 'p-3 bg-[#f8fafc] rounded border border-[#d6dde6] space-y-2';
        fatoDiv.innerHTML = `
          <div class="flex items-center justify-between">
            <span class="text-[13px] font-bold text-[#111827]">Data do fato (ocorrência)</span>
            <span class="text-[13px] text-[#4b5563]">Filtro MicroStrategy</span>
          </div>
          <div class="grid grid-cols-2 gap-3">
            <div>
              <label class="block text-[13px] font-medium text-[#4b5563] mb-0.5">De</label>
              <input type="text" id="expDataFatoInicio" value="${fatoIniVal}" data-valor-original="${fatoIniVal}" oninput="onDataAnyChange()" placeholder="Ex: 01/09/2026" class="w-full bg-white border border-[#d6dde6] rounded px-2.5 py-1.5 text-sm text-[#111827] placeholder:text-[#6b7280] focus:border-[#0f2d52] outline-none">
            </div>
            <div>
              <label class="block text-[13px] font-medium text-[#4b5563] mb-0.5">Para</label>
              <input type="text" id="expDataFatoFim" value="${fatoFimVal}" data-valor-original="${fatoFimVal}" oninput="onDataAnyChange()" placeholder="Ex: 30/09/2026" class="w-full bg-white border border-[#d6dde6] rounded px-2.5 py-1.5 text-sm text-[#111827] placeholder:text-[#6b7280] focus:border-[#0f2d52] outline-none">
            </div>
          </div>
        `;
        container.appendChild(fatoDiv);
      }

      // Bloco Ano, Mês e UF
      // REGRA CRÍTICA: Se o cubo não tem ano fixo definido (valores_padrao vazio ou Todos), vem como 'TODOS'
      // para NUNCA criar conflito com o intervalo de datas salvo no cubo!
      let anoPadrao = 'TODOS';
      if (filtroAno && Array.isArray(filtroAno.valores_padrao) && filtroAno.valores_padrao.length > 0) {
        anoPadrao = filtroAno.valores_padrao.join(', ');
      } else if (filtroAno && filtroAno.valores_padrao && typeof filtroAno.valores_padrao === 'string' && filtroAno.valores_padrao.trim() && filtroAno.valores_padrao !== '[]') {
        anoPadrao = filtroAno.valores_padrao.trim();
      }

      const ufPadrao = (filtroUf && Array.isArray(filtroUf.valores_padrao) && filtroUf.valores_padrao.length > 0)
        ? filtroUf.valores_padrao[0]
        : (filtroUf && filtroUf.valores_padrao ? String(filtroUf.valores_padrao) : 'Amazonas');

      let mesPadrao = 'TODOS';
      if (filtroMes && filtroMes.valores_padrao) {
        if (Array.isArray(filtroMes.valores_padrao) && filtroMes.valores_padrao.length > 0) {
          mesPadrao = filtroMes.valores_padrao.join(', ');
        } else if (typeof filtroMes.valores_padrao === 'string' && filtroMes.valores_padrao.trim()) {
          mesPadrao = filtroMes.valores_padrao.trim();
        }
      }

      const gridDiv = document.createElement('div');
      gridDiv.className = 'grid grid-cols-2 gap-3';
      
      let gridHtml = '';
      if (filtroAno || !filtros.length) {
        gridHtml += `
          <div>
            <div class="flex items-center justify-between mb-1">
              <label class="block text-[13px] font-semibold text-[#4b5563]">${filtroAno ? filtroAno.filtro : 'Ano início fato'}</label>
              <span class="text-[13px] text-[#4b5563]">Salvo: ${anoPadrao}</span>
            </div>
            <input type="text" id="expAno" value="${anoPadrao}" data-valor-original="${anoPadrao}" placeholder="Ex: 2026 ou TODOS" class="w-full bg-white border border-[#d6dde6] rounded px-3 py-1.5 text-sm text-[#111827] placeholder:text-[#6b7280] focus:border-[#0f2d52] outline-none">
          </div>
        `;
      }
      if (filtroUf || !filtros.length) {
        gridHtml += `
          <div>
            <div class="flex items-center justify-between mb-1">
              <label class="block text-[13px] font-semibold text-[#4b5563]">UF (Estado)</label>
              <span class="text-[13px] text-[#4b5563]">Salvo: ${ufPadrao}</span>
            </div>
            <input type="text" id="expUf" value="${ufPadrao}" data-valor-original="${ufPadrao}" placeholder="Ex: Amazonas ou AM" class="w-full bg-white border border-[#d6dde6] rounded px-3 py-1.5 text-sm text-[#111827] placeholder:text-[#6b7280] focus:border-[#0f2d52] outline-none">
          </div>
        `;
      }
      gridDiv.innerHTML = gridHtml;
      container.appendChild(gridDiv);

      if (filtroMes) {
        const mesesPadraoFixos = ['JAN','FEV','MAR','ABR','MAI','JUN','JUL','AGO','SET','OUT','NOV','DEZ'];
        const mesCard = document.createElement('div');
        mesCard.className = 'p-3 bg-[#f8fafc] rounded border border-[#d6dde6] space-y-2.5';
        mesCard.innerHTML = `
          <div class="flex items-center justify-between">
            <div class="flex items-center gap-2">
              <span class="text-[13px] font-bold text-[#111827]">Mês início fato</span>
              <span id="expMesResumoBadge" class="text-[13px] font-semibold text-[#0f2d52]">Todos os meses (12)</span>
            </div>
            <span class="text-[13px] text-[#4b5563]">Salvo: ${mesPadrao}</span>
          </div>

          <div class="flex flex-wrap items-center gap-1.5 text-[13px]">
            <button type="button" onclick="setMesesPredefinidos('TODOS')" class="dw-btn px-2 py-1 bg-white hover:bg-[#eef2f6] border border-[#d6dde6] rounded font-medium text-[#111827]">Todos (12M)</button>
            <button type="button" onclick="setMesesPredefinidos('1SEM')" class="dw-btn px-2 py-1 bg-white hover:bg-[#eef2f6] border border-[#d6dde6] rounded font-medium text-[#111827]">1º Sem</button>
            <button type="button" onclick="setMesesPredefinidos('2SEM')" class="dw-btn px-2 py-1 bg-white hover:bg-[#eef2f6] border border-[#d6dde6] rounded font-medium text-[#111827]">2º Sem</button>
            <button type="button" onclick="setMesesPredefinidos('Q1')" class="dw-btn px-2 py-1 bg-white hover:bg-[#eef2f6] border border-[#d6dde6] rounded font-medium text-[#4b5563]">1º Tri</button>
            <button type="button" onclick="setMesesPredefinidos('Q2')" class="dw-btn px-2 py-1 bg-white hover:bg-[#eef2f6] border border-[#d6dde6] rounded font-medium text-[#4b5563]">2º Tri</button>
            <button type="button" onclick="setMesesPredefinidos('Q3')" class="dw-btn px-2 py-1 bg-white hover:bg-[#eef2f6] border border-[#d6dde6] rounded font-medium text-[#4b5563]">3º Tri</button>
            <button type="button" onclick="setMesesPredefinidos('Q4')" class="dw-btn px-2 py-1 bg-white hover:bg-[#eef2f6] border border-[#d6dde6] rounded font-medium text-[#4b5563]">4º Tri</button>
            <button type="button" onclick="setMesesPredefinidos('LIMPAR')" class="dw-btn px-2 py-1 bg-white hover:bg-[#fef2f2] text-[#b91c1c] border border-[#d6dde6] rounded font-medium ml-auto">Limpar</button>
          </div>

          <div id="gridMesesSeletores" class="grid grid-cols-6 sm:grid-cols-12 gap-1">
            ${mesesPadraoFixos.map(m => `
              <button type="button" data-mes-sigla="${m}" onclick="toggleMesSeletor('${m}')"
                class="btn-mes-seletor dw-btn py-1.5 text-center text-[13px] font-semibold rounded border">
                ${m}
              </button>
            `).join('')}
          </div>

          <input type="hidden" id="expMes" value="${mesPadrao}" data-valor-original="${mesPadrao}">
          <div class="flex items-center justify-between text-[13px] text-[#4b5563]">
            <span>Clique nos meses para ativar/desativar</span>
            <span id="expMesListaTexto" class="font-medium text-[#111827]"></span>
          </div>
        `;
        container.appendChild(mesCard);
        setTimeout(() => inicializarSelecaoMeses(mesPadrao), 10);
      }

      // Bloco com TODOS os outros filtros específicos do cubo (ex: Grupo Natureza, Grupo Objeto, Ind Tentativa, etc.)
      const outrosFiltros = filtros.filter(f => {
        const fn = normStr(f.filtro);
        const t = f.tipo || '';
        const ehDataReg = fn.includes('data registro') || fn.includes('registro (bo)') || fn.includes('data de registro');
        const ehDataFato = fn.includes('data inicio fato') || fn.includes('data fato') || fn.includes('fato inicio');
        const ehAno = fn.includes('ano') || t === 'selecao_ano';
        const ehMes = fn.includes('mes') || t === 'selecao_mes';
        const ehUf = fn.includes('uf') || fn.includes('estado') || t === 'selecao_uf';
        return !ehDataReg && !ehDataFato && !ehAno && !ehMes && !ehUf;
      });

      if (outrosFiltros.length > 0) {
        const outrosCard = document.createElement('div');
        outrosCard.className = 'space-y-3 pt-3 border-t border-slate-200';
        outrosCard.innerHTML = `
          <div class="flex items-center justify-between">
            <label class="block text-xs font-bold text-slate-800 uppercase tracking-wider flex items-center gap-1.5">
              <span>⚙️</span> Filtros Específicos do Relatório (${outrosFiltros.length})
            </label>
            <span class="text-[10px] text-slate-500">Separar por vírgula ou TODOS</span>
          </div>
        `;

        outrosFiltros.forEach(f => {
          let valPadrao = '';
          if (f.valores_padrao) {
            if (Array.isArray(f.valores_padrao)) {
              valPadrao = f.valores_padrao.join(', ');
            } else if (typeof f.valores_padrao === 'object') {
              valPadrao = f.valores_padrao.de ? `${f.valores_padrao.de} a ${f.valores_padrao.para}` : '';
            } else {
              valPadrao = String(f.valores_padrao);
            }
          }

          const valEscapado = valPadrao.replace(/"/g, '&quot;');
          const fDiv = document.createElement('div');
          fDiv.className = 'p-3 bg-slate-50 rounded-xl border border-slate-200 space-y-1.5';
          fDiv.innerHTML = `
            <div class="flex items-center justify-between">
              <label class="block text-xs font-bold text-slate-800 flex items-center gap-1.5">
                <span>📌</span> ${f.filtro}
              </label>
              <span class="text-[10px] px-2 py-0.5 rounded font-semibold bg-indigo-50 text-indigo-700 border border-indigo-200">
                ${f.tipo === 'selecao_multipla' ? 'Seleção Múltipla' : 'Filtro Cubo'}
              </span>
            </div>
            <input type="text" data-filtro-campo="${f.filtro}" data-valor-original="${valEscapado}" value="${valEscapado}" placeholder="Ex: ${valEscapado || 'TODOS'}" class="w-full bg-white border border-slate-300 rounded-lg px-3 py-1.5 text-xs text-slate-800 placeholder:text-slate-400 focus:ring-2 focus:ring-sky-500 outline-none">
            <div class="flex items-center justify-between text-[10px] text-slate-500 pt-0.5">
              <span class="truncate max-w-[260px]">Salvo no Cubo: <span class="font-mono text-slate-700 font-semibold">${valPadrao || 'Todos'}</span></span>
              <button type="button" onclick="this.parentElement.previousElementSibling.value='TODOS'" class="text-sky-600 hover:text-sky-800 font-semibold hover:underline">
                Selecionar TODOS
              </button>
            </div>
          `;
          outrosCard.appendChild(fDiv);
        });

        container.appendChild(outrosCard);
      }
    }

    let currentAbortController = null;
    let downloadStatusInterval = null;
    let downloadStartTime = null;
    let downloadEmAndamento = false;

    function fecharModalExportar() {
      if (downloadEmAndamento) {
        cancelarOuFecharExportar();
        return;
      }
      document.getElementById('modalExportar').classList.add('hidden');
    }

    async function cancelarOuFecharExportar() {
      if (downloadEmAndamento) {
        if (!confirm('Deseja interromper a exportação em andamento? O navegador será fechado e o sistema liberado imediatamente.')) {
          return;
        }
        const btnCancel = document.getElementById('btnCancelarExportar');
        btnCancel.disabled = true;
        btnCancel.innerHTML = '<span>⏳</span> Interrompendo...';

        try {
          if (currentAbortController) {
            currentAbortController.abort();
          }
          await fetch('/api/cancelar-download', { method: 'POST' });
          showToast('Download cancelado imediatamente! Recursos liberados.', 'info');
        } catch (e) {
          console.error(e);
        } finally {
          finalizarFluxoDownload(false, 'Exportação cancelada pelo usuário. Sistema pronto.');
        }
      } else {
        document.getElementById('modalExportar').classList.add('hidden');
      }
    }

    function toggleEspelhar() {
      const espelhar = document.getElementById('checkEspelharDatas')?.checked;
      const bloco = document.getElementById('blocoDataFato');
      if (!bloco) return;
      if (espelhar) {
        bloco.classList.add('opacity-90');
        onDataAnyChange();
      } else {
        bloco.classList.remove('opacity-90');
      }
    }

    // -------------------------------------------------------------------------
    // Gerenciador Interativo de Seleção de Meses (Seleção Livre Multi-Mês)
    // -------------------------------------------------------------------------
    let mesesSelecionados = new Set();
    const MESES_SIGLAS_LISTA = ['JAN','FEV','MAR','ABR','MAI','JUN','JUL','AGO','SET','OUT','NOV','DEZ'];

    function validarEClamparDataStr(val) {
      if (!val) return val;
      const m = val.trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
      if (!m) return val;
      let dia = parseInt(m[1], 10);
      const mes = parseInt(m[2], 10);
      const ano = parseInt(m[3], 10);
      if (mes >= 1 && mes <= 12 && ano >= 1900 && ano <= 2100) {
        const ultimoDia = new Date(ano, mes, 0).getDate(); // Último dia real do mês (ex: 30 para Junho, 28/29 para Fev)
        if (dia > ultimoDia) dia = ultimoDia;
        if (dia < 1) dia = 1;
        return `${String(dia).padStart(2, '0')}/${String(mes).padStart(2, '0')}/${ano}`;
      }
      return val;
    }

    function inicializarSelecaoMeses(valorInicial) {
      mesesSelecionados.clear();
      const v = (valorInicial || 'TODOS').trim().toUpperCase();
      if (v === 'TODOS' || v === 'ALL' || v === '*' || !v) {
        MESES_SIGLAS_LISTA.forEach(m => mesesSelecionados.add(m));
      } else {
        v.split(',').map(s => s.trim().toUpperCase()).forEach(m => {
          if (MESES_SIGLAS_LISTA.includes(m)) mesesSelecionados.add(m);
        });
        if (mesesSelecionados.size === 0) {
          MESES_SIGLAS_LISTA.forEach(m => mesesSelecionados.add(m));
        }
      }
      atualizarVisualMeses(false);
    }

    function toggleMesSeletor(sigla) {
      const m = sigla.toUpperCase();
      if (mesesSelecionados.has(m)) {
        mesesSelecionados.delete(m);
      } else {
        mesesSelecionados.add(m);
      }
      atualizarVisualMeses(false);
    }

    function setMesesPredefinidos(modo) {
      mesesSelecionados.clear();
      if (modo === 'TODOS') {
        MESES_SIGLAS_LISTA.forEach(m => mesesSelecionados.add(m));
      } else if (modo === '1SEM') {
        ['JAN','FEV','MAR','ABR','MAI','JUN'].forEach(m => mesesSelecionados.add(m));
      } else if (modo === '2SEM') {
        ['JUL','AGO','SET','OUT','NOV','DEZ'].forEach(m => mesesSelecionados.add(m));
      } else if (modo === 'Q1') {
        ['JAN','FEV','MAR'].forEach(m => mesesSelecionados.add(m));
      } else if (modo === 'Q2') {
        ['ABR','MAI','JUN'].forEach(m => mesesSelecionados.add(m));
      } else if (modo === 'Q3') {
        ['JUL','AGO','SET'].forEach(m => mesesSelecionados.add(m));
      } else if (modo === 'Q4') {
        ['OUT','NOV','DEZ'].forEach(m => mesesSelecionados.add(m));
      } else if (modo === 'LIMPAR') {
        // esvazia
      }
      atualizarVisualMeses(false);
    }

    function atualizarVisualMeses(sincronizarDatas = false) {
      const inputHidden = document.getElementById('expMes');
      const badge = document.getElementById('expMesResumoBadge');
      const txtLista = document.getElementById('expMesListaTexto');

      document.querySelectorAll('.btn-mes-seletor').forEach(btn => {
        const m = btn.getAttribute('data-mes-sigla');
        if (mesesSelecionados.has(m)) {
          btn.className = 'btn-mes-seletor py-1.5 text-center text-xs font-bold rounded-lg border transition-all duration-150 active:scale-95 bg-sky-600 text-white border-sky-600 shadow-2xs';
        } else {
          btn.className = 'btn-mes-seletor py-1.5 text-center text-xs font-medium rounded-lg border transition-all duration-150 active:scale-95 bg-white text-slate-600 hover:bg-slate-100 border-slate-300';
        }
      });

      const total = mesesSelecionados.size;
      const listaOrdenada = MESES_SIGLAS_LISTA.filter(m => mesesSelecionados.has(m));

      if (total === 12) {
        if (inputHidden) inputHidden.value = 'TODOS';
        if (badge) {
          badge.textContent = 'Todos os Meses (12)';
          badge.className = 'px-2 py-0.5 rounded-full text-[10px] font-bold bg-emerald-100 text-emerald-800 border border-emerald-200';
        }
        if (txtLista) txtLista.textContent = 'JAN a DEZ (Ano Completo)';
      } else if (total === 0) {
        if (inputHidden) inputHidden.value = 'TODOS';
        if (badge) {
          badge.textContent = 'Nenhum mês marcado (usará TODOS)';
          badge.className = 'px-2 py-0.5 rounded-full text-[10px] font-bold bg-amber-100 text-amber-800 border border-amber-200';
        }
        if (txtLista) txtLista.textContent = 'Sem restrição de mês';
      } else {
        const valStr = listaOrdenada.join(', ');
        if (inputHidden) inputHidden.value = valStr;
        if (badge) {
          badge.textContent = `${total} ${total === 1 ? 'mês' : 'meses'} selecionado${total === 1 ? '' : 's'}`;
          badge.className = 'px-2 py-0.5 rounded-full text-[10px] font-bold bg-sky-100 text-sky-800 border border-sky-200';
        }
        if (txtLista) txtLista.textContent = valStr;
      }
      // Campos totalmente livres: o seletor de mês afeta estritamente o filtro de Mês Início Fato
    }

    function sincronizarDatasComMeses(listaOrdenada, anoForcado = null) {
      // Intencionalmente mantido sem ação: campos de data de registro permanecem livres
    }

    function onDataAnyChange() {
      let regIni = document.getElementById('expDataRegInicio')?.value || '';
      let regFim = document.getElementById('expDataRegFim')?.value || '';

      // Clampa dias que ultrapassem o limite do mês (ex: 31/06 -> 30/06)
      const regIniFmt = validarEClamparDataStr(regIni);
      const regFimFmt = validarEClamparDataStr(regFim);
      if (regIniFmt !== regIni) {
        const el = document.getElementById('expDataRegInicio');
        if (el) el.value = regIniFmt;
        regIni = regIniFmt;
      }
      if (regFimFmt !== regFim) {
        const el = document.getElementById('expDataRegFim');
        if (el) el.value = regFimFmt;
        regFim = regFimFmt;
      }

      const espelhar = document.getElementById('checkEspelharDatas')?.checked;
      if (espelhar) {
        const fatoIni = document.getElementById('expDataFatoInicio');
        const fatoFim = document.getElementById('expDataFatoFim');
        if (fatoIni) fatoIni.value = regIni;
        if (fatoFim) fatoFim.value = regFim;
      }

      let fatoIni = document.getElementById('expDataFatoInicio')?.value || '';
      let fatoFim = document.getElementById('expDataFatoFim')?.value || '';
      const fatoIniFmt = validarEClamparDataStr(fatoIni);
      const fatoFimFmt = validarEClamparDataStr(fatoFim);
      if (fatoIniFmt !== fatoIni) {
        const el = document.getElementById('expDataFatoInicio');
        if (el) el.value = fatoIniFmt;
        fatoIni = fatoIniFmt;
      }
      if (fatoFimFmt !== fatoFim) {
        const el = document.getElementById('expDataFatoFim');
        if (el) el.value = fatoFimFmt;
        fatoFim = fatoFimFmt;
      }
    }

    function onAnoChange(val) {
      // Campos livres: a digitação do ano de fato não sobrescreve as datas de registro
    }

    function setPeriodo(tipo) {
      const hoje = new Date();
      const formatar = (d) => String(d.getDate()).padStart(2, '0') + '/' + String(d.getMonth() + 1).padStart(2, '0') + '/' + d.getFullYear();

      if (tipo === 'padrao_cubo') {
        // Restaura exatamente os valores originais do cubo
        document.querySelectorAll('#containerFiltrosDinamicos input[data-valor-original], #containerFiltrosDinamicos select[data-valor-original]').forEach(el => {
          el.value = el.getAttribute('data-valor-original');
        });
        const elMesHidden = document.getElementById('expMes');
        if (elMesHidden) {
          inicializarSelecaoMeses(elMesHidden.getAttribute('data-valor-original') || 'TODOS');
        }
        showToast('Filtros restaurados para o padrão original do cubo no DW!', 'info');
        return;
      }

      let ini = '', fim = '', ano = '';
      if (tipo === 'ano2026') {
        ini = '01/01/2026';
        fim = formatar(hoje);
        ano = '2026';
        if (typeof setMesesPredefinidos === 'function') setMesesPredefinidos('TODOS');
      } else if (tipo === 'ontem') {
        const ontem = new Date(hoje);
        ontem.setDate(hoje.getDate() - 1);
        ini = formatar(ontem);
        fim = formatar(ontem);
        ano = ontem.getFullYear().toString();
      } else if (tipo === 'ultimos7') {
        const seteDias = new Date(hoje);
        seteDias.setDate(hoje.getDate() - 7);
        ini = formatar(seteDias);
        fim = formatar(hoje);
        ano = hoje.getFullYear().toString();
      } else if (tipo === 'mes_atual') {
        const primeiroDia = new Date(hoje.getFullYear(), hoje.getMonth(), 1);
        ini = formatar(primeiroDia);
        fim = formatar(hoje);
        ano = hoje.getFullYear().toString();
        const mSigla = MESES_SIGLAS_LISTA[hoje.getMonth()];
        if (typeof mesesSelecionados !== 'undefined') {
          mesesSelecionados.clear();
          mesesSelecionados.add(mSigla);
          atualizarVisualMeses(false);
        }
      }

      const inputRegIni = document.getElementById('expDataRegInicio');
      const inputRegFim = document.getElementById('expDataRegFim');
      const inputFatoIni = document.getElementById('expDataFatoInicio');
      const inputFatoFim = document.getElementById('expDataFatoFim');
      const inputAno = document.getElementById('expAno');

      if (inputRegIni) inputRegIni.value = ini;
      if (inputRegFim) inputRegFim.value = fim;
      if (inputFatoIni) inputFatoIni.value = ini;
      if (inputFatoFim) inputFatoFim.value = fim;
      if (inputAno) inputAno.value = ano;

      onDataAnyChange();
    }

    async function consultarStatusDownload() {
      if (!downloadEmAndamento) return;
      try {
        const res = await fetch('/api/download/status');
        const st = await res.json();
        if (!downloadEmAndamento) return;
        const decorrido = Math.floor((Date.now() - downloadStartTime) / 1000);
        document.getElementById('expStatusTimer').textContent = `⏱️ ${decorrido}s`;
        
        const pct = st.porcentagem || 5;
        document.getElementById('expProgressBar').style.width = `${pct}%`;
        document.getElementById('expStatusPct').textContent = `${pct}%`;
        if (st.etapa) {
          document.getElementById('expStatusMsg').textContent = st.etapa;
        }
      } catch (e) {
        // silencioso
      }
    }

    function finalizarFluxoDownload(sucesso, msg) {
      downloadEmAndamento = false;
      if (downloadStatusInterval) {
        clearInterval(downloadStatusInterval);
        downloadStatusInterval = null;
      }

      const btnConfirm = document.getElementById('btnConfirmarExportar');
      const btnCancel = document.getElementById('btnCancelarExportar');
      btnConfirm.disabled = false;
      btnConfirm.classList.remove('opacity-50');

      btnCancel.className = 'px-4 py-2 bg-white hover:bg-slate-100 text-slate-700 text-xs font-medium rounded-lg border border-slate-300 transition';
      btnCancel.disabled = false;
      btnCancel.innerHTML = 'Fechar';

      const statusTit = document.getElementById('expStatusTituloTexto');
      const statusMsg = document.getElementById('expStatusMsg');
      const pbar = document.getElementById('expProgressBar');

      if (sucesso) {
        pbar.style.width = '100%';
        pbar.className = 'bg-emerald-500 h-2 rounded-full transition-all duration-300';
        statusTit.innerHTML = '<span class="text-emerald-700 font-bold">Download Concluído com Sucesso!</span>';
        statusMsg.innerHTML = msg;
      } else {
        pbar.className = 'bg-rose-500 h-2 rounded-full transition-all duration-300';
        statusTit.innerHTML = '<span class="text-rose-700 font-bold">Interrompido / Erro</span>';
        statusMsg.innerHTML = msg;
      }
    }

    async function executarDownload(e) {
      e.preventDefault();
      
      const nome = document.getElementById('expInputNome').value;
      const pasta = document.getElementById('expInputPasta').value;
      const dataRegInicio = document.getElementById('expDataRegInicio')?.value.trim() || '';
      const dataRegFim = document.getElementById('expDataRegFim')?.value.trim() || '';
      const dataFatoInicio = document.getElementById('expDataFatoInicio')?.value.trim() || '';
      const dataFatoFim = document.getElementById('expDataFatoFim')?.value.trim() || '';
      const ano = document.getElementById('expAno')?.value.trim() || '';
      const mes = document.getElementById('expMes')?.value.trim() || '';
      const uf = document.getElementById('expUf')?.value.trim() || '';

      // Coleta TODOS os filtros dinâmicos adicionais renderizados no modal
      const filtrosCustomizados = {};
      document.querySelectorAll('#containerFiltrosDinamicos [data-filtro-campo]').forEach(inp => {
        const campo = inp.getAttribute('data-filtro-campo');
        const val = inp.value.trim();
        if (val) {
          filtrosCustomizados[campo] = val;
        }
      });

      downloadEmAndamento = true;
      currentAbortController = new AbortController();
      downloadStartTime = Date.now();

      const btnConfirm = document.getElementById('btnConfirmarExportar');
      const btnCancel = document.getElementById('btnCancelarExportar');
      btnConfirm.disabled = true;
      btnConfirm.classList.add('opacity-50');

      btnCancel.className = 'px-4 py-2 bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-300 text-xs font-bold rounded-lg transition flex items-center gap-1.5 shadow-2xs';
      btnCancel.innerHTML = '<span>⏹️</span> Cancelar Download';

      const statusBox = document.getElementById('expStatusBox');
      const statusTit = document.getElementById('expStatusTituloTexto');
      const statusMsg = document.getElementById('expStatusMsg');
      const pbar = document.getElementById('expProgressBar');
      statusBox.classList.remove('hidden');
      pbar.className = 'bg-sky-600 h-2 rounded-full transition-all duration-300';
      pbar.style.width = '10%';
      document.getElementById('expStatusPct').textContent = '10%';
      document.getElementById('expStatusTimer').textContent = '⏱️ 0s';
      statusTit.textContent = 'Robô em Execução...';
      statusMsg.textContent = `Iniciando automação SINESP DW para ${formatoSelecionado.toUpperCase()}...`;

      downloadStatusInterval = setInterval(consultarStatusDownload, 600);

      try {
        const res = await fetch('/api/download', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          signal: currentAbortController.signal,
          body: JSON.stringify({
            nome_relatorio: nome,
            pasta: pasta,
            data_registro_inicio: dataRegInicio || null,
            data_registro_fim: dataRegFim || null,
            data_fato_inicio: dataFatoInicio || null,
            data_fato_fim: dataFatoFim || null,
            ano: ano || null,
            mes: mes || null,
            uf: uf || null,
            filtros_customizados: filtrosCustomizados,
            formato: formatoSelecionado
          })
        });

        const data = await res.json();

        if (data.ok) {
          const ehVazio = data.total_linhas_dados === 0 || (data.aviso_dados && data.aviso_dados.includes('exclui todos os dados'));
          if (ehVazio) {
            finalizarFluxoDownload(false, `
              <div class="space-y-1 text-xs text-amber-800">
                <p class="font-bold text-amber-900">⚠️ Nenhum registro encontrado para estes filtros no DW.</p>
                <p>Não há ocorrências registradas para o período ou filtros selecionados na base do SINESP.</p>
                <p class="text-[11px] text-slate-600 mt-1">💡 Ajuste o intervalo de datas, ano ou mês informado e tente novamente.</p>
              </div>
            `);
            showToast('Nenhum dado retornado para o período selecionado.', 'warning');
          } else {
            const infoLinhas = (typeof data.total_linhas_dados === 'number')
              ? ` • <span class="text-emerald-700 font-bold">${data.total_linhas_dados} registros exportados</span>`
              : '';
            finalizarFluxoDownload(true, `Salvo em downloads/: <span class="text-slate-900 font-mono font-bold">${data.arquivo}</span> (${(data.bytes / 1024).toFixed(1)} KB)${infoLinhas}`);
            showToast(`Arquivo ${formatoSelecionado.toUpperCase()} baixado com sucesso (${data.total_linhas_dados || ''} registros)!`, 'success');
            // Dispara download automático diretamente no navegador do usuário
            const nomeArquivo = data.nome_arquivo || data.arquivo.replace(/^.*[\\\/]/, '');
            const link = document.createElement('a');
            link.href = `/download-file/${encodeURIComponent(nomeArquivo)}`;
            link.download = nomeArquivo;
            document.body.appendChild(link);
            link.click();
            document.body.removeChild(link);
          }
          await carregarDownloads();
        } else {
          finalizarFluxoDownload(false, data.erro || 'Falha ao processar o relatório no SINESP DW.');
          showToast(data.erro || 'Falha no download.', 'error');
        }
      } catch (err) {
        if (err.name === 'AbortError') {
          finalizarFluxoDownload(false, 'Exportação interrompida pelo usuário.');
        } else {
          finalizarFluxoDownload(false, 'Erro de conexão: ' + err.message);
          showToast('Erro de requisição: ' + err.message, 'error');
        }
      }
    }

    // ----------------------------------------------------
    // Agendamentos Automáticos
    // ----------------------------------------------------
    async function carregarAgendamentos() {
      try {
        const res = await fetch('/api/agendamentos');
        agendamentos = await res.json();
        document.getElementById('badgeAgendamentos').textContent = agendamentos.length;

        const tbody = document.getElementById('tabelaAgendamentos');
        tbody.innerHTML = '';

        if (agendamentos.length === 0) {
          tbody.innerHTML = '<tr><td colspan="6" class="py-8 text-center text-slate-400">Nenhum agendamento cadastrado.</td></tr>';
          return;
        }

        agendamentos.forEach(a => {
          const tr = document.createElement('tr');
          tr.className = 'hover:bg-[#f8fafc]';
          tr.innerHTML = `
            <td class="py-3 px-4 font-bold text-[#111827]">${a.id}</td>
            <td class="py-3 px-4">
              <div class="font-semibold text-[#111827]">${a.relatorio}</div>
              <div class="text-[13px] text-[#4b5563]">${a.pasta || 'Raiz'}</div>
            </td>
            <td class="py-3 px-4 text-[#4b5563] font-medium">${a.frequencia}</td>
            <td class="py-3 px-4 font-semibold text-[#111827]">${a.hora}</td>
            <td class="py-3 px-4 font-medium ${a.agendado_no_windows ? 'text-[#166534]' : 'text-[#b45309]'}">
              ${a.agendado_no_windows ? 'Ativo (Task Scheduler)' : 'Apenas local'}
            </td>
            <td class="py-3 px-4 text-right">
              <button onclick="removerAgendamento('${a.id}')" class="dw-btn px-2.5 py-1 text-[#b91c1c] hover:underline text-[13px] font-semibold">
                Excluir
              </button>
            </td>
          `;
          tbody.appendChild(tr);
        });
      } catch (e) {
        console.error(e);
      }
    }

    function preencherSelectRelatoriosAgendamento() {
      const select = document.getElementById('agendRelatorio');
      select.innerHTML = '';
      Object.entries(catalogo).forEach(([pasta, rels]) => {
        const optgroup = document.createElement('optgroup');
        optgroup.label = pasta;
        rels.forEach(r => {
          const opt = document.createElement('option');
          opt.value = JSON.stringify({ relatorio: r, pasta: pasta });
          opt.textContent = r;
          optgroup.appendChild(opt);
        });
        select.appendChild(optgroup);
      });
    }

    function abrirModalAgendamento() {
      document.getElementById('modalAgendamento').classList.remove('hidden');
    }

    function fecharModalAgendamento() {
      document.getElementById('modalAgendamento').classList.add('hidden');
    }

    async function criarAgendamento(e) {
      e.preventDefault();
      const id = document.getElementById('agendId').value.trim();
      const { relatorio, pasta } = JSON.parse(document.getElementById('agendRelatorio').value);
      const freq = document.getElementById('agendFreq').value;
      const hora = document.getElementById('agendHora').value.trim();
      const ontem = document.getElementById('agendOntem').checked;

      try {
        const res = await fetch('/api/agendamentos', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            identificador: id,
            nome_relatorio: relatorio,
            pasta: pasta,
            frequencia: freq,
            hora: hora,
            usar_data_ontem: ontem
          })
        });
        const data = await res.json();
        if (data.ok) {
          showToast(data.mensagem, 'success');
          fecharModalAgendamento();
          await carregarAgendamentos();
        } else {
          showToast(data.erro || 'Falha ao agendar tarefa.', 'error');
        }
      } catch (err) {
        showToast('Erro: ' + err.message, 'error');
      }
    }

    async function removerAgendamento(id) {
      if (!confirm(`Deseja realmente remover o agendamento '${id}'?`)) return;
      try {
        const res = await fetch(`/api/agendamentos/${id}`, { method: 'DELETE' });
        const data = await res.json();
        if (data.ok) {
          showToast(data.mensagem, 'success');
          await carregarAgendamentos();
        } else {
          showToast(data.erro || 'Erro ao remover.', 'error');
        }
      } catch (e) {
        showToast('Erro: ' + e.message, 'error');
      }
    }

    // ----------------------------------------------------
    // Downloads e Histórico
    // ----------------------------------------------------
    async function carregarDownloads() {
      try {
        const res = await fetch('/api/downloads');
        downloads = await res.json();
        document.getElementById('badgeDownloads').textContent = downloads.length;

        const tbody = document.getElementById('tabelaDownloads');
        tbody.innerHTML = '';

        if (downloads.length === 0) {
          tbody.innerHTML = '<tr><td colspan="5" class="py-8 text-center text-slate-400">Nenhum arquivo baixado ainda em downloads/.</td></tr>';
          return;
        }

        downloads.forEach(d => {
          const nomeArquivo = d.arquivo.split('\\\\').pop().split('/').pop();
          const isCsv = nomeArquivo.toLowerCase().endsWith('.csv');
          const isXlsx = nomeArquivo.toLowerCase().endsWith('.xlsx');
          const tipoTexto = isCsv ? 'CSV' : (isXlsx ? 'XLSX' : 'Arquivo');

          const tr = document.createElement('tr');
          tr.className = 'hover:bg-[#f8fafc]';
          tr.innerHTML = `
            <td class="py-3 px-4 font-semibold text-[#0f2d52]">${tipoTexto}</td>
            <td class="py-3 px-4 font-medium text-[#111827] truncate max-w-xs" title="${nomeArquivo}">${nomeArquivo}</td>
            <td class="py-3 px-4 text-[#4b5563]">${(d.bytes / 1024).toFixed(1)} KB</td>
            <td class="py-3 px-4 text-[#4b5563]">${d.data || '-'}</td>
            <td class="py-3 px-4 text-right">
              <a href="/download-file/${encodeURIComponent(nomeArquivo)}" download class="dw-btn px-3 py-1 bg-[#f8fafc] hover:bg-[#eef2f6] text-[#0f2d52] text-[13px] font-semibold rounded border border-[#d6dde6] inline-block">
                Baixar
              </a>
            </td>
          `;
          tbody.appendChild(tr);
        });
      } catch (e) {
        console.error(e);
      }
    }

    function recarregarDownloads() {
      carregarDownloads();
      showToast('Lista de arquivos atualizada!', 'info');
    }

    // ----------------------------------------------------
    // UI Helpers e Navegação
    // ----------------------------------------------------
    function mudarAba(aba) {
      const ehCatalogoOuComp = (aba === 'catalogo' || aba === 'compartilhados');
      if (ehCatalogoOuComp) {
        filtroCategoriaAtiva = (aba === 'compartilhados') ? 'compartilhados' : 'todas';
        pastaAtiva = 'TODAS';
      }

      ['catalogo', 'compartilhados', 'agendamentos', 'historico'].forEach(a => {
        const btn = document.getElementById(`tab-${a}`);
        if (btn) {
          btn.className = (a === aba)
            ? 'py-3 px-1 border-b-2 font-semibold text-[#0f2d52] border-[#0f2d52]'
            : 'py-3 px-1 border-b-2 font-medium text-[#4b5563] border-transparent hover:text-[#111827]';
        }
      });

      document.getElementById('aba-catalogo').classList.toggle('hidden', !ehCatalogoOuComp);
      document.getElementById('aba-agendamentos').classList.toggle('hidden', aba !== 'agendamentos');
      document.getElementById('aba-historico').classList.toggle('hidden', aba !== 'historico');

      if (ehCatalogoOuComp) {
        const titulo = document.getElementById('tituloPastaAtiva');
        const desc = document.getElementById('descPastaAtiva');
        if (aba === 'compartilhados') {
          titulo.textContent = 'Relatórios Compartilhados';
          desc.textContent = 'Pastas e cubos compartilhados disponíveis para a conta logada';
        } else {
          titulo.textContent = 'Todas as pastas';
          desc.textContent = 'Mostrando todos os relatórios disponíveis para a conta logada';
        }
        renderizarSidebarPastas();
        renderizarRelatorios();
      }
    }

    function showToast(msg, tipo = 'info') {
      const toast = document.getElementById('toast');
      const content = document.getElementById('toastContent');

      const cores = {
        success: 'bg-white text-[#166534] border-[#bbf7d0] shadow-md',
        error: 'bg-white text-[#b91c1c] border-[#fecaca] shadow-md',
        info: 'bg-white text-[#0f2d52] border-[#d6dde6] shadow-md'
      };

      content.className = `px-4 py-3 rounded shadow-md flex items-center gap-2 text-[13px] font-semibold border ${cores[tipo] || cores.info}`;
      content.textContent = msg;

      toast.classList.remove('translate-y-12', 'opacity-0', 'pointer-events-none');
      setTimeout(() => {
        toast.classList.add('translate-y-12', 'opacity-0', 'pointer-events-none');
      }, 4000);
    }
  </script>
</body>
</html>
"""

# ==============================================================================
# Rotas e Endpoints da Aplicação Starlette
# ==============================================================================

async def homepage(request: Request):
    return HTMLResponse(HTML_PAGE)


async def logo_sinesp(request: Request):
    """Serve a imagem oficial do logotipo do SINESP."""
    logo_path = BASE_DIR / "logo_sinesp.png"
    if logo_path.exists():
        return FileResponse(path=str(logo_path), media_type="image/png")
    return JSONResponse({"erro": "Logo não encontrado."}, status_code=404)


async def api_status(request: Request):
    """Verifica se a sessão do SINESP DW é válida."""
    status_str = await sinesp.verificar_sessao()
    return JSONResponse(json.loads(status_str))


async def api_keepalive(request: Request):
    """Executa o procedimento de keepalive para renovar a sessão do SINESP."""
    try:
        resultado_str = await sinesp.renovar_sessao_keepalive()
        resultado = json.loads(resultado_str)
        if resultado.get("ok"):
            KEEPALIVE_STATE["ultima_execucao"] = datetime.now().strftime("%H:%M:%S")
            KEEPALIVE_STATE["ultimo_status"] = "Sessão renovada com sucesso"
            KEEPALIVE_STATE["sucessos"] += 1
        else:
            KEEPALIVE_STATE["ultimo_status"] = resultado.get("erro", "Erro desconhecido")
            KEEPALIVE_STATE["falhas"] += 1
        return JSONResponse(resultado)
    except Exception as e:
        KEEPALIVE_STATE["ultimo_status"] = str(e)
        KEEPALIVE_STATE["falhas"] += 1
        return JSONResponse({"ok": False, "erro": str(e)})


async def api_keepalive_status(request: Request):
    """Retorna o estado e estatísticas do mecanismo de keepalive."""
    return JSONResponse(KEEPALIVE_STATE)


def _ler_env_var(nome: str) -> str:
    env_path = BASE_DIR / ".env"
    if env_path.exists():
        for line in env_path.read_text(encoding="utf-8").splitlines():
            if line.strip().startswith(f"{nome}="):
                return line.split("=", 1)[1].strip().strip('"').strip("'")
    return os.getenv(nome, "").strip()


def _gravar_env_vars(updates: Dict[str, Optional[str]]):
    env_path = BASE_DIR / ".env"
    linhas = []
    chaves = set(updates.keys())
    if env_path.exists():
        for l in env_path.read_text(encoding="utf-8").splitlines():
            chave_linha = l.split("=", 1)[0].strip() if "=" in l else ""
            if chave_linha not in chaves:
                linhas.append(l)
    for k, v in updates.items():
        if v:
            linhas.append(f"{k}={v}")
            os.environ[k] = v
        else:
            os.environ.pop(k, None)
    env_path.write_text("\n".join(linhas) + ("\n" if linhas else ""), encoding="utf-8")


async def api_totp(request: Request):
    if request.method == "GET":
        usuario = _ler_env_var("SINESP_LOGIN_USER")
        sec = _ler_env_var("SINESP_TOTP_SECRET")
        setup_done = _ler_env_var("SINESP_SETUP_DONE") == "1"
        setup_pendente = (not setup_done) and (not usuario) and (not sec)
        if not sec:
            return JSONResponse({"configurado": False, "usuario": usuario, "setup_pendente": setup_pendente})
        if not sinesp.STATE.exists():
            return JSONResponse({"configurado": True, "usuario": usuario, "setup_pendente": False})
        try:
            codigo, restante = gerar_totp(sec)
            return JSONResponse({"configurado": True, "usuario": usuario, "codigo": codigo, "restante": restante, "setup_pendente": False})
        except Exception as e:
            return JSONResponse({"configurado": False, "usuario": usuario, "setup_pendente": setup_pendente, "erro": str(e)})
    if request.method == "POST":
        body = await request.json()
        if body.get("pular"):
            _gravar_env_vars({"SINESP_SETUP_DONE": "1"})
            return JSONResponse({"ok": True})
        usuario = str(body.get("usuario") or "").strip()
        sec_raw = str(body.get("secret") or "").strip()
        updates: Dict[str, Optional[str]] = {"SINESP_SETUP_DONE": "1"}
        if usuario:
            updates["SINESP_LOGIN_USER"] = usuario
        if sec_raw:
            try:
                contas = extrair_segredo_totp(sec_raw)
            except Exception as e:
                return JSONResponse({"erro": f"Chave/QR inválido: {e}"}, status_code=400)
            if len(contas) > 1:
                gov_contas = [c for c in contas if any(k in (c["emissor"] + " " + c["nome"]).lower() for k in ("gov", "sinesp", "serpro"))]
                if len(gov_contas) == 1:
                    updates["SINESP_TOTP_SECRET"] = gov_contas[0]["secret"]
                else:
                    if usuario:
                        _gravar_env_vars({"SINESP_LOGIN_USER": usuario, "SINESP_SETUP_DONE": "1"})
                    return JSONResponse({"escolher_conta": True, "contas": contas})
            else:
                updates["SINESP_TOTP_SECRET"] = contas[0]["secret"]
        _gravar_env_vars(updates)
        return JSONResponse({"ok": True})
    if request.method == "DELETE":
        _gravar_env_vars({"SINESP_LOGIN_USER": None, "SINESP_TOTP_SECRET": None, "SINESP_SETUP_DONE": None})
        return JSONResponse({"ok": True})


async def api_login(request: Request):
    """Abre uma janela visível do navegador para login com Gov.br (com preenchimento automático de CPF/OTP)."""
    global LOGIN_PROC
    try:
        if LOGIN_PROC is None or LOGIN_PROC.poll() is not None:
            py_bin = str(BASE_DIR / ".venv" / "Scripts" / "python.exe")
            if not os.path.exists(py_bin):
                py_bin = sys.executable
            cmd = [py_bin, str(BASE_DIR / "sinesp_mcp_server.py"), "login"]
            flags = subprocess.CREATE_NEW_CONSOLE if os.name == "nt" else 0
            LOGIN_PROC = subprocess.Popen(cmd, cwd=str(BASE_DIR), creationflags=flags)
        return JSONResponse({
            "ok": True,
            "mensagem": "Janela do Microsoft Edge aberta. Conclua o login no Gov.br."
        })
    except Exception as e:
        return JSONResponse({"ok": False, "erro": str(e)})


async def api_login_status(request: Request):
    em_andamento = LOGIN_PROC is not None and LOGIN_PROC.poll() is None
    return JSONResponse({"em_andamento": em_andamento})


async def api_logout(request: Request):
    global LOGIN_PROC
    import shutil

    if LOGIN_PROC is not None and LOGIN_PROC.poll() is None:
        try:
            LOGIN_PROC.terminate()
        except Exception:
            pass
        LOGIN_PROC = None

    # Encerra sessão no servidor (SSO/MicroStrategy) antes de apagar os cookies locais
    if sinesp.STATE.exists():
        try:
            sm = sinesp.SinespSessionManager()
            cli = sm.criar_cliente_http()
            dw_url = os.getenv("SINESP_DW_URL", "https://dw.sinesp.gov.br/DWSINESP/").rstrip("/") + "/"
            for url_out in (
                f"{dw_url}servlet/mstrWeb?evt=3008",
                "https://seguranca.sinesp.gov.br/sinesp-seguranca/logout.jsf",
            ):
                try:
                    cli.get(url_out, timeout=4.0)
                except Exception:
                    pass
        except Exception:
            pass
        try:
            sinesp.STATE.unlink()
        except Exception:
            pass

    sinesp.limpar_catalogo_dw()
    sinesp.ESTRUTURA_SINESP.clear()

    # Limpa o perfil do Edge para evitar auto-login na mesma conta ao entrar novamente
    profile_dir = BASE_DIR / ".edge_profile"
    shutil.rmtree(profile_dir, ignore_errors=True)
    try:
        (BASE_DIR / ".force_fresh_login").write_text("1", encoding="utf-8")
    except Exception:
        pass

    return JSONResponse({"ok": True})


async def api_pastas(request: Request):
    """Retorna o catálogo completo de pastas e relatórios sincronizado com o SINESP DW."""
    if request.query_params.get("detalhado") == "1":
        det = await asyncio.to_thread(sinesp.obter_estrutura_detalhada, True)
        await asyncio.to_thread(sinesp.obter_estrutura_sinesp, False)
        return JSONResponse(det)
    estrutura = await asyncio.to_thread(sinesp.obter_estrutura_sinesp, True)
    return JSONResponse(estrutura)


async def api_catalogo_filtros(request: Request):
    """Retorna todos os filtros mapeados dos 46 relatórios do SINESP DW."""
    cat_completo = sinesp.BASE_DIR / "catalogo_filtros_completo.json"
    if cat_completo.exists():
        try:
            return JSONResponse(json.loads(cat_completo.read_text(encoding="utf-8")))
        except Exception:
            pass
    return JSONResponse({})


async def api_filtros_inspecionar(request: Request):
    """Inspeciona os filtros disponíveis para um relatório."""
    data = await request.json()
    nome = data.get("nome_relatorio") or data.get("nome_ou_id") or data.get("cubo")
    pasta = data.get("pasta")
    resultado = await asyncio.to_thread(sinesp.inspecionar_filtros, nome_relatorio=nome, pasta=pasta)
    if isinstance(resultado, str):
        return JSONResponse(json.loads(resultado))
    return JSONResponse(resultado)



async def api_download_status(request: Request):
    """Retorna o estado do download ativo, percentual de progresso e tempo decorrido."""
    st = dict(DOWNLOAD_STATE)
    if st.get("iniciado_em"):
        decorrido = int((datetime.now() - st["iniciado_em"]).total_seconds())
        st["segundos"] = decorrido
        st["iniciado_em"] = st["iniciado_em"].isoformat()
    return JSONResponse(st)


async def api_cancelar_download(request: Request):
    """Interrompe imediatamente o download em andamento, fecha o navegador e libera recursos."""
    global CURRENT_DOWNLOAD_TASK
    print("[API] Solicitando cancelamento imediato de extração ativa...")
    DOWNLOAD_STATE["cancelado"] = True
    DOWNLOAD_STATE["etapa"] = "Cancelando e fechando navegador..."
    await sinesp.cancelar_operacao_ativa()
    if CURRENT_DOWNLOAD_TASK and not CURRENT_DOWNLOAD_TASK.done():
        CURRENT_DOWNLOAD_TASK.cancel()
    DOWNLOAD_STATE["ativo"] = False
    DOWNLOAD_STATE["etapa"] = "Download cancelado pelo usuário."
    DOWNLOAD_STATE["porcentagem"] = 0
    return JSONResponse({"ok": True, "mensagem": "Cancelamento realizado com sucesso."})


async def api_download(request: Request):
    """Dispara a extração de um relatório individual aplicando filtros e formato escolhido (xlsx ou csv)."""
    global CURRENT_DOWNLOAD_TASK
    data = await request.json()
    nome = data.get("nome_relatorio") or data.get("relatorio") or data.get("nome_ou_id") or data.get("cubo")
    pasta = data.get("pasta")

    dt_reg_ini = data.get("data_registro_inicio")
    dt_reg_fim = data.get("data_registro_fim")
    dt_fato_ini = data.get("data_fato_inicio")
    dt_fato_fim = data.get("data_fato_fim")
    ano = data.get("ano")
    mes = data.get("mes")
    uf = data.get("uf")
    filtros_custom = data.get("filtros_customizados", {})
    formato = data.get("formato", "xlsx")

    # Se já houver um download ativo marcado e o usuário pedir outro, garante reset limpo
    if DOWNLOAD_STATE.get("ativo"):
        await sinesp.cancelar_operacao_ativa()
        if CURRENT_DOWNLOAD_TASK and not CURRENT_DOWNLOAD_TASK.done():
            CURRENT_DOWNLOAD_TASK.cancel()

    DOWNLOAD_STATE["ativo"] = True
    DOWNLOAD_STATE["relatorio"] = nome
    DOWNLOAD_STATE["cancelado"] = False
    DOWNLOAD_STATE["etapa"] = "Iniciando robô SINESP DW..."
    DOWNLOAD_STATE["porcentagem"] = 5
    DOWNLOAD_STATE["iniciado_em"] = datetime.now()

    CURRENT_DOWNLOAD_TASK = asyncio.current_task()

    def callback_progresso(msg: str, pct: int):
        DOWNLOAD_STATE["etapa"] = msg
        DOWNLOAD_STATE["porcentagem"] = pct

    try:
        resultado = await sinesp.baixar_relatorio(
            nome=nome,
            pasta=pasta,
            data_registro_inicio=dt_reg_ini,
            data_registro_fim=dt_reg_fim,
            data_fato_inicio=dt_fato_ini,
            data_fato_fim=dt_fato_fim,
            ano=ano,
            mes=mes,
            uf=uf,
            filtros_customizados=filtros_custom,
            formato=formato,
            callback_progresso=callback_progresso
        )
        return JSONResponse(json.loads(resultado))
    finally:
        DOWNLOAD_STATE["ativo"] = False
        DOWNLOAD_STATE["iniciado_em"] = None


async def api_agendamentos_get(request: Request):
    """Lista os agendamentos registrados."""
    agends = sinesp.carregar_agendamentos()
    return JSONResponse(agends)


async def api_agendamentos_post(request: Request):
    """Cria um novo agendamento no Agendador do Windows."""
    data = await request.json()
    identificador = data.get("identificador")
    nome_relatorio = data.get("nome_relatorio")
    frequencia = data.get("frequencia")
    hora = data.get("hora", "06:30")
    pasta = data.get("pasta")
    usar_data_ontem = data.get("usar_data_ontem", True)

    resultado = sinesp.agendar_exportacao(
        identificador=identificador,
        nome_relatorio=nome_relatorio,
        frequencia=frequencia,
        hora=hora,
        pasta=pasta,
        usar_data_ontem=usar_data_ontem
    )
    return JSONResponse(json.loads(resultado))


async def api_agendamentos_delete(request: Request):
    """Remove um agendamento existente."""
    identificador = request.path_params.get("id")
    resultado = sinesp.remover_agendamento(identificador=identificador)
    return JSONResponse(json.loads(resultado))


async def api_downloads(request: Request):
    """Lista todos os arquivos baixados na pasta downloads/."""
    downloads_str = sinesp.listar_downloads()
    arquivos = json.loads(downloads_str)
    # Adiciona data de modificação formatada
    for item in arquivos:
        p = Path(item.get("caminho_completo") or (sinesp.OUT_DIR / item["arquivo"]))
        if p.exists():
            item["data"] = datetime.fromtimestamp(p.stat().st_mtime).strftime("%d/%m/%Y %H:%M")
        else:
            item["data"] = "-"
    return JSONResponse(arquivos)


async def download_file(request: Request):
    """Permite baixar a planilha ou arquivo CSV diretamente pelo navegador com nome limpo."""
    raw_param = request.path_params.get("filename", "")
    filename = Path(raw_param.replace("\\", "/")).name
    filepath = sinesp.OUT_DIR / filename
    if filepath.exists() and filepath.is_file():
        media_type = "text/csv; charset=utf-8" if filename.lower().endswith(".csv") else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        return FileResponse(
            path=str(filepath),
            filename=filename,
            media_type=media_type
        )
    return JSONResponse({"erro": "Arquivo não encontrado."}, status_code=404)


async def api_abrir_pasta(request: Request):
    """Abre o diretório downloads/ no Windows Explorer."""
    sinesp.OUT_DIR.mkdir(parents=True, exist_ok=True)
    subprocess.Popen(f'explorer "{sinesp.OUT_DIR.resolve()}"')
    return JSONResponse({"ok": True})


# ------------------------------------------------------------------------------
# Loop em background para renovação contínua de sessão (Keep-Alive)
# ------------------------------------------------------------------------------
async def keepalive_background_loop():
    """Worker em background que renova periodicamente a sessão para evitar expiração por inatividade."""
    await asyncio.sleep(30)  # aguarda subida inicial do servidor
    while True:
        try:
            if DOWNLOAD_STATE.get("ativo"):
                print("[KEEPALIVE] Download em andamento. Postergando ciclo de keepalive...")
                await asyncio.sleep(45)
                continue

            if sinesp.STATE.exists():
                print(f"[{datetime.now().strftime('%H:%M:%S')}] [KEEPALIVE-WORKER] Executando renovação preventiva de sessão...")
                res_str = await sinesp.renovar_sessao_keepalive()
                res = json.loads(res_str)
                if res.get("ok"):
                    KEEPALIVE_STATE["ultima_execucao"] = datetime.now().strftime("%H:%M:%S")
                    KEEPALIVE_STATE["ultimo_status"] = "Sessão renovada com sucesso"
                    KEEPALIVE_STATE["sucessos"] += 1
                    print(f"[{datetime.now().strftime('%H:%M:%S')}] [KEEPALIVE-WORKER] Sessão SINESP renovada com sucesso!")
                else:
                    KEEPALIVE_STATE["ultimo_status"] = res.get("erro", "Erro na renovação")
                    KEEPALIVE_STATE["falhas"] += 1
        except Exception as e:
            KEEPALIVE_STATE["ultimo_status"] = str(e)
            KEEPALIVE_STATE["falhas"] += 1
            print(f"[KEEPALIVE-WORKER] Erro: {e}")
        
        # Aguarda 2 minutos (120s) para o próximo ciclo de keepalive (garante que não atinja o timeout de 15-20 min)
        await asyncio.sleep(120)


routes = [
    Route("/", homepage),
    Route("/logo-sinesp.png", logo_sinesp),
    Route("/api/status", api_status),
    Route("/api/totp", api_totp, methods=["GET", "POST", "DELETE"]),
    Route("/api/keepalive", api_keepalive, methods=["POST"]),
    Route("/api/keepalive/status", api_keepalive_status, methods=["GET"]),
    Route("/api/login", api_login, methods=["POST"]),
    Route("/api/login/status", api_login_status),
    Route("/api/logout", api_logout, methods=["POST"]),
    Route("/api/pastas", api_pastas),
    Route("/api/catalogo-filtros", api_catalogo_filtros),
    Route("/api/filtros/inspecionar", api_filtros_inspecionar, methods=["POST"]),
    Route("/api/download", api_download, methods=["POST"]),
    Route("/api/download/status", api_download_status, methods=["GET"]),
    Route("/api/cancelar-download", api_cancelar_download, methods=["POST"]),
    Route("/api/agendamentos", api_agendamentos_get, methods=["GET"]),
    Route("/api/agendamentos", api_agendamentos_post, methods=["POST"]),
    Route("/api/agendamentos/{id}", api_agendamentos_delete, methods=["DELETE"]),
    Route("/api/downloads", api_downloads),
    Route("/download-file/{filename}", download_file),
    Route("/api/abrir-pasta", api_abrir_pasta, methods=["POST"]),
]

async def startup_sync_pastas():
    """Sincroniza automaticamente o catálogo de pastas e relatórios sempre que o aplicativo é ligado."""
    try:
        if sinesp.STATE.exists():
            print("[STARTUP] Sincronizando catálogo de pastas e relatórios com o SINESP DW...")
            await asyncio.to_thread(sinesp.obter_estrutura_sinesp, True)
            print("[STARTUP] Catálogo de pastas e relatórios sincronizado com sucesso!")
    except Exception as e:
        print(f"[STARTUP] Aviso ao sincronizar pastas na inicialização: {e}")


@asynccontextmanager
async def lifespan(app):
    sync_task = asyncio.create_task(startup_sync_pastas())
    task = asyncio.create_task(keepalive_background_loop())
    yield
    sync_task.cancel()
    task.cancel()


app = Starlette(
    routes=routes,
    lifespan=lifespan
)


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    porta = int(os.environ.get("PORT", "8000"))
    url = f"http://localhost:{porta}"
    print("=" * 65)
    print("  [OK] SINESP DW Automation - Painel Web v1.2 (Light & Fast Engine)")
    print(f"  [OK] Acesse no seu navegador: {url}")
    # Abre uma única janela no Microsoft Edge (exceto em hot-restart)
    if not os.environ.get("SINESP_NO_BROWSER") and "--no-browser" not in sys.argv:
        try:
            subprocess.Popen(f'start msedge "{url}"', shell=True)
        except Exception:
            webbrowser.open(url)
    uvicorn.run(app, host="127.0.0.1", port=porta, log_level="info")


if __name__ == "__main__":
    main()
