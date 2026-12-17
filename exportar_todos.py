"""
Script CLI para execução e agendamento de exportações em lote dos relatórios do SINESP DW.
Pode ser executado manualmente ou agendado no Agendador de Tarefas do Windows (Task Scheduler).

Exemplos de uso:
    # Exportar todos os relatórios diários com datas do mês atual
    python exportar_todos.py --diarios --inicio 01/09/2026 --fim 30/09/2026

    # Exportar todos os relatórios da pasta SSP DADOS
    python exportar_todos.py --ssp --inicio 01/09/2026 --fim 30/09/2026

    # Exportar todos os relatórios mensais
    python exportar_todos.py --mensais

    # Exportar uma lista específica de relatórios
    python exportar_todos.py --relatorios "banco de dados diario" "ARMAS_RELATÓRIO" --inicio 29/09/2026 --fim 30/09/2026
"""
import argparse
import asyncio
import json
import sys
from datetime import datetime, timedelta
from pathlib import Path

# Adiciona o diretório ao sys.path
sys.path.insert(0, str(Path(__file__).resolve().parent))

from sinesp_mcp_server import baixar_todos_relatorios, verificar_sessao


async def main():
    parser = argparse.ArgumentParser(description="Exportador em Lote de Relatórios SINESP DW")
    group = parser.add_mutually_exclusive_group()
    group.add_argument("--diarios", action="store_true", help="Exportar todos da pasta RELATORIOS DIARIOS - BA E INDICADORES")
    group.add_argument("--mensais", action="store_true", help="Exportar todos da pasta RELATÓRIOS MENSAIS")
    group.add_argument("--ssp", action="store_true", help="Exportar todos da pasta SSP DADOS")
    group.add_argument("--padrao", action="store_true", help="Exportar todos da pasta RELATÓRIOS DE EXPORTAÇÃO DE DADOS PADRÃO")
    group.add_argument("--pasta", type=str, help="Nome exato de uma pasta no SINESP DW")
    
    parser.add_argument("--relatorios", nargs="+", help="Nomes específicos de relatórios para exportar")
    parser.add_argument("--inicio", type=str, help="Data inicial no formato DD/MM/AAAA")
    parser.add_argument("--fim", type=str, help="Data final no formato DD/MM/AAAA")
    parser.add_argument("--ontem", action="store_true", help="Usa a data de ontem para início e fim")
    parser.add_argument("--mes-atual", action="store_true", help="Usa o primeiro e último dia do mês atual")

    args = parser.parse_args()

    # Cálculo automático de datas convenientes
    hoje = datetime.now()
    if args.ontem:
        ontem_str = (hoje - timedelta(days=1)).strftime("%d/%m/%Y")
        dt_inicio = ontem_str
        dt_fim = ontem_str
    elif args.mes_atual:
        primeiro_dia = hoje.replace(day=1).strftime("%d/%m/%Y")
        dt_inicio = primeiro_dia
        dt_fim = hoje.strftime("%d/%m/%Y")
    else:
        dt_inicio = args.inicio
        dt_fim = args.fim

    # Determina a pasta alvo
    pasta_alvo = None
    if args.diarios:
        pasta_alvo = "RELATORIOS DIARIOS - BA E INDICADORES"
    elif args.mensais:
        pasta_alvo = "RELATÓRIOS MENSAIS"
    elif args.ssp:
        pasta_alvo = "SSP DADOS"
    elif args.padrao:
        pasta_alvo = "RELATÓRIOS DE EXPORTAÇÃO DE DADOS PADRÃO"
    elif args.pasta:
        pasta_alvo = args.pasta
    elif not args.relatorios:
        # Padrão: diários
        pasta_alvo = "RELATORIOS DIARIOS - BA E INDICADORES"

    print("=" * 60)
    print("SINESP DW - EXPORTADOR EM LOTE AUTOMATIZADO")
    print("=" * 60)
    print(f"Pasta Alvo: {pasta_alvo or 'Personalizada'}")
    print(f"Período: {dt_inicio or 'Padrão do Cubo'} até {dt_fim or 'Padrão do Cubo'}")
    if args.relatorios:
        print(f"Relatórios Selecionados: {args.relatorios}")
    print("=" * 60)

    # 1. Verifica sessão
    print("[1/2] Verificando sessão...")
    sessao_status = json.loads(await verificar_sessao())
    if not sessao_status.get("ok"):
        print(f"\n[ERRO CRÍTICO] {sessao_status.get('erro')}")
        print("Execute: python sinesp_mcp_server.py login para reautenticar antes de rodar o lote.")
        sys.exit(1)
    print("Sessão ativa e válida!")

    # 2. Executa o lote
    print("\n[2/2] Iniciando processamento em lote...")
    resultado_raw = await baixar_todos_relatorios(
        pasta=pasta_alvo,
        periodo_inicio=dt_inicio,
        periodo_fim=dt_fim,
        nomes_relatorios=args.relatorios,
    )
    resultado = json.loads(resultado_raw)

    print("\n" + "=" * 60)
    print("RESUMO DA EXPORTAÇÃO EM LOTE")
    print("=" * 60)
    if resultado.get("ok"):
        print(f"Total Solicitado: {resultado.get('total_solicitado')}")
        print(f"Sucessos:         {resultado.get('sucessos')}")
        print(f"Falhas:           {resultado.get('falhas')}")
        
        print("\nArquivos baixados com sucesso:")
        for item in resultado.get("arquivos_baixados", []):
            print(f"  [OK] {item['relatorio']} -> {item['arquivo']} ({item['bytes']:,} bytes)")

        if resultado.get("falhas", 0) > 0:
            print("\nFalhas encontradas:")
            for err in resultado.get("erros", []):
                print(f"  [FALHA] {err['relatorio']}: {err['erro']}")
    else:
        print(f"[ERRO GERAL NO LOTE]: {resultado.get('erro')}")
    print("=" * 60)


if __name__ == "__main__":
    asyncio.run(main())
