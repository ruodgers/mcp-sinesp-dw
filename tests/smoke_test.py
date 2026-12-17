"""
Smoke test para validar as novas ferramentas do servidor MCP:
- listar_pastas
- listar_relatorios
- inspecionar_filtros
- agendar_exportacao
- listar_agendamentos
- remover_agendamento
"""
import asyncio
import json
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))

from sinesp_mcp_server import (
    agendar_exportacao,
    inspecionar_filtros,
    listar_agendamentos,
    listar_pastas,
    listar_relatorios,
    remover_agendamento,
    verificar_sessao,
)


async def main():
    print("--- 1. Testando listar_pastas() ---")
    pastas = json.loads(listar_pastas())
    print(f"Pastas disponíveis ({len(pastas)}):")
    for p in pastas:
        print(f"  - {p['pasta']} ({p['total_relatorios']} relatórios)")
    assert len(pastas) >= 5, "Esperava pelo menos 5 pastas mapeadas"

    print("\n--- 2. Testando listar_relatorios(pasta='RELATORIOS DIARIOS') ---")
    rel_diarios = json.loads(listar_relatorios(pasta="RELATORIOS DIARIOS"))
    print(f"Relatórios retornados na pasta diários: {rel_diarios}")
    assert "banco de dados diario" in list(rel_diarios.values())[0]

    print("\n--- 3. Testando inspecionar_filtros('banco de dados diario') ---")
    filtros = json.loads(await inspecionar_filtros("banco de dados diario"))
    print(f"Filtros inspecionados: {json.dumps(filtros, indent=2, ensure_ascii=False)}")
    assert filtros.get("ok") is True

    print("\n--- 4. Testando agendamento (agendar, listar, remover) ---")
    res_agendar = json.loads(
        agendar_exportacao(
            identificador="teste_diario",
            nome_relatorio="banco de dados diario",
            frequencia="DIARIA",
            hora="06:30",
            usar_data_ontem=True,
        )
    )
    print(f"Resultado agendamento: {res_agendar}")
    assert res_agendar.get("ok") is True

    agendamentos = json.loads(listar_agendamentos())
    print(f"Agendamentos ativos: {len(agendamentos)}")
    assert any(a["id"] == "teste_diario" for a in agendamentos)

    res_remover = json.loads(remover_agendamento("teste_diario"))
    print(f"Resultado remoção: {res_remover}")
    assert res_remover.get("ok") is True

    print("\n--- 5. Testando verificar_sessao() ---")
    sessao = json.loads(await verificar_sessao())
    print(f"Status da sessão: {sessao}")

    print("\n[SUCESSO] Todas as ferramentas interativas e de agendamento testadas com êxito!")


if __name__ == "__main__":
    asyncio.run(main())
