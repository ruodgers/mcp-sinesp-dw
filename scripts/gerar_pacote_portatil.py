"""
Script de Geração do Pacote Portátil Autônomo - SINESP DW
Cria um arquivo ZIP autocontido com Python Runtime embutido (100% independente da máquina de destino).
Elimina necessidade de instalação de Python, permissões de Administrador e conflitos de pacotes.
"""
import os
import sys
import zipfile
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
OUTPUT_ZIP = BASE_DIR.parent / "MCP_SINESP_Setor_Portatil.zip"

# Arquivos essenciais da raiz
ARQUIVOS_RAIZ = [
    "app_web.py",
    "sinesp_api_client.py",
    "sinesp_mcp_server.py",
    "exportar_todos.py",
    "catalogo_completo_dw.json",
    "catalogo_filtros_completo.json",
    "logo_sinesp.png",
    "iniciar_painel.bat",
    "iniciar.vbs",
    "fazer_login.bat",
    "manual_da_colega.md",
    "Guia_Tecnico_MCP_SINESP.pdf",
    "requirements.txt",
    ".env.example",
]

PASTAS_VAZIAS = [
    "downloads",
    "agendamentos",
]

def deve_ignorar_arquivo(path: Path) -> bool:
    partes = path.parts
    if "__pycache__" in partes:
        return True
    if ".git" in partes:
        return True
    # Ignora pastas de teste da biblioteca padrão do Python para economizar ~30MB
    for dummy in ["test", "idlelib", "tkinter", "turtledemo"]:
        if dummy in partes:
            return True
    if path.suffix in [".pyc", ".pyo", ".log", ".har", ".tmp"]:
        return True
    return False

def gerar_pacote():
    print("=" * 65)
    print("  Gerando Pacote Portátil Autônomo: SINESP DW")
    print(f"  Origem : {BASE_DIR}")
    print(f"  Destino: {OUTPUT_ZIP}")
    print("=" * 65)

    if OUTPUT_ZIP.exists():
        print(f"Removendo ZIP anterior: {OUTPUT_ZIP.name}")
        OUTPUT_ZIP.unlink()

    total_arquivos = 0
    total_bytes = 0

    base_python = Path(sys.base_prefix)
    venv_dir = BASE_DIR / ".venv"

    with zipfile.ZipFile(OUTPUT_ZIP, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zipf:
        # 1. Arquivos da raiz
        for nome_arq in ARQUIVOS_RAIZ:
            p = BASE_DIR / nome_arq
            if p.exists():
                arcname = f"MCP_SINESP/{nome_arq}"
                zipf.write(p, arcname=arcname)
                total_arquivos += 1
                total_bytes += p.stat().st_size
                print(f"  [+] {nome_arq}")
            else:
                print(f"  [AVISO] Arquivo não encontrado: {nome_arq}")

        # 2. Configurações iniciais limpas
        zipf.writestr("MCP_SINESP/agendamentos.json", "[]")
        total_arquivos += 1

        # 3. Pastas estruturais
        for pasta in PASTAS_VAZIAS:
            zipf.writestr(f"MCP_SINESP/{pasta}/.gitkeep", "")
            total_arquivos += 1
            print(f"  [+] Pasta estrutural: {pasta}/")

        # 4. Construir o Python Runtime Embutido (python_runtime)
        print("\nEmpacotando Python Runtime Embutido (Zero dependência externa)...")

        # 4.1 Executáveis e DLLs base do Python
        arquivos_base = [
            "python.exe", "pythonw.exe", "python3.dll", "python311.dll",
            "vcruntime140.dll", "vcruntime140_1.dll"
        ]
        for f in arquivos_base:
            arq_p = base_python / f
            if arq_p.exists():
                arcname = f"MCP_SINESP/python_runtime/{f}"
                zipf.write(arq_p, arcname=arcname)
                total_arquivos += 1
                total_bytes += arq_p.stat().st_size

        # 4.2 DLLs/ do Python
        dlls_dir = base_python / "DLLs"
        if dlls_dir.exists():
            for root, dirs, files in os.walk(dlls_dir):
                for file in files:
                    fp = Path(root) / file
                    if deve_ignorar_arquivo(fp):
                        continue
                    rel = fp.relative_to(dlls_dir)
                    arcname = f"MCP_SINESP/python_runtime/DLLs/{rel.as_posix()}"
                    zipf.write(fp, arcname=arcname)
                    total_arquivos += 1
                    total_bytes += fp.stat().st_size

        # 4.3 Lib/ (biblioteca padrão do Python)
        lib_dir = base_python / "Lib"
        if lib_dir.exists():
            for root, dirs, files in os.walk(lib_dir):
                # Pula site-packages do python base (usaremos o da venv)
                if "site-packages" in dirs:
                    dirs.remove("site-packages")
                for file in files:
                    fp = Path(root) / file
                    if deve_ignorar_arquivo(fp):
                        continue
                    rel = fp.relative_to(lib_dir)
                    arcname = f"MCP_SINESP/python_runtime/Lib/{rel.as_posix()}"
                    zipf.write(fp, arcname=arcname)
                    total_arquivos += 1
                    total_bytes += fp.stat().st_size

        # 4.4 Lib/site-packages/ da .venv (com TODOS os pacotes e .dist-info)
        site_packages_dir = venv_dir / "Lib" / "site-packages"
        if site_packages_dir.exists():
            print("Empacotando bibliotecas instaladas (site-packages + metadados)...")
            for root, dirs, files in os.walk(site_packages_dir):
                # Não ignora .dist-info! Apenas __pycache__
                if "__pycache__" in dirs:
                    dirs.remove("__pycache__")
                for file in files:
                    fp = Path(root) / file
                    if deve_ignorar_arquivo(fp):
                        continue
                    rel = fp.relative_to(site_packages_dir)
                    arcname = f"MCP_SINESP/python_runtime/Lib/site-packages/{rel.as_posix()}"
                    zipf.write(fp, arcname=arcname)
                    total_arquivos += 1
                    total_bytes += fp.stat().st_size

    tamanho_final_mb = OUTPUT_ZIP.stat().st_size / (1024 * 1024)
    tamanho_orig_mb = total_bytes / (1024 * 1024)

    print("\n" + "=" * 65)
    print("  [SUCESSO] Pacote Portátil Autônomo Criado com Sucesso!")
    print(f"  Arquivo   : {OUTPUT_ZIP.name}")
    print(f"  Local     : {OUTPUT_ZIP}")
    print(f"  Arquivos  : {total_arquivos} itens")
    print(f"  Original  : {tamanho_orig_mb:.1f} MB")
    print(f"  Compactado: {tamanho_final_mb:.1f} MB")
    print("=" * 65)
    print("\nEste pacote possui um Python Runtime 100% portátil integrado.")
    print("Qualquer usuário pode descompactar e dar dois cliques em 'iniciar_painel.bat'.")
    print("Não requer instalação de Python, não usa caminhos fixos de usuário e não pede Administrador.")

if __name__ == "__main__":
    gerar_pacote()
