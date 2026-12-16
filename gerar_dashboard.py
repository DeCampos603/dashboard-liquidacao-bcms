# -*- coding: utf-8 -*-
"""
Script Orquestrador Mestre: Build do Dashboard de Liquidação BCMS
Extrai a base SIAFI/PCASP e grava os dados em site/data.js, mantendo site/index.html intacto.
"""

import sys
import json
import pathlib
import subprocess

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

REPO_DIR = pathlib.Path(__file__).resolve().parent
SCRIPTS_DIR = REPO_DIR / "scripts"
DATA_JSON = REPO_DIR / "data" / "liquidacao_data.json"
HTML_FILE = REPO_DIR / "site" / "index.html"
DATA_JS = REPO_DIR / "site" / "data.js"


def build():
    print("==================================================================")
    print("  BUILD DASHBOARD LIQUIDAÇÃO & RESTOS A PAGAR · BCMS (2026)")
    print("  Base de Apoio Logístico (Ba Ap Log) · SIAFI / Tesouro Gerencial")
    print("==================================================================")

    # 1. Executa o extrator de dados
    extrator_py = SCRIPTS_DIR / "extrair_liquidacao_bcms.py"
    print(f"1. Executando extrator: {extrator_py.name}...")
    cmd = [sys.executable, str(extrator_py)]
    res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if res.returncode != 0:
        print(f"Erro ao extrair dados:\n{res.stderr}")
        sys.exit(1)
    print(res.stdout.strip())

    # 2. Carrega os dados gerados
    print("2. Lendo base estruturada JSON...")
    if not DATA_JSON.exists():
        print("Erro: liquidacao_data.json não foi gerado.")
        sys.exit(1)
    payload = json.loads(DATA_JSON.read_text(encoding="utf-8"))

    # 3. Grava site/data.js (sem alterar site/index.html)
    print("3. Gravando dados em site/data.js...")
    if not HTML_FILE.exists():
        print("Erro: site/index.html não encontrado.")
        sys.exit(1)

    compact_json = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    compact_json = compact_json.replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")
    DATA_JS.write_text(
        "// Gerado automaticamente por gerar_dashboard.py — não editar manualmente.\n"
        f"window.LIQUIDACAO_DATA = {compact_json};\n",
        encoding="utf-8",
    )
    print(f"-> site/data.js gravado com sucesso ({DATA_JS.stat().st_size / 1024:.1f} KB)!")

    html_content = HTML_FILE.read_text(encoding="utf-8")
    if "data.js" not in html_content:
        print("Aviso: site/index.html não referencia data.js.")

    print("==================================================================")
    print("  BUILD CONCLUÍDO COM SUCESSO!")
    print(f"  Arquivos prontos para GitHub Pages: {HTML_FILE.name} + {DATA_JS.name}")
    print("==================================================================")


if __name__ == "__main__":
    build()
