"""Gera o instalador docs/instalador/Rastreador-Instalador.cmd a partir de tools/instalador.template.cmd.

Uso: python tools/gerar-instalador.py
"""
import os, re, sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCS = os.path.join(ROOT, "docs")
BASE = "https://amiltonveronez.github.io/excel-rastreador"
# Id fixo do catalogo confiavel que o instalador cadastra no Excel (nunca mudar: e como o instalador se reconhece).
CATALOG_ID = "cd74bc71-71a8-4028-a579-4deac394b12d"


def read(p):
    with open(p, encoding="utf-8") as f:
        return f.read()


def write(p, text, crlf=False):
    os.makedirs(os.path.dirname(p), exist_ok=True)
    data = text.replace("\r\n", "\n")
    if crlf:
        data = data.replace("\n", "\r\n")
    with open(p, "w", encoding="utf-8", newline="") as f:
        f.write(data)


def addin_id():
    return re.search(r"<Id>([^<]+)</Id>", read(os.path.join(DOCS, "manifest.xml"))).group(1)


def installer(canal, manifest_url, out_name):
    t = read(os.path.join(ROOT, "tools", "instalador.template.cmd"))
    t = t.replace("{{CANAL}}", canal).replace("{{MANIFEST_URL}}", manifest_url).replace("{{ADDIN_ID}}", addin_id()).replace("{{CATALOG_ID}}", CATALOG_ID)
    assert "{{" not in t, "placeholder sem valor"
    write(os.path.join(DOCS, "instalador", out_name), t, crlf=True)
    print("instalador:", out_name, "->", manifest_url)


def main():
    if sys.argv[1:]:
        sys.exit(__doc__)
    installer("mais recente", BASE + "/manifest.xml", "Rastreador-Instalador.cmd")


main()
