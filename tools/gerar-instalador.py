"""Gera os instaladores (.cmd) e, se pedido, a pasta fixa de uma versao piloto.

Uso:
  python tools/gerar-instalador.py              -> regenera docs/instalador/Rastreador-Instalador.cmd (canal "mais recente")
                                                   e os instaladores de todos os pilotos existentes em docs/vX.Y/
  python tools/gerar-instalador.py --piloto 5.6 -> cria docs/v5.6/ (copia congelada do site) e o instalador dela

A pasta de um piloto nunca e sobrescrita: apagar docs/vX.Y/ desliga todas as instalacoes feitas com o instalador dela.
"""
import os, re, shutil, sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCS = os.path.join(ROOT, "docs")
BASE = "https://amiltonveronez.github.io/excel-rastreador"
# Id fixo do catalogo confiavel que o instalador cadastra no Excel (nunca mudar: e como o instalador se reconhece).
CATALOG_ID = "cd74bc71-71a8-4028-a579-4deac394b12d"
SITE_FILES = ["taskpane.html", "taskpane.js", "taskpane.css", "formula.js", "evaluator.js", "shortcuts-v4.json"]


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


def make_pilot(ver):
    dest = os.path.join(DOCS, "v" + ver)
    if os.path.exists(dest):
        sys.exit("docs/v%s ja existe; um piloto nunca e sobrescrito." % ver)
    current = re.search(r'VERSION = "([^"]+)"', read(os.path.join(DOCS, "taskpane.js"))).group(1)
    if current != ver:
        sys.exit("o site esta na versao %s, nao %s" % (current, ver))
    os.makedirs(dest)
    for f in SITE_FILES:
        shutil.copy2(os.path.join(DOCS, f), os.path.join(dest, f))
    shutil.copytree(os.path.join(DOCS, "assets"), os.path.join(dest, "assets"))
    man = read(os.path.join(ROOT, "manifest.template.xml")).replace("{{BASE_URL}}", "%s/v%s" % (BASE, ver))
    write(os.path.join(dest, "manifest.xml"), man)
    write(os.path.join(dest, "index.html"),
          '<!DOCTYPE html>\n<html lang="pt-BR"><head><meta charset="utf-8"><title>Rastreador de Fórmulas %s (piloto)</title></head>\n'
          '<body><p>Rastreador de Fórmulas, versão piloto %s (cópia fixa). '
          '<a href="%s/">Página principal</a></p></body></html>\n' % (ver, ver, BASE))
    print("piloto criado: docs/v%s" % ver)


def main():
    args = sys.argv[1:]
    if args[:1] == ["--piloto"] and len(args) == 2:
        make_pilot(args[1])
    elif args:
        sys.exit(__doc__)
    installer("mais recente", BASE + "/manifest.xml", "Rastreador-Instalador.cmd")
    for d in sorted(os.listdir(DOCS)):
        m = re.fullmatch(r"v(\d+\.\d+)", d)
        if m and os.path.exists(os.path.join(DOCS, d, "manifest.xml")):
            installer("piloto " + m.group(1), "%s/%s/manifest.xml" % (BASE, d), "Rastreador-Instalador-%s.cmd" % m.group(1))


main()
