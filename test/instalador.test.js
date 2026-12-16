// Checks the generated installers (docs/instalador/*.cmd) and pilot folders (docs/vX.Y/).
const fs = require("fs"), path = require("path"), assert = require("assert");
const docs = path.join(__dirname, "..", "docs");
const id = /<Id>([^<]+)<\/Id>/.exec(fs.readFileSync(path.join(docs, "manifest.xml"), "utf8"))[1];
const dir = path.join(docs, "instalador");
const files = fs.readdirSync(dir).filter(f => /^Rastreador-Instalador.*\.cmd$/.test(f));
assert(files.includes("Rastreador-Instalador.cmd"), "instalador principal");
for (const f of files) {
  const t = fs.readFileSync(path.join(dir, f), "utf8");
  assert(!t.includes("{{"), f + ": placeholder");
  assert(!/[^\r]\n/.test(t), f + ": linhas precisam de CRLF");
  const batch = t.slice(0, t.lastIndexOf("#>>PS"));
  assert(/^[\x00-\x7f]*$/.test(batch), f + ": parte .cmd so com ASCII");
  // the .cmd part must end with the PowerShell call, pause and exit before the marker line
  assert(/powershell -NoProfile .*LastIndexOf\('#>>PS'\); & \(\[ScriptBlock\]::Create\(\$t\.Substring\(\$i\)\)\)"\r\necho\.\r\npause\r\nexit \/b\r\n$/.test(batch), f + ": final da parte .cmd");
  assert(t.includes("$AddinId       = '" + id + "'"), f + ": Id do suplemento");
  const m = /Rastreador-Instalador-(\d+\.\d+)\.cmd/.exec(f);
  const url = /set "RASTREADOR_MANIFEST=([^"]+)"/.exec(t)[1];
  if (m) {
    assert.strictEqual(url, "https://amiltonveronez.github.io/excel-rastreador/v" + m[1] + "/manifest.xml");
    const man = fs.readFileSync(path.join(docs, "v" + m[1], "manifest.xml"), "utf8");
    assert(man.includes("<Id>" + id + "</Id>"), "piloto: mesmo Id");
    const urls = man.match(/https:\/\/[^"<]+/g);
    assert(urls.every(u => u.startsWith("https://amiltonveronez.github.io/excel-rastreador/v" + m[1] + "/")), "piloto: todas as URLs na pasta fixa");
    for (const u of urls) {
      const rel = u.split("/v" + m[1] + "/")[1].split("?")[0] || "index.html";
      assert(fs.existsSync(path.join(docs, "v" + m[1], rel)), "piloto: falta " + rel);
    }
    const ver = /VERSION = "([^"]+)"/.exec(fs.readFileSync(path.join(docs, "v" + m[1], "taskpane.js"), "utf8"))[1];
    assert.strictEqual(ver, m[1], "piloto: versao do codigo");
  } else {
    assert.strictEqual(url, "https://amiltonveronez.github.io/excel-rastreador/manifest.xml");
  }
}
console.log("instalador: " + files.length + " arquivos ok");
