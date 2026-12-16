#!/usr/bin/env bash
set -euo pipefail
ROOT="$(cd "$(dirname "$0")" && pwd)"
node --check "$ROOT/src/main.js"
node -e 'JSON.parse(require("fs").readFileSync(process.argv[1],"utf8")); JSON.parse(require("fs").readFileSync(process.argv[2],"utf8")); console.log("JSON files OK")' "$ROOT/package.json" "$ROOT/public/manifest.webmanifest"
XLSX_TEST="$(mktemp /tmp/meu-controle-acoes-XXXXXX.xlsx)"
node "$ROOT/tests-xlsx.cjs" "$XLSX_TEST"
python - "$XLSX_TEST" <<'PYXLSX'
import sys, zipfile, xml.etree.ElementTree as ET
path=sys.argv[1]
with zipfile.ZipFile(path) as archive:
    assert archive.testzip() is None, "CRC inválido no arquivo XLSX"
    for name in archive.namelist():
        if name.endswith('.xml') or name.endswith('.rels'):
            ET.fromstring(archive.read(name))
sheet=ET.fromstring(zipfile.ZipFile(path).read('xl/worksheets/sheet1.xml'))
ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
rows=sheet.findall('.//m:row',ns)
assert len(rows)==8, f"Esperadas 8 linhas (cabeçalho + 7 ativos), recebidas {len(rows)}"
assert sheet.find('.//m:c[@r="D2"]/m:v',ns) is not None, "Coluna de preço médio ausente"
styles=ET.fromstring(zipfile.ZipFile(path).read('xl/styles.xml'))
assert styles.find('.//m:numFmt[@numFmtId="164"]',ns) is not None, "Formato monetário R$ ausente"
print("XLSX validado: ZIP íntegro, XML válido, 7 ativos e formato monetário R$.")
PYXLSX
rm -f "$XLSX_TEST"
python - <<'PY'
import json,re,pathlib
root=pathlib.Path(__file__).parent
html=(root/'index.html').read_text(encoding='utf-8')
js=(root/'src/main.js').read_text(encoding='utf-8')
ids=set(re.findall(r'id="([^"]+)"',html))
refs=set(re.findall(r'\$\("([^"]+)"\)',js))
missing=sorted(refs-ids)
assert not missing, f'Missing DOM ids: {missing}'
assert 'Files.ReadWrite.AppFolder' in js
assert 'If-Match' in js and 'status===412' in js
assert 'getDocument({data' in js and 'data.fill(0)' in js
assert 'donut-label' in js and 'Math.round(item.value/total*100)' in js
assert 'toLocaleString("pt-BR"' in js
assert 'exportReportXlsx' in js and 'relatorio_irpf_acoes_' in js
assert 'data-cal-ticker' in js and 'ensureCalendarTicker(ticker)' in js
assert 'carteira.json' in js
assert 'PREENCHER_COM_APPLICATION_CLIENT_ID_MICROSOFT' in (root/'public/config.js').read_text()
# Private transaction history must not be embedded in publicly hosted files.
for path in [root/'index.html', root/'src/main.js', root/'public/config.js', root/'public/sw.js']:
    txt=path.read_text(encoding='utf-8')
    assert 'historico-planilha-' not in txt, f'Financial seed embedded in {path.name}'
    assert '188.1' not in txt, f'Numeric transaction data embedded in {path.name}'
print('Static HTML/JS, feature, and privacy checks OK')
PY
