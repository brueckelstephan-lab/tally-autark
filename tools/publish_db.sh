#!/bin/bash
# Stellt eine Lebensmitteldatenbank als Update fuer die App bereit.
#   ./tools/publish_db.sh                      -> nimmt data/tally_food.db, schreibt nach dist/db/
#   ./tools/publish_db.sh <quelle.db> <ziel>   -> z. B. fuer eine Test-Instanz
# Ergebnis: <ziel>/tally_food-<Stand>-<sha8>.db.gz und <ziel>/info.json (wird zuletzt geschrieben).
# Die App vergleicht "built" aus info.json mit ihrem Stand und prueft nach dem Download die SHA-256.
# Der Download-Server (dist/server.js) liest info.json bei jeder Anfrage neu, ein Neustart ist nicht noetig.
set -e
cd "$(dirname "$0")/.."
SRC=${1:-data/tally_food.db}
OUT=${2:-dist/db}
[ -f "$SRC" ] || { echo "Datenbank nicht gefunden: $SRC"; exit 1; }
mkdir -p "$OUT"
python3 -I - "$SRC" "$OUT" <<'PY'
import gzip, hashlib, json, os, sqlite3, sys
src, out = sys.argv[1], sys.argv[2]
db = sqlite3.connect(f'file:{src}?mode=ro', uri=True)
meta = dict(db.execute('SELECT k, v FROM meta'))
# quick_check meldet bei der FTS4-Tabelle immer "unable to validate the inverted index" (auch bei der funktionierenden
# Original-DB); diese Zeile wird ignoriert, alles andere fuehrt zum Abbruch. Dazu ein echter Lese- und Suchtest.
bad = [r[0] for r in db.execute('PRAGMA quick_check') if r[0] != 'ok' and 'inverted index for FTS' not in r[0]]
if bad:
    sys.exit('Datenbank ist beschaedigt: ' + '; '.join(bad[:3]))
if db.execute('SELECT COUNT(*) FROM food').fetchone()[0] < 1000 or db.execute("SELECT COUNT(*) FROM food_fts WHERE food_fts MATCH 'milch'").fetchone()[0] < 1:
    sys.exit('Datenbank ist unvollstaendig (food/food_fts)')
db.close()
built = meta.get('built')
if not built:
    sys.exit('meta.built fehlt')
h = hashlib.sha256()
tmp = os.path.join(out, '.upload.tmp')
with open(src, 'rb') as f, gzip.open(tmp, 'wb', compresslevel=6) as g:
    while True:
        b = f.read(1 << 20)
        if not b:
            break
        h.update(b)
        g.write(b)
sha = h.hexdigest()
name = f'tally_food-{built}-{sha[:8]}.db.gz'
os.replace(tmp, os.path.join(out, name))
info = {'built': built, 'foods': int(meta.get('foods', 0)), 'barcodes': int(meta.get('barcodes', 0)),
        'size': os.path.getsize(src), 'gzSize': os.path.getsize(os.path.join(out, name)), 'sha256': sha, 'file': name}
with open(os.path.join(out, 'info.json.tmp'), 'w') as f:
    json.dump(info, f)
os.replace(os.path.join(out, 'info.json.tmp'), os.path.join(out, 'info.json'))
# alte Staende entfernen (der aktuelle bleibt)
for f in os.listdir(out):
    if f.startswith('tally_food-') and f.endswith('.db.gz') and f != name:
        os.remove(os.path.join(out, f))
print(json.dumps(info, indent=1))
PY
