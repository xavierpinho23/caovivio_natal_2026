"""Gera players-data.js a partir de players.xlsx + players_photos/.

Uso: python build_data.py   (requer openpyxl, pillow)
"""
import base64, io, json, os, re, unicodedata
import openpyxl
from PIL import Image, ImageOps

HERE = os.path.dirname(os.path.abspath(__file__))
PHOTOS = os.path.join(HERE, "players_photos")


def norm(s):
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode().lower()
    s = re.sub(r"\bde\b", "", s)
    return re.sub(r"[^a-z]", "", s)


MAX_SIDE = 480  # fotos originais, só reduzidas (sem corte)


def thumb(path):
    im = ImageOps.exif_transpose(Image.open(path)).convert("RGB")
    im.thumbnail((MAX_SIDE, MAX_SIDE), Image.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=85)
    return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()

photos, photos2 = {}, {}
for f in os.listdir(PHOTOS):
    stem = os.path.splitext(f)[0]
    m2 = re.match(r"^(.*\S)\s+2$", stem)  # segunda foto: "Nome 2.png"
    if m2:
        photos2[norm(m2.group(1))] = os.path.join(PHOTOS, f)
    else:
        photos[norm(stem)] = os.path.join(PHOTOS, f)
photos["eduardobarrocomelo"] = photos.get("eduardobarrocomelo")
# Ficheiros "Claudio Costa" correspondem a "Cláudio Figueiredo Costa" no Excel.
if "claudiocosta" in photos:
    photos["claudiofigueiredocosta"] = photos["claudiocosta"]
if "claudiocosta" in photos2:
    photos2["claudiofigueiredocosta"] = photos2["claudiocosta"]

players, captains, captain_notes, extra = [], {}, {}, {}
ws = openpyxl.load_workbook(os.path.join(HERE, "players.xlsx")).active
seen = set()
for name, status, nick in list(ws.iter_rows(values_only=True))[1:]:
    if not name or status not in ("Sim", "Talvez", "Capitao") or name in seen:
        continue
    seen.add(name)
    path = photos.get(norm(name))
    photo = thumb(path) if path else ""
    if not path:
        print("sem foto:", name)
    if photos2.get(norm(name)):
        extra[name] = thumb(photos2[norm(name)])
    if status == "Capitao":
        captains[name] = photo
        captain_notes[name] = nick or ""
        continue
    players.append({"id": "p%d" % (len(players) + 1), "name": name, "pos": "FLEX", "note": nick or "", "photo": photo})

# O index.html procura as fotos dos capitães por estes nomes.
if "Eduardo Barroco de Melo" in captains:
    captains["Eduardo Barroco Melo"] = captains["Eduardo Barroco de Melo"]
    captain_notes["Eduardo Barroco Melo"] = captain_notes["Eduardo Barroco de Melo"]
    if "Eduardo Barroco de Melo" in extra:
        extra["Eduardo Barroco Melo"] = extra["Eduardo Barroco de Melo"]

with open(os.path.join(HERE, "players-data.js"), "w", encoding="utf-8") as f:
    f.write("window.DEFAULT_PLAYERS=" + json.dumps(players, ensure_ascii=False) + ";\n")
    f.write("window.CAPTAIN_PHOTOS=" + json.dumps(captains, ensure_ascii=False) + ";\n")
    f.write("window.CAPTAIN_NOTES=" + json.dumps(captain_notes, ensure_ascii=False) + ";\n")
    f.write("window.PHOTOS2=" + json.dumps(extra, ensure_ascii=False) + ";\n")
print(len(players), "jogadores;", len(captains), "capitães")
