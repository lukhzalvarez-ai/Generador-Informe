"""OCR local opcional: solo propone coincidencias exactas con datos conocidos."""
import csv
import io
import re
import shutil
import subprocess
from .imagenes import abrir_normalizada

def reconocer(datos, vin="", km=""):
    if not shutil.which("tesseract"):
        return None
    vin = re.sub(r"[^A-Z0-9]", "", str(vin).upper())
    km = re.sub(r"\D", "", str(km))
    base = abrir_normalizada(datos, 1800)
    for rot in (0, 90, 270, 180):
        img = base.rotate(-rot, expand=True)
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        try:
            res = subprocess.run(["tesseract", "stdin", "stdout", "--psm", "11", "tsv"], input=buf.getvalue(), capture_output=True, timeout=12, check=True)
            rows = list(csv.DictReader(io.StringIO(res.stdout.decode("utf-8", errors="replace")), delimiter="\t"))
        except (OSError, subprocess.SubprocessError):
            continue
        for row in rows:
            token = re.sub(r"[^A-Z0-9]", "", (row.get("text") or "").upper())
            tipo = "VIN" if len(vin)==17 and token==vin else "Odómetro" if len(km)>=4 and token==km else None
            if not tipo or float(row.get("conf") or -1)<65:
                continue
            x,y,w,h = [int(row[k]) for k in ("left","top","width","height")]
            W,H = img.size
            dx,dy = max(w*.35, W*.04), max(h*2, H*.07)
            crop = (max(0,(x-dx)/W),max(0,(y-dy)/H),min(1,(x+w+dx)/W),min(1,(y+h+dy)/H))
            return {"tipo":tipo,"rot":rot,"crop":crop}
    return None
