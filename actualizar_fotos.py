# -*- coding: utf-8 -*-
"""
Busca la foto de cada material del portal en Autoplanet y la deja anotada en
fotos_autoplanet.json  (material -> ruta de la imagen, "" si no tiene foto).

No descarga las imagenes: el portal las carga directo desde Autoplanet, asi que
solo se guarda la ruta (la API publica de producto la entrega por codigo SAP).

Es incremental: solo consulta los materiales que aun no estan en el archivo.
    python actualizar_fotos.py              # materiales nuevos
    python actualizar_fotos.py --reintentar # ademas, los que no tenian foto
    python actualizar_fotos.py --regenerar  # vuelve a consultar todos
Despues hay que regenerar el portal:  python generar_portal.py
"""
from __future__ import annotations

import json
import urllib.error
import sys
import time
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

RAIZ_PORTAL = Path(__file__).resolve().parent
sys.path.insert(0, str(RAIZ_PORTAL.parent / "dashboard-obsolescencia"))

from src.services import cargador_excel as datos  # noqa: E402

CACHE = RAIZ_PORTAL / "fotos_autoplanet.json"
API = "https://api.autoplanet.cl/webapi/product/getProductDetail?productCode={}"
PREFIJO = "/medias/"     # se quita al guardar: el portal lo vuelve a poner
FORMATO = "product"                                # imagen de ~300 px; la grande es «superZoom»


def buscar_ruta(material: str):
    """Ruta de la foto, "" si el producto no tiene, None si la consulta fallo (se reintenta despues)."""
    for intento in range(3):
        try:
            req = urllib.request.Request(API.format(material), headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=25) as r:
                d = json.load(r)
            if not d.get("isValid") and d.get("statusCode") not in (200, None):
                return ""
            imgs = (d.get("data") or {}).get("images") or []
            def ruta(tipo, formato):
                for im in imgs:
                    if im.get("imageType") == tipo and im.get("format") == formato and im.get("url"):
                        u = im["url"]
                        return u[len(PREFIJO):] if u.startswith(PREFIJO) else u
                return ""
            chica = ruta("PRIMARY", FORMATO)
            if not chica:
                return ""
            grande = ruta("GALLERY", "superZoom")      # para ampliar a pantalla completa
            return chica + ("|" + grande if grande and grande != chica else "")
        except urllib.error.HTTPError as e:
            if e.code in (400, 404, 412):     # 412 = el codigo no existe en Autoplanet
                return ""
            time.sleep(1.5 * (intento + 1))
        except Exception:
            time.sleep(1.5 * (intento + 1))
    return None


def main() -> int:
    reintentar = "--reintentar" in sys.argv
    regenerar = "--regenerar" in sys.argv         # vuelve a consultar TODOS (p. ej. si cambia el formato guardado)
    materiales = sorted({str(m).strip() for m in datos.cargar().df["material"]})
    cache = json.loads(CACHE.read_text(encoding="utf-8")) if CACHE.exists() else {}
    pendientes = [m for m in materiales if regenerar or m not in cache or (reintentar and cache[m] == "")]
    print(f"{len(materiales):,} materiales en el portal; {len(pendientes):,} por consultar "
          f"({len(materiales) - len(pendientes):,} ya estaban).")

    hechos = fallidos = 0
    t0 = time.time()
    with ThreadPoolExecutor(max_workers=8) as ex:
        for m, ruta in zip(pendientes, ex.map(buscar_ruta, pendientes)):
            if ruta is None:
                fallidos += 1
                continue
            cache[m] = ruta
            hechos += 1
            if hechos % 250 == 0:
                CACHE.write_text(json.dumps(cache, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
                print(f"  {hechos:,}/{len(pendientes):,}  ({time.time() - t0:.0f} s)", flush=True)
    CACHE.write_text(json.dumps(cache, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")

    con = sum(1 for m in materiales if cache.get(m))
    print(f"Listo: {con:,} con foto, {len(materiales) - con - sum(1 for m in materiales if m not in cache):,} sin foto, "
          f"{fallidos} con error de consulta (se reintentan al volver a correr).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
