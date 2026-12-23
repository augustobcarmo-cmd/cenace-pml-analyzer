#!/usr/bin/env python3
"""Ubicación aproximada de todos los NodosP del catálogo: data/ubicaciones.json.

El CENACE no publica coordenadas. Se piden a OpenStreetMap las subestaciones de México y a
cada nodo se le asigna la de nombre parecido, en el mismo estado y con la misma tensión
(ubicacion.py). Los nodos sin coincidencia no se escriben.

    {"fecha": "2026-12-23", "fuente": "…", "nodos": {clave: [lat, lon, subestación, coincidencia, "way/123"]}}

Si OpenStreetMap falla tres veces o si las coincidencias caen más de 10 %, el archivo anterior
se conserva; solo es un error (código 1) si todavía no hay archivo.

    python scripts/actualizar_ubicaciones.py
"""
import json
import sys
import time
from concurrent.futures import ProcessPoolExecutor
from datetime import datetime, timezone
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ))
from catalogo import parse_catalogo  # noqa: E402
from ubicacion import descargar_subestaciones, matchear_nodos  # noqa: E402

RUTA = RAIZ / "data" / "ubicaciones.json"
FUENTE = "OpenStreetMap (© colaboradores de OpenStreetMap, ODbL)"
CAIDA_MAXIMA = 0.10
POR_TANDA = 100
ESPERAS = (60, 180, 0)           # segundos entre intentos con OpenStreetMap


def ubicar(claves, catalogo, subestaciones):
    """{clave: [lat, lon, subestación, coincidencia, "tipo/id de OSM"]} de los nodos con coincidencia."""
    return {r["clave"]: [round(r["lat"], 5), round(r["lon"], 5), r["nombre_osm"], r["calidad"].split(" ", 1)[1],
                         f"{r['osm_type']}/{r['osm_id']}"]
            for r in matchear_nodos(claves, catalogo, subestaciones) if r["lat"] is not None}


def conservar(antes):
    print(f"::warning::Se conservan las {len(antes)} ubicaciones anteriores" if antes else "::error::No hay ubicaciones")
    return 0 if antes else 1


def main():
    catalogo, version = parse_catalogo(RAIZ / "data" / "catalogo_nodos.xlsx")
    antes = json.loads(RUTA.read_text(encoding="utf-8")).get("nodos", {}) if RUTA.exists() else {}
    for espera in ESPERAS:
        try:
            subestaciones = descargar_subestaciones()
            break
        except RuntimeError as e:
            print(f"::warning::{e}")
            time.sleep(espera)
    else:
        return conservar(antes)
    claves = sorted(catalogo)
    tandas = [claves[i:i + POR_TANDA] for i in range(0, len(claves), POR_TANDA)]
    nodos = {}
    with ProcessPoolExecutor() as procesos:
        for parte in procesos.map(ubicar, tandas, [catalogo] * len(tandas), [subestaciones] * len(tandas)):
            nodos.update(parte)
    print(f"Catálogo {version}: {len(nodos)} de {len(claves)} nodos con subestación ({len(subestaciones)} en OpenStreetMap)")
    if len(nodos) < (1 - CAIDA_MAXIMA) * len(antes) or not nodos:
        return conservar(antes)
    if nodos == antes:
        print("Sin cambios")
        return 0
    lineas = ",\n".join(f"  {json.dumps(c)}: {json.dumps(v, ensure_ascii=False)}" for c, v in sorted(nodos.items()))
    RUTA.write_text(f'{{\n "fecha": "{datetime.now(timezone.utc):%Y-%m-%d}",\n "fuente": {json.dumps(FUENTE, ensure_ascii=False)},\n'
                    f' "nodos": {{\n{lineas}\n }}\n}}\n', encoding="utf-8")
    return 0


if __name__ == "__main__":
    sys.exit(main())
