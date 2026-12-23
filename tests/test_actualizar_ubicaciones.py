"""data/ubicaciones.json: qué se escribe, y que una falla de OpenStreetMap no borre lo que había."""
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import actualizar_ubicaciones as au

CATALOGO = {"04TST-115": {"nombre": "Tastiota", "kv": 115, "estado": "SONORA"},
            "04ZZZ-115": {"nombre": "Nodo Que No Existe", "kv": 115, "estado": "SONORA"}}
SUBS = [{"osm_id": 7, "osm_type": "way", "lat": 28.4, "lon": -111.3, "name": "Tastiota", "operator": "CFE",
         "voltage_kv": 115, "voltage_raw": "115000", "substation": "transmission", "rating": ""}]


@pytest.fixture()
def ruta(tmp_path, monkeypatch):
    monkeypatch.setattr(au, "RUTA", tmp_path / "ubicaciones.json")
    monkeypatch.setattr(au, "parse_catalogo", lambda _: (CATALOGO, "v2026-11-18"))
    monkeypatch.setattr(au, "descargar_subestaciones", lambda: SUBS)
    monkeypatch.setattr(au, "ESPERAS", (0, 0))
    return tmp_path / "ubicaciones.json"


def test_escribe_solo_los_que_coinciden(ruta):
    assert au.main() == 0
    assert json.loads(ruta.read_text(encoding="utf-8"))["nodos"] == {"04TST-115": [28.4, -111.3, "Tastiota", "Excelente", "way/7"]}
    antes = ruta.stat().st_mtime_ns
    assert au.main() == 0 and ruta.stat().st_mtime_ns == antes       # sin cambios no se reescribe


def test_si_openstreetmap_falla_o_trae_de_menos_se_conserva_lo_anterior(ruta, monkeypatch):
    ruta.write_text(json.dumps({"nodos": {f"N{i}": [1, 2, "x", "Bueno", "way/1"] for i in range(5)}}), encoding="utf-8")
    antes = ruta.read_text(encoding="utf-8")
    assert au.main() == 0                                            # 1 coincidencia frente a 5

    def falla():
        raise RuntimeError("Overpass respondió 504")
    monkeypatch.setattr(au, "descargar_subestaciones", falla)
    assert au.main() == 0
    assert ruta.read_text(encoding="utf-8") == antes
    ruta.unlink()
    assert au.main() == 1 and not ruta.exists()
