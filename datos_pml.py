"""Datos de PML del CENACE (MTR) para la app y para la GitHub Action.

- Descarga del servicio web SW-PML: cada consulta admite hasta 7 días y 20 NodosP.
  Las consultas siguen una rejilla fija de semanas (desde el inicio del MTR), así los
  nodos con faltantes distintos comparten consultas.
- Cobertura: intervalos de fechas ya consultados de cada nodo. Un día sin datos dentro
  de la cobertura significa que el CENACE no publicó nada para ese nodo ese día (por
  ejemplo, porque el nodo aún no existía).
- Almacén persistente: la rama `datos` del repositorio, con un Parquet por nodo y año y un
  indice.json. Lo mantiene la GitHub Action con los nodos del registro de guardados
  (rama `guardados`, `nodos.json`), que la app edita con el botón «Guardar».
- Almacén en memoria: lo que la app descarga mientras está despierta.

Comportamiento del SW-PML verificado el 24-nov-2026:
- Lapso mayor a 7 días o más de 20 nodos: HTTP 400 con mensaje.
- Fechas antes del inicio del mercado (MTR: 27-ene-2017): HTTP 400.
- Un nodo sin datos en el lapso (aún no existía o no está publicado) llega con
  «Valores» vacío; los demás nodos de la consulta llegan completos.
- Un lapso que pasa del último día publicado devuelve solo los días publicados.
- Días de cambio de horario (hasta 2022): 23 o 25 horas.
"""
from __future__ import annotations

import io
import json
import os
import re
import threading
import time
from collections import OrderedDict, defaultdict
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta, timezone

import pandas as pd
import requests
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

BASE_URL = "https://ws01.cenace.gob.mx:8082/SWPML/SIM"
PROCESO = "MTR"
INICIO_MTR = date(2017, 1, 27)      # inicio del MTR en SIN, BCA y BCS (manual SW-PML)
REZAGO_MTR = 7                      # el MTR del día D se publica el D+7
DIAS_CONSULTA = 7
NODOS_CONSULTA = 20
TIMEOUT = (10, 45)                  # conexión, lectura (s)
SISTEMAS = ("SIN", "BCA", "BCS")

COLUMNAS = ["fecha", "hora", "pml", "pml_ene", "pml_per", "pml_cng"]
PRECIOS = ["pml", "pml_ene", "pml_per", "pml_cng"]

REPO_DATOS = os.environ.get("PML_REPO_DATOS", "augustobcarmo-cmd/cenace-pml-analyzer")
RAMA_DATOS = os.environ.get("PML_RAMA_DATOS", "datos")
RAMA_GUARDADOS = os.environ.get("PML_RAMA_GUARDADOS", "guardados")
INDICE = "indice.json"
REGISTRO = "nodos.json"             # nodos guardados (rama `guardados`); lo escribe la app
EVENTO_GUARDAR = "nodos-guardados"  # repository_dispatch que lanza la GitHub Action
MAX_GUARDADOS = 80
API_GITHUB = "https://api.github.com"


def ultimo_dia_mtr(hoy: date | None = None) -> date:
    """Último día de operación con MTR publicado (o por publicarse hoy)."""
    return (hoy or date.today()) - timedelta(days=REZAGO_MTR)


# ─── Intervalos de fechas ────────────────────────────────────────────────
def unir(intervalos) -> list[tuple[date, date]]:
    """Une intervalos [ini, fin] (inclusive) que se traslapan o se tocan."""
    out: list[list[date]] = []
    for a, b in sorted((a, b) for a, b in intervalos if a <= b):
        if out and a <= out[-1][1] + timedelta(days=1):
            out[-1][1] = max(out[-1][1], b)
        else:
            out.append([a, b])
    return [(a, b) for a, b in out]


def restar(ini: date, fin: date, intervalos) -> list[tuple[date, date]]:
    """Partes de [ini, fin] que no cubren los intervalos."""
    faltan, cursor = [], ini
    for a, b in unir(intervalos):
        if b < cursor:
            continue
        if a > fin:
            break
        if a > cursor:
            faltan.append((cursor, min(fin, a - timedelta(days=1))))
        cursor = max(cursor, b + timedelta(days=1))
        if cursor > fin:
            break
    if cursor <= fin:
        faltan.append((cursor, fin))
    return faltan


def dias(intervalos) -> int:
    return sum((b - a).days + 1 for a, b in unir(intervalos))


def intervalos_a_json(intervalos):
    return [[a.isoformat(), b.isoformat()] for a, b in unir(intervalos)]


def intervalos_de_json(lista):
    out = []
    for par in lista or []:
        try:
            out.append((date.fromisoformat(par[0]), date.fromisoformat(par[1])))
        except (TypeError, ValueError, IndexError):
            continue
    return unir(out)


def bloques(ini: date, fin: date, tope_fin: date | None = None) -> list[tuple[date, date]]:
    """Semanas de la rejilla fija que cubren [ini, fin], recortadas al mercado."""
    ini = max(ini, INICIO_MTR)
    if tope_fin is not None:
        fin = min(fin, tope_fin)
    out = []
    if ini > fin:
        return out
    k = (ini - INICIO_MTR).days // DIAS_CONSULTA
    while True:
        a = INICIO_MTR + timedelta(days=k * DIAS_CONSULTA)
        if a > fin:
            break
        b = a + timedelta(days=DIAS_CONSULTA - 1)
        out.append((a, min(b, tope_fin) if tope_fin else b))
        k += 1
    return out


# ─── Consultas al SW-PML ─────────────────────────────────────────────────
@dataclass(frozen=True)
class Consulta:
    sistema: str
    nodos: tuple
    ini: date
    fin: date

    def url(self, proceso: str = PROCESO) -> str:
        return (f"{BASE_URL}/{self.sistema}/{proceso}/{','.join(self.nodos)}/"
                f"{self.ini:%Y/%m/%d}/{self.fin:%Y/%m/%d}/JSON")


def planificar(faltantes: dict, sistemas: dict, tope_fin: date) -> list[Consulta]:
    """Consultas para cubrir los faltantes {clave: [(ini, fin)]}.

    Agrupa por semana de la rejilla y por sistema, en lotes de 20 nodos. Las
    semanas más recientes van primero: si la descarga se interrumpe, lo reciente
    ya está.
    """
    por_bloque: dict = defaultdict(lambda: defaultdict(list))
    for clave, rangos in faltantes.items():
        sistema = sistemas.get(clave) or "SIN"
        vistos = set()
        for a, b in rangos:
            for blq in bloques(a, b, tope_fin):
                if blq not in vistos:
                    vistos.add(blq)
                    por_bloque[blq][sistema].append(clave)
    consultas = []
    for blq in sorted(por_bloque, reverse=True):
        for sistema, claves in sorted(por_bloque[blq].items()):
            for i in range(0, len(claves), NODOS_CONSULTA):
                consultas.append(Consulta(sistema, tuple(claves[i:i + NODOS_CONSULTA]), *blq))
    return consultas


def normalizar(df: pd.DataFrame) -> pd.DataFrame:
    """Tipos y orden estándar: fecha (día), hora 1-25, precios float64; sin duplicados."""
    if df is None or df.empty:
        return pd.DataFrame({c: pd.Series(dtype="datetime64[ns]" if c == "fecha" else
                                          "int8" if c == "hora" else "float64")
                             for c in COLUMNAS})
    out = df[COLUMNAS].copy()
    out["fecha"] = pd.to_datetime(out["fecha"]).astype("datetime64[ns]")
    out["hora"] = pd.to_numeric(out["hora"], errors="coerce").fillna(0).astype("int8")
    for c in PRECIOS:
        out[c] = pd.to_numeric(out[c], errors="coerce").astype("float64")
    out = out[(out["hora"] >= 1) & out["pml"].notna()]
    return (out.drop_duplicates(["fecha", "hora"], keep="last")
               .sort_values(["fecha", "hora"], ignore_index=True))


def parsear(texto: str) -> dict:
    """{clave: DataFrame} con los nodos que traen datos."""
    obj = json.loads(texto)
    out = {}
    for nd in obj.get("Resultados") or []:
        valores = nd.get("Valores") or []
        if valores:
            out[str(nd.get("clv_nodo", "?"))] = normalizar(pd.DataFrame(valores, columns=COLUMNAS))
    return out


# Desde el 23-dic-2026 el CENACE contesta 403 al nombre que la biblioteca pone por omisión («python-requests»): hay que presentarse.
CLIENTE = "PML-CENACE/1.0"
# El CENACE atiende unas 350 consultas seguidas y luego contesta 429 con «Retry-After: 299» (medido el 23-dic-2026). Insistir no sirve:
# si pide más de unos segundos, lo que falta queda pendiente.
LIMITE = "HTTP 429"
PAUSA_CORTA = 20
_local = threading.local()


def _sesion() -> requests.Session:
    s = getattr(_local, "sesion", None)
    if s is None:
        s = requests.Session()
        s.headers["User-Agent"] = CLIENTE
        s.verify = False            # la cadena de certificados del CENACE no siempre valida
        _local.sesion = s
    return s


def consultar(consulta: Consulta, reintentos: int = 4, espera: float = 1.0):
    """(datos {clave: df}, None) o (None, error). Reintenta fallas de red y 5xx.

    Tras una falla de red se descarta la sesión: una conexión que el servidor (o un
    intermediario) cerró sin avisar deja colgada la siguiente consulta hasta el timeout.
    Si el CENACE pide una pausa larga, devuelve LIMITE sin reintentar.
    """
    error = "sin respuesta"
    for intento in range(reintentos):
        try:
            r = _sesion().get(consulta.url(), timeout=TIMEOUT)
        except requests.RequestException as e:
            error = type(e).__name__
            _local.sesion = None
        except Exception as e:      # noqa: BLE001 — cualquier otra falla cuenta como error de la consulta
            error = f"{type(e).__name__}: {e}"
            _local.sesion = None
        else:
            if r.status_code == 200:
                try:
                    return parsear(r.text), None
                except ValueError:
                    error = "respuesta no es JSON"
            elif r.status_code == 204:
                return {}, None
            elif r.status_code == 400:      # fechas, lapso o nodos inválidos: no se reintenta
                try:
                    msg = r.json().get("Message", "")
                except ValueError:
                    msg = r.text[:120]
                return None, f"HTTP 400 {msg}".strip()
            else:
                error = f"HTTP {r.status_code}"
                if r.status_code == 429:
                    pausa = r.headers.get("Retry-After", "")
                    pausa = int(pausa) if pausa.isdigit() else 0
                    if pausa > PAUSA_CORTA:
                        return None, LIMITE
                    time.sleep(max(pausa, espera * 4 * 2 ** intento))
        if intento < reintentos - 1:
            time.sleep(espera * 2 ** intento)
    return None, error


def ejecutar(consultas, al_llegar, workers: int = 8, progreso=None, limite: float | None = None,
             espera: float = 1.0, gracia: float = 20.0):
    """Corre las consultas en paralelo; al_llegar(consulta, datos) en el hilo que llama.

    limite: time.time() a partir del cual no se lanzan consultas nuevas; las que siguen en
    curso se esperan `gracia` segundos más y luego se abandonan (cuentan como pendientes).
    Si el CENACE pide una pausa larga tampoco se lanzan más: lo que falta queda pendiente.
    Devuelve (errores [{consulta, error}], pendientes sin resultado).
    """
    errores, pendientes = [], list(consultas)
    total, hechas, frenado = len(pendientes), 0, False
    pendientes.reverse()                    # pop() saca la primera
    ex = ThreadPoolExecutor(max_workers=max(1, workers))
    en_curso = {}
    try:
        while pendientes or en_curso:
            ahora = time.time()
            lanzar = not frenado and (limite is None or ahora < limite)
            while pendientes and len(en_curso) < workers * 2 and lanzar:
                c = pendientes.pop()
                en_curso[ex.submit(consultar, c, 4, espera)] = c
            if not en_curso:
                break
            if limite is None:
                tope = None
            elif lanzar:
                tope = max(0.5, limite - ahora)          # despertar al llegar al límite
            else:
                tope = limite + gracia - ahora
                if tope <= 0:
                    break                                  # se abandonan las que siguen colgadas
            listos, _ = wait(list(en_curso), timeout=tope, return_when=FIRST_COMPLETED)
            for fut in listos:
                c = en_curso.pop(fut)
                datos, error = fut.result()
                if error == LIMITE:
                    frenado = True
                    pendientes.append(c)
                    continue
                hechas += 1
                if error is None:
                    al_llegar(c, datos)
                else:
                    errores.append({"consulta": c, "error": error})
                if progreso:
                    progreso(hechas, total)
    finally:
        ex.shutdown(wait=False, cancel_futures=True)
    pendientes.reverse()
    return errores, list(en_curso.values()) + pendientes


def cubierto(consulta: Consulta, datos: dict, clave: str, ultimo: date):
    """Intervalo que queda consultado para el nodo tras una consulta exitosa.

    Las semanas viejas quedan cubiertas aunque vengan vacías (el nodo no existía).
    En los últimos días, solo hasta el último día con datos: lo no publicado se
    vuelve a pedir.
    """
    if consulta.fin < ultimo - timedelta(days=3):
        return (consulta.ini, consulta.fin)
    df = datos.get(clave)
    if df is None or df.empty:
        return None
    hasta = min(consulta.fin, df["fecha"].max().date())
    return (consulta.ini, hasta) if hasta >= consulta.ini else None


def fusionar(*partes) -> pd.DataFrame:
    partes = [p for p in partes if p is not None and not p.empty]
    if not partes:
        return normalizar(None)
    if len(partes) == 1:
        return partes[0]
    return (pd.concat(partes, ignore_index=True)
              .drop_duplicates(["fecha", "hora"], keep="last")
              .sort_values(["fecha", "hora"], ignore_index=True))


class Recolector:
    """Junta las respuestas de una descarga por nodo, con su cobertura."""

    def __init__(self, ultimo: date):
        self.ultimo = ultimo
        self.partes = defaultdict(list)
        self.cubiertos = defaultdict(list)
        self.consultas = 0

    def __call__(self, consulta: Consulta, datos: dict):
        self.consultas += 1
        for clave in consulta.nodos:
            df = datos.get(clave)
            if df is not None and not df.empty:
                self.partes[clave].append(df)
            iv = cubierto(consulta, datos, clave, self.ultimo)
            if iv:
                self.cubiertos[clave].append(iv)

    def vaciar(self):
        """{clave: (df_nuevo, cubiertos)} y deja el recolector vacío."""
        claves = set(self.partes) | set(self.cubiertos)
        out = {c: (fusionar(*self.partes.get(c, [])), list(self.cubiertos.get(c, [])))
               for c in claves}
        self.partes.clear()
        self.cubiertos.clear()
        return out


# ─── Almacén en memoria (app) ────────────────────────────────────────────
@dataclass
class Serie:
    datos: pd.DataFrame = field(default_factory=lambda: normalizar(None))
    cobertura: list = field(default_factory=list)
    version: int = 0
    remoto: dict = field(default_factory=dict)   # {año: «actualizado»} de lo ya cargado de la rama datos
    intento_cola: float = 0.0       # time.time() del último intento de traer los días nuevos

    def desde(self):
        return self.datos["fecha"].iloc[0].date() if not self.datos.empty else None

    def hasta(self):
        return self.datos["fecha"].iloc[-1].date() if not self.datos.empty else None


class Almacen:
    """Series por nodo compartidas por todas las sesiones de la app (con candado)."""

    def __init__(self, max_series: int = 60):
        self._series: OrderedDict = OrderedDict()
        self._lock = threading.RLock()
        self.max_series = max_series

    def get(self, clave: str) -> Serie | None:
        with self._lock:
            s = self._series.get(clave)
            if s is not None:
                self._series.move_to_end(clave)
            return s

    def agregar(self, clave: str, df: pd.DataFrame | None = None, cubiertos=(),
                remoto: dict | None = None, reemplazar: bool = False) -> Serie:
        with self._lock:
            s = self._series.get(clave) or Serie()
            if reemplazar:
                s = Serie(intento_cola=s.intento_cola)
            if df is not None and not df.empty:
                s.datos = fusionar(s.datos, df)
            s.cobertura = unir(list(s.cobertura) + list(cubiertos))
            if remoto:
                s.remoto = {**s.remoto, **remoto}
            s.version += 1
            self._series[clave] = s
            self._series.move_to_end(clave)
            while len(self._series) > self.max_series:
                self._series.popitem(last=False)
            return s

    def marcar_intento_cola(self, clave: str):
        with self._lock:
            s = self._series.get(clave)
            if s is None:
                s = self._series[clave] = Serie()
            s.intento_cola = time.time()

    def claves(self):
        with self._lock:
            return list(self._series)


# ─── Almacén persistente (rama `datos`) ──────────────────────────────────
# Un Parquet por nodo y año: cada corrida solo reescribe los años con datos nuevos, así
# la rama (un único commit que se reemplaza) deja poco rastro en el repositorio.
def carpeta_nodo(clave: str, proceso: str = PROCESO) -> str:
    return f"{proceso}/{re.sub(r'[^A-Za-z0-9_.-]', '_', clave)}"


def archivo_anio(clave: str, anio, proceso: str = PROCESO) -> str:
    return f"{carpeta_nodo(clave, proceso)}/{anio}.parquet"


def archivo_nodo(clave: str, proceso: str = PROCESO) -> str:
    """Formato anterior (un archivo por nodo); se migra al formato por año."""
    return f"{carpeta_nodo(clave, proceso)}.parquet"


def url_remota(ruta: str, ref: str = RAMA_DATOS) -> str:
    """URL de un archivo del repositorio en una rama o, mejor, en un commit (sha)."""
    return f"https://raw.githubusercontent.com/{REPO_DATOS}/{ref}/{ruta}"


def sha_ramas(timeout: int = 15) -> dict:
    """{rama: sha} del repositorio, por el protocolo git (no gasta el límite de la API).

    Leer por sha y no por nombre de rama evita la caché de raw.githubusercontent.com
    (hasta 5 min): el índice y sus archivos salen siempre del mismo commit.
    """
    try:
        r = requests.get(f"https://github.com/{REPO_DATOS}.git/info/refs?service=git-upload-pack",
                         timeout=timeout)
    except Exception:              # noqa: BLE001 — sin sha se lee por nombre de rama
        return {}
    if r.status_code != 200:
        return {}
    return {m.group(2).decode(): m.group(1).decode()
            for m in re.finditer(rb"([0-9a-f]{40}) refs/heads/([^\x00\n]+)", r.content)}


def _get_remoto(ruta: str, ref: str, timeout: int):
    try:
        return requests.get(url_remota(ruta, ref), timeout=timeout)
    except Exception as e:         # noqa: BLE001 — cualquier falla de red se informa igual
        raise RuntimeError(f"GitHub no respondió: {type(e).__name__}") from e


def leer_json_remoto(ruta: str, ref: str = RAMA_DATOS, timeout: int = 20) -> dict:
    """JSON de una rama o commit del repositorio ({} si no existe); RuntimeError si falla."""
    r = _get_remoto(ruta, ref, timeout)
    if r.status_code == 404:
        return {}
    if r.status_code != 200:
        raise RuntimeError(f"GitHub respondió {r.status_code}")
    try:
        return json.loads(r.text)
    except ValueError as e:
        raise RuntimeError(f"{ruta} inválido") from e


def leer_indice_remoto(timeout: int = 20) -> dict:
    """indice.json de la rama datos, con «_ref» = commit del que salió (para leer sus archivos)."""
    ref = sha_ramas().get(RAMA_DATOS) or RAMA_DATOS
    indice = leer_json_remoto(INDICE, ref, timeout)
    if indice:
        indice["_ref"] = ref
    return indice


def leer_registro_remoto(timeout: int = 20) -> dict:
    return leer_json_remoto(REGISTRO, sha_ramas().get(RAMA_GUARDADOS) or RAMA_GUARDADOS, timeout)


def leer_parquet_remoto(ruta: str, ref: str = RAMA_DATOS, timeout: int = 60) -> pd.DataFrame:
    r = _get_remoto(ruta, ref, timeout)
    if r.status_code != 200:
        raise RuntimeError(f"GitHub respondió {r.status_code} para {ruta}")
    return normalizar(pd.read_parquet(io.BytesIO(r.content)))


def archivos_del_indice(meta: dict) -> dict:
    """{año: (ruta, sello)} de un nodo del índice; acepta el formato anterior de un solo archivo."""
    if meta.get("anios"):
        return {a: (m["archivo"], m.get("actualizado", "")) for a, m in meta["anios"].items()}
    if meta.get("archivo") and meta.get("filas"):
        return {"*": (meta["archivo"], meta.get("actualizado", ""))}
    return {}


def leer_serie_remota(meta: dict, sellos_cargados: dict | None = None, ref: str = RAMA_DATOS,
                      workers: int = 8):
    """(df con los años nuevos o cambiados, {año: sello}) de un nodo de la rama datos."""
    pendientes = {a: v for a, v in archivos_del_indice(meta).items()
                  if (sellos_cargados or {}).get(a) != v[1]}
    if not pendientes:
        return normalizar(None), {}
    with ThreadPoolExecutor(max_workers=min(workers, len(pendientes))) as ex:
        partes = list(ex.map(lambda v: leer_parquet_remoto(v[0], ref), pendientes.values()))
    return fusionar(*partes), {a: v[1] for a, v in pendientes.items()}


def leer_almacen_local(carpeta: str) -> tuple[dict, dict]:
    """(indice, {clave: df}) de una copia local de la rama `datos` (formato por año o anterior)."""
    ruta_ind = os.path.join(carpeta, INDICE)
    indice = {}
    if os.path.exists(ruta_ind):
        with open(ruta_ind, encoding="utf-8") as fh:
            indice = json.load(fh)
    series = {}
    for clave, meta in (indice.get("nodos") or {}).items():
        partes = [normalizar(pd.read_parquet(os.path.join(carpeta, ruta)))
                  for ruta, _ in archivos_del_indice(meta).values()
                  if os.path.exists(os.path.join(carpeta, ruta))]
        if partes:
            series[clave] = fusionar(*partes)
    return indice, series


def escribir_anios(carpeta: str, clave: str, df: pd.DataFrame, previo: pd.DataFrame | None,
                   meta_previa: dict, sello: str) -> dict:
    """Escribe los años de un nodo cuyos datos cambiaron. Devuelve el bloque «anios» del índice."""
    df = normalizar(df)
    previos = {}
    if previo is not None and not previo.empty:
        p = normalizar(previo)
        previos = {int(a): g.reset_index(drop=True) for a, g in p.groupby(p["fecha"].dt.year)}
    anios_previos = (meta_previa or {}).get("anios") or {}
    out = {}
    for anio, g in df.groupby(df["fecha"].dt.year):
        anio = int(anio)
        g = g.reset_index(drop=True)
        rel = archivo_anio(clave, anio)
        ruta = os.path.join(carpeta, rel)
        igual = str(anio) in anios_previos and os.path.exists(ruta) and anio in previos and g.equals(previos[anio])
        if not igual:
            os.makedirs(os.path.dirname(ruta), exist_ok=True)
            g.to_parquet(ruta, index=False, compression="zstd")
        out[str(anio)] = {"archivo": rel, "filas": int(len(g)), "bytes": os.path.getsize(ruta),
                          "actualizado": anios_previos[str(anio)]["actualizado"] if igual else sello}
    legado = os.path.join(carpeta, archivo_nodo(clave))
    if os.path.exists(legado):                         # migración desde un archivo por nodo
        os.remove(legado)
    return out


def borrar_nodo(carpeta: str, clave: str):
    """Quita del almacén local los archivos de un nodo que dejó de estar guardado."""
    import shutil
    shutil.rmtree(os.path.join(carpeta, carpeta_nodo(clave)), ignore_errors=True)
    legado = os.path.join(carpeta, archivo_nodo(clave))
    if os.path.exists(legado):
        os.remove(legado)


# ─── Registro de nodos guardados (rama `guardados`, lo edita la app) ─────
def claves_registro(registro: dict) -> list:
    return list((registro or {}).get("nodos") or {})


def _api(token: str, metodo: str, ruta: str, **kw):
    try:
        return requests.request(metodo, f"{API_GITHUB}{ruta}", timeout=30, headers={
            "Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json",
            "X-GitHub-Api-Version": "2022-11-28"}, **kw)
    except requests.RequestException as e:
        raise RuntimeError(f"GitHub no respondió: {type(e).__name__}") from e


def _error_api(r) -> str:
    try:
        msg = r.json().get("message", "")
    except ValueError:
        msg = r.text[:120]
    if r.status_code in (401, 403):
        return f"el token no sirve o no tiene permiso de escritura en el repositorio ({r.status_code}: {msg})"
    return f"GitHub respondió {r.status_code}: {msg}"


def actualizar_registro(token: str, agregar=(), quitar=(), nombres: dict | None = None,
                        hoy: date | None = None) -> dict:
    """Agrega o quita nodos del registro (rama `guardados`) y lanza la GitHub Action.

    Escritura optimista con el sha del archivo: si otro cambio entró antes, se reintenta.
    Devuelve el registro nuevo; RuntimeError con un mensaje legible si algo falla.
    """
    import base64
    ruta = f"/repos/{REPO_DATOS}/contents/{REGISTRO}"
    for _ in range(4):
        r = _api(token, "GET", ruta, params={"ref": RAMA_GUARDADOS})
        if r.status_code == 404:
            raise RuntimeError(f"no existe la rama «{RAMA_GUARDADOS}» con {REGISTRO} en el repositorio")
        if r.status_code != 200:
            raise RuntimeError(_error_api(r))
        actual = r.json()
        registro = json.loads(base64.b64decode(actual["content"]).decode("utf-8"))
        nodos = dict(registro.get("nodos") or {})
        for c in agregar:
            if c not in nodos:
                nodos[c] = {"guardado": (hoy or date.today()).isoformat(), "nombre": (nombres or {}).get(c, "")}
        for c in quitar:
            nodos.pop(c, None)
        if len(nodos) > MAX_GUARDADOS:
            raise RuntimeError(f"el máximo es {MAX_GUARDADOS} nodos guardados")
        nuevo = {**registro, "version": 1, "nodos": dict(sorted(nodos.items()))}
        if nuevo == registro:
            return registro
        accion = ("Guardar " + ", ".join(agregar)) if agregar else ("Dejar de guardar " + ", ".join(quitar))
        cuerpo = {"message": accion, "branch": RAMA_GUARDADOS, "sha": actual["sha"],
                  "content": base64.b64encode((json.dumps(nuevo, ensure_ascii=False, indent=1) + "\n")
                                              .encode("utf-8")).decode("ascii")}
        w = _api(token, "PUT", ruta, json=cuerpo)
        if w.status_code in (200, 201):
            break
        if w.status_code not in (409, 422):
            raise RuntimeError(_error_api(w))
    else:
        raise RuntimeError("el registro cambió varias veces seguidas; vuelve a intentarlo")
    d = _api(token, "POST", f"/repos/{REPO_DATOS}/dispatches",
             json={"event_type": EVENTO_GUARDAR, "client_payload": {"agregar": list(agregar), "quitar": list(quitar)}})
    if d.status_code not in (200, 204):
        raise RuntimeError("registro actualizado, pero no se pudo lanzar la GitHub Action: " + _error_api(d)
                           + ". Correrá sola a las 9:37 o a las 17:37.")
    return nuevo


def ahora_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")
