# -*- coding: utf-8 -*-
"""
Puente de ejemplo de Asepsia Total.

Deja controlar desde el celular, en cualquier parte, un inventario guardado en
un Excel de este PC y ver la cámara del PC:

  - el inventario vive en datos/inventario.xlsx (se crea con datos de ejemplo),
  - la página del celular está publicada gratis en GitHub Pages (carpeta docs),
  - un túnel gratuito de Cloudflare deja entrar al celular sin abrir puertos
    del router; todo lo que llega del celular necesita la clave del puente.

Uso:
  python servidor.py                 puente + túnel
  python servidor.py --sin-tunel     solo en este PC, para probar
  python servidor.py --nueva-clave   cambia la clave (los celulares viejos quedan fuera)
"""

# ---------------- Parámetros ----------------
PUERTO = 8766                     # 8765 lo usa el servidor del sticker NFC del portapapeles
INDICE_CAMARA = 0                 # 0 = cámara principal del PC
SEGUNDOS_APAGAR_CAMARA = 20       # se apaga si nadie la mira
PAGINA_CELULAR = "https://ingenieriabyd07-tech.github.io/inventario-celular-demo/"
PUBLICAR_DIRECCION_EN_GITHUB = True   # sube docs/servidor.json con la dirección del túnel
MOVIMIENTOS_EN_RESPUESTA = 15

import argparse
import datetime as dt
import base64
import hmac
import io
import json
import os
import re
import secrets
import shutil
import subprocess
import sys
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import quote, urlparse

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("Falta openpyxl. Instálelo con: python -m pip install openpyxl")
try:
    import cv2
except ImportError:
    cv2 = None
try:
    import qrcode
except ImportError:
    qrcode = None

RAIZ = Path(__file__).resolve().parent.parent
DATOS = RAIZ / "datos"
EXCEL = DATOS / "inventario.xlsx"
CONFIG = DATOS / "config_local.json"
RESPALDOS = DATOS / "respaldos"
DOCS = RAIZ / "docs"

_u = urlparse(PAGINA_CELULAR)
ORIGENES = {f"{_u.scheme}://{_u.netloc}", f"http://localhost:{PUERTO}", f"http://127.0.0.1:{PUERTO}"}

ESTADO = {"tunel": "", "tunel_error": "", "inicio": dt.datetime.now()}
CLAVE = ""          # clave de la dueña: todos los permisos
CLAVE_EMP = ""      # clave de la empleada: registra, y lo suyo queda por revisar
LOCK_EXCEL = threading.Lock()


class ErrorUsuario(Exception):
    """Error que se muestra tal cual en el celular."""


def log(msg):
    print(dt.datetime.now().strftime("%H:%M:%S"), msg, flush=True)


# ---------------- Excel ----------------
ENC_INV = ["Código", "Producto", "Unidad", "Existencia", "Mínimo", "Sale de", "Contenido", "Caneca"]
ENC_MOV = ["Fecha", "Hora", "Tipo", "Código", "Producto", "Cantidad", "Unidad", "Nota", "Desde", "Registro", "Quién", "Revisión"]
# Código, producto, unidad, existencia, mínimo, granel del que sale, contenido por unidad,
# cuánto trae una caneca o bulto (en la unidad del producto; vacío si no se maneja por caneca)
EJEMPLO = [
    ("DET", "Detergente lavadora (granel)", "L", 69, 20, None, None, 20),
    ("DET-GAL", "Detergente lavadora, galón", "und", 14, 5, "DET", 3.785, None),
    ("DET-LIT", "Detergente lavadora, litro", "und", 22, 8, "DET", 1, None),
    ("DES", "Desinfectante de piso (granel)", "L", 31, 20, None, None, 20),
    ("CLO", "Cloro 5,25 % (granel)", "L", 46, 20, None, None, 20),
    ("CLO-GAL", "Cloro 5,25 %, galón", "und", 3, 5, "CLO", 3.785, None),
    ("ALC", "Alcohol 70 % (granel)", "L", 36, 20, None, None, 20),
    ("EMO", "Esencia morada", "ml", 900, 1000, None, None, None),
    ("EAM", "Esencia amarilla", "ml", 3100, 1000, None, None, None),
    ("PIS", "Cloro granulado piscina (granel)", "kg", 72, 45, None, None, 45),
    ("PIS-LB", "Cloro granulado piscina, libra", "und", 14, 5, "PIS", 0.5, None),
    ("ESC", "Escoba", "und", 15, 4, None, None, None),
    ("TRA", "Trapero", "und", 3, 4, None, None, None),
]
TIPOS = {"producido": "Producido", "empacado": "Empacado", "descontado": "Descontado"}


def crear_excel():
    DATOS.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    inv = wb.active
    inv.title = "Inventario"
    inv.append(ENC_INV)
    for fila in EJEMPLO:
        inv.append(list(fila))
    mov = wb.create_sheet("Movimientos")
    mov.append(ENC_MOV)
    for hoja, anchos in ((inv, [11, 34, 9, 12, 10, 10, 11, 9]), (mov, [12, 8, 16, 10, 34, 11, 9, 30, 10, 18, 10, 16])):
        for i, ancho in enumerate(anchos, 1):
            hoja.column_dimensions[get_column_letter(i)].width = ancho
        for celda in hoja[1]:
            celda.font = Font(bold=True)
            celda.fill = PatternFill("solid", fgColor="E7ECEF")
        hoja.freeze_panes = "A2"
    for fila in inv.iter_rows(min_row=2):
        fila[3].number_format = "#,##0.00"
        fila[4].number_format = "#,##0.00"
        fila[6].number_format = "0.000"
    wb.save(EXCEL)


def migrar_excel():
    """Agrega la columna Caneca y los productos de ejemplo que falten a un Excel creado antes."""
    with LOCK_EXCEL:
        wb = openpyxl.load_workbook(EXCEL)
        try:
            inv = wb["Inventario"]
            cambios = False
            if str(inv.cell(row=1, column=8).value or "").strip() != "Caneca":
                inv.cell(row=1, column=8, value="Caneca")
                inv.cell(row=1, column=8).font = Font(bold=True)
                inv.cell(row=1, column=8).fill = PatternFill("solid", fgColor="E7ECEF")
                inv.column_dimensions["H"].width = 9
                cambios = True
            por_codigo = {e[0]: e for e in EJEMPLO}
            existentes = set()
            for fila in inv.iter_rows(min_row=2):
                cod = str(fila[0].value or "").strip()
                if not cod:
                    continue
                existentes.add(cod)
                celda = inv.cell(row=fila[0].row, column=8)
                if celda.value in (None, "") and cod in por_codigo and por_codigo[cod][7]:
                    celda.value = por_codigo[cod][7]
                    cambios = True
            mov = wb["Movimientos"]
            for col, nombre, ancho in ((10, "Registro", 18), (11, "Quién", 10), (12, "Revisión", 16)):
                if str(mov.cell(row=1, column=col).value or "").strip() != nombre:
                    mov.cell(row=1, column=col, value=nombre)
                    mov.cell(row=1, column=col).font = Font(bold=True)
                    mov.cell(row=1, column=col).fill = PatternFill("solid", fgColor="E7ECEF")
                    mov.column_dimensions[get_column_letter(col)].width = ancho
                    cambios = True
            for e in EJEMPLO:
                if e[0] not in existentes and e[0] in ("DES", "ALC", "EAM"):
                    inv.append(list(e))
                    cambios = True
            if cambios:
                guardar(wb)
                log("Actualicé el Excel: columna Caneca y productos para producción.")
        finally:
            wb.close()


def numero(v, defecto=0.0):
    if v is None or v == "":
        return defecto
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip().replace(".", "").replace(",", ".")) if "," in str(v) else float(v)
    except ValueError:
        return defecto


def leer_productos(wb):
    lista = []
    for fila in wb["Inventario"].iter_rows(min_row=2, values_only=True):
        fila = (list(fila) + [None] * 8)[:8]
        if not fila[0]:
            continue
        caneca = numero(fila[7], 0) if fila[7] not in (None, "") else 0
        lista.append({
            "codigo": str(fila[0]).strip(),
            "producto": str(fila[1] or ""),
            "unidad": str(fila[2] or ""),
            "existencia": round(numero(fila[3]), 4),
            "minimo": round(numero(fila[4]), 4),
            "origen": str(fila[5]).strip() if fila[5] else "",
            "contenido": numero(fila[6], None) if fila[6] not in (None, "") else None,
            "caneca": caneca if caneca > 0 else None,
        })
    return lista


def leer_movimientos(wb, n=MOVIMIENTOS_EN_RESPUESTA):
    filas = [f for f in wb["Movimientos"].iter_rows(min_row=2, values_only=True) if f and f[0]]
    salida = []
    for f in reversed(filas[-n:]):
        f = (list(f) + [None] * 12)[:12]
        fecha = f[0].strftime("%Y-%m-%d") if hasattr(f[0], "strftime") else str(f[0])
        salida.append({"fecha": fecha, "hora": str(f[1] or ""), "tipo": str(f[2] or ""), "codigo": str(f[3] or ""),
                       "producto": str(f[4] or ""), "cantidad": numero(f[5]), "unidad": str(f[6] or ""),
                       "nota": str(f[7] or ""), "desde": str(f[8] or ""), "registro": str(f[9] or ""),
                       "quien": str(f[10] or ""), "revision": str(f[11] or "")})
    return salida


def leer_pendientes(wb):
    """Registros de la empleada que la dueña todavía no revisa, agrupados por registro."""
    grupos = {}
    for f in wb["Movimientos"].iter_rows(min_row=2, values_only=True):
        f = (list(f) + [None] * 12)[:12]
        if not f[0] or str(f[11] or "") != "Por revisar":
            continue
        fecha = f[0].strftime("%Y-%m-%d") if hasattr(f[0], "strftime") else str(f[0])
        g = grupos.setdefault(str(f[9]), {"id": str(f[9]), "fecha": fecha, "hora": str(f[1] or ""),
                                           "quien": str(f[10] or ""), "filas": []})
        g["filas"].append({"tipo": str(f[2] or ""), "codigo": str(f[3] or ""), "producto": str(f[4] or ""),
                           "cantidad": numero(f[5]), "unidad": str(f[6] or ""), "nota": str(f[7] or "")})
    return list(grupos.values())


def estado_excel(wb, ahora=None):
    return {"productos": leer_productos(wb), "movimientos": leer_movimientos(wb), "pendientes": leer_pendientes(wb),
            "actualizado": (ahora or dt.datetime.now()).isoformat(timespec="seconds")}


def nuevo_registro(ahora):
    return ahora.strftime("%Y%m%d-%H%M%S-") + secrets.token_hex(2)


def revision_inicial(quien):
    return "Por revisar" if quien == "Empleada" else ""


def foto_inventario():
    with LOCK_EXCEL:
        wb = openpyxl.load_workbook(EXCEL)
        try:
            return estado_excel(wb)
        finally:
            wb.close()


def fmt(x):
    r = round(x, 2)
    txt = f"{r:,.2f}".rstrip("0").rstrip(".") if r != int(r) else f"{int(r):,}"
    return txt.replace(",", "§").replace(".", ",").replace("§", ".")


def respaldo_diario():
    RESPALDOS.mkdir(parents=True, exist_ok=True)
    destino = RESPALDOS / f"inventario_{dt.date.today().isoformat()}.xlsx"
    if not destino.exists():
        shutil.copy2(EXCEL, destino)


def guardar(wb):
    temporal = EXCEL.with_name("inventario.tmp.xlsx")
    wb.save(temporal)
    try:
        os.replace(temporal, EXCEL)
    except PermissionError:
        temporal.unlink(missing_ok=True)
        raise ErrorUsuario("El Excel está abierto en el PC. Ciérrelo y vuelva a intentar.")


def registrar(tipo, codigo, cantidad, nota, desde, quien="Dueña"):
    if tipo not in TIPOS:
        raise ErrorUsuario("Tipo de movimiento desconocido.")
    if not isinstance(cantidad, (int, float)) or cantidad <= 0 or cantidad > 1e7:
        raise ErrorUsuario("La cantidad debe ser un número mayor que cero.")
    nota = str(nota or "")[:120]
    with LOCK_EXCEL:
        wb = openpyxl.load_workbook(EXCEL)
        try:
            inv = wb["Inventario"]
            filas = {str(r[0].value).strip(): r for r in inv.iter_rows(min_row=2) if r[0].value}
            if codigo not in filas:
                raise ErrorUsuario("Ese producto no está en el Excel.")
            fila = filas[codigo]
            unidad = str(fila[2].value or "")
            if unidad == "und" and cantidad != int(cantidad):
                raise ErrorUsuario("Este producto se cuenta en unidades enteras.")
            existencia = numero(fila[3].value)
            ahora = dt.datetime.now()
            renglones = []
            if tipo == "producido":
                fila[3].value = round(existencia + cantidad, 4)
                renglones.append([TIPOS[tipo], codigo, fila[1].value, cantidad, unidad, nota])
            elif tipo == "descontado":
                if cantidad > existencia + 1e-9:
                    raise ErrorUsuario(f"No alcanza: hay {fmt(existencia)} {unidad}.")
                fila[3].value = round(existencia - cantidad, 4)
                renglones.append([TIPOS[tipo], codigo, fila[1].value, -cantidad, unidad, nota])
            else:
                origen = str(fila[5].value or "").strip()
                contenido = numero(fila[6].value, 0)
                if not origen or origen not in filas or contenido <= 0:
                    raise ErrorUsuario("Este producto no se empaca desde un granel.")
                fo = filas[origen]
                usa = round(cantidad * contenido, 4)
                exi_o = numero(fo[3].value)
                if usa > exi_o + 1e-9:
                    raise ErrorUsuario(f"No alcanza el granel: hay {fmt(exi_o)} {fo[2].value} y se necesitan {fmt(usa)}.")
                fo[3].value = round(exi_o - usa, 4)
                fila[3].value = round(existencia + cantidad, 4)
                renglones.append([TIPOS[tipo], codigo, fila[1].value, cantidad, unidad, nota])
                renglones.append(["Empacado (sale)", origen, fo[1].value, -usa, fo[2].value, f"Para {fmt(cantidad)} {unidad} de {codigo}"])
            mov = wb["Movimientos"]
            reg = nuevo_registro(ahora)
            for r in renglones:
                mov.append([ahora.date(), ahora.strftime("%H:%M")] + r + [desde, reg, quien, revision_inicial(quien)])
                mov.cell(row=mov.max_row, column=1).number_format = "yyyy-mm-dd"
            respaldo_diario()
            guardar(wb)
            return estado_excel(wb, ahora)
        finally:
            wb.close()


def registrar_produccion(datos, desde, quien="Dueña"):
    """Una tanda: suma las canecas del producto y descuenta todos los insumos en un solo guardado."""
    producto = str(datos.get("producto", "")).strip()
    canecas = datos.get("canecas")
    if isinstance(canecas, str):
        canecas = numero(canecas, -1)
    if not isinstance(canecas, (int, float)) or canecas <= 0 or canecas > 1000:
        raise ErrorUsuario("Escriba cuántas canecas salieron.")
    insumos = datos.get("insumos") or []
    if not isinstance(insumos, list) or len(insumos) > 12:
        raise ErrorUsuario("La lista de insumos no es válida.")
    nota = str(datos.get("nota") or "")[:120]
    with LOCK_EXCEL:
        wb = openpyxl.load_workbook(EXCEL)
        try:
            inv = wb["Inventario"]
            filas = {str(r[0].value).strip(): r for r in inv.iter_rows(min_row=2) if r[0].value}

            def caneca_de(fila):
                return numero(fila[7].value, 0) if len(fila) > 7 and fila[7].value not in (None, "") else 0

            if producto not in filas:
                raise ErrorUsuario("Ese producto no está en el Excel.")
            fp = filas[producto]
            cap = caneca_de(fp)
            if cap <= 0:
                raise ErrorUsuario(f"{fp[1].value}: falta el tamaño de la caneca en la columna Caneca del Excel.")
            entra = round(canecas * cap, 4)
            salen = {}
            for ins in insumos:
                if not isinstance(ins, dict):
                    raise ErrorUsuario("La lista de insumos no es válida.")
                cod = str(ins.get("codigo", "")).strip()
                q = ins.get("cantidad")
                if isinstance(q, str):
                    q = numero(q, -1)
                if cod not in filas:
                    raise ErrorUsuario("Uno de los insumos no está en el Excel.")
                if cod == producto:
                    raise ErrorUsuario("El insumo no puede ser el mismo producto que se preparó.")
                if not isinstance(q, (int, float)) or q <= 0 or q > 1e7:
                    raise ErrorUsuario(f"Escriba cuánto se gastó de {filas[cod][1].value}.")
                if ins.get("en") == "canecas":
                    capi = caneca_de(filas[cod])
                    if capi <= 0:
                        raise ErrorUsuario(f"{filas[cod][1].value} no se maneja por caneca.")
                    q = q * capi
                salen[cod] = round(salen.get(cod, 0) + q, 4)
            for cod, q in salen.items():
                exi = numero(filas[cod][3].value)
                if q > exi + 1e-9:
                    raise ErrorUsuario(f"No alcanza {filas[cod][1].value}: hay {fmt(exi)} {filas[cod][2].value} y se gastan {fmt(q)}.")
            ahora = dt.datetime.now()
            tanda = f"Tanda de {fmt(canecas)} caneca{'s' if canecas != 1 else ''}"
            renglones = []
            fp[3].value = round(numero(fp[3].value) + entra, 4)
            renglones.append(["Producido", producto, fp[1].value, entra, str(fp[2].value or ""), (tanda + (". " + nota if nota else ""))])
            for cod, q in salen.items():
                fi = filas[cod]
                fi[3].value = round(numero(fi[3].value) - q, 4)
                renglones.append(["Insumo de producción", cod, fi[1].value, -q, str(fi[2].value or ""), f"Para {tanda.lower()} de {producto}"])
            mov = wb["Movimientos"]
            reg = nuevo_registro(ahora)
            for r in renglones:
                mov.append([ahora.date(), ahora.strftime("%H:%M")] + r + [desde, reg, quien, revision_inicial(quien)])
                mov.cell(row=mov.max_row, column=1).number_format = "yyyy-mm-dd"
            respaldo_diario()
            guardar(wb)
            return estado_excel(wb, ahora)
        finally:
            wb.close()


def revisar(registro, accion, desde):
    """La dueña aprueba o anula lo que registró la empleada. Anular devuelve el inventario y deja constancia."""
    if accion not in ("aprobar", "anular", "aprobar_todo"):
        raise ErrorUsuario("Acción de revisión desconocida.")
    with LOCK_EXCEL:
        wb = openpyxl.load_workbook(EXCEL)
        try:
            mov = wb["Movimientos"]
            ahora = dt.datetime.now()
            hhmm = ahora.strftime("%H:%M")
            filas = [r for r in mov.iter_rows(min_row=2) if len(r) >= 12 and str(r[11].value or "") == "Por revisar"
                     and (accion == "aprobar_todo" or str(r[9].value or "") == str(registro))]
            if not filas:
                raise ErrorUsuario("Ese registro ya fue revisado.")
            if accion in ("aprobar", "aprobar_todo"):
                for r in filas:
                    r[11].value = f"Aprobado {hhmm}"
            else:
                prods = {str(x[0].value).strip(): x for x in wb["Inventario"].iter_rows(min_row=2) if x[0].value}
                nuevos = {}
                for r in filas:
                    cod = str(r[3].value or "").strip()
                    if cod not in prods:
                        raise ErrorUsuario(f"{r[4].value}: ya no está en el Excel; corríjalo a mano.")
                    nuevos[cod] = round(nuevos.get(cod, numero(prods[cod][3].value)) - numero(r[5].value), 4)
                for cod, v in nuevos.items():
                    if v < -1e-9:
                        raise ErrorUsuario(f"No se puede anular: {prods[cod][1].value} quedaría en negativo. "
                                           "Seguramente ya se usó; corríjalo con un conteo.")
                for cod, v in nuevos.items():
                    prods[cod][3].value = v
                hora_orig = str(filas[0][1].value or "")
                for r in filas:
                    r[11].value = f"Anulado {hhmm}"
                for r in list(filas):
                    mov.append([ahora.date(), hhmm, "Anulación", r[3].value, r[4].value, -numero(r[5].value), r[6].value,
                                f"Anula lo registrado a las {hora_orig}", desde, r[9].value, "Dueña", ""])
                    mov.cell(row=mov.max_row, column=1).number_format = "yyyy-mm-dd"
            guardar(wb)
            return estado_excel(wb, ahora)
        finally:
            wb.close()


# ---------------- Cámara ----------------
class Camara:
    def __init__(self, indice):
        self.indice = indice
        self.cap = None
        self.cuadro = None
        self.uso = 0.0
        self.lock = threading.Lock()
        self.disponible = cv2 is not None

    def _abrir(self):
        cap = cv2.VideoCapture(self.indice, cv2.CAP_DSHOW) if os.name == "nt" else cv2.VideoCapture(self.indice)
        if not cap.isOpened():
            cap.release()
            return False
        cap.set(cv2.CAP_PROP_FRAME_WIDTH, 640)
        cap.set(cv2.CAP_PROP_FRAME_HEIGHT, 480)
        self.cap = cap
        threading.Thread(target=self._leer, daemon=True).start()
        log("Cámara encendida")
        return True

    def _leer(self):
        while True:
            with self.lock:
                cap = self.cap
                if cap is None:
                    return
                if time.time() - self.uso > SEGUNDOS_APAGAR_CAMARA:
                    cap.release()
                    self.cap = None
                    self.cuadro = None
                    log("Cámara apagada (nadie la está mirando)")
                    return
            ok, cuadro = cap.read()
            if ok:
                self.cuadro = cuadro
            else:
                time.sleep(0.05)

    def foto(self):
        if not self.disponible:
            return None
        self.uso = time.time()
        with self.lock:
            if self.cap is None and not self._abrir():
                return None
        t0 = time.time()
        while self.cuadro is None and time.time() - t0 < 5:
            time.sleep(0.05)
        cuadro = self.cuadro
        if cuadro is None:
            return None
        cuadro = cuadro.copy()
        sello = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        y = cuadro.shape[0] - 14
        cv2.putText(cuadro, sello, (12, y), cv2.FONT_HERSHEY_SIMPLEX, 0.6, (0, 0, 0), 3, cv2.LINE_AA)
        cv2.putText(cuadro, sello, (12, y), cv2.FONT_HERSHEY_SIMPLEX, 0.6, (255, 255, 255), 1, cv2.LINE_AA)
        ok, buf = cv2.imencode(".jpg", cuadro, [cv2.IMWRITE_JPEG_QUALITY, 70])
        return buf.tobytes() if ok else None

    def cerrar(self):
        with self.lock:
            if self.cap is not None:
                self.cap.release()
                self.cap = None


CAMARA = Camara(INDICE_CAMARA)


# ---------------- Clave ----------------
def leer_config():
    DATOS.mkdir(parents=True, exist_ok=True)
    if CONFIG.exists():
        try:
            return json.loads(CONFIG.read_text(encoding="utf-8"))
        except ValueError:
            pass
    return {}


def cargar_claves(nueva=False, nueva_emp=False):
    """La clave de siempre queda para la dueña; la empleada tiene la suya y se puede cambiar sin tocar la otra."""
    cfg = leer_config()
    cambio = False
    if nueva or not cfg.get("clave"):
        cfg["clave"] = secrets.token_urlsafe(12)
        cambio = True
        log("Clave nueva de la dueña: su celular debe volver a escanear el código.")
    if nueva_emp or not cfg.get("clave_empleada"):
        cfg["clave_empleada"] = secrets.token_urlsafe(12)
        cambio = True
        log("Clave nueva de la empleada: su celular debe volver a escanear el código.")
    if cambio:
        CONFIG.write_text(json.dumps(cfg, indent=2), encoding="utf-8")
    return cfg["clave"], cfg["clave_empleada"]


def renovar_clave_empleada():
    global CLAVE_EMP
    _, CLAVE_EMP = cargar_claves(nueva_emp=True)


def enlace_celular(clave):
    if not ESTADO["tunel"]:
        return ""
    return f"{PAGINA_CELULAR}#s={quote(ESTADO['tunel'], safe='')}&k={quote(clave, safe='')}"


def enlace_tunel_directo(clave):
    # La misma página servida por el puente a través del túnel; no depende de GitHub Pages.
    if not ESTADO["tunel"]:
        return ""
    t = ESTADO["tunel"]
    return f"{t}/app/#s={quote(t, safe='')}&k={quote(clave, safe='')}"


def enlace_local(clave):
    return f"http://localhost:{PUERTO}/app/#s={quote(f'http://localhost:{PUERTO}', safe='')}&k={quote(clave, safe='')}"


def qr_png_base64(texto):
    if not qrcode or not texto:
        return ""
    img = qrcode.make(texto, box_size=8, border=2)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return base64.b64encode(buf.getvalue()).decode("ascii")


def pagina_conectar():
    tunel = ESTADO["tunel"]
    if tunel:
        def tarjeta(titulo, texto, clave):
            qr = qr_png_base64(enlace_celular(clave))
            return (f'<section class="rol"><h2>{titulo}</h2><img src="data:image/png;base64,{qr}" alt="Código QR: {titulo}" width="240" height="240">'
                    f'<p class="mut">{texto}</p></section>')
        qr_bd = qr_png_base64(enlace_tunel_directo(CLAVE))
        qr_be = qr_png_base64(enlace_tunel_directo(CLAVE_EMP))
        bloque = ('<p>Cada persona escanea <b>su</b> código con la cámara del celular. Queda guardado y no hay que repetirlo.</p>'
                  '<div class="roles">'
                  + tarjeta("Celular de la dueña", "Todos los permisos: registrar, revisar lo de la empleada, anular, ver la cámara y desconectar celulares.", CLAVE)
                  + tarjeta("Celular de la empleada", "Registra producción, empaque y salidas. Lo suyo cuenta al instante y queda marcado para que la dueña lo revise.", CLAVE_EMP)
                  + f'</div><p class="mut">Túnel activo: {tunel}</p>'
                  f'<details><summary>Plan B: si GitHub Pages muestra 404</summary><div class="roles">'
                  f'<section class="rol"><h2>Dueña</h2><img src="data:image/png;base64,{qr_bd}" alt="Plan B dueña" width="180" height="180"></section>'
                  f'<section class="rol"><h2>Empleada</h2><img src="data:image/png;base64,{qr_be}" alt="Plan B empleada" width="180" height="180"></section></div>'
                  f'<p class="mut">Abre la misma página directo por el túnel. Hay que volver a escanearlo cada vez que se reinicia el puente.</p></details>')
    elif ESTADO["tunel_error"]:
        bloque = f'<p class="err">{ESTADO["tunel_error"]}</p>'
    else:
        bloque = '<p>Abriendo el túnel seguro... esta página se actualiza sola.</p>'
    recarga = "" if tunel or ESTADO["tunel_error"] else '<meta http-equiv="refresh" content="3">'
    return f"""<!doctype html><html lang="es"><head><meta charset="utf-8">{recarga}
<meta name="viewport" content="width=device-width, initial-scale=1"><title>Conectar el celular</title>
<style>body{{font-family:system-ui,Segoe UI,Arial,sans-serif;background:#f3f5f6;color:#13191d;margin:0;display:grid;place-items:center;min-height:100vh}}
main{{background:#fff;border:1px solid #d6dee3;border-radius:14px;padding:28px;max-width:640px;display:grid;gap:12px;justify-items:center;text-align:center}}
.roles{{display:flex;flex-wrap:wrap;gap:16px;justify-content:center}}.rol{{border:1px solid #d6dee3;border-radius:12px;padding:12px;width:270px;display:grid;gap:6px;justify-items:center}}
h2{{font-size:1.05rem;margin:0}}
h1{{font-size:1.35rem;margin:0}}.mut{{color:#62707a;font-size:.88rem;word-break:break-all}}.err{{color:#ad2f1b;font-weight:600}}
a{{color:#1b5ca4}}details{{border-top:1px solid #d6dee3;padding-top:10px;width:100%}}summary{{cursor:pointer;font-weight:600;color:#3b4750}}</style></head><body><main>
<h1>Conectar el celular al puente</h1>{bloque}
<p class="mut">Para probar en este PC: <a href="{enlace_local(CLAVE)}">como dueña</a> · <a href="{enlace_local(CLAVE_EMP)}">como empleada</a>.</p>
<p class="mut">No muestre el código de la dueña a nadie más: quien lo escanee tiene todos los permisos. Si la empleada deja de trabajar, la dueña la desconecta desde su celular.</p>
</main></body></html>"""


# ---------------- Servidor HTTP ----------------
TIPOS_ARCHIVO = {".html": "text/html; charset=utf-8", ".json": "application/json; charset=utf-8",
                 ".webmanifest": "application/manifest+json", ".png": "image/png", ".svg": "image/svg+xml",
                 ".js": "text/javascript; charset=utf-8", ".css": "text/css; charset=utf-8", ".ico": "image/x-icon"}


class Manejador(BaseHTTPRequestHandler):
    server_version = "PuenteAsepsia/1.0"

    def log_message(self, formato, *args):
        pass

    def _cors(self):
        origen = self.headers.get("Origin")
        if origen and origen in ORIGENES:
            self.send_header("Access-Control-Allow-Origin", origen)
            self.send_header("Vary", "Origin")

    def _enviar(self, codigo, cuerpo, tipo="application/json; charset=utf-8"):
        if isinstance(cuerpo, (dict, list)):
            cuerpo = json.dumps(cuerpo, ensure_ascii=False, default=str).encode("utf-8")
        elif isinstance(cuerpo, str):
            cuerpo = cuerpo.encode("utf-8")
        self.send_response(codigo)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(cuerpo)))
        self.send_header("Cache-Control", "no-store")
        self._cors()
        self.end_headers()
        self.wfile.write(cuerpo)

    def _es_local(self):
        # Lo que entra por el túnel trae cabeceras de Cloudflare.
        if self.headers.get("Cf-Connecting-Ip") or self.headers.get("Cf-Ray"):
            return False
        host = (self.headers.get("Host") or "").rsplit(":", 1)[0]
        return self.client_address[0] in ("127.0.0.1", "::1") and host in ("localhost", "127.0.0.1")

    def _rol(self):
        dada = (self.headers.get("X-Clave") or "").encode("utf-8", "ignore")
        if hmac.compare_digest(dada, CLAVE.encode("utf-8")):
            return "Dueña"
        if CLAVE_EMP and hmac.compare_digest(dada, CLAVE_EMP.encode("utf-8")):
            return "Empleada"
        time.sleep(0.8)
        return None

    def _respuesta(self, rol, datos):
        datos = dict(datos)
        datos["rol"] = rol
        if rol != "Dueña":
            datos["pendientes_n"] = len(datos.get("pendientes") or [])
            datos["pendientes"] = []
        return datos

    def _desde(self):
        return "Celular" if self.headers.get("Cf-Connecting-Ip") else "Este PC"

    def do_OPTIONS(self):
        self.send_response(204)
        self._cors()
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "X-Clave, Content-Type")
        self.send_header("Access-Control-Max-Age", "600")
        self.end_headers()

    def _estatico(self, ruta):
        relativa = ruta[len("/app"):].lstrip("/") or "index.html"
        archivo = (DOCS / relativa).resolve()
        if DOCS.resolve() not in archivo.parents or not archivo.is_file():
            return self._enviar(404, {"error": "No existe"})
        self._enviar(200, archivo.read_bytes(), TIPOS_ARCHIVO.get(archivo.suffix.lower(), "application/octet-stream"))

    def do_GET(self):
        ruta = urlparse(self.path).path
        try:
            if ruta in ("/", "/conectar"):
                if not self._es_local():
                    return self._enviar(403, {"error": "Solo desde este PC"})
                return self._enviar(200, pagina_conectar(), "text/html; charset=utf-8")
            if ruta == "/app" or ruta.startswith("/app/"):
                if ruta == "/app":
                    self.send_response(302)
                    self.send_header("Location", "/app/")
                    self.end_headers()
                    return
                return self._estatico(ruta)
            if not ruta.startswith("/api/"):
                return self._enviar(404, {"error": "No existe"})
            rol = self._rol()
            if not rol:
                return self._enviar(401, {"error": "Clave incorrecta"})
            if ruta == "/api/estado":
                return self._enviar(200, {"ok": True, "hora": dt.datetime.now().isoformat(timespec="seconds"),
                                          "excel": EXCEL.name, "camara": CAMARA.disponible})
            if ruta == "/api/inventario":
                return self._enviar(200, self._respuesta(rol, foto_inventario()))
            if ruta == "/api/camara":
                if rol != "Dueña":
                    return self._enviar(403, {"error": "La cámara solo la ve la dueña."})
                imagen = CAMARA.foto()
                if not imagen:
                    return self._enviar(503, {"error": "No se pudo leer la cámara del PC."})
                return self._enviar(200, imagen, "image/jpeg")
            return self._enviar(404, {"error": "No existe"})
        except ErrorUsuario as e:
            return self._enviar(409, {"error": str(e)})
        except Exception as e:
            log(f"Error en {ruta}: {e!r}")
            return self._enviar(500, {"error": "Error en el puente del PC."})

    def do_POST(self):
        ruta = urlparse(self.path).path
        if ruta not in ("/api/movimiento", "/api/produccion", "/api/revision", "/api/empleada/desconectar"):
            return self._enviar(404, {"error": "No existe"})
        rol = self._rol()
        if not rol:
            return self._enviar(401, {"error": "Clave incorrecta"})
        if ruta in ("/api/revision", "/api/empleada/desconectar") and rol != "Dueña":
            return self._enviar(403, {"error": "Eso solo lo puede hacer la dueña."})
        try:
            largo = int(self.headers.get("Content-Length") or 0)
            if largo <= 0 or largo > 10000:
                raise ErrorUsuario("Pedido vacío o demasiado grande.")
            datos = json.loads(self.rfile.read(largo).decode("utf-8"))
            if not isinstance(datos, dict):
                raise ValueError
            if ruta == "/api/empleada/desconectar":
                renovar_clave_empleada()
                log("La dueña desconectó el celular de la empleada (clave nueva).")
                return self._enviar(200, {"ok": True})
            if ruta == "/api/revision":
                resultado = revisar(str(datos.get("id", "")), str(datos.get("accion", "")), self._desde())
                log(f"Dueña: {datos.get('accion')} {datos.get('id') or ''}")
                return self._enviar(200, self._respuesta(rol, resultado))
            if ruta == "/api/produccion":
                resultado = registrar_produccion(datos, self._desde(), rol)
                log(f"{rol}: producción de {datos.get('canecas')} canecas de {datos.get('producto')}, {len(datos.get('insumos') or [])} insumos")
                return self._enviar(200, self._respuesta(rol, resultado))
            cantidad = datos.get("cantidad")
            if isinstance(cantidad, str):
                cantidad = numero(cantidad, -1)
            resultado = self._respuesta(rol, registrar(str(datos.get("tipo", "")), str(datos.get("codigo", "")).strip(),
                                                       cantidad, datos.get("nota", ""), self._desde(), rol))
            log(f"{self._desde()}: {datos.get('tipo')} {cantidad} de {datos.get('codigo')}")
            return self._enviar(200, resultado)
        except ErrorUsuario as e:
            return self._enviar(409, {"error": str(e)})
        except ValueError:
            return self._enviar(400, {"error": "Datos mal formados."})
        except Exception as e:
            log(f"Error al registrar: {e!r}")
            return self._enviar(500, {"error": "Error en el puente del PC."})


# ---------------- Túnel ----------------
def buscar_cloudflared():
    candidatos = [shutil.which("cloudflared"), str(RAIZ / "herramientas" / "cloudflared.exe")]
    for c in candidatos:
        if c and Path(c).is_file():
            return c
    return None


def iniciar_tunel(exe):
    patron = re.compile(r"https://[a-z0-9]+(?:-[a-z0-9]+)+\.trycloudflare\.com")
    banderas = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
    proc = subprocess.Popen([exe, "tunnel", "--no-autoupdate", "--url", f"http://127.0.0.1:{PUERTO}"],
                            stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
                            encoding="utf-8", errors="replace", creationflags=banderas)

    def leer():
        for linea in proc.stdout:
            m = patron.search(linea)
            if m and not ESTADO["tunel"]:
                ESTADO["tunel"] = m.group(0)
                log(f"Túnel activo: {ESTADO['tunel']}")
                threading.Thread(target=publicar_direccion, args=(ESTADO["tunel"],), daemon=True).start()
        if not ESTADO["tunel"]:
            ESTADO["tunel_error"] = "El túnel se cerró sin dar una dirección. Revise la conexión a internet."
            log(ESTADO["tunel_error"])

    threading.Thread(target=leer, daemon=True).start()
    return proc


def publicar_direccion(url):
    archivo = DOCS / "servidor.json"
    archivo.write_text(json.dumps({"url": url, "actualizado": dt.datetime.now().isoformat(timespec="seconds")},
                                  ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    if not PUBLICAR_DIRECCION_EN_GITHUB or not (RAIZ / ".git").exists():
        return

    def git(*args):
        return subprocess.run(["git", *args], cwd=RAIZ, capture_output=True, text=True, timeout=90,
                              creationflags=subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0)

    git("add", "docs/servidor.json")
    if git("diff", "--cached", "--quiet").returncode == 0:
        return
    git("commit", "-m", "Actualiza la dirección del puente")
    r = git("push", "--quiet")
    if r.returncode == 0:
        log("Dirección publicada en GitHub. La página del celular la toma en uno o dos minutos.")
    else:
        log("No se pudo publicar la dirección en GitHub: " + (r.stderr or r.stdout).strip()[:200])


# ---------------- Arranque ----------------
def main():
    global CLAVE, CLAVE_EMP
    ap = argparse.ArgumentParser(description="Puente de ejemplo: Excel y cámara del PC para el celular.")
    ap.add_argument("--sin-tunel", action="store_true", help="solo en este PC, sin túnel")
    ap.add_argument("--nueva-clave", action="store_true", help="crea una clave nueva para la dueña")
    ap.add_argument("--nueva-clave-empleada", action="store_true", help="crea una clave nueva para la empleada")
    ap.add_argument("--no-abrir", action="store_true", help="no abre el navegador al arrancar")
    args = ap.parse_args()

    if not EXCEL.exists():
        crear_excel()
        log(f"Creé el Excel de ejemplo: {EXCEL}")
    try:
        migrar_excel()
    except ErrorUsuario as e:
        log(f"No pude actualizar el Excel: {e}")
    CLAVE, CLAVE_EMP = cargar_claves(args.nueva_clave, args.nueva_clave_empleada)

    servidor = ThreadingHTTPServer(("127.0.0.1", PUERTO), Manejador)
    threading.Thread(target=servidor.serve_forever, daemon=True).start()
    log(f"Puente listo en http://localhost:{PUERTO}  (Excel: {EXCEL.name}, cámara: {'sí' if CAMARA.disponible else 'no'})")

    proc = None
    if not args.sin_tunel:
        exe = buscar_cloudflared()
        if exe:
            proc = iniciar_tunel(exe)
        else:
            ESTADO["tunel_error"] = ("No encontré cloudflared. Póngalo en la carpeta herramientas "
                                     "o instálelo con: winget install Cloudflare.cloudflared")
            log(ESTADO["tunel_error"])
    if not args.no_abrir:
        webbrowser.open(f"http://localhost:{PUERTO}/conectar")
    log("Deje esta ventana abierta. Para apagar el puente: Ctrl + C.")
    try:
        while True:
            time.sleep(1)
            if proc is not None and proc.poll() is not None and ESTADO["tunel"]:
                log("El túnel se cerró. Reinicie el puente.")
                ESTADO["tunel"] = ""
                ESTADO["tunel_error"] = "El túnel se cerró. Reinicie el puente."
    except KeyboardInterrupt:
        log("Apagando...")
    finally:
        if proc is not None:
            proc.terminate()
        CAMARA.cerrar()
        servidor.shutdown()


if __name__ == "__main__":
    main()
