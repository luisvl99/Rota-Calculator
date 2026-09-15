#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
===============================================================================
 GENERADOR DE GUARDIAS  --  Hospital
===============================================================================

Rellena automaticamente los "1" de una hoja mensual del Excel de guardias,
respetando las restricciones duras y optimizando las blandas.

RESTRICCIONES DURAS
  1. Colores: cualquier celda coloreada (salvo los verdes) = NO puede trabajar.
  2. Cada día del mes debe tener entre MIN_POR_DIA y MAX_POR_DIA médicos.
  3. Cada médico hace exactamente el número de guardias de la columna A.
  4. Los "1" ya escritos a mano se respetan y no se mueven.
  5. Separación mínima de 3 días entre guardias del mismo médico
     (un 1 el día 7 impide el 8 y el 9).  Se tiene en cuenta el mes anterior.

OBJETIVOS BLANDOS
  1. Los verdes son días que la persona PREFIERE trabajar -> bonus.
  2. Equilibrar porcentualmente los bloques acumulados (L-M-X, J, V, S-D,
     PREFESTIVO, FESTIVO) según el histórico "HASTA AHORA".

USO
    python guardias.py                          # hoja por defecto (HOJA_OBJETIVO)
    python guardias.py --hoja "Septiembre"
    python guardias.py --semilla 7 --iter 400000
    python guardias.py --dry-run                # calcula pero no escribe

Requiere unicamente:  pip install openpyxl
===============================================================================
"""

import argparse
import calendar
import colorsys
import datetime as _dt
import math
import os
import random
import re
import shutil
import sys
from collections import defaultdict, namedtuple

try:
    import openpyxl
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("Falta openpyxl.  Instalalo con:  pip install openpyxl")

# Los nombres de los médicos y estos mensajes llevan tildes.  La consola de
# Windows viene en una página de códigos antigua que no las entiende, así que
# la cambiamos a UTF-8 antes de escribir nada.
try:
    if sys.platform == "win32":
        import ctypes
        ctypes.windll.kernel32.SetConsoleOutputCP(65001)
except Exception:
    pass
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


# =============================================================================
# 1. CONFIGURACIÓN
# =============================================================================

# Valores por defecto de la línea de órdenes.  Lo normal es no tocarlos: el
# fichero y el mes se ponen en Opciones.txt (FICHERO EXCEL y MES).
RUTA_EXCEL = "Provisional.xlsx"
HOJA_OBJETIVO = None

MIN_POR_DIA = 2
MAX_POR_DIA = 3

# Cuántos médicos por día, por bloque.  None = libre entre MIN y MAX y lo decide
# el optimizador.  Un número fuerza ese día a tener exactamente esa cifra.
# OJO: el reparto equitativo, por sí solo, tiende a dejar los findes con el
# mínimo (cuánto menos guardias de finde haya, más fácil es repartirlas bien),
# así que conviene fijar aquí lo que quieras de verdad.
COBERTURA_POR_BLOQUE = {
    "LMX": None,
    "J":   None,
    "V":   None,
    "SD":  3,
    "PRE": 3,
    "FES": 3,
}

# Si la hoja tiene una fila "Deberia", sus números mandan sobre lo anterior.
USAR_FILA_DEBERIA = True

# --- Pesos del objetivo blando ---------------------------------------------
# Peso relativo de cada bloque en el reparto equitativo.  Subir un peso hace
# que el reparto de ese bloque sea más estricto.
PESO_BLOQUE = {
    "LMX": 1.0,
    "J":   1.0,
    "V":   1.0,
    "SD":  1.0,
    "PRE": 1.0,
    "FES": 1.0,
}

# Cuánto vale colocar una guardia en un día verde (preferencia).
# 0 = ignorar los verdes.  ~0.35 = "equilibrado".  >1 = los verdes mandan.
BONUS_VERDE = 0.35

# Normalización del termino de equidad:
#   "none"       -> minimiza  sum_i sum_b (real_ib - T_i * p_b)^2      [elegido]
#   "per_doctor" -> divide cada termino por T_i (favorece a quien hace pocas)
NORMALIZACION_EQUIDAD = "none"

# --- Festivos ---------------------------------------------------------------
# A partir de ahora los FESTIVOS se marcan pintando de ROJO la celda del día
# en la fila de las letras (S D L M X J V).  El PREFESTIVO se deduce solo
# (el día anterior a un festivo).
#
# Para hojas que no sigan esa convención -- normalmente meses ya cerrados que se
# rellenaron a mano -- los festivos se declaran en Opciones.txt:
#
#     FESTIVOS DE ESTE MES   = 15, 25          (la hoja que se está calculando)
#     FESTIVOS DE OTROS MESES = Julio 26: 31   (hojas anteriores, para el
#                                               histórico de bloques)
#
# Este diccionario se rellena desde ahí y arranca vacío a propósito: son datos
# de un hospital concreto, no del programa.
FESTIVOS_MANUALES = {}

# Si el día 1 del mes SIGUIENTE es festivo, el último día de este mes es
# prefestivo.  Se declara aquí:  {"Agosto": True}
ULTIMO_DIA_ES_PREFESTIVO = {}

# Mes/año de cada hoja.  Solo hace falta para hojas que NO tienen la fila de
# letras de día de la semana.  El resto se deduce del nombre de la hoja.
MESES_ES = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10,
    "noviembre": 11, "diciembre": 12,
}
# Escotilla de emergencia: {"nombre de la hoja": (año, mes)}.  Casi nunca hace
# falta -- del nombre "Julio 26" ya salen el mes y el año.  Para una hoja
# llamada solo "Agosto", sin año y sin fila de letras, basta con poner
# AÑO = 2026 en Opciones.txt.
FECHA_HOJA_MANUAL = {}
ANIO_POR_DEFECTO = None

# --- Separación mínima entre guardias del mismo médico ----------------------
# SEPARACION_IDEAL = 3 significa "un 1 el día 7 impide el 8 y el 9".
# En general, un nivel k prohíbe los k-1 días siguientes; k = 1 no prohíbe nada.
#
# Si con la separación normal el mes NO tiene solución y RELAJAR_SEPARACION
# está activo, se vuelve a intentar con 2 y luego con 1, avisando por pantalla.
# Al relajarla, cada par de guardias por debajo de SEPARACION_IDEAL cuesta
# PENAL_APRETADO, así que la búsqueda usa los MENOS posibles: se relaja solo
# donde hace falta de verdad, no en todo el mes.
SEPARACION_IDEAL = 3
SEPARACION_MINIMA_ABSOLUTA = 1
RELAJAR_SEPARACION = True
PENAL_APRETADO = 200.0

# --- Modo retoque ------------------------------------------------------------
# Lo que cuesta cada celda que se aparta del cuadrante que ya había.  Va por
# debajo de PENAL_APRETADO (no compensa apretar a nadie para ahorrarse un
# cambio) y muy por encima de la equidad, que se mueve entre 25 y 60: así
# ninguna mejora de reparto justifica tocar una guardia de más.
PENAL_CAMBIO = 150.0

# --- Motor de búsqueda ------------------------------------------------------
ITERACIONES = 400_000
REINICIOS = 4              # cuántas soluciones iniciales distintas se prueban
# Base a la que VARIANTE le suma 7919 x n.  El número en sí da igual: lo único
# que importa es que el resultado sea reproducible.
SEMILLA = 20260801

BLOQUES = ["LMX", "J", "V", "SD", "PRE", "FES"]
NOMBRE_BLOQUE = {
    "LMX": "L-M-X", "J": "Jueves", "V": "Viernes",
    "SD": "S-D", "PRE": "Prefestivo", "FES": "Festivo",
}


# =============================================================================
# 1b. LECTURA DE "Opciones.txt"
# =============================================================================
#
# El fichero de opciones existe para que quien use esto no tenga que tocar ni
# el código ni la línea de órdenes.  Formato:  CLAVE = valor,  y todo lo que
# empiece por # es un comentario.

FICHERO_OPCIONES = "Opciones.txt"

NIVEL_VERDES = {
    "NINGUNA": 0.0, "NADA": 0.0,
    "BAJA": 0.15,
    "NORMAL": 0.35, "MEDIA": 0.35,
    "ALTA": 0.80,
    "MAXIMA": 1.50, "MUY ALTA": 1.50,
}
NIVEL_CALIDAD = {
    "RAPIDA": (150_000, 2),
    "NORMAL": (400_000, 4),
    "ALTA":   (1_200_000, 6),
    "MAXIMA": (3_000_000, 8),
}
SI_NO = {"SI": True, "S": True, "YES": True, "TRUE": True, "1": True,
         "NO": False, "N": False, "FALSE": False, "0": False}


def _clave(t):
    t = _norm(t).upper()
    t = t.replace(":", " ").replace("_", " ")
    return " ".join(t.split())


def leer_opciones(ruta):
    """Devuelve {clave normalizada: valor} o {} si el fichero no existe."""
    if not os.path.exists(ruta):
        return {}
    texto = None
    for codificacion in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            with open(ruta, "r", encoding=codificacion) as f:
                texto = f.read()
            break
        except UnicodeDecodeError:
            continue
    if texto is None:
        with open(ruta, "r", encoding="utf-8", errors="replace") as f:
            texto = f.read()
    op = {}
    for linea in texto.splitlines():
        if linea.lstrip().startswith("#"):
            continue
        # Un "#" a media línea solo empieza comentario si va SUELTO (" # nota").
        # Así un nombre de fichero como "Guardias #2.xlsx" no se parte por la
        # mitad y el programa no acaba buscando un fichero llamado "Guardias".
        linea = re.split(r"\s#(?:\s|$)", linea, maxsplit=1)[0].strip()
        if not linea:
            continue
        for sep in ("=", ":"):
            if sep in linea:
                k, v = linea.split(sep, 1)
                op[_clave(k)] = v.strip()
                break
    return op


class ErrorOpcion(Exception):
    pass


def _opcion_cobertura(valor, donde):
    v = _clave(valor)
    if v in ("", "AUTOMATICO", "AUTO", "LIBRE"):
        return None
    if v in ("2", "3"):
        return int(v)
    raise ErrorOpcion("En Opciones.txt, '%s' solo puede ser 2, 3 o AUTOMÁTICO "
                      "(has puesto '%s')." % (donde, valor))


def _opcion_festivos_otros(valor, sheetnames):
    """'Julio 26: 31; Septiembre: 1, 15'  ->  {'Julio 26 ': [31], ...}

    El nombre de la hoja se busca sin distinguir mayúsculas ni espacios de más:
    en el Excel real hay una pestaña llamada 'Julio 26 ', con un espacio al
    final que nadie ve y que nadie va a escribir aquí.
    """
    out = {}
    for trozo in valor.split(";"):
        trozo = trozo.strip()
        if not trozo:
            continue
        if ":" not in trozo:
            raise ErrorOpcion(
                "En Opciones.txt, FESTIVOS DE OTROS MESES se escribe "
                "'Hoja: días', y varias hojas se separan con ';'.  Por ejemplo: "
                " Julio 26: 31; Septiembre: 1, 15   (has puesto '%s')." % trozo)
        hoja, dias = trozo.split(":", 1)
        clave = " ".join(hoja.strip().split()).lower()
        real = next((h for h in sheetnames
                     if " ".join(h.strip().split()).lower() == clave), None)
        if real is None:
            raise ErrorOpcion(
                "En Opciones.txt, FESTIVOS DE OTROS MESES habla de una hoja "
                "'%s' que no existe en este Excel.  Las hojas son: %s."
                % (hoja.strip(), ", ".join("'%s'" % h for h in sheetnames)))
        lista = []
        for x in dias.replace(",", " ").split():
            if not x.isdigit() or not (1 <= int(x) <= 31):
                raise ErrorOpcion(
                    "En Opciones.txt, en FESTIVOS DE OTROS MESES, '%s' no es un "
                    "día del mes." % x)
            lista.append(int(x))
        out[real] = sorted(set(lista))
    return out


def _opcion_lista_dias(valor, ndias, donde):
    v = valor.replace(";", ",").replace(" ", ",")
    dias = []
    for trozo in v.split(","):
        trozo = trozo.strip()
        if not trozo:
            continue
        if not trozo.isdigit() or not (1 <= int(trozo) <= ndias):
            raise ErrorOpcion("En Opciones.txt, '%s' debe ser una lista de días "
                              "del 1 al %d separados por comas (has puesto '%s')."
                              % (donde, ndias, valor))
        dias.append(int(trozo))
    return sorted(set(dias))


# =============================================================================
# 2. COLORES
# =============================================================================
#
# Excel guarda los rellenos de tres formas: RGB directo, color de tema (+tinte)
# o color indexado.  Hay que resolver las tres a un RGB real para poder
# clasificarlas por tono.

TEMA_OFFICE = {
    0: "FFFFFF", 1: "000000", 2: "E7E6E6", 3: "44546A", 4: "4472C4",
    5: "ED7D31", 6: "A5A5A5", 7: "FFC000", 8: "5B9BD5", 9: "70AD47",
    10: "0563C1", 11: "954F72",
}

LIBRE, VERDE, BLOQUEADO = "LIBRE", "VERDE", "BLOQUEADO"


def _aplicar_tinte(rgb, tinte):
    """Excel aclara/oscurece un color de tema con un 'tint' entre -1 y 1."""
    if not tinte:
        return rgb
    out = []
    for c in rgb:
        c /= 255.0
        c = c * (1 + tinte) if tinte < 0 else c * (1 - tinte) + tinte
        out.append(max(0, min(255, int(round(c * 255)))))
    return tuple(out)


def color_de_celda(celda, tema=None):
    """Devuelve (rgb|None, etiqueta_legible).  None = sin relleno."""
    tema = tema or TEMA_OFFICE
    f = celda.fill
    if f is None or f.patternType is None:
        return None, "sin relleno"
    fg = f.fgColor
    if fg is None:
        return None, "sin relleno"
    if fg.type == "rgb":
        v = fg.rgb
        if not isinstance(v, str):
            return None, "sin relleno"
        if v in ("00000000",):          # transparente
            return None, "sin relleno"
        v = v[-6:]
        return tuple(int(v[i:i + 2], 16) for i in (0, 2, 4)), "#" + v
    if fg.type == "theme":
        base = tema.get(fg.theme, "FFFFFF")
        rgb = tuple(int(base[i:i + 2], 16) for i in (0, 2, 4))
        t = float(fg.tint or 0.0)
        rgb = _aplicar_tinte(rgb, t)
        etq = "tema%d" % fg.theme + ("" if abs(t) < 0.005 else " tinte%+.2f" % t)
        return rgb, etq
    if fg.type == "indexed":
        from openpyxl.styles.colors import COLOR_INDEX
        try:
            v = COLOR_INDEX[fg.indexed][-6:]
            return tuple(int(v[i:i + 2], 16) for i in (0, 2, 4)), "idx%d" % fg.indexed
        except Exception:
            return None, "sin relleno"
    return None, "desconocido"


def color_de_fuente(celda, tema=None):
    """RGB del color de LETRA de la celda, o None si no se puede resolver.

    Mismo lío que con los rellenos: RGB directo, color de tema con tinte o
    indexado.  Se usa para los VETOS: un 1 escrito en ROJO quiere decir "esta
    persona al final no puede ese día".
    """
    tema = tema or TEMA_OFFICE
    f = celda.font
    if f is None or f.color is None:
        return None
    col = f.color
    if col.type == "rgb":
        v = col.rgb
        if not isinstance(v, str) or v == "00000000":
            return None
        v = v[-6:]
        return tuple(int(v[i:i + 2], 16) for i in (0, 2, 4))
    if col.type == "theme":
        base = tema.get(col.theme, "000000")
        rgb = tuple(int(base[i:i + 2], 16) for i in (0, 2, 4))
        return _aplicar_tinte(rgb, float(col.tint or 0.0))
    if col.type == "indexed":
        from openpyxl.styles.colors import COLOR_INDEX
        try:
            v = COLOR_INDEX[col.indexed][-6:]
            return tuple(int(v[i:i + 2], 16) for i in (0, 2, 4))
        except Exception:
            return None
    return None


def clasificar(rgb):
    """LIBRE (sin color / blanco / gris muy claro), VERDE (preferencia) o BLOQUEADO."""
    if rgb is None:
        return LIBRE
    r, g, b = [x / 255.0 for x in rgb]
    h, s, v = colorsys.rgb_to_hsv(r, g, b)
    h *= 360
    if s < 0.12 and v > 0.75:           # blanco o gris clarito -> no es un color
        return LIBRE
    if 80 <= h <= 175 and s >= 0.15 and v >= 0.15:
        return VERDE
    return BLOQUEADO


def es_rojo(rgb):
    """Rojo puro/oscuro.  Dos usos: relleno = FESTIVO en la fila de letras;
    letra sobre un 1 = VETO (esa persona al final no puede ese día)."""
    if rgb is None:
        return False
    r, g, b = [x / 255.0 for x in rgb]
    h, s, v = colorsys.rgb_to_hsv(r, g, b)
    h *= 360
    return (h <= 12 or h >= 350) and s >= 0.55 and v >= 0.35


def es_verde(rgb):
    """Verde.  Como LETRA sobre un 1 significa GUARDIA PACTADA a mano: es
    intocable, pase lo que pase.  (Como relleno, el verde es otra cosa: una
    preferencia; de eso se encarga clasificar().)"""
    if rgb is None:
        return False
    r, g, b = [x / 255.0 for x in rgb]
    h, s, v = colorsys.rgb_to_hsv(r, g, b)
    h *= 360
    return 80 <= h <= 175 and s >= 0.25 and v >= 0.25


# =============================================================================
# 3. LECTURA DE UNA HOJA MENSUAL
# =============================================================================

PARADAS = {"total guardia", "total guardias", "deberia", "debería", "total",
           "suma", "sugerencias"}


def _norm(s):
    s = str(s).strip().lower()
    for a, b in (("á", "a"), ("é", "e"), ("í", "i"), ("ó", "o"), ("ú", "u")):
        s = s.replace(a, b)
    return s


def fecha_de_hoja(nombre):
    """Deduce (año, mes) del nombre de la hoja: 'Julio 26 ' -> (2026, 7)."""
    if nombre in FECHA_HOJA_MANUAL:
        return FECHA_HOJA_MANUAL[nombre]
    t = _norm(nombre)
    mes = next((m for k, m in MESES_ES.items() if k in t), None)
    if mes is None:
        return None
    m = re.search(r"(\d{2,4})", t)
    if m:
        y = int(m.group(1))
        y += 2000 if y < 100 else 0
    else:
        # Una hoja llamada solo "Agosto" no dice el año; lo coge de Opciones.txt.
        y = ANIO_POR_DEFECTO
    return (y, mes) if y else None


class Hoja:
    """Una hoja mensual ya interpretada: rejilla, colores, festivos, bloques."""

    LETRA_A_DOW = {"L": 0, "M": 1, "X": 2, "J": 3, "V": 4, "S": 5, "D": 6}

    def __init__(self, wb, nombre, verbose=False):
        self.wb, self.nombre = wb, nombre
        self.ws = wb[nombre]
        self.verbose = verbose
        self._localizar_rejilla()
        self._leer_medicos()
        self._leer_dias_semana()
        self._leer_festivos()
        self._leer_colores()

    # -- estructura ----------------------------------------------------------
    def _localizar_rejilla(self):
        """Busca la fila con los números de día 1,2,3,... consecutivos."""
        ws = self.ws
        mejor = None
        for r in range(1, min(12, ws.max_row) + 1):
            for c0 in range(1, min(8, ws.max_column) + 1):
                n = 0
                while (c0 + n <= ws.max_column
                       and ws.cell(row=r, column=c0 + n).value == n + 1):
                    n += 1
                if n >= 28 and (mejor is None or n > mejor[2]):
                    mejor = (r, c0, n)
        if mejor is None:
            raise ValueError("No encuentro la fila de números de día en '%s'" % self.nombre)
        self.fila_dias, self.col_dia1, self.n_dias = mejor
        if mejor[1] < 2:
            # Sin al menos una columna a la izquierda no hay dónde leer los
            # nombres, y openpyxl reventaría con un "Row or column values must
            # be at least 1" que no le dice nada a nadie.
            raise ValueError(
                "En la hoja '%s' los números de día empiezan en la primera "
                "columna, así que no queda sitio para los nombres.  Inserta dos "
                "columnas a la izquierda: la de los nombres y, antes, la del "
                "número de guardias de cada uno." % self.nombre)
        self.col_nombre = self.col_dia1 - 1
        self.col_cupo = self.col_dia1 - 2

    def col_de(self, dia):
        return self.col_dia1 + dia - 1

    def _leer_medicos(self):
        """Filas de médicos + cupo mensual (columna a la izquierda del nombre)."""
        ws = self.ws
        self.filas, self.nombres, self.cupo = [], {}, {}
        r = self.fila_dias + 1
        vacias = 0
        while r <= ws.max_row and vacias < 3:
            v = ws.cell(row=r, column=self.col_nombre).value
            if v is None or not str(v).strip():
                vacias += 1
                r += 1
                continue
            # startswith, no igualdad: "TOTAL GUARDIAS MES" también cierra la
            # lista.  Si no, esa fila se colaba como si fuera un médico más.
            if any(_norm(v).startswith(p) for p in PARADAS):
                break
            vacias = 0
            self.filas.append(r)
            self.nombres[r] = str(v).strip()
            cupo = ws.cell(row=r, column=self.col_cupo).value if self.col_cupo >= 1 else None
            self.cupo[r] = int(cupo) if isinstance(cupo, (int, float)) else None
            r += 1
        if not self.filas:
            raise ValueError("No encuentro médicos en la hoja '%s'" % self.nombre)
        # El NOMBRE es lo que enlaza cada médico con los meses anteriores, así
        # que dos filas con el mismo nombre se fusionarían sin avisar: el
        # histórico sumaría las dos y el arrastre del mes pasado se perdería.
        visto = {}
        for r in self.filas:
            k = self.nombres[r]
            if k in visto:
                raise ValueError(
                    "En la hoja '%s' hay dos filas con el mismo nombre, '%s' "
                    "(filas %d y %d).  El programa usa el nombre para enlazar "
                    "con los meses anteriores, así que tienen que ser "
                    "distintos: añade la inicial del segundo apellido, por "
                    "ejemplo." % (self.nombre, k, visto[k], r))
            visto[k] = r
        self.fila_total = self._buscar_fila("total guardia") or (self.filas[-1] + 1)

    def _buscar_fila(self, etiqueta):
        ws = self.ws
        for r in range(self.fila_dias + 1, ws.max_row + 2):
            v = ws.cell(row=r, column=self.col_nombre).value
            if isinstance(v, str) and _norm(v).startswith(etiqueta):
                return r
        return None

    def _leer_dias_semana(self):
        """dow[día] = 0..6 (lunes..domingo).  De las letras si existen, si no
        de la fecha real del mes."""
        ws = self.ws
        self.fila_letras = None
        self.dow = {}
        if self.fila_dias > 1:
            fr = self.fila_dias - 1
            letras = [ws.cell(row=fr, column=self.col_de(d)).value
                      for d in range(1, self.n_dias + 1)]
            ok = [l for l in letras
                  if isinstance(l, str) and l.strip().upper() in self.LETRA_A_DOW]
            if len(ok) == self.n_dias:
                self.fila_letras = fr
                for d in range(1, self.n_dias + 1):
                    self.dow[d] = self.LETRA_A_DOW[str(letras[d - 1]).strip().upper()]
        if not self.dow:
            f = fecha_de_hoja(self.nombre)
            if f is None:
                raise ValueError(
                    "La hoja '%s' no tiene fila de letras (L M X...) y no puedo "
                    "deducir el mes de su nombre.  Anadelo a FECHA_HOJA_MANUAL."
                    % self.nombre)
            y, m = f
            largo = calendar.monthrange(y, m)[1]
            if self.n_dias > largo:
                raise ValueError(
                    "La hoja '%s' tiene %d columnas de día, pero ese mes "
                    "(%02d/%d) solo tiene %d.  Borra las columnas que sobran, o "
                    "añade encima de los números la fila de letras "
                    "(L M X J V S D) y se leerá de ahí."
                    % (self.nombre, self.n_dias, m, y, largo))
            for d in range(1, self.n_dias + 1):
                self.dow[d] = _dt.date(y, m, d).weekday()

    def _leer_festivos(self):
        """Festivos = celdas ROJAS en la fila de letras.  Prefestivo = víspera."""
        man = FESTIVOS_MANUALES.get(self.nombre)
        if man is not None:
            self.festivos = set(man.get("festivos", []))
            pre = man.get("prefestivos")
            self.prefestivos = set(pre) if pre is not None else self._derivar_pre(self.festivos)
        else:
            fest = set()
            if self.fila_letras:
                for d in range(1, self.n_dias + 1):
                    rgb, _ = color_de_celda(self.ws.cell(row=self.fila_letras,
                                                         column=self.col_de(d)))
                    if es_rojo(rgb):
                        fest.add(d)
            self.festivos = fest
            self.prefestivos = self._derivar_pre(fest)
        if ULTIMO_DIA_ES_PREFESTIVO.get(self.nombre):
            if self.n_dias not in self.festivos:
                self.prefestivos.add(self.n_dias)

    def _derivar_pre(self, festivos):
        return {f - 1 for f in festivos if f - 1 >= 1 and (f - 1) not in festivos}

    def bloque(self, dia):
        """A qué bloque pertenece un día.  Festivo y prefestivo son bloques
        independientes y ganan al día de la semana."""
        if dia in self.festivos:
            return "FES"
        if dia in self.prefestivos:
            return "PRE"
        w = self.dow[dia]
        if w in (0, 1, 2):
            return "LMX"
        if w == 3:
            return "J"
        if w == 4:
            return "V"
        return "SD"

    # -- contenido -----------------------------------------------------------
    def _leer_colores(self):
        """estado[fila][día] = LIBRE/VERDE/BLOQUEADO   y   fijos[fila] = {días}"""
        self.estado = {}
        self.fijos = {}
        self.vetos = {}
        self.pactados = {}
        self.rojos_raros = []
        self.paleta = defaultdict(lambda: [0, None])
        for r in self.filas:
            est, fij, vet, pac = {}, set(), set(), set()
            for d in range(1, self.n_dias + 1):
                c = self.ws.cell(row=r, column=self.col_de(d))
                rgb, etq = color_de_celda(c)
                k = clasificar(rgb)
                est[d] = k
                self.paleta[etq][0] += 1
                self.paleta[etq][1] = k
                if c.value == 1:
                    fij.add(d)
                    # El COLOR DE LETRA del 1 dice de dónde viene:
                    #   ROJO  = veto, al final esa persona no puede ese día
                    #   VERDE = guardia pactada a mano, intocable
                    #   negro = la puso el programa, se puede recolocar
                    tinta = color_de_fuente(c)
                    if es_rojo(tinta):
                        vet.add(d)
                    elif es_verde(tinta):
                        pac.add(d)
                elif c.value not in (None, "") and es_rojo(color_de_fuente(c)):
                    self.rojos_raros.append((self.nombres[r], d, c.value))
            self.estado[r] = est
            self.fijos[r] = fij
            self.vetos[r] = vet
            self.pactados[r] = pac

    def asignaciones(self):
        """Guardias realmente escritas en la hoja (para el histórico)."""
        out = {}
        for r in self.filas:
            out[r] = {d for d in range(1, self.n_dias + 1)
                      if self.ws.cell(row=r, column=self.col_de(d)).value == 1}
        return out

    def fila_deberia_valores(self):
        """Lee la fila 'Debería' si existe: {día: n_medicos}."""
        ws = self.ws
        for r in range(self.fila_dias + 1, ws.max_row + 1):
            v = ws.cell(row=r, column=self.col_nombre).value
            if isinstance(v, str) and _norm(v).startswith("deberia"):
                out = {}
                for d in range(1, self.n_dias + 1):
                    x = ws.cell(row=r, column=self.col_de(d)).value
                    if isinstance(x, (int, float)):
                        out[d] = int(x)
                return out
        return {}

    def resumen_paleta(self):
        lin = []
        for etq, (n, k) in sorted(self.paleta.items(), key=lambda x: -x[1][0]):
            lin.append("   %-22s %4d celdas -> %s" % (etq, n, k))
        return "\n".join(lin)


# =============================================================================
# 4. HISTÓRICO ("HASTA AHORA")
# =============================================================================

def construir_historico(wb, hojas_previas, verbose=False):
    """Recalcula el acumulado por médico y bloque leyendo las hojas anteriores.

    No se fia de las fórmulas del Excel: en 'Julio 26 ' las filas 25-29 están
    cruzadas y algunas sumas apuntan a la celda equivocada.

    Devuelve (hist, total, ultima, saltadas):
      ultima   = la última hoja mensual que se ha podido leer, que es con la que
                 se cuenta la separación entre meses.  None si no hay ninguna.
      saltadas = [(nombre, motivo)] de las hojas que no son un mes.  Un libro
                 real suele traer portadas, plantillas o resúmenes anuales; que
                 el programa reventara con ellas era un fallo, no un aviso.
    """
    hist = defaultdict(lambda: dict((b, 0) for b in BLOQUES))
    total = defaultdict(int)
    detalle = []
    ultima = None
    saltadas = []
    for nom in hojas_previas:
        try:
            h = Hoja(wb, nom)
        except Exception as e:
            saltadas.append((nom, str(e).split(".")[0]))
            continue
        ultima = h
        asig = h.asignaciones()
        n = 0
        for r in h.filas:
            nombre = h.nombres[r]
            for d in asig[r]:
                hist[nombre][h.bloque(d)] += 1
                total[nombre] += 1
                n += 1
        detalle.append((nom, n, sorted(h.festivos), sorted(h.prefestivos)))
    if verbose:
        for nom, n, f, p in detalle:
            print("   %-14s %3d guardias  festivos=%s prefestivos=%s" % (nom, n, f, p))
    return hist, total, ultima, saltadas


# =============================================================================
# 5. MODELO DEL MES A RESOLVER
# =============================================================================

ErrorRevision = namedtuple("ErrorRevision", "texto por_separacion")


def separacion_del_cuadrante(hoja, hoja_prev):
    """El hueco más pequeño que ya trae la hoja tal y como está.

    Hace falta para retocar: si el mes se generó relajando la separación a 2,
    retocarlo exigiendo 3 obligaría a deshacer guardias que ya se habían dado
    por buenas, y el retoque dejaría de ser mínimo.  Se mide sobre lo que hay
    escrito, antes de filtrar por colores, para que no se escape nada.
    """
    peor = SEPARACION_IDEAL
    vivos = {}
    for r in hoja.filas:
        vivos[r] = sorted(d for d in hoja.fijos[r]
                          if d not in hoja.vetos.get(r, ()))
        for a, b in zip(vivos[r], vivos[r][1:]):
            peor = min(peor, b - a)
    if hoja_prev is not None:
        np_ = hoja_prev.n_dias
        asig = hoja_prev.asignaciones()
        por_nombre = {hoja_prev.nombres[r]: asig[r] for r in hoja_prev.filas}
        for r in hoja.filas:
            for p in por_nombre.get(hoja.nombres[r], ()):
                for d in vivos[r]:
                    peor = min(peor, (np_ - p) + d)
    return max(SEPARACION_MINIMA_ABSOLUTA, min(SEPARACION_IDEAL, peor))


class Problema:
    def __init__(self, hoja, hoja_prev, hist, histT, respetar_unos=True,
                 sep=None, retoque=None):
        self.sep = SEPARACION_IDEAL if sep is None else sep
        self.relajada = self.sep < SEPARACION_IDEAL
        self.h = hoja
        self.N = hoja.n_dias
        self.filas = hoja.filas
        self.nombres = [hoja.nombres[r] for r in self.filas]
        self.M = len(self.filas)
        self.avisos = []

        # --- cupo mensual -------------------------------------------------
        self.req = []
        for r in self.filas:
            c = hoja.cupo[r]
            if c is None:
                self.avisos.append("%s no tiene número de guardias en la columna "
                                   "de la izquierda; se asume 0." % hoja.nombres[r])
                c = 0
            self.req.append(c)

        # --- vetos (unos en rojo) y modo retoque ---------------------------
        #
        # MODO RETOQUE: la hoja ya está resuelta y alguien ha marcado en rojo
        # un 1 que al final no puede hacer.  En vez de recalcular el mes
        # entero, se parte del cuadrante que ya hay y se cambia lo MÍNIMO:
        # ningún 1 queda clavado (si no, no habría margen para recolocar),
        # pero moverlo cuesta PENAL_CAMBIO, así que solo se mueve lo justo.
        self.veto = [set(hoja.vetos.get(r, ())) for r in self.filas]
        self.modo_retoque = any(self.veto) if retoque is None else retoque
        self.previo = [set(hoja.fijos[r]) - self.veto[idx]
                       for idx, r in enumerate(self.filas)]
        if not self.modo_retoque:
            self.previo = [set() for _ in self.filas]

        # --- guardias PACTADAS (los 1 en verde) ---------------------------
        # Son intocables SIEMPRE: al retocar, al recalcular el mes entero y
        # aunque se ponga RESPETAR LOS UNOS YA ESCRITOS = NO.  Esa opción
        # manda solo sobre los 1 sin marcar, que son los que puso el programa.
        self.pactado = [set(hoja.pactados.get(r, ())) - self.veto[idx]
                        for idx, r in enumerate(self.filas)]

        # --- disponibilidad, verdes, fijos --------------------------------
        self.avail, self.verde, self.fijo = [], [], []
        for idx, r in enumerate(self.filas):
            est = hoja.estado[r]
            if self.modo_retoque:
                # solo las pactadas quedan clavadas; el resto, movible pero
                # pegajoso (cada cambio cuesta PENAL_CAMBIO)
                fij = set(self.pactado[idx])
            elif respetar_unos:
                fij = set(hoja.fijos[r]) - self.veto[idx]
            else:
                fij = set(self.pactado[idx])
            a = {d for d in range(1, self.N + 1) if est[d] in (LIBRE, VERDE)}
            for d in (self.previo[idx] if self.modo_retoque else fij):
                if d not in a:
                    self.avisos.append(
                        "%s tiene un 1 escrito a mano el día %d sobre una celda "
                        "coloreada; mando el 1 (restricción dura 4)." %
                        (hoja.nombres[r], d))
                    a.add(d)
            a -= self.veto[idx]      # el veto manda sobre todo lo demás
            self.previo[idx] &= a
            self.pactado[idx] &= a
            self.verde.append({d for d in range(1, self.N + 1) if est[d] == VERDE})
            self.fijo.append(fij)
            self.avail.append(a)

        # --- arrastre del mes anterior (separación >= sep días) -----------
        # `arrastre`       = prohibido de verdad, al nivel que se esté usando.
        # `arrastre_ideal` = lo que estaría prohibido con la separación normal.
        # Si no se ha relajado nada, los dos son iguales.
        # `arrastre_perdonado` = días que chocan con el mes anterior pero se
        #   consienten porque llevan un 1 escrito a mano.  Van aparte para poder
        #   exceptuarlos de la comprobación SIN borrar la prueba: se quedan en
        #   `arrastre_ideal`, así que pares_apretados() los sigue listando.
        #   Antes se borraban de los dos sitios y el programa acababa cantando
        #   "OK 5, nadie repite antes de 3 días" con dos guardias seguidas.
        self.arrastre = [set() for _ in range(self.M)]
        self.arrastre_ideal = [set() for _ in range(self.M)]
        self.arrastre_perdonado = [set() for _ in range(self.M)]
        if hoja_prev is not None:
            np_ = hoja_prev.n_dias
            asig = hoja_prev.asignaciones()
            por_nombre = {hoja_prev.nombres[r]: asig[r] for r in hoja_prev.filas}
            for idx, nom in enumerate(self.nombres):
                for p in por_nombre.get(nom, ()):
                    for d in range(1, self.N + 1):
                        dist = (np_ - p) + d
                        if dist < self.sep:
                            self.arrastre[idx].add(d)
                        if dist < SEPARACION_IDEAL:
                            self.arrastre_ideal[idx].add(d)
            for idx in range(self.M):
                for d in sorted(self.arrastre[idx]):
                    if d in self.fijo[idx]:
                        self.avisos.append(
                            "%s: el 1 del día %d choca con su guardia de fin del "
                            "mes anterior; lo respeto igualmente, pero sale "
                            "listado al final como guardia apretada." %
                            (self.nombres[idx], d))
                        self.arrastre[idx].discard(d)
                        self.arrastre_perdonado[idx].add(d)
                self.avail[idx] -= self.arrastre[idx]

        for idx in range(self.M):
            self.previo[idx] &= self.avail[idx]
            self.pactado[idx] &= self.avail[idx]
        self.avail_l = [sorted(a) for a in self.avail]
        # máscara de bits del reparto de partida, para contar cambios en O(1)
        self.previo_mask = [0] * self.M
        for idx in range(self.M):
            for d in self.previo[idx]:
                self.previo_mask[idx] |= 1 << d

        # --- bloques ------------------------------------------------------
        self.bloque_dia = [None] + [hoja.bloque(d) for d in range(1, self.N + 1)]
        self.bidx = {b: i for i, b in enumerate(BLOQUES)}
        self.bd = [0] + [self.bidx[self.bloque_dia[d]] for d in range(1, self.N + 1)]

        # --- histórico ----------------------------------------------------
        # Ojo al orden: histT es un defaultdict y consultarlo crea la entrada,
        # así que el aviso de "este no sale en ningún mes anterior" va ANTES.
        if histT:
            nuevos = [n for n in self.nombres if n not in histT]
            if nuevos:
                self.avisos.append(
                    "no encuentro histórico de %s: cuenta%s con 0 guardias "
                    "anteriores y el reparto equitativo le%s saldrá desviado.  "
                    "Si es gente nueva es lo normal; si no, casi seguro que el "
                    "nombre está escrito distinto en alguna hoja anterior (una "
                    "tilde, un espacio de más)."
                    % (", ".join(nuevos), "" if len(nuevos) == 1 else "n",
                       "" if len(nuevos) == 1 else "s"))
        self.hist = [[hist[n][b] for b in BLOQUES] for n in self.nombres]
        self.T = [histT[n] + self.req[i] for i, n in enumerate(self.nombres)]

        # --- cobertura exigida cada día ------------------------------------
        self.dmin = [0] * (self.N + 1)
        self.dmax = [0] * (self.N + 1)
        deb = hoja.fila_deberia_valores() if USAR_FILA_DEBERIA else {}
        # La fila "Debería" de la hoja MANDA sobre lo que diga Opciones.txt.  Es
        # a propósito (permite afinar un día suelto), pero es invisible: si la
        # hoja se ha hecho duplicando otro mes, se arrastra sin querer y luego
        # el programa se quejaba de una cobertura que el usuario no había
        # pedido.  Así que, cuando esté ahí, que se vea.
        self.usa_deberia = bool(deb)
        if deb:
            usados = sorted(d for d in range(1, self.N + 1) if d in deb)
            contra = [d for d in usados
                      if COBERTURA_POR_BLOQUE.get(self.bloque_dia[d]) is not None
                      and max(MIN_POR_DIA, min(MAX_POR_DIA, int(deb[d])))
                      != COBERTURA_POR_BLOQUE[self.bloque_dia[d]]]
            self.avisos.append(
                "la hoja tiene una fila 'Debería' y sus números MANDAN sobre "
                "Opciones.txt: fija la cobertura de %d día(s)." % len(usados))
            if contra:
                self.avisos.append(
                    "OJO: %s la fila 'Debería' pide una cobertura distinta de la "
                    "que has puesto en Opciones.txt, y gana la hoja.  Si esa "
                    "fila es una copia de otro mes, bórrala."
                    % ("el día %d" % contra[0] if len(contra) == 1
                       else "los días " + ", ".join(str(x) for x in contra)))
        for d in range(1, self.N + 1):
            objetivo = deb.get(d, COBERTURA_POR_BLOQUE.get(self.bloque_dia[d]))
            if objetivo is None:
                self.dmin[d], self.dmax[d] = MIN_POR_DIA, MAX_POR_DIA
            else:
                objetivo = max(MIN_POR_DIA, min(MAX_POR_DIA, int(objetivo)))
                self.dmin[d] = self.dmax[d] = objetivo

        # --- máscaras de vecindad (días prohibidos alrededor de uno dado) --
        # `vec`       = lo que la separación en uso prohíbe de verdad.
        # `vec_ideal` = lo que prohibiría la separación normal; sirve para
        #               contar (y penalizar) los pares que quedan apretados
        #               cuando se ha tenido que relajar.
        def _mascaras(k):
            v = [0] * (self.N + 2)
            for d in range(1, self.N + 1):
                m = 0
                for o in range(1, k):
                    for x in (d - o, d + o):
                        if 1 <= x <= self.N:
                            m |= 1 << x
                v[d] = m
            return v

        self.vec = _mascaras(self.sep)
        self.vec_ideal = self.vec if not self.relajada else _mascaras(SEPARACION_IDEAL)

    # -- comprobaciones previas ---------------------------------------------
    def dias_forzados(self, i):
        """Días que aparecen en TODOS los repartos válidos del médico i.

        Los unos escritos a mano lo son por definición.  Y además, si al
        quitarle un día ya no le caben sus guardias (por los colores y la
        separación de 3), ese día también es obligatorio aunque no esté
        escrito: no hay ningún reparto suyo que lo esquive.
        """
        forz = set(self.fijo[i])
        if self.req[i] <= 0:
            return forz
        A = self.avail_l[i]
        if max_guardias(A, self.fijo[i], self.sep) < self.req[i]:
            return forz          # ya es imposible de por sí; lo dice revisar()
        for d in A:
            if d in forz:
                continue
            A2 = [x for x in A if x != d]
            if max_guardias(A2, self.fijo[i], self.sep) < self.req[i]:
                forz.add(d)
        return forz

    def revisar(self):
        """Lista de ErrorRevision.  `por_separacion` marca los que podrían
        desaparecer si se bajara la separación mínima; el resto no los arregla
        relajarla, así que no merece la pena reintentar."""
        errores = []

        def err(texto, por_separacion=False):
            errores.append(ErrorRevision(texto, por_separacion))

        for i in range(self.M):
            mx = max_guardias(self.avail_l[i], self.fijo[i], self.sep)
            if self.req[i] > mx:
                err("IMPOSIBLE: %s necesita %d guardias pero como mucho caben %d "
                    "(días libres: %s)" %
                    (self.nombres[i], self.req[i], mx, self.avail_l[i]),
                    # solo la separación lo estrecha; si ni con los días sueltos
                    # le caben, es cosa de los colores y no tiene arreglo
                    por_separacion=(len(self.avail_l[i]) >= self.req[i]))
            if len(self.fijo[i]) > self.req[i]:
                err("IMPOSIBLE: %s tiene %d unos escritos pero solo "
                    "%d guardias asignadas." %
                    (self.nombres[i], len(self.fijo[i]), self.req[i]))
            fj = sorted(self.fijo[i])
            for a, b in zip(fj, fj[1:]):
                if b - a < self.sep:
                    ambas = a in self.pactado[i] and b in self.pactado[i]
                    err("IMPOSIBLE: %s tiene %s los días %d y %d, y entre dos "
                        "guardias tiene que haber %d días." %
                        (self.nombres[i],
                         "dos guardias pactadas (en verde)" if ambas
                         else "unos escritos", a, b, self.sep),
                        por_separacion=True)
        tot = sum(self.req)
        smin = sum(self.dmin[1:])
        smax = sum(self.dmax[1:])
        if tot < smin:
            err("IMPOSIBLE: hay %d guardias repartidas entre los médicos "
                "pero la cobertura exigida necesita al menos %d.  Sube "
                "algún cupo o baja COBERTURA_POR_BLOQUE." % (tot, smin))
        if tot > smax:
            err("IMPOSIBLE: hay %d guardias pero como mucho caben %d." %
                (tot, smax))
        for d in range(1, self.N + 1):
            libres = sum(1 for i in range(self.M) if d in self.avail[i])
            if libres < self.dmin[d]:
                err("IMPOSIBLE: el día %d hacen falta %d médicos y solo "
                    "tienen libre %d." % (d, self.dmin[d], libres))

        # --- demasiados unos escritos a mano el mismo día -------------------
        for d in range(1, self.N + 1):
            quien = [self.nombres[i] for i in range(self.M) if d in self.fijo[i]]
            if len(quien) > self.dmax[d]:
                err("IMPOSIBLE: el día %d tiene %d unos escritos a mano (%s) y el "
                    "máximo por día son %d.  Borra alguno." %
                    (d, len(quien), ", ".join(quien), self.dmax[d]))

        # --- días a los que van a la fuerza más médicos de los que caben ----
        #
        # Un médico muy tachado puede no tener ninguna forma de repartir sus
        # guardias que esquive cierto día.  Si en ese día coinciden varios de
        # esos, más los unos escritos a mano, y suman más que el máximo, NO
        # hay solución: da igual la VARIANTE y la CALIDAD.  Sin esta
        # comprobación el programa se limitaba a buscar en vano y a sugerir
        # justo esas dos cosas, que es lo único que no arregla el problema.
        obligados = defaultdict(list)
        for i in range(self.M):
            for d in self.dias_forzados(i):
                obligados[d].append(i)
        for d in sorted(obligados):
            quien = obligados[d]
            if len(quien) <= self.dmax[d]:
                continue
            lineas = []
            for i in quien:
                if d in self.fijo[i]:
                    lineas.append("%s: tiene un 1 escrito a mano" % self.nombres[i])
                else:
                    lineas.append(
                        "%s: necesita %d guardias y, con los días que tiene libres "
                        "(%s) y la separación de 3 días, TODOS sus repartos "
                        "posibles pasan por el día %d" %
                        (self.nombres[i], self.req[i],
                         ", ".join(str(x) for x in self.avail_l[i]), d))
            sueltos = [self.nombres[i] for i in quien if d not in self.fijo[i]]
            arreglo = ("Arréglalo quitando uno de los unos escritos a mano del "
                       "día %d, o dejando libre algún día más a %s." %
                       (d, " o ".join(sueltos))) if sueltos else \
                      ("Arréglalo quitando alguno de esos unos del día %d." % d)
            err("IMPOSIBLE: el día %d tienen que trabajar a la fuerza %d médicos, "
                "pero el máximo son %d:\n       - %s\n     %s" %
                (d, len(quien), self.dmax[d], "\n       - ".join(lineas), arreglo),
                # los días forzados salen de la separación: aflojarla los suelta
                por_separacion=bool(sueltos))
        return errores


def _tabla_max(A, forzados, sep=SEPARACION_IDEAL):
    """DP: M[k] = máximo de guardias elegibles en A[k:] (incluyendo todos los
    forzados), respetando separación >= sep.  minF[k] = forzados restantes."""
    n = len(A)
    NEG = -10 ** 6
    M = [NEG] * (n + 1)
    M[n] = 0
    minF = [0] * (n + 1)
    salto = [n] * n
    for k in range(n - 1, -1, -1):
        minF[k] = minF[k + 1] + (1 if A[k] in forzados else 0)
        j = k + 1
        while j < n and A[j] < A[k] + sep:
            j += 1
        salto[k] = j
        # al saltar de A[k] a A[j] no puede quedarse ningún forzado por el camino
        hueco_ok = not any(A[k] < f < (A[j] if j < n else 10 ** 6) for f in forzados)
        tomar = (1 + M[j]) if hueco_ok else NEG
        saltar = M[k + 1] if A[k] not in forzados else NEG
        M[k] = max(tomar, saltar)
    return M, minF, salto


def max_guardias(A, forzados, sep=SEPARACION_IDEAL):
    if not A:
        return 0
    M, _, _ = _tabla_max(A, forzados, sep)
    return max(0, M[0])


def dias_aleatorios(A, forzados, need, rng, verdes=(), sep=SEPARACION_IDEAL):
    """Elige exactamente `need` días de A, con separación >= sep, incluyendo los
    forzados.  Devuelve None si no es posible."""
    if need == 0 and not forzados:
        return []
    M, minF, salto = _tabla_max(A, forzados, sep)
    n = len(A)
    if not (minF[0] <= need <= M[0]):
        return None
    elegidos, k = [], 0
    while k < n and need >= 0:
        if need == 0 and minF[k] == 0:
            break
        j = salto[k]
        hueco_ok = not any(A[k] < f < (A[j] if j < n else 10 ** 6) for f in forzados)
        puede_tomar = (need >= 1 and hueco_ok and 1 + M[j] >= need
                       and 1 + minF[j] <= need)
        puede_saltar = (A[k] not in forzados and M[k + 1] >= need
                        and minF[k + 1] <= need)
        if puede_tomar and puede_saltar:
            # probabilidad proporcional a lo apretado que va + empujón a verdes
            p = need / max(1.0, M[k])
            if A[k] in verdes:
                p *= 1.8
            p = max(0.15, min(0.85, p))
            tomar = rng.random() < p
        elif puede_tomar:
            tomar = True
        elif puede_saltar:
            tomar = False
        else:
            return None
        if tomar:
            elegidos.append(A[k])
            need -= 1
            k = j
        else:
            k += 1
    return elegidos if need == 0 else None


# =============================================================================
# 6. SOLUCIONADOR  (recocido simulado en Python puro)
# =============================================================================
#
# Idea: las restricciones DURAS por médico (cupo exacto, colores, unos fijos,
# separación de 3 días) se mantienen SIEMPRE como invariante -- ninguna jugada
# puede romperlas.  Lo único que puede estar mal durante la búsqueda es el
# número de médicos por día, que se penaliza muy fuerte y acaba en cero.
#
# El termino de equidad se evalua en O(6) gracias a desarrollar el cuadrado:
#     sum_i (C_ib - T_i*p_b)^2  =  A_b - 2*p_b*B_b + p_b^2*K
# con A_b = sum_i C_ib^2,  B_b = sum_i C_ib*T_i,  K = sum_i T_i^2  (constante).

PENAL_COBERTURA = 5000.0
NB = len(BLOQUES)


def _bits(x):
    """Cuántos bits a 1.  Las máscaras aquí tienen 4 como mucho."""
    return bin(x).count("1")


def _pen_dia(pr, d, x):
    if x < pr.dmin[d]:
        return (pr.dmin[d] - x) ** 2
    if x > pr.dmax[d]:
        return (x - pr.dmax[d]) ** 2
    return 0


class Estado:
    def __init__(self, pr):
        self.pr = pr
        M, N = pr.M, pr.N
        self.u = [1.0 / t if (NORMALIZACION_EQUIDAD == "per_doctor" and t) else 1.0
                  for t in pr.T]
        self.K = [0.0] * NB
        for b in range(NB):
            self.K[b] = sum(self.u[i] * pr.T[i] ** 2 for i in range(M))
        self.pesos = [PESO_BLOQUE[b] for b in BLOQUES]
        self.total_T = float(sum(pr.T)) or 1.0
        self.reset()

    def reset(self):
        pr = self.pr
        M, N = pr.M, pr.N
        self.mask = [0] * M
        self.dias = [set() for _ in range(M)]
        self.load = [0] * (N + 2)
        self.C = [list(pr.hist[i]) for i in range(M)]
        self.A = [0.0] * NB
        self.B = [0.0] * NB
        self.tot = [0.0] * NB
        for i in range(M):
            for b in range(NB):
                self.A[b] += self.u[i] * self.C[i][b] ** 2
                self.B[b] += self.u[i] * self.C[i][b] * pr.T[i]
                self.tot[b] += self.C[i][b]
        self.pen = sum(_pen_dia(pr, d, 0) for d in range(1, N + 1))
        self.verdes = 0
        self.apretados = 0
        # celdas que difieren del cuadrante de partida.  Empieza valiendo
        # "todas las del reparto previo", porque aún no hay nada colocado, y
        # va bajando a medida que se recolocan donde estaban.
        self.cambios = sum(len(s) for s in pr.previo) if pr.modo_retoque else 0

    # -- movimientos elementales --------------------------------------------
    def poner(self, i, d):
        pr = self.pr
        if pr.relajada:
            # pares por debajo de la separación normal: se cuentan ANTES de
            # meter el día, contra los que el médico ya tiene puestos
            self.apretados += _bits(self.mask[i] & pr.vec_ideal[d])
            if d in pr.arrastre_ideal[i]:
                self.apretados += 1
        if pr.modo_retoque:
            self.cambios += -1 if (pr.previo_mask[i] >> d) & 1 else 1
        self.mask[i] |= 1 << d
        self.dias[i].add(d)
        self.pen -= _pen_dia(pr, d, self.load[d])
        self.load[d] += 1
        self.pen += _pen_dia(pr, d, self.load[d])
        b = pr.bd[d]
        c = self.C[i][b]
        self.A[b] += self.u[i] * (2 * c + 1)
        self.B[b] += self.u[i] * pr.T[i]
        self.tot[b] += 1
        self.C[i][b] = c + 1
        if d in pr.verde[i]:
            self.verdes += 1

    def quitar(self, i, d):
        pr = self.pr
        self.mask[i] &= ~(1 << d)
        if pr.relajada:
            # simétrico de poner(): se cuentan DESPUÉS de sacar el día
            self.apretados -= _bits(self.mask[i] & pr.vec_ideal[d])
            if d in pr.arrastre_ideal[i]:
                self.apretados -= 1
        if pr.modo_retoque:
            self.cambios += 1 if (pr.previo_mask[i] >> d) & 1 else -1
        self.dias[i].discard(d)
        self.pen -= _pen_dia(pr, d, self.load[d])
        self.load[d] -= 1
        self.pen += _pen_dia(pr, d, self.load[d])
        b = pr.bd[d]
        c = self.C[i][b]
        self.A[b] -= self.u[i] * (2 * c - 1)
        self.B[b] -= self.u[i] * pr.T[i]
        self.tot[b] -= 1
        self.C[i][b] = c - 1
        if d in pr.verde[i]:
            self.verdes -= 1

    # -- función objetivo ----------------------------------------------------
    def equidad(self):
        s = 0.0
        for b in range(NB):
            p = self.tot[b] / self.total_T
            s += self.pesos[b] * (self.A[b] - 2 * p * self.B[b] + p * p * self.K[b])
        return s

    def blando(self):
        # el término de los apretados va aquí, y no solo en coste(), para que
        # al comparar soluciones YA válidas también gane la que menos tenga
        return (self.equidad() - BONUS_VERDE * self.verdes
                + PENAL_APRETADO * self.apretados
                + PENAL_CAMBIO * self.cambios)

    def coste(self):
        return PENAL_COBERTURA * self.pen + self.blando()

    # -- utilidades ----------------------------------------------------------
    def hueco_ok(self, i, d, ignorando=None):
        m = self.mask[i]
        if ignorando is not None:
            m &= ~(1 << ignorando)
        return not (m & self.pr.vec[d])

    def instantanea(self):
        return [set(s) for s in self.dias]

    def cargar(self, dias):
        self.reset()
        for i, s in enumerate(dias):
            for d in s:
                self.poner(i, d)


def solucion_inicial(pr, est, rng, intentos=25):
    """Reparte a cada médico sus días respetando TODAS sus restricciones
    individuales.  La cobertura diaria puede quedar mal: la arregla el recocido."""
    est.reset()
    orden = sorted(range(pr.M), key=lambda i: len(pr.avail_l[i]))
    for i in orden:
        # En modo retoque se arranca del reparto que YA tenía cada médico: a
        # quien no le afecta el veto le sale exactamente lo mismo, y al
        # vetado, sus días de siempre más uno nuevo.  Así la solución inicial
        # ya está a un paso de la de partida y el recocido solo tiene que
        # cuadrar la cobertura.
        semilla = pr.previo[i] if pr.modo_retoque else pr.fijo[i]
        elegido = None
        for _ in range(intentos):
            cand = dias_aleatorios(pr.avail_l[i], semilla, pr.req[i], rng,
                                   pr.verde[i], pr.sep)
            if cand is None and semilla is not pr.fijo[i]:
                # el reparto de partida ya no le cabe: que empiece de cero
                cand = dias_aleatorios(pr.avail_l[i], pr.fijo[i], pr.req[i],
                                       rng, pr.verde[i], pr.sep)
            if cand is None:
                continue
            # preferimos repartos que no amontonen gente el mismo día
            if elegido is None:
                elegido = cand
            else:
                pc = sum(max(0, est.load[d] - pr.dmin[d] + 1) for d in cand)
                pe = sum(max(0, est.load[d] - pr.dmin[d] + 1) for d in elegido)
                if pc < pe:
                    elegido = cand
        if elegido is None:
            raise RuntimeError("No consigo repartir las guardias de %s" % pr.nombres[i])
        for d in elegido:
            est.poner(i, d)
    return est


def recocido(pr, est, rng, iteraciones, t0=2.5, t1=0.02, log=None):
    """Devuelve (dias, valor, casi).

    `casi` es (penalizacion, dias) del reparto que MENOS incumplió la cobertura
    diaria, valido o no.  Si no se encuentra nada valido, es lo que se usa para
    explicar qué días no cuadran, en vez de dejar al usuario a ciegas.
    """
    M = pr.M
    moviles = [i for i in range(M) if pr.req[i] > len(pr.fijo[i])]
    if not moviles:
        inst = est.instantanea()
        return inst, (est.coste() if est.pen == 0 else float("inf")), (est.pen, inst)
    coste = est.coste()
    mejor_dias, mejor_coste = est.instantanea(), coste
    mejor_pen, mejor_pen_dias = est.pen, est.instantanea()
    mejor_valida = None
    mejor_valida_val = float("inf")
    if est.pen == 0:
        mejor_valida, mejor_valida_val = est.instantanea(), est.blando()
    dec = (t1 / t0) ** (1.0 / max(1, iteraciones))
    T = t0
    for it in range(iteraciones):
        T *= dec
        i = moviles[rng.randrange(len(moviles))]
        libres = [d for d in est.dias[i] if d not in pr.fijo[i]]
        if not libres:
            continue
        d = libres[rng.randrange(len(libres))]
        av = pr.avail_l[i]

        if rng.random() < 0.45:
            # ---- INTERCAMBIO entre dos médicos (no altera la cobertura) ----
            j = moviles[rng.randrange(len(moviles))]
            if j == i:
                continue
            libres_j = [x for x in est.dias[j] if x not in pr.fijo[j]]
            if not libres_j:
                continue
            e = libres_j[rng.randrange(len(libres_j))]
            if e == d or e in est.dias[i] or d in est.dias[j]:
                continue
            if e not in pr.avail[i] or d not in pr.avail[j]:
                continue
            if not est.hueco_ok(i, e, ignorando=d) or not est.hueco_ok(j, d, ignorando=e):
                continue
            est.quitar(i, d); est.quitar(j, e)
            est.poner(i, e); est.poner(j, d)
            nuevo = est.coste()
            if nuevo <= coste or rng.random() < math.exp((coste - nuevo) / max(T, 1e-9)):
                coste = nuevo
            else:
                est.quitar(i, e); est.quitar(j, d)
                est.poner(i, d); est.poner(j, e)
                continue
        else:
            # ---- MOVER una guardia de sitio ----
            nd = None
            for _ in range(10):
                cand = av[rng.randrange(len(av))]
                if cand == d or cand in est.dias[i]:
                    continue
                if est.hueco_ok(i, cand, ignorando=d):
                    nd = cand
                    break
            if nd is None:
                continue
            est.quitar(i, d); est.poner(i, nd)
            nuevo = est.coste()
            if nuevo <= coste or rng.random() < math.exp((coste - nuevo) / max(T, 1e-9)):
                coste = nuevo
            else:
                est.quitar(i, nd); est.poner(i, d)
                continue

        if coste < mejor_coste:
            mejor_coste, mejor_dias = coste, est.instantanea()
        if est.pen < mejor_pen:
            mejor_pen, mejor_pen_dias = est.pen, est.instantanea()
        if est.pen == 0:
            v = est.blando()
            if v < mejor_valida_val:
                mejor_valida_val, mejor_valida = v, est.instantanea()
    if mejor_valida is not None:
        return mejor_valida, mejor_valida_val, (0, mejor_valida)
    return mejor_dias, float("inf"), (mejor_pen, mejor_pen_dias)


def resolver(pr, semilla, reinicios, iteraciones, verbose=True):
    """Devuelve (dias, valor, casi).  `casi` es el intento que más cerca se
    quedó de cuadrar la cobertura; sirve para explicar el fallo si no hay
    ninguna solución válida."""
    mejor, mejor_val = None, float("inf")
    casi_mejor = None
    for k in range(reinicios):
        rng = random.Random(semilla + 1000 * k)
        est = Estado(pr)
        try:
            solucion_inicial(pr, est, rng)
        except RuntimeError as e:
            if verbose:
                print("   intento %d/%d -> %s" % (k + 1, reinicios, e))
            continue
        dias, val, casi = recocido(pr, est, rng, iteraciones)
        if val < float("inf"):
            # pulido final: solo movimientos que mejoran
            est.cargar(dias)
            dias2, val2, _ = recocido(pr, est, rng, iteraciones // 4,
                                      t0=0.05, t1=0.001)
            if val2 < val:
                dias, val = dias2, val2
        if verbose:
            print("   intento %d/%d -> %s" %
                  (k + 1, reinicios,
                   ("objetivo %.3f" % val) if val < float("inf") else "sin solución valida"))
        if casi_mejor is None or casi[0] < casi_mejor[0]:
            casi_mejor = casi
        if val < mejor_val:
            mejor, mejor_val = dias, val
    if mejor is None or mejor_val == float("inf"):
        return None, None, casi_mejor
    return mejor, mejor_val, casi_mejor


def aviso_relajacion(viejo, nuevo, motivos):
    """El aviso en grande de que se baja la separación mínima.  Tiene que
    verse: el cuadrante que salga ya no cumple la regla de siempre."""
    print("")
    print("   " + "!" * 68)
    print("   NO HAY SOLUCIÓN CON SEPARACIÓN DE %d DÍAS" % viejo)
    for m in motivos[:4]:
        print("     %s" % m.splitlines()[0])
    if len(motivos) > 4:
        print("     ... y %d motivo(s) más." % (len(motivos) - 4))
    print("")
    if nuevo > 1:
        print("   Bajo la separación mínima a %d días: un 1 el día 7 pasará a "
              "permitir el 9," % nuevo)
        print("   pero todavía no el 8.")
    else:
        print("   Bajo la separación mínima a 1 día: se permiten guardias en "
              "días seguidos.")
    print("   Se usarán las MENOS posibles (cada una penaliza mucho), y al "
          "final te digo")
    print("   exactamente a quién y qué días le han quedado juntos.")
    print("   " + "!" * 68)


def buscar(pr, hoja, hoja_prev, hist, histT, a):
    """Resuelve el mes.  Si no hay manera con la separación normal y
    RELAJAR_SEPARACION está puesto, la baja a 2 y luego a 1, avisando cada vez.

    Devuelve (pr, dias, val) con el Problema del nivel que haya funcionado, o
    (pr, None, None) si no hay solución ni en el último nivel."""
    niveles = [pr.sep]
    if RELAJAR_SEPARACION:
        niveles += list(range(pr.sep - 1, SEPARACION_MINIMA_ABSOLUTA - 1, -1))
    casi = None
    totales_dichos = False

    for k, sep in enumerate(niveles):
        ultimo = (k == len(niveles) - 1)
        if sep != pr.sep:
            pr = Problema(hoja, hoja_prev, hist, histT,
                          respetar_unos=a.respetar_unos, sep=sep)

        errores = pr.revisar()
        if errores:
            # Si algún motivo NO depende de la separación, bajarla no lo va a
            # arreglar: no tiene sentido reintentar.
            duros = [e for e in errores if not e.por_separacion]
            if duros or ultimo:
                print("\n   *** El problema no tiene solución.  Motivos: ***")
                for e in errores:
                    print("   - " + e.texto)
                if duros and not ultimo:
                    print("\n   Bajar la separación entre guardias no arregla "
                          "esto, así que no lo intento.")
                print("\n   Suele deberse a que alguien tiene demasiados días "
                      "tachados para las guardias que le tocan, o a que la "
                      "cobertura pedida no cuadra con el total de guardias.")
                if pr.usa_deberia:
                    print("   OJO: la cobertura de este mes NO sale de "
                          "Opciones.txt, sale de la fila")
                    print("   'Debería' de la hoja, que manda sobre él.  "
                          "Mírala antes de tocar nada más.")
                return pr, None, None
            aviso_relajacion(sep, sep - 1, [e.texto for e in errores])
            continue

        if not totales_dichos:
            totales_dichos = True
            nfij = sum(1 for d in range(1, pr.N + 1) if pr.dmin[d] == pr.dmax[d])
            print("   total de guardias a repartir: %d  (la cobertura pedida "
                  "admite entre %d y %d)" %
                  (sum(pr.req), sum(pr.dmin[1:]), sum(pr.dmax[1:])))
            if nfij:
                print("   %d días con cobertura fijada, %d días libres entre %d y %d"
                      % (nfij, pr.N - nfij, MIN_POR_DIA, MAX_POR_DIA))

        print("\n3%s) BÚSQUEDA  (%d intentos x %d jugadas, separación de %d día%s)"
              % ("" if k == 0 else chr(ord("a") + k - 1), a.reinicios, a.iter,
                 pr.sep, "" if pr.sep == 1 else "s"))
        dias, val, c = resolver(pr, a.semilla, a.reinicios, a.iter)
        if c is not None and (casi is None or c[0] < casi[0]):
            casi = c
        if dias is not None:
            return pr, dias, val
        if ultimo:
            print("\n   *** No he encontrado ninguna solución valida.")
            diagnostico_fallo(pr, casi)
            print("")
            print("   Si los días de arriba te parecen correctos, prueba a poner "
                  "CALIDAD = ALTA en Opciones.txt o a cambiar VARIANTE.")
            return pr, None, None
        aviso_relajacion(sep, sep - 1,
                         ["la búsqueda no ha encontrado ningún reparto válido"])
    return pr, None, None


def diagnostico_fallo(pr, casi):
    """Explica POR QUÉ no ha salido, mirando el intento que más cerca estuvo.

    Sin esto el programa solo sabía decir "prueba otra VARIANTE", que es
    justo lo que no sirve cuando el problema es que las restricciones chocan.
    """
    if not casi or not casi[1]:
        print("   Ni siquiera he conseguido un reparto de partida: alguien no")
        print("   tiene sitio para todas sus guardias.")
        return
    _pen, dias = casi
    carga = [0] * (pr.N + 1)
    for s in dias:
        for d in s:
            carga[d] += 1
    malos = [d for d in range(1, pr.N + 1)
             if not (pr.dmin[d] <= carga[d] <= pr.dmax[d])]
    if not malos:
        return
    print("   Lo más cerca que he llegado deja %d día(s) sin cuadrar:" % len(malos))
    MAX_LISTADOS = 8
    for d in malos[:MAX_LISTADOS]:
        cuantos = ("%d" % pr.dmin[d] if pr.dmin[d] == pr.dmax[d]
                   else "entre %d y %d" % (pr.dmin[d], pr.dmax[d]))
        print("   - día %d: quedan %d médicos y tendrían que ser %s"
              % (d, carga[d], cuantos))
        puestos = [pr.nombres[i] for i in range(pr.M) if d in dias[i]]
        fij = [pr.nombres[i] for i in range(pr.M) if d in pr.fijo[i]]
        if puestos:
            print("       puestos ese día: %s" % ", ".join(puestos))
        if fij:
            print("       de ellos, escritos a mano: %s" % ", ".join(fij))
        if carga[d] < pr.dmin[d]:
            libres = [pr.nombres[i] for i in range(pr.M)
                      if d in pr.avail[i] and d not in dias[i]]
            print("       tienen el día libre pero no caben: %s"
                  % (", ".join(libres) if libres else "nadie"))
    if len(malos) > MAX_LISTADOS:
        print("   ... y %d día(s) más.  Que fallen tantos suele significar que "
              "la búsqueda se ha quedado corta:" % (len(malos) - MAX_LISTADOS))
        print("   sube CALIDAD en Opciones.txt antes de tocar el Excel.")
    print("")
    print("   Mira esos días en el Excel: casi siempre sobra o falta un 1")
    print("   escrito a mano, o hay demasiado color alrededor.")


# =============================================================================
# 7. ESCRITURA EN EL EXCEL
# =============================================================================

ALIAS_CAB = {
    "LMX": "LMX", "L-M-X": "LMX", "L-X": "LMX", "LX": "LMX",
    "J": "J", "JUEVES": "J",
    "V": "V", "VIERNES": "V",
    "S-D": "SD", "SD": "SD", "S-D-FESTIVOS": "SD", "S/D": "SD",
    "PREFEST": "PRE", "PREFESTIVO": "PRE", "PREFESTIVOS": "PRE",
    "FESTIVO": "FES", "FESTIVOS": "FES",
    "TOTAL": "TOTAL",
}


def localizar_columnas(hoja):
    """Encuentra las columnas de 'ESTE MES' y 'HASTA AHORA' leyendo las
    cabeceras que ya hay en la hoja.  Devuelve (mes, acum) como dicts
    clave_bloque -> columna."""
    ws = hoja.ws
    fila = hoja.fila_dias
    encontrados = []
    for c in range(hoja.col_de(hoja.n_dias) + 1, ws.max_column + 1):
        v = ws.cell(row=fila, column=c).value
        if isinstance(v, str) and v.strip():
            k = ALIAS_CAB.get(v.strip().upper().replace(" ", ""))
            if k:
                encontrados.append((c, k))
    grupos, actual = [], []
    vistos = set()
    for c, k in encontrados:
        if k in vistos:
            grupos.append(actual)
            actual, vistos = [], set()
        actual.append((c, k))
        vistos.add(k)
    if actual:
        grupos.append(actual)
    mes = dict((k, c) for c, k in grupos[0]) if grupos else {}
    acum = dict((k, c) for c, k in grupos[1]) if len(grupos) > 1 else {}
    return mes, acum


def escribir(hoja, pr, dias, hist, histT, escribir_resumen=True):
    from copy import copy
    ws = hoja.ws
    # --- los unos ----------------------------------------------------------
    for i, r in enumerate(pr.filas):
        for d in range(1, pr.N + 1):
            c = ws.cell(row=r, column=hoja.col_de(d))
            nuevo = d in dias[i]
            if pr.modo_retoque:
                # el 1 vetado se va y su letra roja con él; los que se mueven
                # se marcan en AZUL para que se vean de un vistazo
                if d in pr.veto[i] or (not nuevo and d in pr.previo[i]):
                    f = copy(c.font)
                    f.color = None
                    c.font = f
                elif nuevo and d not in pr.previo[i]:
                    f = copy(c.font)
                    f.color = openpyxl.styles.Color(rgb="FF0070C0")
                    f.b = True
                    c.font = f
            if nuevo:
                c.value = 1
            elif c.value == 1:
                c.value = None

    if not escribir_resumen:
        return {}, {}

    mes_col, acum_col = localizar_columnas(hoja)
    for i, r in enumerate(pr.filas):
        nom = pr.nombres[i]
        cm = dict((b, 0) for b in BLOQUES)
        for d in dias[i]:
            cm[hoja.bloque(d)] += 1
        for b in BLOQUES:
            if b in mes_col:
                ws.cell(row=r, column=mes_col[b]).value = cm[b]
        if "TOTAL" in mes_col:
            ws.cell(row=r, column=mes_col["TOTAL"]).value = len(dias[i])
        for b in BLOQUES:
            if b in acum_col:
                ws.cell(row=r, column=acum_col[b]).value = hist[nom][b] + cm[b]
        if "TOTAL" in acum_col:
            ws.cell(row=r, column=acum_col["TOTAL"]).value = histT[nom] + len(dias[i])

    # --- fila TOTAL GUARDIA ------------------------------------------------
    fr = hoja.fila_total
    etiqueta = ws.cell(row=fr, column=hoja.col_nombre)
    if etiqueta.value in (None, "", "TOTAL GUARDIA"):
        etiqueta.value = "TOTAL GUARDIA"
        for d in range(1, pr.N + 1):
            ws.cell(row=fr, column=hoja.col_de(d)).value = sum(
                1 for i in range(pr.M) if d in dias[i])
    return mes_col, acum_col


# =============================================================================
# 8. VERIFICACIÓN E INFORME
# =============================================================================

def verificar(pr, dias):
    """Comprueba UNA A UNA las cinco restricciones duras.  Lista vacía = perfecto."""
    fallos = []
    for i in range(pr.M):
        n = pr.nombres[i]
        ds = sorted(dias[i])
        for d in ds:                                                    # dura 1
            if d not in pr.avail[i]:
                fallos.append("[color] %s tiene guardia el %d y esa celda está "
                              "coloreada / bloqueada" % (n, d))
        if len(ds) != pr.req[i]:                                        # dura 3
            fallos.append("[cupo] %s hace %d guardias y le tocan %d" %
                          (n, len(ds), pr.req[i]))
        for d in pr.fijo[i]:                                            # dura 4
            if d not in dias[i]:
                fallos.append("[fijo] %s ha perdido el 1 escrito a mano del día %d"
                              % (n, d))
        for a, b in zip(ds, ds[1:]):                                    # dura 5
            if b - a < pr.sep:
                fallos.append("[separación] %s: guardias los días %d y %d" % (n, a, b))
        for d in ds:
            # `arrastre` ya no contiene los días perdonados (los 1 escritos a
            # mano que chocan con el mes anterior): esos son una excepción
            # deliberada, no un fallo.  Pero siguen en `arrastre_ideal`, así que
            # pares_apretados() los lista y main() matiza el "OK 5".
            if d in pr.arrastre[i]:
                fallos.append("[separación mes anterior] %s: el día %d está a menos "
                              "de %d días de su última guardia del mes pasado"
                              % (n, d, pr.sep))
    for d in range(1, pr.N + 1):                                        # dura 2
        c = sum(1 for i in range(pr.M) if d in dias[i])
        if not (MIN_POR_DIA <= c <= MAX_POR_DIA):
            fallos.append("[cobertura] el día %d tiene %d médicos" % (d, c))
        elif not (pr.dmin[d] <= c <= pr.dmax[d]):
            fallos.append("[cobertura fijada] el día %d tiene %d médicos y se pedian "
                          "%d" % (d, c, pr.dmin[d]))
    return fallos


def pares_apretados(pr, dias):
    """Guardias que quedan por debajo de la separación NORMAL.

    Con la separación sin relajar esto sale vacío, salvo que un 1 escrito a
    mano choque con el mes anterior (se respeta, pero conviene decirlo)."""
    # Se listan TODAS las parejas por debajo del ideal, no solo las
    # consecutivas: con separación 1, tres días seguidos (5, 6, 7) son tres
    # parejas apretadas, no dos, y así la lista cuadra con lo que penaliza
    # la búsqueda.
    out = []
    for i in range(pr.M):
        ds = sorted(dias[i])
        for x, a in enumerate(ds):
            for b in ds[x + 1:]:
                if b - a >= SEPARACION_IDEAL:
                    break
                out.append("%s: días %d y %d (solo %d día%s de separación)" %
                           (pr.nombres[i], a, b, b - a, "" if b - a == 1 else "s"))
        for d in ds:
            if d in pr.arrastre_ideal[i]:
                out.append("%s: día %d, pegado a su última guardia del mes pasado%s"
                           % (pr.nombres[i], d,
                              "  (lo pusiste tú a mano: se respeta, pero ahí está)"
                              if d in pr.arrastre_perdonado[i] else ""))
    return out


def cambios_retoque(pr, dias):
    """(lista_por_medico, celdas_tocadas).  Cada entrada:
    (nombre, días que pierde, días que gana)."""
    filas, celdas = [], 0
    for i in range(pr.M):
        fuera = sorted(pr.previo[i] - dias[i])
        dentro = sorted(dias[i] - pr.previo[i])
        if fuera or dentro:
            filas.append((pr.nombres[i], fuera, dentro))
            celdas += len(fuera) + len(dentro)
    return filas, celdas


def lineas_retoque(pr, dias):
    """El resumen de QUÉ ha cambiado.  Es lo único que hay que comunicar a la
    gente, así que va tanto por pantalla como al informe."""
    L = []
    vetos = [(pr.nombres[i], d) for i in range(pr.M) for d in sorted(pr.veto[i])]
    L.append("VETOS LEÍDOS (los 1 escritos en ROJO): %d" % len(vetos))
    for n, d in vetos:
        L.append("  - %s ya no hace la guardia del día %d" % (n, d))
    filas, celdas = cambios_retoque(pr, dias)
    L.append("")
    L.append("CAMBIOS RESPECTO AL CUADRANTE QUE HABÍA: %d celda%s, %d médico%s "
             "afectado%s" % (celdas, "" if celdas == 1 else "s",
                             len(filas), "" if len(filas) == 1 else "s",
                             "" if len(filas) == 1 else "s"))
    for n, fuera, dentro in filas:
        if len(fuera) == len(dentro) == 1:
            L.append("  - %s: del día %d al día %d" % (n, fuera[0], dentro[0]))
        else:
            trozos = []
            if fuera:
                trozos.append("deja %s" % ", ".join(str(x) for x in fuera))
            if dentro:
                trozos.append("coge %s" % ", ".join(str(x) for x in dentro))
            L.append("  - %s: %s" % (n, "; ".join(trozos)))
    sin_tocar = pr.M - len(filas)
    L.append("  (%d médicos se quedan exactamente igual)" % sin_tocar)
    npac = sum(len(p) for p in pr.pactado)
    if npac:
        L.append("  (%d guardias pactadas, las que van en verde, siguen "
                 "intactas)" % npac)
    return L


def informe(pr, hoja, dias, hist, histT):
    L = []
    ap = L.append
    tot_b = dict((b, 0) for b in BLOQUES)
    acum = {}
    for i, n in enumerate(pr.nombres):
        cm = dict((b, 0) for b in BLOQUES)
        for d in dias[i]:
            cm[hoja.bloque(d)] += 1
        acum[i] = dict((b, hist[n][b] + cm[b]) for b in BLOQUES)
        for b in BLOQUES:
            tot_b[b] += acum[i][b]
    total_T = sum(pr.T) or 1
    p = dict((b, tot_b[b] / total_T) for b in BLOQUES)

    if pr.modo_retoque:
        ap("")
        ap("=" * 70)
        ap("RETOQUE DE UN CUADRANTE YA HECHO")
        for linea in lineas_retoque(pr, dias):
            ap(linea)
        ap("=" * 70)

    apretados = pares_apretados(pr, dias)
    if apretados:
        n_ap = len(apretados)
        ap("")
        ap("!" * 70)
        ap("AVISO: %d GUARDIA%s POR DEBAJO DE LA SEPARACIÓN NORMAL DE %d DÍAS"
           % (n_ap, "" if n_ap == 1 else "S", SEPARACION_IDEAL))
        n_perd = sum(len(s) for s in pr.arrastre_perdonado)
        if pr.relajada:
            ap("Este mes no tenía solución con %d días de separación, así que se "
               "ha" % SEPARACION_IDEAL)
            ap("bajado a %d.  Es el mínimo de guardias juntas que ha hecho falta:"
               % pr.sep)
            if n_perd:
                ap("(y %d viene%s de un 1 escrito a mano que choca con el mes "
                   "anterior)" % (n_perd, "" if n_perd == 1 else "n"))
        else:
            ap("Vienen de unos escritos a mano que chocan con el mes anterior:")
        for t in apretados:
            ap("  - " + t)
        ap("Revísalo antes de publicar el cuadrante.")
        ap("!" * 70)

    ap("")
    ap("REPARTO POR BLOQUES  (acumulado incluyendo este mes)")
    ap("  p_b objetivo: " + "  ".join("%s=%.1f%%" % (NOMBRE_BLOQUE[b], 100 * p[b])
                                      for b in BLOQUES if tot_b[b]))
    ap("")
    cab = ("%-18s %3s %-14s | " % ("MÉDICO", "N", "días del mes")
           + " ".join("%9s" % NOMBRE_BLOQUE[b] for b in BLOQUES) + " | %5s %5s" % ("TOT", "verdes"))
    ap(cab)
    ap("-" * len(cab))
    peor = []
    for i, n in enumerate(pr.nombres):
        ds = sorted(dias[i])
        cel = []
        dev = 0.0
        for b in BLOQUES:
            objetivo = pr.T[i] * p[b]
            real = acum[i][b]
            dev += PESO_BLOQUE[b] * (real - objetivo) ** 2
            cel.append("%2d(%+4.1f)" % (real, real - objetivo) if (real or objetivo > 0.4)
                       else "        .")
        v = len(dias[i] & pr.verde[i])
        peor.append((dev, n))
        ap("%-18s %3d %-14s | %s | %5d %3d/%d" %
           (n[:18], len(ds), ",".join(str(x) for x in ds), " ".join(cel),
            pr.T[i], v, len(pr.verde[i])))
    ap("")
    ap("  (entre paréntesis: desviación respecto a su cuota proporcional)")
    peor.sort(reverse=True)
    ap("  peor ajustados: " + ", ".join("%s (%.2f)" % (n, d) for d, n in peor[:4]))

    ap("")
    ap("COBERTURA DIARIA")
    letras = "LMXJVSD"
    fila1 = fila2 = fila3 = ""
    for d in range(1, pr.N + 1):
        c = sum(1 for i in range(pr.M) if d in dias[i])
        fila1 += "%3d" % d
        fila2 += "%3s" % ("F" if d in hoja.festivos else
                          "p" if d in hoja.prefestivos else letras[hoja.dow[d]])
        fila3 += "%3d" % c
    ap("  día   " + fila1)
    ap("  bloq  " + fila2)
    ap("  n med " + fila3)
    tot = sum(len(dias[i]) for i in range(pr.M))
    ap("  total %d guardias;  días con %d médicos: %d;  con %d: %d" %
       (tot, MAX_POR_DIA,
        sum(1 for d in range(1, pr.N + 1)
            if sum(1 for i in range(pr.M) if d in dias[i]) == MAX_POR_DIA),
        MIN_POR_DIA,
        sum(1 for d in range(1, pr.N + 1)
            if sum(1 for i in range(pr.M) if d in dias[i]) == MIN_POR_DIA)))
    nv = sum(len(dias[i] & pr.verde[i]) for i in range(pr.M))
    tv = sum(len(pr.verde[i]) for i in range(pr.M))
    ap("  preferencias verdes respetadas: %d guardias en verde de %d guardias "
       "totales (había %d celdas verdes)" % (nv, tot, tv))
    return "\n".join(L)


# =============================================================================
# 9. PROGRAMA PRINCIPAL
# =============================================================================

def aplicar_opciones(op, a):
    """Vuelca Opciones.txt sobre los ajustes.  Lo escrito en la línea de
    órdenes (si alguien la usa) tiene prioridad sobre el fichero."""
    global BONUS_VERDE, COBERTURA_POR_BLOQUE, ITERACIONES, REINICIOS, SEMILLA
    global SEPARACION_IDEAL, RELAJAR_SEPARACION, ANIO_POR_DEFECTO
    usado = []

    v = op.get("AÑO") or op.get("ANO") or op.get("ANIO")
    if v and v.strip():
        if not v.strip().isdigit() or not (1900 <= int(v.strip()) <= 2999):
            raise ErrorOpcion("En Opciones.txt, AÑO debe ser un año de cuatro "
                              "cifras (has puesto '%s')." % v)
        ANIO_POR_DEFECTO = int(v.strip())
        usado.append("año por defecto: %d" % ANIO_POR_DEFECTO)

    v = op.get("FICHERO EXCEL") or op.get("EXCEL")
    if v and a.excel == RUTA_EXCEL:
        a.excel = v
        usado.append("fichero Excel: %s" % v)

    v = op.get("MES") or op.get("HOJA")
    if v and a.hoja == HOJA_OBJETIVO:
        a.hoja = v
        usado.append("mes: %s" % v)

    v = op.get("VARIANTE")
    if v:
        if not v.strip().lstrip("-").isdigit():
            raise ErrorOpcion("En Opciones.txt, VARIANTE debe ser un número "
                              "entero (has puesto '%s')." % v)
        SEMILLA = SEMILLA + 7919 * int(v)
        if a.semilla == globals()["_SEMILLA_CLI_DEFECTO"]:
            a.semilla = SEMILLA
        usado.append("variante: %s" % v.strip())

    fin = _opcion_cobertura(op.get("MEDICOS EN FINDES Y FESTIVOS", ""),
                            "MEDICOS EN FINDES Y FESTIVOS") \
        if "MEDICOS EN FINDES Y FESTIVOS" in op else "?"
    sem = _opcion_cobertura(op.get("MEDICOS ENTRE SEMANA", ""),
                            "MEDICOS ENTRE SEMANA") \
        if "MEDICOS ENTRE SEMANA" in op else "?"
    if fin != "?" or sem != "?":
        cob = dict(COBERTURA_POR_BLOQUE)
        if fin != "?":
            cob["SD"] = cob["PRE"] = cob["FES"] = fin
            usado.append("findes y festivos: %s" %
                         ("%d médicos" % fin if fin else "automático"))
        if sem != "?":
            cob["LMX"] = cob["J"] = cob["V"] = sem
            usado.append("entre semana: %s" %
                         ("%d médicos" % sem if sem else "automático"))
        COBERTURA_POR_BLOQUE = cob

    v = op.get("IMPORTANCIA DE LAS PREFERENCIAS") or op.get("PREFERENCIAS")
    if v and a.verdes is None:
        k = _clave(v)
        if k not in NIVEL_VERDES:
            raise ErrorOpcion("En Opciones.txt, IMPORTANCIA DE LAS PREFERENCIAS "
                              "solo puede ser %s (has puesto '%s')."
                              % (", ".join(sorted(set(NIVEL_VERDES))), v))
        BONUS_VERDE = NIVEL_VERDES[k]
        usado.append("preferencias verdes: %s" % v.strip().lower())

    v = op.get("CALIDAD")
    if v:
        k = _clave(v)
        if k not in NIVEL_CALIDAD:
            raise ErrorOpcion("En Opciones.txt, CALIDAD solo puede ser %s "
                              "(has puesto '%s')."
                              % (", ".join(NIVEL_CALIDAD), v))
        it, re_ = NIVEL_CALIDAD[k]
        if a.iter == ITERACIONES:
            a.iter = it
        if a.reinicios == REINICIOS:
            a.reinicios = re_
        usado.append("calidad: %s" % v.strip().lower())

    v = op.get("SEPARACION MINIMA ENTRE GUARDIAS") or op.get("SEPARACION MINIMA")
    if v and a.separacion is None:
        k = _clave(v)
        if k in ("AUTOMATICO", "AUTO", "LIBRE"):
            RELAJAR_SEPARACION = True
            usado.append("separación mínima: %d días, bajando a 2 o a 1 solo si "
                         "el mes no tiene solución" % SEPARACION_IDEAL)
        elif k in ("1", "2", "3"):
            SEPARACION_IDEAL = int(k)
            RELAJAR_SEPARACION = False
            usado.append("separación mínima: %s día(s), fija (no se relaja)" % k)
        else:
            raise ErrorOpcion("En Opciones.txt, SEPARACIÓN MÍNIMA ENTRE GUARDIAS "
                              "solo puede ser 3, 2, 1 o AUTOMÁTICO (has puesto "
                              "'%s')." % v)

    v = op.get("RESPETAR LOS UNOS YA ESCRITOS") or op.get("RESPETAR LOS UNOS")
    if v:
        k = _clave(v)
        if k not in SI_NO:
            raise ErrorOpcion("En Opciones.txt, RESPETAR LOS UNOS YA ESCRITOS "
                              "debe ser SI o NO (has puesto '%s')." % v)
        # Igual que el resto de opciones: el fichero solo manda si NO se ha
        # pedido lo contrario por la línea de órdenes.  (--partir-de-cero pone
        # respetar_unos a False; si ya está a False, es que lo han pedido.)
        if a.respetar_unos:
            a.respetar_unos = SI_NO[k]
        if not a.respetar_unos:
            usado.append("los unos sin marcar se BORRAN y se recalcula el mes "
                         "(las guardias pactadas, en verde, se mantienen)")

    v = op.get("PROBAR SIN GUARDAR")
    if v:
        k = _clave(v)
        if k not in SI_NO:
            raise ErrorOpcion("En Opciones.txt, PROBAR SIN GUARDAR debe ser SI o "
                              "NO (has puesto '%s')." % v)
        if SI_NO[k]:
            a.dry_run = True
            usado.append("modo prueba: no se guardará nada")

    return usado


def guardar_informe(ruta_excel, hoja, texto, conservar_anterior=False):
    """Escribe 'Informe <Mes>.txt' junto al Excel.

    `conservar_anterior` se usa al retocar: la lista de cambios es lo único que
    hay que comunicar a la gente, así que aplastar el informe del retoque
    anterior deja sin rastro de lo que ya se avisó.  Se aparta con la fecha.
    """
    destino = os.path.join(os.path.dirname(os.path.abspath(ruta_excel)),
                           "Informe %s.txt" % hoja)
    try:
        if conservar_anterior and os.path.exists(destino):
            viejo = "%s (anterior %s).txt" % (
                os.path.splitext(destino)[0],
                _dt.datetime.now().strftime("%Y%m%d-%H%M%S"))
            shutil.copy2(destino, viejo)
        with open(destino, "w", encoding="utf-8-sig") as f:
            f.write(texto)
        return destino
    except Exception as e:
        return "(no he podido escribir el informe: %s)" % e


def nombre_salida(ruta_excel, hoja):
    """'Provisional.xlsx' + 'Agosto' -> 'Provisional - AGOSTO.xlsx'.

    Si el Excel de entrada YA es una salida anterior -- que es exactamente lo
    que pasa al retocar, porque se le dice al usuario que ponga el cuadrante
    generado en FICHERO EXCEL -- no se encadena otro sufijo.  Si no, el segundo
    retoque salía como 'Provisional - AGOSTO - AGOSTO.xlsx' y el tercero peor.
    """
    base, ext = os.path.splitext(ruta_excel)
    limpio = " ".join(str(hoja).strip().split()).upper()
    sufijo = " - " + limpio
    while base.upper().endswith(sufijo):
        base = base[:-len(sufijo)]
    return "%s%s%s" % (base, sufijo, ext or ".xlsx")


_SEMILLA_CLI_DEFECTO = SEMILLA


def main(argv=None):
    global BONUS_VERDE, COBERTURA_POR_BLOQUE, FESTIVOS_MANUALES
    global SEPARACION_IDEAL, RELAJAR_SEPARACION

    ap = argparse.ArgumentParser(
        description="Rellena las guardias de un mes en el Excel del hospital. "
                    "Normalmente no hace falta escribir nada aquí: las opciones "
                    "se ponen en Opciones.txt.")
    ap.add_argument("--excel", default=RUTA_EXCEL)
    ap.add_argument("--hoja", default=HOJA_OBJETIVO)
    ap.add_argument("--semilla", type=int, default=_SEMILLA_CLI_DEFECTO)
    ap.add_argument("--iter", type=int, default=ITERACIONES)
    ap.add_argument("--reinicios", type=int, default=REINICIOS)
    ap.add_argument("--salida", default=None)
    ap.add_argument("--sobrescribir", action="store_true",
                    help="escribir sobre el Excel original en vez de crear uno nuevo")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--sin-resumen", action="store_true")
    ap.add_argument("--verdes", type=float, default=None)
    ap.add_argument("--findes-libres", action="store_true")
    ap.add_argument("--opciones", default=FICHERO_OPCIONES)
    ap.add_argument("--partir-de-cero", dest="respetar_unos", action="store_false",
                    default=True,
                    help="ignorar los 1 que ya haya escritos en la hoja")
    ap.add_argument("--separacion", type=int, default=None, choices=(1, 2, 3),
                    help="separación mínima entre guardias del mismo médico; "
                         "fijarla aquí desactiva el relajado automático")
    a = ap.parse_args(argv)

    aqui = os.path.dirname(os.path.abspath(__file__))

    def resolver_ruta(r):
        if os.path.exists(r):
            return r
        alt = os.path.join(aqui, os.path.basename(r))
        return alt if os.path.exists(alt) else r

    print("=" * 78)
    print(" GENERADOR DE GUARDIAS")
    print("=" * 78)

    # ---- 0) opciones -----------------------------------------------------
    ruta_op = resolver_ruta(a.opciones)
    op = leer_opciones(ruta_op)
    if op:
        print("\n0) OPCIONES  (%s)" % os.path.basename(ruta_op))
        try:
            for linea in aplicar_opciones(op, a):
                print("   " + linea)
        except ErrorOpcion as e:
            print("\n   *** %s" % e)
            print("   Corrige el fichero de opciones y vuelve a intentarlo.")
            return 1
    else:
        print("\n0) No hay fichero de opciones (%s); uso los valores por defecto."
              % a.opciones)

    if a.separacion is not None:
        SEPARACION_IDEAL = a.separacion
        RELAJAR_SEPARACION = False
        print("   separación mínima: %d día(s), fijada en la línea de órdenes"
              % SEPARACION_IDEAL)
    if a.verdes is not None:
        BONUS_VERDE = a.verdes
    if a.findes_libres:
        COBERTURA_POR_BLOQUE = dict((b, None) for b in BLOQUES)

    a.excel = resolver_ruta(a.excel)
    if not os.path.exists(a.excel):
        print("\n   *** No encuentro el fichero '%s'." % a.excel)
        print("   Comprueba el nombre en Opciones.txt y que el Excel esté en "
              "esta misma carpeta:")
        print("   %s" % aqui)
        return 1

    print("   fichero: %s" % os.path.basename(a.excel))

    try:
        wb = openpyxl.load_workbook(a.excel)
    except Exception as e:
        print("\n   *** No he podido abrir el Excel: %s" % e)
        return 1
    if a.hoja is None:
        print("\n   *** No me has dicho qué mes calcular.")
        print("   Escribe la línea  MES = <nombre de la pestaña>  en "
              "Opciones.txt.")
        print("   Las hojas de este Excel son: %s"
              % ", ".join("'%s'" % h for h in wb.sheetnames))
        return 1
    if a.hoja not in wb.sheetnames:
        print("\n   *** No existe la hoja '%s'." % a.hoja)
        print("   Las hojas de este Excel son: %s"
              % ", ".join("'%s'" % h for h in wb.sheetnames))
        print("   Escribe una de esas en la línea MES de Opciones.txt.")
        return 1
    idx = wb.sheetnames.index(a.hoja)
    previas = wb.sheetnames[:idx]

    # Festivos de hojas ANTERIORES.  Van antes del histórico porque cambian a
    # qué bloque (FES / PRE / día de la semana) cuenta cada guardia pasada.
    v = op.get("FESTIVOS DE OTROS MESES") or op.get("FESTIVOS DE MESES ANTERIORES")
    if v is not None and v.strip():
        try:
            otros = _opcion_festivos_otros(v, wb.sheetnames)
        except ErrorOpcion as e:
            print("\n   *** %s" % e)
            return 1
        FESTIVOS_MANUALES = dict(FESTIVOS_MANUALES)
        for h, dd in otros.items():
            FESTIVOS_MANUALES[h] = {"festivos": dd, "prefestivos": None}
        print("   festivos declarados en Opciones.txt: %s"
              % "; ".join("%s -> %s" % (h, ", ".join(str(x) for x in dd) or "ninguno")
                          for h, dd in sorted(otros.items())))

    print("\n1) HISTÓRICO")
    print("   hojas anteriores: %s" % (", ".join(previas) if previas else "ninguna"))
    hist, histT, hoja_prev, saltadas = construir_historico(wb, previas,
                                                           verbose=True)
    for nom, motivo in saltadas:
        print("   AVISO: me salto la hoja '%s', no parece un mes (%s)"
              % (nom, motivo))
    if saltadas and hoja_prev is None and previas:
        print("   Ninguna hoja anterior es un mes: empiezo sin histórico y sin "
              "enlazar con el mes pasado.")

    print("\n2) LECTURA DE LA HOJA '%s'" % a.hoja)
    try:
        hoja_pre = Hoja(wb, a.hoja)
    except ValueError as e:
        print("\n   *** %s" % e)
        return 1

    v = op.get("FESTIVOS DE ESTE MES") or op.get("FESTIVOS")
    if v is not None and v.strip():
        try:
            fest = _opcion_lista_dias(v, hoja_pre.n_dias, "FESTIVOS DE ESTE MES")
        except ErrorOpcion as e:
            print("\n   *** %s" % e)
            return 1
        FESTIVOS_MANUALES = dict(FESTIVOS_MANUALES)
        FESTIVOS_MANUALES[a.hoja] = {"festivos": fest, "prefestivos": None}
        print("   festivos indicados en Opciones.txt: %s"
              % ", ".join(str(x) for x in fest))

    hoja = Hoja(wb, a.hoja)
    print("   %d médicos, %d días" % (len(hoja.filas), hoja.n_dias))
    print("   festivos: %s   prefestivos: %s" %
          (", ".join(str(x) for x in sorted(hoja.festivos)) or "ninguno",
           ", ".join(str(x) for x in sorted(hoja.prefestivos)) or "ninguno"))
    print("   colores encontrados:")
    print(hoja.resumen_paleta())

    pr = Problema(hoja, hoja_prev, hist, histT, respetar_unos=a.respetar_unos)
    for nom, d, v in hoja.rojos_raros:
        print("   AVISO: %s tiene letra roja el día %d pero la celda pone '%s', "
              "no un 1: no lo tomo como veto." % (nom, d, v))
    if pr.modo_retoque:
        nvet = sum(len(v) for v in pr.veto)
        print("")
        print("   " + "=" * 68)
        print("   MODO RETOQUE: la hoja ya está resuelta y hay %d guardia%s "
              "marcada%s en ROJO" % (nvet, "" if nvet == 1 else "s",
                                     "" if nvet == 1 else "s"))
        for i in range(pr.M):
            for d in sorted(pr.veto[i]):
                print("     - %s no puede el día %d" % (pr.nombres[i], d))
        print("")
        print("   Parto del cuadrante que ya hay y cambio lo MENOS posible.")
        npac = sum(len(p) for p in pr.pactado)
        if npac:
            print("   Las %d guardias en VERDE son pactadas: no se mueven." % npac)
            print("   El resto se puede recolocar, pero cada cambio penaliza.")
        else:
            print("   Ningún 1 queda clavado (haría falta margen para recolocar),")
            print("   pero mover cada uno penaliza, así que solo se mueve lo justo.")
        s0 = separacion_del_cuadrante(hoja, hoja_prev)
        if a.separacion is None and s0 < SEPARACION_IDEAL:
            print("")
            print("   El cuadrante de partida ya trae huecos de %d día(s), o sea"
                  % s0)
            print("   que se generó con la separación relajada.  Retoco con esa")
            print("   misma separación: exigir %d obligaría a deshacer guardias"
                  % SEPARACION_IDEAL)
            print("   que ya habías dado por buenas, y el retoque no sería mínimo.")
            pr = Problema(hoja, hoja_prev, hist, histT,
                          respetar_unos=a.respetar_unos, sep=s0)
        print("   " + "=" * 68)
    npactadas = sum(len(p) for p in pr.pactado)
    nfijos = sum(len(f) for f in pr.fijo)
    if npactadas and not pr.modo_retoque:
        print("   %d guardias PACTADAS (los 1 en verde): intocables, mande lo que "
              "mande RESPETAR LOS UNOS" % npactadas)
    if a.respetar_unos and not pr.modo_retoque and nfijos:
        print("   %d guardias ya escritas a mano en la hoja: se respetan" % nfijos)
        if nfijos >= 0.9 * sum(pr.req):
            print("")
            print("   " + "!" * 68)
            print("   AVISO IMPORTANTE")
            print("   Esta hoja ya está prácticamente rellena (%d de %d guardias)."
                  % (nfijos, sum(pr.req)))
            print("   El programa NO puede moverlas: los unos escritos son una")
            print("   condición obligatoria, así que el resultado será casi igual")
            print("   al que ya hay y cambiar VARIANTE no servirá de nada.")
            print("")
            print("   Si lo que quieres es recalcular el mes entero desde cero,")
            print("   pon en Opciones.txt:   RESPETAR LOS UNOS YA ESCRITOS = NO")
            if npactadas:
                print("   Las %d guardias en VERDE se respetarán igualmente: esa "
                      "opción" % npactadas)
                print("   solo manda sobre los 1 sin marcar, los que puso el "
                      "programa.")
            else:
                print("   OJO: así se pierden también las guardias pactadas.  Para")
                print("   conservarlas, márcalas antes con LETRA VERDE.")
            print("   " + "!" * 68)
            print("")
    elif not a.respetar_unos:
        if npactadas:
            print("   se recalcula el mes entero, pero las %d guardias en verde "
                  "siguen donde están" % npactadas)
        else:
            print("   los unos que ya había se ignoran (se recalcula todo de cero)")
    for m in pr.avisos:
        print("   AVISO: " + m)

    pr, dias, val = buscar(pr, hoja, hoja_prev, hist, histT, a)
    if dias is None:
        return 1

    print("\n4) COMPROBACIÓN DE LAS RESTRICCIONES")
    fallos = verificar(pr, dias)
    if fallos:
        print("   *** HAY %d FALLOS.  No escribo nada. ***" % len(fallos))
        for f in fallos:
            print("   - " + f)
        return 1
    print("   OK  1. colores respetados")
    print("   OK  2. entre %d y %d médicos cada día" % (MIN_POR_DIA, MAX_POR_DIA))
    print("   OK  3. cada uno hace las guardias que le tocan")
    npac = sum(len(p) for p in pr.pactado)
    if a.respetar_unos and not pr.modo_retoque:
        ok4 = "los unos escritos a mano siguen en su sitio"
    elif npac:
        ok4 = ("las %d guardias pactadas (en verde) siguen en su sitio" % npac)
    else:
        ok4 = "(se han ignorado los unos que ya había, como pediste)"
    print("   OK  4. %s" % ok4)
    nperd = sum(len(s) for s in pr.arrastre_perdonado)
    if nperd:
        # Decir "OK 5" a secas aquí sería mentira: hay guardias seguidas.  Son
        # las que el usuario escribió a mano, y se respetan, pero tiene que
        # verlas.
        print("   OK* 5. nadie repite antes de %d día%s, SALVO %d guardia%s que "
              "escribiste" % (pr.sep, "" if pr.sep == 1 else "s",
                              nperd, "" if nperd == 1 else "s"))
        print("          a mano y choca%s con el final del mes anterior (van "
              "listadas abajo)." % ("" if nperd == 1 else "n"))
    else:
        print("   OK  5. nadie repite antes de %d día%s (ni enlazando con el mes "
              "anterior)" % (pr.sep, "" if pr.sep == 1 else "s"))

    if pr.modo_retoque:
        print("")
        print("   " + "=" * 68)
        for linea in lineas_retoque(pr, dias):
            print("   " + linea)
        print("   " + "=" * 68)

    apretados = pares_apretados(pr, dias)
    if apretados:
        print("")
        print("   " + "!" * 68)
        print("   OJO: %d guardia%s por debajo de la separación normal de %d días"
              % (len(apretados), "" if len(apretados) == 1 else "s",
                 SEPARACION_IDEAL))
        for t in apretados:
            print("   - " + t)
        print("")
        print("   Es lo mínimo que he podido dejar.  Repásalo antes de publicar")
        print("   el cuadrante: si no te vale, hay que tocar el Excel (quitar")
        print("   algún 1 escrito a mano o liberar días) y volver a ejecutarlo.")
        print("   " + "!" * 68)

    texto = informe(pr, hoja, dias, hist, histT)
    print(texto)

    if a.dry_run:
        ruta = guardar_informe(a.excel, a.hoja, texto)
        print("\n5) MODO PRUEBA: no se ha modificado ningún Excel.")
        print("   Informe guardado en: %s" % os.path.basename(str(ruta)))
        return 0

    # ---- 5) escritura ----------------------------------------------------
    if a.salida:
        destino = a.salida
    elif a.sobrescribir:
        destino = a.excel
    else:
        destino = nombre_salida(a.excel, a.hoja)

    print("\n5) GUARDANDO")
    if os.path.abspath(destino) == os.path.abspath(a.excel):
        cop = "%s.copia-%s.xlsx" % (os.path.splitext(a.excel)[0],
                                    _dt.datetime.now().strftime("%Y%m%d-%H%M%S"))
        try:
            shutil.copy2(a.excel, cop)
            print("   copia de seguridad: %s" % os.path.basename(cop))
        except Exception as e:
            print("   *** No he podido hacer la copia de seguridad: %s" % e)
            return 1

    mes_col, acum_col = escribir(hoja, pr, dias, hist, histT,
                                 escribir_resumen=not a.sin_resumen)
    if not a.sin_resumen:
        faltan = [b for b in BLOQUES if b not in acum_col]
        if faltan:
            print("   AVISO: en la tabla HASTA AHORA faltan las columnas de %s. "
                  "Añade la cabecera y se rellenarán solas la próxima vez."
                  % " y ".join(NOMBRE_BLOQUE[b] for b in faltan))
    try:
        wb.save(destino)
    except PermissionError:
        print("\n   *** No he podido guardar '%s'." % os.path.basename(destino))
        print("   Casi seguro que es porque ese Excel está ABIERTO.  Ciérralo y "
              "vuelve a ejecutar.")
        return 1
    except Exception as e:
        print("\n   *** No he podido guardar: %s" % e)
        return 1

    ruta = guardar_informe(a.excel, a.hoja, texto,
                           conservar_anterior=pr.modo_retoque)
    print("   cuadrante:  %s" % os.path.basename(destino))
    print("   informe:    %s" % os.path.basename(str(ruta)))
    print("\n   Listo.")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print("\nCancelado.")
        sys.exit(1)
    except Exception:
        import traceback
        print("\n" + "=" * 78)
        print(" ERROR INESPERADO -- copia todo esto y pasaselo a quien lo mantenga")
        print("=" * 78)
        traceback.print_exc()
        sys.exit(1)
