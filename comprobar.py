#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
comprobar.py -- Verificador INDEPENDIENTE del cuadrante.

Vuelve a leer el Excel desde cero, sin usar NADA del generador, y comprueba una
por una las restricciones.  Sirve para auditar el resultado aunque el generador
tuviera un fallo, y para revisar un cuadrante que se haya retocado a mano.

    python comprobar.py "Provisional - AGOSTO.xlsx" Agosto
    python comprobar.py "Provisional - AGOSTO.xlsx" Agosto 2     # mes relajado
    python comprobar.py "Provisional - AGOSTO.xlsx" Agosto 3 --min 2 --max 3

El tercer argumento es la separación que se exige (3 por defecto).  Si el
generador tuvo que relajarla, hay que pasar aquí el mismo número que dijo por
pantalla; si no, saldrán como fallo las guardias que apretó a propósito.

POR QUÉ ESTE FICHERO NO COMPARTE CÓDIGO CON guardias.py
-------------------------------------------------------
Todo su valor está en haberse escrito aparte: si importara las funciones del
generador, heredaría sus mismas suposiciones y dejaría de ser una segunda
opinión.  Por eso vuelve a resolver los colores, a localizar la rejilla y a
contar las guardias con código propio, aunque se parezca.  Si algún día hay que
tocar los dos, conviene tocarlos por separado y a propósito.
"""
import sys
import colorsys

try:
    import openpyxl
except ImportError:
    sys.exit("Falta openpyxl.  Instalalo con:  pip install openpyxl")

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

TEMA = {0: "FFFFFF", 1: "000000", 2: "E7E6E6", 3: "44546A", 4: "4472C4",
        5: "ED7D31", 6: "A5A5A5", 7: "FFC000", 8: "5B9BD5", 9: "70AD47",
        10: "0563C1", 11: "954F72"}

# Etiquetas que cierran la lista de médicos (filas de totales al pie).
CIERRAN = ("TOTAL", "DEBER", "SUMA", "SUGERENC")

SEPARACION_NORMAL = 3


# ---------------------------------------------------------------------------
# Colores
# ---------------------------------------------------------------------------

def _tinte(componentes, t):
    if not t:
        return tuple(componentes)
    out = []
    for x in componentes:
        x /= 255.0
        x = x * (1 + t) if t < 0 else x * (1 - t) + t
        out.append(max(0, min(255, int(round(x * 255)))))
    return tuple(out)


def rgb(celda):
    """RGB del RELLENO de la celda, o None si no tiene.

    Excel guarda el color de tres maneras y hay que resolver las tres.  Faltaba
    el caso 'indexed', así que una celda pintada con la paleta antigua se leía
    como sin color: el auditor la daba por libre y se le escapaba justo el tipo
    de violación que tiene que cazar.
    """
    f = celda.fill
    if f is None or f.patternType is None:
        return None
    fg = f.fgColor
    if fg is None:
        return None
    if fg.type == "rgb":
        v = fg.rgb
        if not isinstance(v, str) or v == "00000000":
            return None
        v = v[-6:]
        return tuple(int(v[i:i + 2], 16) for i in (0, 2, 4))
    if fg.type == "theme":
        v = TEMA.get(fg.theme, "FFFFFF")
        base = [int(v[i:i + 2], 16) for i in (0, 2, 4)]
        return _tinte(base, float(fg.tint or 0))
    if fg.type == "indexed":
        from openpyxl.styles.colors import COLOR_INDEX
        try:
            v = COLOR_INDEX[fg.indexed][-6:]
        except Exception:
            return None
        return tuple(int(v[i:i + 2], 16) for i in (0, 2, 4))
    return None


def es_verde(c):
    if c is None:
        return False
    h, s, v = colorsys.rgb_to_hsv(*[x / 255 for x in c])
    h *= 360
    return 80 <= h <= 175 and s >= .15 and v >= .15


def bloqueada(c):
    if c is None:
        return False
    h, s, v = colorsys.rgb_to_hsv(*[x / 255 for x in c])
    if s < .12 and v > .75:         # blanco / gris claro: no es un color
        return False
    return not es_verde(c)


# ---------------------------------------------------------------------------
# Lectura de la hoja
# ---------------------------------------------------------------------------

def localizar(ws):
    """(fila, col_dia1, n_dias) de la rejilla, o None si la hoja no es un mes."""
    mejor = None
    tope_f = min(12, ws.max_row or 0)
    tope_c = min(8, ws.max_column or 0)
    for r in range(1, tope_f + 1):
        for c0 in range(1, tope_c + 1):
            k = 0
            while (c0 + k <= ws.max_column
                   and ws.cell(row=r, column=c0 + k).value == k + 1):
                k += 1
            if k >= 28 and (mejor is None or k > mejor[2]):
                mejor = (r, c0, k)
    # Sin al menos una columna a la izquierda no hay dónde leer los nombres.
    if mejor is None or mejor[1] < 2:
        return None
    return mejor


def leer_filas(ws, fila, col1):
    """[(fila, nombre)] de los médicos, parando en la primera fila de totales."""
    filas = []
    r = fila + 1
    vacias = 0
    while r <= (ws.max_row or 0) and vacias < 3:
        v = ws.cell(row=r, column=col1 - 1).value
        if v is None or not str(v).strip():
            vacias += 1
            r += 1
            continue
        t = str(v).strip()
        if t.upper().startswith(CIERRAN):
            break
        vacias = 0
        filas.append((r, t))
        r += 1
    return filas


def leer_deberia(ws, fila, col1, n):
    """{día: n_medicos} de la fila 'Debería', si la hoja la tiene."""
    for r in range(fila + 1, (ws.max_row or 0) + 1):
        v = ws.cell(row=r, column=col1 - 1).value
        if isinstance(v, str) and v.strip().upper().startswith("DEBER"):
            out = {}
            for d in range(1, n + 1):
                x = ws.cell(row=r, column=col1 + d - 1).value
                if isinstance(x, (int, float)) and not isinstance(x, bool):
                    out[d] = int(x)
            return out
    return {}


def guardias_de(ws, fila, col1, n):
    """{nombre: {días}} de una hoja cualquiera.  Para el mes anterior."""
    out = {}
    for r, nom in leer_filas(ws, fila, col1):
        out[nom] = {d for d in range(1, n + 1)
                    if ws.cell(row=r, column=col1 + d - 1).value == 1}
    return out


def hoja_anterior(wb, indice):
    """La última hoja ANTES de `indice` que sea un mes de verdad.

    Se va hacia atrás en vez de coger la inmediatamente anterior: un libro real
    suele llevar portadas, plantillas o resúmenes por medio, y con ellas el
    enlace entre meses se perdía sin avisar.
    """
    for i in range(indice - 1, -1, -1):
        ws = wb[wb.sheetnames[i]]
        pos = localizar(ws)
        if pos:
            return wb.sheetnames[i], ws, pos
    return None, None, None


# ---------------------------------------------------------------------------
# Comprobación
# ---------------------------------------------------------------------------

def main(ruta, hoja_obj, minimo=2, maximo=3, separacion=SEPARACION_NORMAL):
    try:
        wb = openpyxl.load_workbook(ruta)
    except FileNotFoundError:
        print("No encuentro el fichero '%s'." % ruta)
        return 2
    except Exception as e:
        print("No he podido abrir '%s': %s" % (ruta, e))
        return 2

    if hoja_obj not in wb.sheetnames:
        print("No existe la hoja '%s'." % hoja_obj)
        print("Las hojas de este Excel son: %s"
              % ", ".join("'%s'" % h for h in wb.sheetnames))
        return 2

    ws = wb[hoja_obj]
    pos = localizar(ws)
    if pos is None:
        print("La hoja '%s' no parece un mes: no encuentro una fila con los "
              "números de día 1, 2, 3... seguidos, con al menos una columna a "
              "su izquierda para los nombres." % hoja_obj)
        return 2
    fila, col1, n = pos

    filas = leer_filas(ws, fila, col1)
    if not filas:
        print("No encuentro médicos en la hoja '%s'." % hoja_obj)
        return 2

    fallos = []
    avisos = []

    # El nombre es lo que enlaza con el mes anterior, así que dos filas iguales
    # se pisarían y el enlace se perdería sin que se notase.
    visto = {}
    for r, nom in filas:
        if nom in visto:
            fallos.append("NOMBRE REPETIDO: '%s' aparece en las filas %d y %d; "
                          "no se puede saber qué guardias son de quién"
                          % (nom, visto[nom], r))
        visto[nom] = r

    asign, cupo, libre, verde = {}, {}, {}, {}
    for r, nom in filas:
        ds, lb, vd = set(), set(), set()
        for d in range(1, n + 1):
            c = ws.cell(row=r, column=col1 + d - 1)
            col = rgb(c)
            if c.value == 1:
                ds.add(d)
            if not bloqueada(col):
                lb.add(d)
            if es_verde(col):
                vd.add(d)
        asign[nom], libre[nom], verde[nom] = ds, lb, vd
        q = ws.cell(row=r, column=col1 - 2).value if col1 - 2 >= 1 else None
        cupo[nom] = int(q) if isinstance(q, (int, float)) and not isinstance(q, bool) else None

    # ---- 1. colores --------------------------------------------------------
    for _, nom in filas:
        for d in sorted(asign[nom] - libre[nom]):
            fallos.append("COLOR: %s tiene guardia el %d y esa celda está "
                          "coloreada" % (nom, d))

    # ---- 2. cobertura ------------------------------------------------------
    carga = {}
    for d in range(1, n + 1):
        carga[d] = sum(1 for _, nom in filas if d in asign[nom])
        if not (minimo <= carga[d] <= maximo):
            fallos.append("COBERTURA: día %d con %d médicos (tienen que ser "
                          "entre %d y %d)" % (d, carga[d], minimo, maximo))

    # ---- 2b. fila "Debería" ------------------------------------------------
    # Si la hoja trae esa fila, manda sobre la cobertura de Opciones.txt, así
    # que aquí también se exige.  Se recorta a [min, max]: pedir 4 cuando el
    # máximo son 3 no es alcanzable y no tiene sentido darlo por fallo.
    deb = leer_deberia(ws, fila, col1, n)
    if deb:
        avisos.append("la hoja tiene fila 'Debería': compruebo también que cada "
                      "día tenga exactamente lo que pide (%d días)" % len(deb))
        for d in sorted(deb):
            pedido = max(minimo, min(maximo, deb[d]))
            if carga[d] != pedido:
                fallos.append("DEBERÍA: día %d tiene %d médicos y la fila "
                              "'Debería' pide %d%s"
                              % (d, carga[d], pedido,
                                 " (recortado desde %d)" % deb[d]
                                 if pedido != deb[d] else ""))

    # ---- 3. cupo -----------------------------------------------------------
    for _, nom in filas:
        if cupo[nom] is None:
            avisos.append("%s no tiene número de guardias en la columna "
                          "izquierda: no puedo comprobarle el cupo" % nom)
        elif len(asign[nom]) != cupo[nom]:
            fallos.append("CUPO: %s hace %d guardias y le tocan %d"
                          % (nom, len(asign[nom]), cupo[nom]))

    # ---- 4. separación dentro del mes --------------------------------------
    hueco_minimo = None
    for _, nom in filas:
        ds = sorted(asign[nom])
        for a, b in zip(ds, ds[1:]):
            hueco_minimo = (b - a) if hueco_minimo is None else min(hueco_minimo, b - a)
            if b - a < separacion:
                fallos.append("SEPARACIÓN: %s tiene guardia los días %d y %d "
                              "(solo %d de separación)" % (nom, a, b, b - a))

    # ---- 5. separación con el mes anterior ---------------------------------
    idx = wb.sheetnames.index(hoja_obj)
    nom_prev, ws_prev, pos_prev = hoja_anterior(wb, idx)
    choques_previos = 0
    if ws_prev is None:
        if idx > 0:
            avisos.append("ninguna hoja anterior a '%s' es un mes: no puedo "
                          "comprobar el enlace con el mes pasado" % hoja_obj)
    else:
        if nom_prev != wb.sheetnames[idx - 1]:
            avisos.append("para el mes anterior uso '%s' (las hojas de en medio "
                          "no son meses)" % nom_prev)
        pf, pc, pn = pos_prev
        previo = guardias_de(ws_prev, pf, pc, pn)
        for _, nom in filas:
            for p in sorted(previo.get(nom, ())):
                for d in sorted(asign[nom]):
                    if (pn - p) + d < separacion:
                        choques_previos += 1
                        fallos.append(
                            "SEPARACIÓN MES ANTERIOR: %s trabajó el %d de '%s' "
                            "y el %d de este (solo %d de separación)"
                            % (nom, p, nom_prev, d, (pn - p) + d))

    # ---- 6. parejas por debajo de lo normal (informativo) ------------------
    if separacion < SEPARACION_NORMAL:
        for _, nom in filas:
            ds = sorted(asign[nom])
            for x, a in enumerate(ds):
                for b in ds[x + 1:]:
                    if b - a >= SEPARACION_NORMAL:
                        break
                    avisos.append("APRETADO: %s días %d y %d (solo %d de "
                                  "separación; lo normal son %d)"
                                  % (nom, a, b, b - a, SEPARACION_NORMAL))

    # ---- salida ------------------------------------------------------------
    total = sum(len(asign[nom]) for _, nom in filas)
    print("Verificación independiente de '%s'  (%d médicos, %d días)"
          % (hoja_obj, len(filas), n))
    print("  separación exigida : %d día(s)%s"
          % (separacion, "   <-- RELAJADA, lo normal son %d" % SEPARACION_NORMAL
             if separacion < SEPARACION_NORMAL else ""))
    if hueco_minimo is not None:
        print("  hueco más pequeño  : %d día(s) entre dos guardias de la misma "
              "persona" % hueco_minimo)
    print("  guardias asignadas : %d" % total)
    print("  médicos por día    : %d días con %d, %d días con %d"
          % (sum(1 for d in carga if carga[d] == maximo), maximo,
             sum(1 for d in carga if carga[d] == minimo), minimo))
    print("  en celda verde     : %d de %d celdas verdes"
          % (sum(len(asign[nm] & verde[nm]) for _, nm in filas),
             sum(len(verde[nm]) for _, nm in filas)))
    print("  mes anterior       : %s" % (nom_prev or "ninguno"))

    for a in avisos:
        print("  aviso: " + a)

    if fallos:
        print("\n  *** %d FALLOS ***" % len(fallos))
        for f in fallos:
            print("   - " + f)
        if choques_previos and separacion >= SEPARACION_NORMAL:
            print("")
            print("  Nota sobre el enlace con el mes anterior: si ese 1 lo")
            print("  escribiste tú a mano, el generador lo respeta a propósito y")
            print("  lo canta como \"OK* 5\" en vez de OK.  Aquí sale como fallo")
            print("  igualmente, que para eso es un auditor: decide tú si esa")
            print("  guardia seguida te vale.")
        if separacion >= SEPARACION_NORMAL and any(
                f.startswith("SEPARACIÓN") for f in fallos):
            print("")
            print("  Si el generador avisó de que bajaba la separación, vuelve a")
            print("  lanzar esto con ese número:  python comprobar.py \"%s\" %s 2"
                  % (ruta, hoja_obj))
        return 1

    print("\n  TODO CORRECTO: colores, %d-%d médicos/día%s, cupos y separación "
          "de %d día(s)." % (minimo, maximo, ", fila 'Debería'" if deb else "",
                             separacion))
    return 0


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(
        description="Audita un cuadrante ya hecho releyendo el Excel desde "
                    "cero, con código independiente del generador.",
        epilog='ejemplo:  python comprobar.py "Provisional - AGOSTO.xlsx" '
               'Agosto 2')
    ap.add_argument("excel", help="el Excel a auditar")
    ap.add_argument("hoja", help="nombre de la pestaña del mes")
    ap.add_argument("separacion", nargs="?", type=int,
                    default=SEPARACION_NORMAL, choices=(1, 2, 3),
                    help="separación exigida entre guardias (3 por defecto); "
                         "si el generador la relajó, pon aquí ese número")
    ap.add_argument("--min", dest="minimo", type=int, default=2,
                    help="médicos mínimos por día (2)")
    ap.add_argument("--max", dest="maximo", type=int, default=3,
                    help="médicos máximos por día (3)")
    a = ap.parse_args()
    try:
        sys.exit(main(a.excel, a.hoja, minimo=a.minimo, maximo=a.maximo,
                      separacion=a.separacion))
    except KeyboardInterrupt:
        print("\nCancelado.")
        sys.exit(2)
