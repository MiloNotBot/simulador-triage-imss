# -*- coding: utf-8 -*-
"""
=============================================================================
 PROYECTO FINAL - INVESTIGACION DE OPERACIONES
 Modelo de Triage del IMSS:   M / M / 1 / infinito / infinito / PR
 Prioridad apropiativa con reanudacion, 2 clases:
     Clase 1 = ROJO    (Reanimacion, nivel 1)
     Clase 2 = NARANJA (Emergencia,  nivel 2)
=============================================================================
 Ejecutar:  python pia_colas.py
 Genera:    PIA_Colas_IMSS.xlsx   +   ventana interactiva
=============================================================================
"""

import sys, os, subprocess, math, random
from collections import deque

# =============================================================================
# SECCION 0 - AUTO-INSTALACION DE DEPENDENCIAS
# =============================================================================
def asegurar_dependencias():
    """Revisa que existan openpyxl, numpy y pillow. Si no, los instala con pip."""
    requeridos = [("openpyxl", "openpyxl"), ("numpy", "numpy"), ("PIL", "pillow"),
                  ("matplotlib", "matplotlib")]
    faltantes = []
    for modulo, paquete in requeridos:
        try:
            __import__(modulo)
        except ImportError:
            faltantes.append(paquete)

    if faltantes:
        print("=" * 60)
        print(" Faltan dependencias:", ", ".join(faltantes))
        print(" Instalando automaticamente...")
        print("=" * 60)
        for paquete in faltantes:
            try:
                subprocess.check_call([sys.executable, "-m", "pip", "install", paquete])
            except Exception as e:
                print(f"  [!] No se pudo instalar {paquete}: {e}")
                if paquete == "pillow":
                    print("      (Pillow es OPCIONAL: solo se usa para tus fotos)")
                elif paquete == "numpy":
                    print("      numpy es necesario para la simulacion.")
                elif paquete == "matplotlib":
                    print("      matplotlib es necesario para las graficas en vivo.")
                    raise
                else:
                    print("      openpyxl es necesario para generar el Excel.")
                    raise

    try:
        import tkinter  # noqa: F401
    except ImportError:
        print("\n[!] tkinter no esta disponible.")
        print("    En Linux:  sudo apt install python3-tk")
        print("    En Windows/Mac viene incluido con Python oficial.")
        sys.exit(1)

    print("[OK] Dependencias verificadas.\n")


asegurar_dependencias()

import numpy as np
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# =============================================================================
# SECCION 1 - MODELO TEORICO  M/M/1/inf/inf/PR
# =============================================================================
def metricas_teoricas(lam1, lam2, mu1, mu2, c=1):
    """
    Calcula las metricas de desempeno del modelo M/M/1/inf/inf/PR
    (prioridad apropiativa con reanudacion, 2 clases).

    Parametros (todos en la MISMA unidad de tiempo, p.ej. pacientes/hora):
        lam1 : tasa de llegada clase 1 (ROJO)
        lam2 : tasa de llegada clase 2 (NARANJA)
        mu1  : tasa de servicio clase 1
        mu2  : tasa de servicio clase 2
        c    : numero de servidores (consultorios)

    Devuelve un diccionario. Si rho >= 1 -> estado "SATURADO" y las metricas
    de espera valen infinito (el sistema no alcanza estado estacionario).
    """
    r1 = lam1 / (mu1 * c) if mu1 > 0 and c > 0 else 0.0
    r2 = lam2 / (mu2 * c) if mu2 > 0 and c > 0 else 0.0
    rho = r1 + r2

    res = {"lambda1": lam1, "lambda2": lam2, "mu1": mu1, "mu2": mu2,
           "rho1": r1, "rho2": r2, "rho": rho}

    if rho >= 1.0:
        res["estado"] = "SATURADO"
        for k in ("Lq1", "Wq1", "L1", "W1", "Lq2", "Wq2", "L2", "W2",
                  "Lq", "L", "Wq", "W"):
            res[k] = float("inf")
        res["P0"] = 0.0
        res["Pden"] = 0.0
        return res

    res["estado"] = "ESTABLE"

    # ---- Clase 1 : se comporta como un M/M/1 propio -------------------------
    Wq1 = r1 / (mu1 * (1 - r1))          # horas (o unidad de lam/mu)
    W1 = Wq1 + 1.0 / mu1
    Lq1 = lam1 * Wq1
    L1 = lam1 * W1

    # ---- Clase 2 : prioridad apropiativa con reanudacion --------------------
    numerador = lam1 / mu1**2 + lam2 / mu2**2
    Wq2 = numerador / ((1 - r1) * (1 - rho))
    
    # FORMULA CORREGIDA (Consistente con Adan & Resing y el dictamen)
    W2 = Wq2 + 1.0 / (mu2 * (1 - r1))
    
    Lq2 = lam2 * Wq2
    L2 = lam2 * W2

    # ---- Totales ------------------------------------------------------------
    Lq = Lq1 + Lq2
    L = L1 + L2
    lam_tot = lam1 + lam2
    Wq = Lq / lam_tot if lam_tot > 0 else 0.0
    W = L / lam_tot if lam_tot > 0 else 0.0

    res.update({"Lq1": Lq1, "Wq1": Wq1, "L1": L1, "W1": W1,
                "Lq2": Lq2, "Wq2": Wq2, "L2": L2, "W2": W2,
                "Lq": Lq, "L": L, "Wq": Wq, "W": W,
                "P0": 1 - rho, "Pden": 0.0})
    return res


# =============================================================================
# SECCION 2 - SIMULACION DE EVENTOS DISCRETOS (para teoria vs simulacion)
# =============================================================================
def simular_des(lam1, lam2, mu1, mu2, T=20000.0, semilla=None, c=1):
    """
    Simulacion de eventos discretos del M/M/1/inf/inf/PR.
    Unidades de tiempo = las mismas que lam y mu (horas).

    Modela:
      - llegadas Poisson independientes por clase
      - servicio exponencial
      - prioridad APROPIATIVA con REANUDACION (la clase 2 se pausa y
        retoma exactamente donde se quedo)
      - c servidores (consultorios) trabajando en paralelo
    """
    rng = np.random.default_rng(semilla)
    INF = float("inf")

    def gen_llegadas(lam):
        out = []
        if lam <= 0:
            return out
        t = 0.0
        while True:
            t += float(rng.exponential(1.0 / lam))
            if t > T:
                return out
            out.append(t)

    A1 = gen_llegadas(lam1)
    A2 = gen_llegadas(lam2)

    i1 = i2 = 0
    cola1 = deque()     # [llegada, S_total, restante]
    cola2 = deque()
    serv = [None] * c
    fin = [INF] * c
    t = 0.0

    area_n = area_q = area_busy = 0.0
    W = {1: [], 2: []}
    Wq = {1: [], 2: []}
    atendidos = 0

    while True:
        na = A1[i1] if i1 < len(A1) else INF
        nb = A2[i2] if i2 < len(A2) else INF
        t_next = min(na, nb, min(fin))

        if t_next > T:                              # cerramos la ventana en T
            dt = T - t
            n_s = len(cola1) + len(cola2) + sum(1 for s in serv if s is not None)
            area_n += n_s * dt
            area_q += (len(cola1) + len(cola2)) * dt
            area_busy += sum(1 for s in serv if s is not None) * dt
            t = T
            break

        dt = t_next - t
        n_s = len(cola1) + len(cola2) + sum(1 for s in serv if s is not None)
        area_n += n_s * dt
        area_q += (len(cola1) + len(cola2)) * dt
        area_busy += sum(1 for s in serv if s is not None) * dt
        t = t_next

        # ---------- 1) arribos ------------------------------------------------
        while i1 < len(A1) and A1[i1] <= t + 1e-12:
            s = float(rng.exponential(1.0 / mu1))
            cola1.append([t, s, s]); i1 += 1
        while i2 < len(A2) and A2[i2] <= t + 1e-12:
            s = float(rng.exponential(1.0 / mu2))
            cola2.append([t, s, s]); i2 += 1

        # ---------- 2) fin de servicio ---------------------------------------
        for i in range(c):
            if serv[i] is not None and abs(fin[i] - t) < 1e-9:
                Wt = t - serv[i]["llegada"]
                W[serv[i]["clase"]].append(Wt)
                Wq[serv[i]["clase"]].append(Wt - serv[i]["S"])
                atendidos += 1
                serv[i] = None
                fin[i] = INF

        # ---------- 3) PREEMPCION: si atiende clase 2 y hay clase 1 --------
        if any(s is not None and s["clase"] == 2 for s in serv) and cola1:
            for i in range(c):
                if serv[i] is not None and serv[i]["clase"] == 2:
                    serv[i]["restante"] = fin[i] - t
                    cola2.appendleft([serv[i]["llegada"], serv[i]["S"], serv[i]["restante"]])
                    serv[i] = None
                    fin[i] = INF
                    break

        # ---------- 4) asignacion del servidor -------------------------------
        for i in range(c):
            if serv[i] is None:
                if cola1:
                    p = cola1.popleft(); clase = 1
                elif cola2:
                    p = cola2.popleft(); clase = 2
                else:
                    p = None
                if p is not None:
                    serv[i] = {"llegada": p[0], "S": p[1], "clase": clase}
                    fin[i] = t + p[2]

    def media(lst):
        return float(np.mean(lst)) if lst else 0.0

    todos_W = W[1] + W[2]
    todos_Wq = Wq[1] + Wq[2]

    return {
        "T": T,
        "L": area_n / T,
        "Lq": area_q / T,
        "rho": area_busy / (T * c) if c > 0 else 0.0,
        "W": media(todos_W),
        "Wq": media(todos_Wq),
        "W1": media(W[1]), "Wq1": media(Wq[1]),
        "W2": media(W[2]), "Wq2": media(Wq[2]),
        "L1": media(W[1]) * lam1, "Lq1": media(Wq[1]) * lam1,
        "L2": media(W[2]) * lam2, "Lq2": media(Wq[2]) * lam2,
        "atendidos": atendidos,
    }


# =============================================================================
# SECCION 3 - GENERACION DEL EXCEL (con formulas vivas)
# =============================================================================
VERDE_OK  = PatternFill("solid", fgColor="C8E6C9")
AMBAR     = PatternFill("solid", fgColor="FFE082")
AZUL_HDR  = PatternFill("solid", fgColor="1565C0")
GRIS      = PatternFill("solid", fgColor="ECEFF1")
ROJO_FILL = PatternFill("solid", fgColor="EF9A9A")

THIN = Side(style="thin", color="B0BEC5")
BORDE = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def crear_excel(ruta="PIA_Colas_IMSS.xlsx",
                lam1=1.0, lam2=2.0, mu1=12.0, mu2=4.0,
                lam1_p=2.0, lam2_p=3.0, c=1):
    """Crea el libro de Excel con 4 hojas: Parametros, Metricas, Comparacion, Juego."""

    wb = Workbook()

    # ======================= HOJA 1: PARAMETROS ==============================
    ws = wb.active
    ws.title = "Parametros"

    ws["A1"] = "PROYECTO FINAL - TEORIA DE COLAS  |  TRIAGE IMSS"
    ws["A1"].font = Font(size=14, bold=True, color="FFFFFF")
    ws["A1"].fill = AZUL_HDR
    ws.merge_cells("A1:D1")

    ws["A2"] = "Modelo asignado: M / M / 1 / infinito / infinito / PR   (prioridad apropiativa con reanudacion)"
    ws["A2"].font = Font(italic=True, size=10)

    enc = ["Parametro", "Valor", "Unidad", "Descripcion"]
    for j, h in enumerate(enc, start=1):
        c_ = ws.cell(row=4, column=j, value=h)
        c_.font = Font(bold=True, color="FFFFFF")
        c_.fill = AZUL_HDR
        c_.border = BORDE
        c_.alignment = Alignment(horizontal="center")

    filas = [
        ("lambda1  - llegadas ROJO",     lam1,   "pac/h", "Tasa de llegada nivel 1 (control)"),
        ("lambda2  - llegadas NARANJA",  lam2,   "pac/h", "Tasa de llegada nivel 2 (control)"),
        ("mu1      - servicio ROJO",     mu1,    "pac/h", "Tasa de atencion nivel 1"),
        ("mu2      - servicio NARANJA",  mu2,    "pac/h", "Tasa de atencion nivel 2"),
        ("lambda1 PICO (fuera control)", lam1_p, "pac/h", "Tasa de llegada nivel 1 en el pico"),
        ("lambda2 PICO (fuera control)", lam2_p, "pac/h", "Tasa de llegada nivel 2 en el pico"),
        ("c        - numero de servidores", c,   "servidores", "Numero de consultorios disponibles"),
    ]
    for i, (nom, val, uni, desc) in enumerate(filas, start=5):
        ws.cell(row=i, column=1, value=nom).border = BORDE
        c_ = ws.cell(row=i, column=2, value=val)
        c_.fill = AMBAR
        c_.font = Font(bold=True)
        c_.border = BORDE
        c_.alignment = Alignment(horizontal="center")
        ws.cell(row=i, column=3, value=uni).border = BORDE
        ws.cell(row=i, column=4, value=desc).border = BORDE

    ws["A13"] = ("NOTA: cambia SOLO las celdas amarillas (B5:B11). "
                 "La hoja 'Metricas' se recalcula automaticamente con formulas de Excel.")
    ws["A13"].font = Font(italic=True, color="B71C1C")
    ws.merge_cells("A13:D13")

    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 10
    ws.column_dimensions["D"].width = 46

    # ======================= HOJA 2: METRICAS ================================
    wm = wb.create_sheet("Metricas")

    wm["A1"] = "METRICAS DE DESEMPENO - ANALISIS TEORICO (formulas vivas)"
    wm["A1"].font = Font(size=13, bold=True, color="FFFFFF")
    wm["A1"].fill = AZUL_HDR
    wm.merge_cells("A1:D1")

    hdr = ["Metrica", "Unidad", "ESCENARIO CONTROL", "ESCENARIO FUERA DE CONTROL"]
    for j, h in enumerate(hdr, start=1):
        c_ = wm.cell(row=3, column=j, value=h)
        c_.font = Font(bold=True, color="FFFFFF")
        c_.fill = AZUL_HDR
        c_.border = BORDE
        c_.alignment = Alignment(horizontal="center", wrap_text=True)

    P = "'Parametros'!"
    #  fila, nombre, unidad, formula_control, formula_pico
    definicion = [
        (4,  "lambda1 (llegadas ROJO)",     "pac/h", f"={P}B5",  f"={P}B9"),
        (5,  "lambda2 (llegadas NARANJA)",  "pac/h", f"={P}B6",  f"={P}B10"),
        (6,  "mu1 (servicio ROJO)",         "pac/h", f"={P}$B$7", f"={P}$B$7"),
        (7,  "mu2 (servicio NARANJA)",      "pac/h", f"={P}$B$8", f"={P}$B$8"),
        (8,  "rho1 = lambda1/(mu1*c)",      "-",     f"=C4/(C6*{P}B11)",     f"=D4/(D6*{P}B11)"),
        (9,  "rho2 = lambda2/(mu2*c)",      "-",     f"=C5/(C7*{P}B11)",     f"=D5/(D7*{P}B11)"),
        (10, "rho = rho1 + rho2",           "-",     "=C8+C9",     "=D8+D9"),
        (11, "Estado del sistema",          "-",
             '=IF(C10>=1,"SATURADO","ESTABLE")', '=IF(D10>=1,"SATURADO","ESTABLE")'),
        (12, "Lq1 (esperados en cola ROJO)",     "pacientes", '=IF(C10>=1,"inf",C8^2/(1-C8))', '=IF(D10>=1,"inf",D8^2/(1-D8))'),
        (13, "Wq1 (tiempo en cola ROJO)",        "h",         '=IF(C10>=1,"inf",C12/C4)',      '=IF(D10>=1,"inf",D12/D4)'),
        (14, "L1 (esperados en sistema ROJO)",   "pacientes", '=IF(C10>=1,"inf",C4*(C13+1/C6))','=IF(D10>=1,"inf",D4*(D13+1/D6))'),
        (15, "W1 (tiempo en sistema ROJO)",      "h",         '=IF(C10>=1,"inf",C13+1/C6)',    '=IF(D10>=1,"inf",D13+1/D6)'),
        (16, "Wq2 (tiempo en cola NARANJA)",     "h",         '=IF(C10>=1,"inf",(C4/C6^2+C5/C7^2)/((1-C8)*(1-C10)))',
                                                              '=IF(D10>=1,"inf",(D4/D6^2+D5/D7^2)/((1-D8)*(1-D10)))'),
        (17, "Lq2 (esperados en cola NARANJA)",  "pacientes", '=IF(C10>=1,"inf",C5*C16)',      '=IF(D10>=1,"inf",D5*D16)'),
        (18, "W2 (tiempo en sistema NARANJA)",   "h",         '=IF(C10>=1,"inf",C16+1/(C7*(1-C8)))', '=IF(D10>=1,"inf",D16+1/(D7*(1-D8)))'),
        (19, "L2 (esperados en sistema NARANJA)","pacientes", '=IF(C10>=1,"inf",C5*C18)',      '=IF(D10>=1,"inf",D5*D18)'),
        (20, "Lq TOTAL en cola",                 "pacientes", '=IF(C10>=1,"inf",C12+C17)',     '=IF(D10>=1,"inf",D12+D17)'),
        (21, "L TOTAL en el sistema",            "pacientes", '=IF(C10>=1,"inf",C14+C19)',     '=IF(D10>=1,"inf",D14+D19)'),
        (22, "Wq promedio en cola (global)",     "h",         '=IF(C10>=1,"inf",C20/(C4+C5))', '=IF(D10>=1,"inf",D20/(D4+D5))'),
        (23, "W promedio en el sistema (global)","h",         '=IF(C10>=1,"inf",C21/(C4+C5))', '=IF(D10>=1,"inf",D21/(D4+D5))'),
        (24, "Wq promedio en cola (global)",     "min",       '=IF(C10>=1,"inf",C22*60)',      '=IF(D10>=1,"inf",D22*60)'),
        (25, "W promedio en sistema (global)",   "min",       '=IF(C10>=1,"inf",C23*60)',      '=IF(D10>=1,"inf",D23*60)'),
        (26, "P0 (probabilidad de sistema vacio)","-",        '=IF(C10>=1,0,1-C10)',           '=IF(D10>=1,0,1-D10)'),
        (27, "P denegacion de servicio",         "-",         "=0",                            "=0"),
    ]

    for fila, nombre, unidad, f_ctrl, f_pico in definicion:
        a = wm.cell(row=fila, column=1, value=nombre); a.border = BORDE
        b = wm.cell(row=fila, column=2, value=unidad); b.border = BORDE
        b.alignment = Alignment(horizontal="center")
        c1 = wm.cell(row=fila, column=3, value=f_ctrl); c1.border = BORDE
        c1.alignment = Alignment(horizontal="center")
        c2 = wm.cell(row=fila, column=4, value=f_pico); c2.border = BORDE
        c2.alignment = Alignment(horizontal="center")
        if fila in (10, 11, 20, 21, 22, 23, 26, 27):
            for cc in (a, c1, c2):
                cc.font = Font(bold=True)
                cc.fill = GRIS
        if fila in (10, 22, 23, 24, 25):
            for cc in (c1, c2):
                cc.number_format = "0.0000"

    wm["A29"] = ("Modelo M/M/1/inf/inf/PR.  Wq2 usa la formula de prioridad apropiativa "
                 "con reanudacion.  Si rho >= 1 el sistema esta SATURADO (no hay estado estacionario).")
    wm["A29"].font = Font(italic=True, size=9, color="555555")
    wm.merge_cells("A29:D29")
    wm.column_dimensions["A"].width = 40
    wm.column_dimensions["B"].width = 12
    wm.column_dimensions["C"].width = 24
    wm.column_dimensions["D"].width = 28

    # ======================= HOJA 3: COMPARACION =============================
    wc = wb.create_sheet("Comparacion")
    wc["A1"] = "COMPARACION  TEORIA  vs  SIMULACION"
    wc["A1"].font = Font(size=13, bold=True, color="FFFFFF")
    wc["A1"].fill = AZUL_HDR
    wc.merge_cells("A1:E1")

    cab = ["Metrica", "Teoria CONTROL", "Simulacion CONTROL",
           "Teoria PICO", "Simulacion PICO"]
    for j, h in enumerate(cab, start=1):
        c_ = wc.cell(row=3, column=j, value=h)
        c_.font = Font(bold=True, color="FFFFFF"); c_.fill = AZUL_HDR
        c_.border = BORDE; c_.alignment = Alignment(horizontal="center", wrap_text=True)
    wc.column_dimensions["A"].width = 30
    for col in "BCDE":
        wc.column_dimensions[col].width = 18

    # ======================= HOJA 4: JUEGO ===================================
    wj = wb.create_sheet("Juego")
    wj["A1"] = "RESULTADOS DE LA SIMULACION INTERACTIVA (en vivo)"
    wj["A1"].font = Font(size=13, bold=True, color="FFFFFF")
    wj["A1"].fill = AZUL_HDR
    wj.merge_cells("A1:C1")
    wj["A3"] = "Presiona 'Guardar en Excel' en la ventana del juego para actualizar."
    wj["A3"].font = Font(italic=True)
    wj.column_dimensions["A"].width = 34
    wj.column_dimensions["B"].width = 18
    wj.column_dimensions["C"].width = 18

    wb.save(ruta)
    print(f"[OK] Excel creado: {os.path.abspath(ruta)}")
    return ruta


def llenar_comparacion(ruta, teo_ctrl, teo_pico, sim_ctrl, sim_pico):
    """
    Escribe los valores de teoria y simulacion en la hoja Comparacion.
    """
    wb = load_workbook(ruta)
    wc = wb["Comparacion"]

    filas = [
        (4,  "Lq total (pacientes)",
             teo_ctrl["Lq"], sim_ctrl["Lq"], teo_pico["Lq"], sim_pico["Lq"]),
        (5,  "L total (pacientes)",
             teo_ctrl["L"],  sim_ctrl["L"],  teo_pico["L"],  sim_pico["L"]),
        (6,  "Wq promedio (h)",
             teo_ctrl["Wq"], sim_ctrl["Wq"], teo_pico["Wq"], sim_pico["Wq"]),
        (7,  "W promedio (h)",
             teo_ctrl["W"],  sim_ctrl["W"],  teo_pico["W"],  sim_pico["W"]),
        (8,  "Wq promedio (min)",
             teo_ctrl["Wq"] * 60, sim_ctrl["Wq"] * 60,
             teo_pico["Wq"] * 60, sim_pico["Wq"] * 60),
        (9,  "W promedio (min)",
             teo_ctrl["W"] * 60,  sim_ctrl["W"] * 60,
             teo_pico["W"] * 60,  sim_pico["W"] * 60),
        (10, "rho (utilizacion)",
             teo_ctrl["rho"], sim_ctrl["rho"], teo_pico["rho"], sim_pico["rho"]),
        (11, "Wq1 ROJO (min)",
             teo_ctrl["Wq1"] * 60, sim_ctrl["Wq1"] * 60,
             teo_pico["Wq1"] * 60, sim_pico["Wq1"] * 60),
        (12, "Wq2 NARANJA (min)",
             teo_ctrl["Wq2"] * 60, sim_ctrl["Wq2"] * 60,
             teo_pico["Wq2"] * 60, sim_pico["Wq2"] * 60),
    ]
    for fila, nombre, a, b, c, d in filas:
        wc.cell(row=fila, column=1, value=nombre).border = BORDE
        for j, v in enumerate([a, b, c, d], start=2):
            if v is None:
                cel = wc.cell(row=fila, column=j, value="N/A")
                cel.font = Font(italic=True, color="999999")
            elif isinstance(v, float) and math.isinf(v):
                cel = wc.cell(row=fila, column=j, value="infinito")
            else:
                cel = wc.cell(row=fila, column=j, value=round(float(v), 4))
                cel.number_format = "0.0000"
            cel.border = BORDE
            cel.alignment = Alignment(horizontal="center")

    wc["A14"] = ("Nota: las diferencias entre teoria PR y simulacion se deben al error de "
                 "muestreo de la simulacion (colas de prioridad tienen alta varianza) y a que "
                 "los pacientes aun en el sistema al final de la simulacion no se contabilizan.")
    wc["A14"].font = Font(italic=True, size=9)
    wc.merge_cells("A14:E15")

    wb.save(ruta)


def guardar_juego_excel(ruta, datos):
    """Vuelca las estadisticas de la partida interactiva a la hoja Juego."""
    try:
        wb = load_workbook(ruta)
    except Exception as e:
        print("[!] No se pudo abrir el Excel:", e)
        return False
    wj = wb["Juego"]
    filas = [
        ("Tiempo simulado (min)",        datos["t"]),
        ("Pacientes atendidos",          datos["atendidos"]),
        ("Pacientes fallecidos",         datos["muertos"]),
        ("Pacientes rechazados",         datos["rechazados"]),
        ("Promedio en el sistema (L)",   round(datos["L"], 4)),
        ("Promedio en cola (Lq)",        round(datos["Lq"], 4)),
        ("Espera promedio (min)",        round(datos["Wq"], 4)),
        ("Tiempo total promedio (min)",  round(datos["W"], 4)),
        ("Utilizacion empirica (rho)",   round(datos["rho"], 4)),
        ("lambda1 usada (pac/h)",        datos["lam1"]),
        ("lambda2 usada (pac/h)",        datos["lam2"]),
        ("mu1 usada (pac/h)",            datos["mu1"]),
        ("mu2 usada (pac/h)",            datos["mu2"]),
    ]
    for i, (nombre, valor) in enumerate(filas, start=5):
        wj.cell(row=i, column=1, value=nombre).border = BORDE
        c_ = wj.cell(row=i, column=2, value=valor)
        c_.border = BORDE
        c_.alignment = Alignment(horizontal="center")
    try:
        wb.save(ruta)
        return True
    except PermissionError:
        print("[!] Cierra el Excel antes de guardar.")
        return False


# =============================================================================
# SECCION 4 - JUEGO INTERACTIVO (tkinter)
# =============================================================================
import tkinter as tk
import tkinter.font as tkfont
from tkinter import ttk, messagebox, filedialog

import matplotlib
matplotlib.use("TkAgg")
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

# -----------------------------------------------------------------------------
# Paleta visual (solo estetica)
# -----------------------------------------------------------------------------
COLOR_FONDO     = "#060912"
COLOR_PANEL     = "#0E1424"
COLOR_PANEL2    = "#161D33"
COLOR_PANEL3    = "#1E2742"
COLOR_BORDER    = "#232D4A"
COLOR_BORDER_L  = "#374466"
COLOR_TEXT      = "#EEF2FF"
COLOR_TEXT_DIM  = "#6878A8"
COLOR_ACCENT    = "#6B8AFD"
COLOR_ACCENT2   = "#9F5FFD"
COLOR_ACCENT3   = "#38BDF8"
COLOR_ROJO      = "#FF4757"
COLOR_ROJO_DEEP = "#6B0018"
COLOR_NARANJA   = "#FFA502"
COLOR_NARANJA_D = "#8C5800"
COLOR_NEGRO     = "#0A0005"
COLOR_LIBRE     = "#161D33"
COLOR_CONSUL    = "#3B82F6"
COLOR_SUCCESS   = "#22C55E"
COLOR_SUCCESS_D = "#15803D"
COLOR_WARNING   = "#F59E0B"
COLOR_WARNING_D = "#B45309"
COLOR_DANGER    = "#EF4444"
COLOR_DANGER_D  = "#B91C1C"
COLOR_GOLD      = "#FBBF24"
COLOR_TRACK     = "#0A0F1C"

LIM_ROJO        = 6
LIM_NARANJA     = 25
MAX_FILA        = 8
TICK_MS         = 1000
ANIM_MS         = 50


# -----------------------------------------------------------------------------
# Utilidades de color y animacion (solo estetica)
# -----------------------------------------------------------------------------
def _hex_a_rgb(c):
    return int(c[1:3], 16), int(c[3:5], 16), int(c[5:7], 16)


def _rgb_a_hex(r, g, b):
    r = max(0, min(255, int(r)))
    g = max(0, min(255, int(g)))
    b = max(0, min(255, int(b)))
    return f"#{r:02x}{g:02x}{b:02x}"


def interpolar_color(c1, c2, t):
    t = max(0.0, min(1.0, t))
    r1, g1, b1 = _hex_a_rgb(c1)
    r2, g2, b2 = _hex_a_rgb(c2)
    return _rgb_a_hex(r1 + (r2 - r1) * t,
                      g1 + (g2 - g1) * t,
                      b1 + (b2 - b1) * t)


# -----------------------------------------------------------------------------
# Boton con gradiente real (Canvas) + hover animado
# -----------------------------------------------------------------------------
class GradientButton(tk.Canvas):
    def __init__(self, parent, text, command, c1, c2, fg="white",
                 font=("Segoe UI", 10, "bold"), height=38, padx=22):
        self.c1 = c1
        self.c2 = c2
        self.fg = fg
        self.text = text
        self.command = command
        self._bg = parent.cget("bg")

        fnt = tkfont.Font(family=font[0], size=font[1],
                          weight=font[2] if len(font) > 2 else "normal")
        w = fnt.measure(text) + padx * 2
        super().__init__(parent, width=w, height=height,
                         highlightthickness=0, bd=0, bg=self._bg,
                         cursor="hand2")

        self.font = fnt
        self._hover = False
        self._disabled = False

        self._draw(self.c1, self.c2)

        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_click)

    def _draw(self, c1, c2, fg=None):
        self.delete("all")
        w = int(self.cget("width"))
        h = int(self.cget("height"))

        for x in range(w):
            t = x / max(1, w - 1)
            col = interpolar_color(c1, c2, t)
            self.create_line(x, 0, x, h, fill=col)

        color_txt = fg if fg else self.fg
        self.create_text(w // 2, h // 2, text=self.text, fill=color_txt,
                         font=self.font)

    def _anim_hover(self, entering, i=0, steps=6):
        if i > steps:
            return
        t = i / steps
        boost = 0.22 * (t if entering else (1 - t))
        c1 = interpolar_color(self.c1, "#FFFFFF", boost)
        c2 = interpolar_color(self.c2, "#FFFFFF", boost)
        self._draw(c1, c2)
        self.after(14, lambda: self._anim_hover(entering, i + 1, steps))

    def _on_enter(self, _e):
        if self._disabled:
            return
        self._hover = True
        self._anim_hover(True)

    def _on_leave(self, _e):
        if self._disabled:
            return
        self._hover = False
        self._anim_hover(False)

    def _on_click(self, _e):
        if self._disabled:
            return
        if self.command:
            self.command()

    def set_text(self, text):
        self.text = text
        fnt_w = self.font.measure(text)
        self.config(width=fnt_w + 44)
        self._draw(self.c1, self.c2)

    def set_colors(self, c1, c2):
        self.c1 = c1
        self.c2 = c2
        self._draw(c1, c2)


class AnimatedTitle(tk.Canvas):
    """Titulo compacto con onda sinusoidal y pulso de color letra por letra."""

    def __init__(self, parent, text, family="Segoe UI", size=14, weight="bold",
                 c1=COLOR_ACCENT, c2=COLOR_ACCENT2, bg=COLOR_FONDO, height=32):
        super().__init__(parent, bg=bg, highlightthickness=0, height=height, bd=0)
        self.text = text
        self.c1 = c1
        self.c2 = c2
        self.font = tkfont.Font(family=family, size=size, weight=weight)
        self.letters = []
        self.phase = 0
        self._build()
        self.after(50, self._animate)

    def _build(self):
        x = 4
        for ch in self.text:
            item = self.create_text(x, 18, text=ch, anchor="w",
                                    font=self.font, fill=self.c1)
            w = self.font.measure(ch)
            self.letters.append((item, x))
            x += w
        self.config(width=x + 8, height=32)

    def _animate(self):
        try:
            if not self.winfo_exists():
                return
        except tk.TclError:
            return
        self.phase = (self.phase + 2) % 120
        for i, (item, x0) in enumerate(self.letters):
            wave = math.sin((self.phase / 120) * 2 * math.pi + i * 0.4) * 1.6
            self.coords(item, x0, 18 + wave)
            t = (math.sin((self.phase / 120) * 2 * math.pi + i * 0.4) + 1) / 2
            self.itemconfig(item, fill=interpolar_color(self.c1, self.c2, t))
        self.after(50, self._animate)


class Paciente:
    _contador = 0

    def __init__(self, nivel, t):
        Paciente._contador += 1
        self.id = Paciente._contador
        self.nivel = nivel
        self.nivel_original = nivel
        self.llegada = t
        self.espera = 0
        self.espera_rojo = 0
        self.restante_servicio = None


class JuegoTriage(tk.Tk):

    def __init__(self, ruta_excel="PIA_Colas_IMSS.xlsx"):
        super().__init__()
        self.ruta_excel = ruta_excel

        self.title("Simulador de Triage IMSS  -  M/M/1/inf/inf/PR")
        self.geometry("1320x920")
        self.minsize(1160, 820)
        self.configure(bg=COLOR_FONDO)

        self.rng          = random.Random(2024)
        self.t            = 0
        self.fila         = []
        self.c            = tk.IntVar(value=1)
        self.servidores   = [None]
        self.restantes    = [0]
        self.atendidos    = 0
        self.muertos      = 0
        self.rechazados   = 0
        self.busy_time    = 0
        self.w_sist       = []
        self.w_cola       = []
        self.area_n       = 0.0
        self.area_q       = 0.0
        self.corriendo    = False
        self._job         = None

        self.hist_t          = []
        self.hist_L          = []
        self.hist_Lq         = []
        self.hist_rho        = []
        self.hist_atendidos  = []
        self.hist_muertos    = []
        self.hist_rechazados = []
        self.metrica_actual  = "L"

        self.lam1 = tk.DoubleVar(value=1.0)
        self.lam2 = tk.DoubleVar(value=2.0)
        self.mu1  = tk.DoubleVar(value=12.0)
        self.mu2  = tk.DoubleVar(value=4.0)

        self._anim_phase = 0.0
        self.cons_frames = []
        self.cons_lbls = []

        self._construir_ui()
        self._dibujar()
        self.after(ANIM_MS, self._anim_loop)

    # ------------------------------------------------------------------
    def _anim_loop(self):
        self._anim_phase = (self._anim_phase + 1) % 100
        bright = 0.5 + 0.5 * math.sin((self._anim_phase / 100.0) * 2 * math.pi)

        for i in range(self.c.get()):
            if self.servidores[i] is not None:
                base = COLOR_ROJO if self.servidores[i].nivel == 1 else COLOR_NARANJA
                glow = interpolar_color(base, "#FFFFFF", 0.35 * bright)
                try:
                    self.cons_frames[i].config(highlightbackground=glow)
                except tk.TclError:
                    pass

        for i, slot in enumerate(self.slots):
            frame = slot[0]
            if i >= len(self.fila):
                continue
            p = self.fila[i]
            rem = (LIM_ROJO - p.espera_rojo) if p.nivel == 1 else (LIM_NARANJA - p.espera)
            if rem <= 2:
                pulse_c = interpolar_color(COLOR_DANGER, COLOR_DANGER_D, bright)
                try:
                    frame.config(highlightbackground=pulse_c)
                except tk.TclError:
                    pass

        if self.corriendo:
            try:
                pulse_c = interpolar_color(COLOR_SUCCESS, "#9CFFB8", bright * 0.6)
                self.indicador.config(bg=pulse_c)
            except tk.TclError:
                pass

        self.after(ANIM_MS, self._anim_loop)

    # ------------------------------------------------------------------
    def _small_btn(self, parent, text, cmd, bg, hover):
        b = tk.Button(parent, text=text, command=cmd, bg=bg, fg="white",
                      font=("Segoe UI", 7, "bold"), relief="flat", bd=0,
                      padx=8, pady=2, cursor="hand2",
                      activebackground=hover, activeforeground="white")
        b.bind("<Enter>", lambda e, bb=b: bb.config(bg=hover))
        b.bind("<Leave>", lambda e, bb=b: bb.config(bg=bg))
        return b

    # ------------------------------------------------------------------
    def _construir_ui(self):
        self.grid_rowconfigure(5, weight=1)
        self.grid_columnconfigure(0, weight=1)

        # ---------- Cabecera compacta -------------------------------------
        header = tk.Frame(self, bg=COLOR_FONDO)
        header.grid(row=0, column=0, sticky="ew", padx=14, pady=(8, 2))

        title_wrap = tk.Frame(header, bg=COLOR_FONDO)
        title_wrap.pack(side="left")
        AnimatedTitle(title_wrap, "TRIAGE  IMSS", size=14).pack(anchor="w")
        tk.Label(title_wrap,
                 text="Modelo  M / M / 1 / inf / inf / PR   |   Prioridad apropiativa con reanudacion",
                 bg=COLOR_FONDO, fg=COLOR_TEXT_DIM,
                 font=("Segoe UI", 8, "italic")).pack(anchor="w")

        self.indicador = tk.Label(header, text="  EN PAUSA  ",
                                  bg=COLOR_PANEL2, fg=COLOR_TEXT_DIM,
                                  font=("Segoe UI", 9, "bold"),
                                  padx=12, pady=6)
        self.indicador.pack(side="right", padx=4)

        # ---------- Parametros --------------------------------------------
        top = tk.Frame(self, bg=COLOR_PANEL,
                       highlightthickness=1, highlightbackground=COLOR_BORDER)
        top.grid(row=1, column=0, sticky="ew", padx=14, pady=3)

        tk.Label(top, text="PARAMETROS (pacientes / hora)",
                 bg=COLOR_PANEL, fg=COLOR_ACCENT,
                 font=("Segoe UI", 8, "bold")).grid(
            row=0, column=0, columnspan=8, sticky="w", padx=10, pady=(4, 0))

        def campo(parent, etiqueta, var, col):
            f = tk.Frame(parent, bg=COLOR_PANEL)
            f.grid(row=1, column=col, padx=8, pady=(0, 5), sticky="w")
            tk.Label(f, text=etiqueta, bg=COLOR_PANEL, fg=COLOR_TEXT_DIM,
                     font=("Segoe UI", 7)).pack(anchor="w")
            e = tk.Entry(f, textvariable=var, width=7, justify="center",
                         font=("Consolas", 11, "bold"),
                         bg=COLOR_PANEL3, fg=COLOR_TEXT,
                         insertbackground=COLOR_ACCENT,
                         relief="flat", bd=0, highlightthickness=2,
                         highlightbackground=COLOR_BORDER,
                         highlightcolor=COLOR_ACCENT)
            e.pack(ipady=3)
            return e

        campo(top, "lambda1 (ROJO)",    self.lam1, 1)
        campo(top, "lambda2 (NARANJA)", self.lam2, 2)
        campo(top, "mu1 (ROJO)",        self.mu1,  3)
        campo(top, "mu2 (NARANJA)",     self.mu2,  4)

        GradientButton(top, "Aplicar", self._aplicar,
                       COLOR_ACCENT, COLOR_ACCENT2,
                       font=("Segoe UI", 9, "bold"),
                       height=34, padx=16).grid(row=1, column=5, padx=4, pady=(0, 5))

        GradientButton(top, "Escenario CAOTICO (10 N + 3 R)", self._caos,
                       "#9333EA", "#EC4899",
                       font=("Segoe UI", 9, "bold"),
                       height=34, padx=14).grid(row=1, column=6, padx=4, pady=(0, 5))

        # ---------- Controles ---------------------------------------------
        ctrl = tk.Frame(self, bg=COLOR_FONDO)
        ctrl.grid(row=2, column=0, sticky="ew", padx=14, pady=3)

        self.btn_play = GradientButton(ctrl, "INICIAR", self._toggle,
                                       COLOR_SUCCESS, COLOR_SUCCESS_D,
                                       font=("Segoe UI", 10, "bold"),
                                       height=36, padx=22)
        self.btn_play.pack(side="left")

        GradientButton(ctrl, "Reiniciar", self._reiniciar,
                       "#64748B", "#334155",
                       font=("Segoe UI", 9, "bold"),
                       height=36, padx=16).pack(side="left", padx=6)

        GradientButton(ctrl, "Guardar en Excel", self._guardar,
                       "#0891B2", "#0E7490",
                       font=("Segoe UI", 9, "bold"),
                       height=36, padx=16).pack(side="left", padx=6)

        self.lbl_rho_teo = tk.Label(ctrl, text="", bg=COLOR_FONDO,
                                    fg=COLOR_TEXT_DIM,
                                    font=("Consolas", 10, "bold"))
        self.lbl_rho_teo.pack(side="right", padx=8)

        # ---------- Marcador ---------------------------------------------
        self.stats_frame = tk.Frame(self, bg=COLOR_FONDO)
        self.stats_frame.grid(row=3, column=0, sticky="ew", padx=14, pady=3)

        self.stat_cells = {}
        definicion_stats = [
            ("t",           "TIEMPO",       "0 min",  COLOR_ACCENT),
            ("sistema",     "EN SISTEMA",   "0",      COLOR_ACCENT3),
            ("fila",        "EN FILA",      "0",      COLOR_WARNING),
            ("atendidos",   "ATENDIDOS",    "0",      COLOR_SUCCESS),
            ("muertes",     "MUERTES",      "0",      COLOR_DANGER),
            ("rechazados",  "RECHAZADOS",   "0",      COLOR_ACCENT2),
            ("rho",         "RHO EMPIRICO", "0.00",   COLOR_GOLD),
        ]
        for i, (key, label_txt, initial, color) in enumerate(definicion_stats):
            cell = tk.Frame(self.stats_frame, bg=COLOR_PANEL2,
                            highlightthickness=1, highlightbackground=COLOR_BORDER)
            cell.grid(row=0, column=i, padx=(0 if i == 0 else 5, 0), sticky="ew")
            self.stats_frame.grid_columnconfigure(i, weight=1)
            tk.Label(cell, text=label_txt, bg=COLOR_PANEL2, fg=COLOR_TEXT_DIM,
                     font=("Segoe UI", 7, "bold")).pack(pady=(4, 0))
            v = tk.Label(cell, text=initial, bg=COLOR_PANEL2, fg=color,
                         font=("Consolas", 13, "bold"))
            v.pack(pady=(0, 4))
            self.stat_cells[key] = v

        # ---------- Pasillo ----------------------------------------------
        pasillo = tk.Frame(self, bg=COLOR_PANEL,
                           highlightthickness=1, highlightbackground=COLOR_BORDER)
        pasillo.grid(row=4, column=0, sticky="ew", padx=14, pady=4)

        ctrl_pasillo = tk.Frame(pasillo, bg=COLOR_PANEL)
        ctrl_pasillo.pack(fill="x", padx=10, pady=(4, 2))
        tk.Label(ctrl_pasillo, text="FILA DE ESPERA", bg=COLOR_PANEL,
                 font=("Segoe UI", 8, "bold"), fg=COLOR_ACCENT).pack(side="left")
                 
        self._small_btn(ctrl_pasillo, "+ Consultorio", lambda: self._ajustar_servidores(1),
                        COLOR_SUCCESS, COLOR_SUCCESS_D).pack(side="left", padx=10)
        self._small_btn(ctrl_pasillo, "- Consultorio", lambda: self._ajustar_servidores(-1),
                        COLOR_DANGER, COLOR_DANGER_D).pack(side="left")

        cuerpo = tk.Frame(pasillo, bg=COLOR_PANEL)
        cuerpo.pack(padx=10, pady=(0, 4))

        self.slots = []
        for i in range(MAX_FILA):
            f = tk.Frame(cuerpo, width=84, height=96, bg=COLOR_LIBRE,
                         bd=0, highlightthickness=2,
                         highlightbackground=COLOR_BORDER)
            f.grid(row=0, column=i, padx=3)
            f.pack_propagate(False)
            lbl = tk.Label(f, text="", bg=COLOR_LIBRE, fg=COLOR_TEXT,
                           font=("Consolas", 10, "bold"))
            lbl.pack(expand=True, fill="both")

            bar_track = tk.Frame(f, bg=COLOR_TRACK, height=8)
            bar_track.pack(side="bottom", fill="x")
            bar_fill = tk.Frame(bar_track, bg=COLOR_SUCCESS, height=8)
            bar_fill.place(x=0, y=0, relwidth=0.0, relheight=1.0)
            death_line = tk.Frame(bar_track, bg=COLOR_DANGER, width=2)
            death_line.place(relx=1.0, y=0, anchor="ne",
                             relheight=1.0, width=2)

            self.slots.append((f, lbl, bar_fill, bar_track, death_line))

        tk.Label(cuerpo, text="\u27A4", bg=COLOR_PANEL,
                 font=("Segoe UI", 20), fg=COLOR_ACCENT).grid(
            row=0, column=MAX_FILA, padx=6)

        self.cuerpo_servidores = tk.Frame(cuerpo, bg=COLOR_PANEL)
        self.cuerpo_servidores.grid(row=0, column=MAX_FILA + 1, padx=4)
        self._reconstruir_consultorios()

        tk.Label(pasillo,
                 text=("ROJO = nivel 1 (muere a los 6 min de espera)   |   "
                       "NARANJA = nivel 2 (a los 25 min se vuelve ROJO)   |   "
                       "NEGRO = a punto de morir (<=2 min)   |   1 seg real = 1 min simulado"),
                 bg=COLOR_PANEL, font=("Segoe UI", 7), fg=COLOR_TEXT_DIM
                 ).pack(anchor="w", padx=10, pady=(0, 6))

        # ---------- Fondo (bitacora + grafica) ---------------------------
        fondo = tk.Frame(self, bg=COLOR_FONDO)
        fondo.grid(row=5, column=0, sticky="nsew", padx=14, pady=(0, 10))
        fondo.grid_rowconfigure(0, weight=1)
        fondo.grid_columnconfigure(0, weight=1, minsize=320)
        fondo.grid_columnconfigure(1, weight=3, minsize=520)

        # --- Bitacora ---
        logframe = tk.Frame(fondo, bg=COLOR_PANEL,
                            highlightthickness=1, highlightbackground=COLOR_BORDER)
        logframe.grid(row=0, column=0, sticky="nsew", padx=(0, 6))

        log_title = tk.Frame(logframe, bg=COLOR_PANEL)
        log_title.pack(fill="x", padx=10, pady=(6, 2))
        tk.Label(log_title, text="BITACORA", bg=COLOR_PANEL, fg=COLOR_ACCENT,
                 font=("Segoe UI", 8, "bold")).pack(side="left")
        self._small_btn(log_title, "Descargar TXT", self._descargar_bitacora,
                        "#0891B2", "#0E7490").pack(side="right")

        log_inner = tk.Frame(logframe, bg=COLOR_PANEL)
        log_inner.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.log_txt = tk.Text(log_inner, bg="#050912", fg=COLOR_TEXT,
                               font=("Consolas", 9), bd=0, highlightthickness=0,
                               insertbackground=COLOR_ACCENT, wrap="word")
        self.log_txt.pack(side="left", fill="both", expand=True)
        sb = tk.Scrollbar(log_inner, command=self.log_txt.yview,
                          bg=COLOR_PANEL2, troughcolor=COLOR_PANEL,
                          activebackground=COLOR_ACCENT, bd=0, relief="flat",
                          width=10)
        sb.pack(side="right", fill="y")
        self.log_txt.config(yscrollcommand=sb.set)

        self.log_txt.tag_config("info",   foreground=COLOR_TEXT)
        self.log_txt.tag_config("ok",     foreground=COLOR_SUCCESS)
        self.log_txt.tag_config("warn",   foreground=COLOR_WARNING)
        self.log_txt.tag_config("danger", foreground=COLOR_DANGER)
        self.log_txt.tag_config("arrive", foreground=COLOR_ACCENT3)
        self.log_txt.tag_config("time",   foreground=COLOR_TEXT_DIM)

        # --- Grafica ---
        graphframe = tk.Frame(fondo, bg=COLOR_PANEL,
                              highlightthickness=1, highlightbackground=COLOR_BORDER)
        graphframe.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

        top_g = tk.Frame(graphframe, bg=COLOR_PANEL)
        top_g.pack(fill="x", padx=10, pady=(6, 2))
        tk.Label(top_g, text="GRAFICA EN VIVO", bg=COLOR_PANEL, fg=COLOR_ACCENT,
                 font=("Segoe UI", 8, "bold")).pack(side="left")
        self._small_btn(top_g, "Descargar grafica", self._descargar_grafica,
                        "#0891B2", "#0E7490").pack(side="right")

        btn_g = tk.Frame(graphframe, bg=COLOR_PANEL)
        btn_g.pack(fill="x", padx=10, pady=(0, 3))
        for txt, key, c1, c2 in [
                ("L sistema", "L",       "#EF4444", "#B91C1C"),
                ("Lq cola",   "Lq",      "#F59E0B", "#B45309"),
                ("Utilizacion","rho",    "#38BDF8", "#0369A1"),
                ("Eventos",   "eventos", "#22C55E", "#15803D")]:
            GradientButton(btn_g, txt,
                           lambda k=key: self._cambiar_metrica(k),
                           c1, c2,
                           font=("Segoe UI", 8, "bold"),
                           height=26, padx=10).pack(side="left", padx=3)

        self.fig = Figure(figsize=(7, 4), dpi=90, facecolor=COLOR_PANEL)
        self.ax = self.fig.add_subplot(111)
        self.ax.set_facecolor(COLOR_PANEL)
        self.canvas = FigureCanvasTkAgg(self.fig, master=graphframe)
        self.canvas.get_tk_widget().pack(fill="both", expand=True,
                                         padx=6, pady=(0, 6))
        self._actualizar_grafica()
        self._actualizar_rho_teo()

    # ------------------------------------------------------------------
    def _reconstruir_consultorios(self):
        for w in self.cons_frames:
            w.destroy()
        self.cons_frames = []
        self.cons_lbls = []
        for i in range(self.c.get()):
            cons_frame = tk.Frame(self.cuerpo_servidores, width=170, height=96,
                                  bg=COLOR_PANEL2, bd=0, highlightthickness=3,
                                  highlightbackground=COLOR_BORDER_L)
            cons_frame.grid(row=0, column=i, padx=4)
            cons_frame.pack_propagate(False)
            cons_lbl = tk.Label(cons_frame, text=f"CONSULTORIO {i+1}\nlibre",
                                bg=COLOR_PANEL2, fg=COLOR_TEXT_DIM,
                                font=("Consolas", 9, "bold"))
            cons_lbl.pack(expand=True, fill="both")
            self.cons_frames.append(cons_frame)
            self.cons_lbls.append(cons_lbl)

    def _ajustar_servidores(self, delta):
        nuevo_c = max(1, min(5, self.c.get() + delta))
        if nuevo_c == self.c.get():
            return
        self.c.set(nuevo_c)
        
        while len(self.servidores) < nuevo_c:
            self.servidores.append(None)
            self.restantes.append(0)
        while len(self.servidores) > nuevo_c:
            p = self.servidores.pop()
            self.restantes.pop()
            if p is not None:
                self.fila.append(p)
                
        self._reconstruir_consultorios()
        self._actualizar_rho_teo()
        self._dibujar()
        self._log(f"Servidores ajustados a {nuevo_c}")

    # ------------------------------------------------------------------
    def _descargar_bitacora(self):
        contenido = self.log_txt.get("1.0", "end").strip()
        if not contenido:
            messagebox.showinfo("Sin datos", "La bitacora esta vacia.")
            return
        ruta = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("Archivos de texto", "*.txt"), ("Todos", "*.*")],
            initialfile="bitacora_triage.txt",
            title="Guardar bitacora como..."
        )
        if not ruta:
            return
        try:
            with open(ruta, "w", encoding="utf-8") as f:
                f.write(contenido + "\n")
            messagebox.showinfo("Listo", f"Bitacora guardada en:\n{ruta}")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo guardar:\n{e}")

    def _descargar_grafica(self):
        if not self.hist_t:
            messagebox.showinfo("Sin datos", "Primero corre la simulacion.")
            return
        ruta = filedialog.asksaveasfilename(
            defaultextension=".png",
            filetypes=[("Imagen PNG", "*.png"), ("Imagen JPG", "*.jpg"),
                       ("PDF", "*.pdf"), ("Todos", "*.*")],
            initialfile=f"grafica_{self.metrica_actual}.png",
            title="Guardar grafica como..."
        )
        if not ruta:
            return
        try:
            self.fig.savefig(ruta, dpi=150, facecolor=COLOR_PANEL,
                             bbox_inches="tight", edgecolor="none")
            messagebox.showinfo("Listo", f"Grafica guardada en:\n{ruta}")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo guardar:\n{e}")

    # ------------------------------------------------------------------
    def _log(self, msg):
        tag = "info"
        if "FALLECIO" in msg or "[X]" in msg:
            tag = "danger"
        elif "PREEMPCION" in msg or "-> ROJO" in msg:
            tag = "warn"
        elif "Atendido" in msg or "[OK]" in msg:
            tag = "ok"
        elif "Llega" in msg or "-->" in msg:
            tag = "arrive"
        self.log_txt.insert("end", f"[{self.t:>4} min] ", "time")
        self.log_txt.insert("end", f"{msg}\n", tag)
        self.log_txt.see("end")

    def _actualizar_rho_teo(self):
        try:
            m = metricas_teoricas(self.lam1.get(), self.lam2.get(),
                                  self.mu1.get(), self.mu2.get(), self.c.get())
            if m["estado"] == "SATURADO":
                self.lbl_rho_teo.config(
                    text="rho teorico = %.3f  ->  SATURADO" % m["rho"],
                    fg=COLOR_DANGER)
            else:
                self.lbl_rho_teo.config(
                    text="rho teorico = %.3f" % m["rho"],
                    fg=COLOR_SUCCESS)
        except Exception:
            pass

    def _aplicar(self):
        try:
            l1, l2 = float(self.lam1.get()), float(self.lam2.get())
            m1, m2 = float(self.mu1.get()), float(self.mu2.get())
            if min(l1, l2, m1, m2) < 0 or m1 <= 0 or m2 <= 0:
                raise ValueError
        except Exception:
            messagebox.showerror("Error", "Los parametros deben ser numeros >= 0 y mu > 0.")
            return
        self._log(f"Parametros aplicados: l1={l1} l2={l2} m1={m1} m2={m2}")
        self._actualizar_rho_teo()

    # ------------------------------------------------------------------
    def _toggle(self):
        if self.corriendo:
            self.corriendo = False
            if self._job:
                self.after_cancel(self._job)
                self._job = None
            self.btn_play.set_text("CONTINUAR")
            self.btn_play.set_colors(COLOR_WARNING, COLOR_WARNING_D)
            self.indicador.config(text="  EN PAUSA  ", bg=COLOR_PANEL2,
                                  fg=COLOR_TEXT_DIM)
            self._log("-- PAUSA --")
        else:
            self.corriendo = True
            self.btn_play.set_text("PAUSA")
            self.btn_play.set_colors(COLOR_DANGER, COLOR_DANGER_D)
            self.indicador.config(text="  EJECUTANDO  ", bg=COLOR_SUCCESS,
                                  fg="white")
            self._tick()

    def _reiniciar(self):
        self.corriendo = False
        if self._job:
            self.after_cancel(self._job)
            self._job = None
        Paciente._contador = 0
        self.rng = random.Random(2024)
        self.t = 0
        self.fila = []
        self.c.set(1)
        self.servidores = [None]
        self.restantes = [0]
        self.atendidos = self.muertos = self.rechazados = 0
        self.busy_time = 0
        self.w_sist = []
        self.w_cola = []
        self.area_n = self.area_q = 0.0
        self.hist_t          = []
        self.hist_L          = []
        self.hist_Lq         = []
        self.hist_rho        = []
        self.hist_atendidos  = []
        self.hist_muertos    = []
        self.hist_rechazados = []
        self.log_txt.delete("1.0", "end")
        self.btn_play.set_text("INICIAR")
        self.btn_play.set_colors(COLOR_SUCCESS, COLOR_SUCCESS_D)
        self.indicador.config(text="  EN PAUSA  ", bg=COLOR_PANEL2,
                              fg=COLOR_TEXT_DIM)
        self._log("Sistema reiniciado.")
        self._reconstruir_consultorios()
        self._dibujar()
        self._actualizar_grafica()

    def _caos(self):
        """Precarga la fila con 10 NARANJA y 3 ROJO (situacion catastrofica)."""
        for _ in range(10):
            self.fila.append(Paciente(2, self.t))
        for _ in range(3):
            self.fila.append(Paciente(1, self.t))
        self._log(">>> ESCENARIO CAOTICO: 10 NARANJA + 3 ROJO en la fila <<<")
        self._dibujar()

    # ------------------------------------------------------------------
    def _tick(self):
        """1 tick = 1 minuto simulado (1 segundo real)."""
        if not self.corriendo:
            return

        self.t += 1
        lam1, lam2 = self.lam1.get(), self.lam2.get()
        mu1, mu2 = self.mu1.get(), self.mu2.get()

        for i in range(self.c.get()):
            if self.servidores[i] is not None:
                self.busy_time += 1
                self.restantes[i] -= 1
                if self.restantes[i] <= 0:
                    p = self.servidores[i]
                    w_s = self.t - p.llegada
                    w_q = w_s - (p.restante_servicio_original if hasattr(p, "restante_servicio_original") else 0)
                    self.w_sist.append(w_s)
                    self.atendidos += 1
                    self.servidores[i] = None
                    self.restantes[i] = 0
                    self._log(f"[OK] Atendido P{p.id} (nivel {p.nivel_original}) "
                              f"en {w_s} min (Consultorio {i+1})")

        fallecidos = []
        for p in list(self.fila):
            p.espera += 1
            if p.nivel == 1:
                p.espera_rojo += 1
                if p.espera_rojo >= LIM_ROJO:
                    fallecidos.append(p)
            else:
                if p.espera >= LIM_NARANJA:
                    p.nivel = 1
                    p.espera_rojo = 0
                    self._log(f"[!] P{p.id}: NARANJA -> ROJO (espero {p.espera} min)")

        for p in fallecidos:
            self.fila.remove(p)
            self.muertos += 1
            self._log(f"[X] P{p.id} FALLECIO esperando ({p.espera} min en fila)")

        for nivel, lam in ((1, lam1), (2, lam2)):
            if self.rng.random() < lam / 60.0:
                p = Paciente(nivel, self.t)
                if len(self.fila) < MAX_FILA + 6:
                    self.fila.append(p)
                    self._log(f"--> Llega P{p.id} "
                              f"{'ROJO' if nivel == 1 else 'NARANJA'}")
                else:
                    self.rechazados += 1
                    self._log(f"--> P{p.id} rechazado (fila desbordada)")

        self._asignar(mu1, mu2)

        n_s = len(self.fila) + sum(1 for s in self.servidores if s is not None)
        n_q = len(self.fila)
        self.area_n += n_s
        self.area_q += n_q

        self.hist_t.append(self.t)
        self.hist_L.append(n_s)
        self.hist_Lq.append(n_q)
        self.hist_rho.append(self.busy_time / (self.t * self.c.get()) if self.t > 0 else 0)
        self.hist_atendidos.append(self.atendidos)
        self.hist_muertos.append(self.muertos)
        self.hist_rechazados.append(self.rechazados)

        self._dibujar()
        self._actualizar_grafica()
        self._job = self.after(TICK_MS, self._tick)

    # ------------------------------------------------------------------
    def _asignar(self, mu1, mu2):
        rojos_en_cola = any(p.nivel == 1 for p in self.fila)
        if rojos_en_cola:
            for i in range(self.c.get()):
                if self.servidores[i] is not None and self.servidores[i].nivel == 2:
                    pausado = self.servidores[i]
                    pausado.restante_servicio = self.restantes[i]
                    self.fila.append(pausado)
                    self._log(f"[!] PREEMPCION: P{pausado.id} (NARANJA) sale del "
                              f"consultorio {i+1}, le quedan {self.restantes[i]} min")
                    self.servidores[i] = None
                    self.restantes[i] = 0
                    break

        for i in range(self.c.get()):
            if self.servidores[i] is None and self.fila:
                rojos = [p for p in self.fila if p.nivel == 1]
                p = rojos[0] if rojos else self.fila[0]
                self.fila.remove(p)
                self.servidores[i] = p

                if p.restante_servicio is not None:
                    self.restantes[i] = p.restante_servicio
                    self._log(f"[>] Se REANUDA P{p.id} en el consultorio {i+1} "
                              f"({self.restantes[i]} min restantes)")
                else:
                    mu = mu1 if p.nivel_original == 1 else mu2
                    s = self.rng.expovariate(max(mu, 1e-6) / 60.0)
                    self.restantes[i] = max(1, int(round(s)))
                    p.restante_servicio_original = self.restantes[i]
                    self._log(f"[>] Entra P{p.id} "
                              f"{'ROJO' if p.nivel == 1 else 'NARANJA'} "
                              f"(servicio {self.restantes[i]} min) (Consultorio {i+1})")

    # ------------------------------------------------------------------
    # Color del paciente: NARANJA -> ROJO -> NEGRO (ultimos 2 min)
    # ------------------------------------------------------------------
    def _color_pac(self, p):
        if p.nivel == 1:
            rem = LIM_ROJO - p.espera_rojo
            if rem <= 2:
                return COLOR_NEGRO
            ratio = min(1.0, p.espera_rojo / LIM_ROJO)
            return interpolar_color(COLOR_ROJO, COLOR_ROJO_DEEP, ratio * 0.85)
        else:
            rem = LIM_NARANJA - p.espera
            if rem <= 2:
                return COLOR_NEGRO
            ratio = min(1.0, p.espera / LIM_NARANJA)
            return interpolar_color(COLOR_NARANJA, COLOR_NARANJA_D, ratio * 0.85)

    def _texto_pac(self, p):
        if p.nivel == 1:
            return f"R{p.id}\n{max(0, LIM_ROJO - p.espera_rojo)}m"
        return f"N{p.id}\n{max(0, LIM_NARANJA - p.espera)}m"

    def _dibujar(self):
        # --- fila ---------------------------------------------------------
        for i, (frame, lbl, bar_fill, bar_track, death_line) in enumerate(self.slots):
            if i < len(self.fila):
                p = self.fila[i]
                color = self._color_pac(p)
                txt = self._texto_pac(p)

                # Tiempo restante real para mostrar umbral
                if p.nivel == 1:
                    ratio_elapsed = min(1.0, p.espera_rojo / LIM_ROJO)
                    rem = LIM_ROJO - p.espera_rojo
                else:
                    ratio_elapsed = min(1.0, p.espera / LIM_NARANJA)
                    rem = LIM_NARANJA - p.espera

                lbl.config(text=txt, bg=color, fg="white")
                frame.config(bg=color,
                             highlightbackground=COLOR_DANGER if rem <= 2 else COLOR_BORDER)

                # Barra de progreso hacia la linea de muerte
                if ratio_elapsed < 0.4:
                    bcol = COLOR_SUCCESS
                elif ratio_elapsed < 0.7:
                    bcol = COLOR_GOLD
                elif ratio_elapsed < 0.9:
                    bcol = COLOR_WARNING
                else:
                    bcol = COLOR_DANGER
                bar_fill.config(bg=bcol)
                bar_fill.place(x=0, y=0, relwidth=ratio_elapsed, relheight=1.0)
            else:
                lbl.config(text="", bg=COLOR_LIBRE)
                frame.config(bg=COLOR_LIBRE, highlightbackground=COLOR_BORDER)
                bar_fill.place(relwidth=0.0)

        if len(self.fila) > MAX_FILA:
            self.slots[-1][1].config(
                text=f"+{len(self.fila)-MAX_FILA+1}\n...",
                bg=COLOR_NEGRO, fg="white")

        # --- consultorios ---------------------------------------------------
        for i in range(self.c.get()):
            if self.servidores[i] is not None:
                p = self.servidores[i]
                color = COLOR_ROJO if p.nivel == 1 else COLOR_NARANJA
                txt = (f"ATENDIENDO\nP{p.id} "
                       f"{'R' if p.nivel == 1 else 'N'}\nquedan {self.restantes[i]} min")
                self.cons_lbls[i].config(image="", text=txt, bg=color, fg="white")
                self.cons_frames[i].config(bg=color)
            else:
                self.cons_lbls[i].config(image="", text=f"CONSULTORIO {i+1}\nlibre",
                                     bg=COLOR_PANEL2, fg=COLOR_TEXT_DIM)
                self.cons_frames[i].config(bg=COLOR_PANEL2,
                                       highlightbackground=COLOR_BORDER_L)

        # --- marcador -------------------------------------------------------
        rho_emp = self.busy_time / (self.t * self.c.get()) if self.t > 0 else 0.0
        n_s = len(self.fila) + sum(1 for s in self.servidores if s is not None)

        self._set_stat("t",         f"{self.t} min",     COLOR_ACCENT)
        self._set_stat("sistema",   str(n_s),            COLOR_ACCENT3)
        self._set_stat("fila",      str(len(self.fila)), COLOR_WARNING)
        self._set_stat("atendidos", str(self.atendidos), COLOR_SUCCESS)
        self._set_stat("muertes",   str(self.muertos),   COLOR_DANGER)
        self._set_stat("rechazados",str(self.rechazados),COLOR_ACCENT2)
        self._set_stat("rho",       f"{rho_emp:.2f}",    COLOR_GOLD)

    def _set_stat(self, key, val, color):
        lbl = self.stat_cells[key]
        if lbl.cget("text") != val:
            lbl.config(text=val)
            bright = interpolar_color(color, "#FFFFFF", 0.55)
            lbl.config(fg=bright)
            lbl.after(200, lambda: lbl.config(fg=color))

    # ------------------------------------------------------------------
    def _cambiar_metrica(self, key):
        self.metrica_actual = key
        self._actualizar_grafica()

    def _actualizar_grafica(self):
        self.ax.clear()
        self.ax.set_facecolor(COLOR_PANEL)

        for spine in self.ax.spines.values():
            spine.set_color(COLOR_BORDER)
        self.ax.tick_params(colors=COLOR_TEXT_DIM, labelsize=8)

        if not self.hist_t:
            self.ax.text(0.5, 0.5, "T = 0 min  (sin datos)",
                         transform=self.ax.transAxes, ha="center", va="center",
                         color=COLOR_TEXT_DIM, fontsize=12)
            self.ax.set_xlabel("Tiempo (min)", fontsize=9, color=COLOR_TEXT_DIM)
            self.ax.grid(True, alpha=0.18, color=COLOR_BORDER)
            self.fig.tight_layout(pad=1.2)
            self.canvas.draw()
            return

        k = self.metrica_actual
        if k == "L":
            self.ax.plot(self.hist_t, self.hist_L, color=COLOR_DANGER, linewidth=1.9)
            self.ax.fill_between(self.hist_t, self.hist_L, color=COLOR_DANGER, alpha=0.18)
            self.ax.set_ylabel("Pacientes en sistema (L)", fontsize=9, color=COLOR_TEXT_DIM)
            self.ax.set_title(f"L en sistema   (T = {self.t} min)",
                              fontsize=11, color=COLOR_TEXT)
            self.ax.set_ylim(bottom=0)
        elif k == "Lq":
            self.ax.plot(self.hist_t, self.hist_Lq, color=COLOR_WARNING, linewidth=1.9)
            self.ax.fill_between(self.hist_t, self.hist_Lq, color=COLOR_WARNING, alpha=0.18)
            self.ax.set_ylabel("Pacientes en cola (Lq)", fontsize=9, color=COLOR_TEXT_DIM)
            self.ax.set_title(f"Lq en cola   (T = {self.t} min)",
                              fontsize=11, color=COLOR_TEXT)
            self.ax.set_ylim(bottom=0)
        elif k == "rho":
            self.ax.plot(self.hist_t, self.hist_rho, color=COLOR_ACCENT3, linewidth=1.9)
            self.ax.fill_between(self.hist_t, self.hist_rho, color=COLOR_ACCENT3, alpha=0.18)
            self.ax.set_ylabel("Utilizacion (rho)", fontsize=9, color=COLOR_TEXT_DIM)
            self.ax.set_title(f"Utilizacion empirica   (T = {self.t} min)",
                              fontsize=11, color=COLOR_TEXT)
            self.ax.set_ylim(0, 1.05)
        elif k == "eventos":
            self.ax.plot(self.hist_t, self.hist_atendidos, color=COLOR_SUCCESS,
                         linewidth=1.9, label="Atendidos")
            self.ax.plot(self.hist_t, self.hist_muertos, color=COLOR_DANGER,
                         linewidth=1.9, label="Muertos")
            self.ax.plot(self.hist_t, self.hist_rechazados, color=COLOR_ACCENT2,
                         linewidth=1.9, label="Rechazados")
            leg = self.ax.legend(loc="upper left", fontsize=9, framealpha=0.0)
            for text in leg.get_texts():
                text.set_color(COLOR_TEXT)
            self.ax.set_ylabel("Conteo acumulado", fontsize=9, color=COLOR_TEXT_DIM)
            self.ax.set_title(f"Eventos acumulados   (T = {self.t} min)",
                              fontsize=11, color=COLOR_TEXT)
            self.ax.set_ylim(bottom=0)

        self.ax.set_xlabel("Tiempo (min)", fontsize=9, color=COLOR_TEXT_DIM)
        self.ax.grid(True, alpha=0.18, color=COLOR_BORDER)
        self.fig.patch.set_facecolor(COLOR_PANEL)
        self.fig.tight_layout(pad=1.2)
        self.canvas.draw()

    # ------------------------------------------------------------------
    def _guardar(self):
        if self.t == 0:
            messagebox.showinfo("Sin datos", "Primero corre la simulacion.")
            return
        L = self.area_n / self.t if self.t else 0
        Lq = self.area_q / self.t if self.t else 0
        W = sum(self.w_sist) / len(self.w_sist) if self.w_sist else 0
        Wq = sum(self.w_cola) / len(self.w_cola) if self.w_cola else 0
        datos = {
            "t": self.t, "atendidos": self.atendidos, "muertos": self.muertos,
            "rechazados": self.rechazados, "L": L, "Lq": Lq,
            "W": W, "Wq": Wq,
            "rho": self.busy_time / (self.t * self.c.get()) if self.t else 0,
            "lam1": self.lam1.get(), "lam2": self.lam2.get(),
            "mu1": self.mu1.get(), "mu2": self.mu2.get(),
        }
        if guardar_juego_excel(self.ruta_excel, datos):
            messagebox.showinfo("Listo", f"Resultados guardados en '{self.ruta_excel}' (hoja Juego).")


# =============================================================================
# SECCION 5 - MAIN
# =============================================================================
def main():
    RUTA_XLSX = "PIA_Colas_IMSS.xlsx"

    L1, L2 = 1.0, 2.0        # control   (pac/h)
    M1, M2 = 12.0, 4.0       # servicio  (pac/h)
    L1P, L2P = 2.0, 3.0      # pico      (pac/h)

    crear_excel(RUTA_XLSX, L1, L2, M1, M2, L1P, L2P, c=1)

    teo_ctrl = metricas_teoricas(L1, L2, M1, M2, c=1)
    teo_pico = metricas_teoricas(L1P, L2P, M1, M2, c=1)
    
    print("\nSimulando... espera un momento.")
    sim_ctrl = simular_des(L1, L2, M1, M2, T=20000.0, semilla=7, c=1)
    sim_pico = simular_des(L1P, L2P, M1, M2, T=20000.0, semilla=13, c=1)
    llenar_comparacion(RUTA_XLSX, teo_ctrl, teo_pico, sim_ctrl, sim_pico)

    print("\nAbriendo la ventana interactiva...\n")
    app = JuegoTriage(RUTA_XLSX)
    app.mainloop()


if __name__ == "__main__":
    main()