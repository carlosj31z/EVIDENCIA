#!/usr/bin/env python3
"""
Genera la carga de Supabase y el reporte de pendientes DOC (P1 y P2) a partir del
"REGISTRO DE CONTROLES DE CAMBIO P1-P2" (.xlsx).

Alcance (lo que baja los pendientes DOC de "INDICADORES REG CC - ACC CC"):
  - Hoja ACCIONES CC, columna "SIN ESPACIOS" = DOC
  - STATUS DE ACCIONES = ABIERTO VENCIDO o ABIERTO EN PLAZO
  - PLANTA EN GESTION = P1 o P2
  - Todas las acciones DOC abiertas; tipo_doc las clasifica según la descripción en
    Listas de materiales (LM / LMat / lista de acondicionado), Hojas de ruta (HR / receta SAP),
    Versiones de fabricación (VF / VFab), RMD (registro de manufactura) u Otro.
  - Se cruza con la hoja REGISTRO CC por código de CC para traer la sección donde aplica
    el cambio y el estado del CC.

Uso:
  python3 scripts/generar_doc_pendientes.py <excel.xlsx> [carpeta_salida]

Salida (carpeta "datos/" por defecto, ignorada por git porque contiene información interna):
  - levantar_bd.sql             esquema (supabase/setup.sql) + carga de las acciones, para pegar
                                una sola vez en Supabase → SQL Editor
  - DOC_pendientes_P1_P2.xlsx   reporte: resumen frente al indicador y lista de acciones
"""
import datetime as dt
import os
import re
import sys
import unicodedata
from collections import Counter

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ABIERTOS = ("ABIERTO VENCIDO", "ABIERTO EN PLAZO")

# Patrones sobre la descripción normalizada (mayúsculas, sin tildes, espacios simples)
CATS = {
    "LM": r"LISTA[S]? DE (MATERIAL|ACONDICIONADO|ENVASE|FABRICACION)|\bLMAT|\bLMS?\b|\bBOM\b",
    "HR": r"HOJA[S]? DE RUTA|\bHRS?\b|\bRECETA",
    "VF": r"VERSION(ES)? DE (FABRICACION|PRODUCCION)|\bVFAB|\bVFS?\b",
    "RMD": r"REGISTRO[S]? (MAESTRO[S]? )?DE MANUFACTURA|\bRMDS?\b|BATCH RECORD",
}
NOMBRE_CAT = {"LM": "Lista de materiales", "HR": "Hoja de ruta", "VF": "Versión de fabricación", "RMD": "RMD",
              "Otro": "Otro (planos, SMF, códigos, TCME, etc.)"}

# Columnas (0-based) de cada hoja, según la fila de encabezados del Excel
A_PLANTA, A_PGEST, A_COD, A_NUM, A_DESC, A_RESP, A_AREA, A_SINESP = 1, 2, 3, 4, 5, 6, 7, 8
A_FECHA, A_NUEVA, A_EJEC, A_VIG, A_STATUS, A_CIERRE, A_ESTATUS, A_ANALISTA, A_OBS = 9, 10, 11, 12, 13, 14, 15, 16, 17
R_PLANTA, R_PGEST, R_SECCION, R_COD, R_DESC, R_PRIORIDAD, R_ESTADO = 3, 5, 6, 7, 16, 18, 36


def norm(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().upper()


def clean(s):
    """Texto tal cual, sin espacios sobrantes (conserva saltos de línea internos)."""
    if s is None:
        return ""
    lines = [re.sub(r"[ \t ]+", " ", ln).strip() for ln in str(s).replace("\r", "").split("\n")]
    return "\n".join(ln for ln in lines if ln)


def code_key(c):
    return norm(c)


def code_base(c):
    m = re.search(r"(\d{2})\s*-\s*(\d{3})\s*-?\s*CC", norm(c))
    return f"{m.group(1)}-{m.group(2)}-CC" if m else None


def cats_of(desc):
    t = norm(desc)
    return [k for k, p in CATS.items() if re.search(p, t)]


def as_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return None


def fmt(d):
    return d.strftime("%d/%m/%Y") if d else ""


def load(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    for need in ("ACCIONES CC", "REGISTRO CC"):
        if need not in wb.sheetnames:
            sys.exit(f"No se encontró la hoja '{need}' en {path}")
    acc = [r for r in wb["ACCIONES CC"].iter_rows(min_row=4, values_only=True) if len(r) > A_OBS and r[A_COD]]
    reg = [r for r in wb["REGISTRO CC"].iter_rows(min_row=5, values_only=True) if len(r) > R_ESTADO and r[R_COD]]
    return acc, reg


def build(acc, reg):
    by_key, by_base = {}, {}
    for r in reg:
        by_key.setdefault(code_key(r[R_COD]), r)
    # Código base (NN-NNN-CC): se prefiere la fila del CC original sobre la de una adenda
    for r in sorted(reg, key=lambda r: "ADENDA" in norm(r[R_COD])):
        b = code_base(r[R_COD])
        if b:
            by_base.setdefault(b, r)

    en_alcance, fuera = [], []
    for r in acc:
        if str(r[A_SINESP] or "").strip() != "DOC":
            continue
        status = str(r[A_STATUS] or "").strip()
        pg = str(r[A_PGEST] or "").strip()
        if status not in ABIERTOS or pg not in ("P1", "P2"):
            continue
        rg = by_key.get(code_key(r[A_COD])) or by_base.get(code_base(r[A_COD]))
        fecha, nueva = as_date(r[A_FECHA]), as_date(r[A_NUEVA])
        cats = cats_of(r[A_DESC])
        num = r[A_NUM]
        num = str(int(num)) if isinstance(num, (int, float)) else clean(num)
        item = {
            "codigo_cc": re.sub(r"\s+", " ", str(r[A_COD])).strip(),
            "num_accion": num,
            "descripcion": clean(r[A_DESC]),
            "responsable": clean(r[A_RESP]),
            "area": clean(r[A_AREA]) or "DOC",
            "fecha": nueva or fecha,                 # fecha vigente: la reprogramada si existe
            "fecha_original": fecha,
            "nueva_fecha": nueva,
            "status_acciones": status,
            "status": clean(rg[R_ESTADO]) if rg else "",   # estado del CC en REGISTRO CC
            "comentario": clean(r[A_OBS]),
            "tipo_doc": " + ".join(cats) or "Otro",
            "analista": clean(r[A_ANALISTA]),
            "planta": 1 if pg == "P1" else 2,
            "planta_gestion": pg,
            "planta_origen": clean(r[A_PLANTA]),
            "seccion": "DOC",                         # sección del formato FASC-205: siempre DOC
            "seccion_cc": clean(rg[R_SECCION]) if rg else "",   # sección donde aplica el cambio (REGISTRO CC)
            "prioridad": clean(rg[R_PRIORIDAD]) if rg else "",
            "cc_encontrado": bool(rg),
        }
        en_alcance.append(item)   # todas las DOC abiertas; tipo_doc solo clasifica

    # (código, acción) es la clave única de cc_acciones: si se repite, se conserva la primera fila
    seen, uniq, dups = set(), [], []
    for it in en_alcance:
        k = (it["codigo_cc"], it["num_accion"])
        (dups if k in seen else uniq).append(it)
        seen.add(k)
    return uniq, fuera, dups


def sql_str(v):
    if v is None or v == "":
        return "null"
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, int):
        return str(v)
    if isinstance(v, dt.date):
        return f"'{v.isoformat()}'"
    return "'" + str(v).replace("'", "''") + "'"


SEED_COLS = ["codigo_cc", "num_accion", "descripcion", "responsable", "area", "fecha", "status_acciones",
             "status", "comentario", "tipo_doc", "analista", "planta", "seccion"]


def comentario_sql(it):
    partes = [it["comentario"]] if it["comentario"] else []
    if it["nueva_fecha"] and it["fecha_original"]:
        partes.append(f"Fecha original {fmt(it['fecha_original'])}, reprogramada al {fmt(it['nueva_fecha'])}")
    return " · ".join(partes)


def write_sql(items, setup_sql, out):
    lines = [setup_sql.rstrip(), "",
             "-- =============================================================",
             f"--  Carga: todas las acciones DOC abiertas (vencidas y en plazo) de P1 y P2 — {len(items)} filas",
             f"--  Generado el {dt.date.today().isoformat()} con scripts/generar_doc_pendientes.py",
             "--  Se puede volver a ejecutar: actualiza los datos del Excel sin tocar imágenes ni lo editado",
             "--  en la app (anexo, texto, evidencia cargada).",
             "-- =============================================================", ""]
    rows = []
    for it in items:
        vals = dict(it, comentario=comentario_sql(it))
        rows.append("(" + ", ".join(sql_str(vals[c]) for c in SEED_COLS) + ", true)")
    lines.append(f"insert into public.cc_acciones ({', '.join(SEED_COLS)}, activo) values")
    lines.append(",\n".join(rows))
    upd = [c for c in SEED_COLS if c not in ("codigo_cc", "num_accion")] + ["activo"]
    lines.append("on conflict (codigo_cc, num_accion) do update set\n  "
                 + ",\n  ".join(f"{c} = excluded.{c}" for c in upd)
                 + ",\n  updated_at = now();")
    lines += ["", "-- Verificación",
              "select tipo_doc, status_acciones, planta, count(*) from public.cc_acciones",
              "where activo group by 1,2,3 order by 3,2,1;", ""]
    with open(out, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


HEAD = PatternFill("solid", fgColor="1F3864")
VENC = PatternFill("solid", fgColor="F8CBAD")
PLAZO = PatternFill("solid", fgColor="FFE699")


def sheet_table(ws, headers, rows, widths):
    ws.append(headers)
    for c in ws[ws.max_row]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HEAD
        c.alignment = Alignment(vertical="center", wrap_text=True)
    first = ws.max_row
    for r in rows:
        ws.append(r)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = ws.cell(row=first + 1, column=1)
    ws.auto_filter.ref = f"A{first}:{get_column_letter(len(headers))}{ws.max_row}"
    for row in ws.iter_rows(min_row=first + 1, max_row=ws.max_row):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if isinstance(c.value, dt.date):
                c.number_format = "DD/MM/YYYY"


def write_report(items, fuera, dups, src, out):
    hoy = dt.date.today()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Resumen"
    ws.append(["PENDIENTES DOC ABIERTOS (VENCIDOS Y EN PLAZO) — P1 y P2"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([f"Fuente: {os.path.basename(src)} · hojas ACCIONES CC y REGISTRO CC · generado {fmt(hoy)}"])
    ws.append([])

    total_doc = Counter((it["planta_gestion"], it["status_acciones"]) for it in items + fuera)
    alc = Counter((it["planta_gestion"], it["status_acciones"]) for it in items)
    ws.append(["Planta", "Status", "DOC abiertas (indicador)", "Cargadas en la app", "No cargadas", "% cubierto"])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True, color="FFFFFF"); c.fill = HEAD
    for pg in ("P1", "P2"):
        for st in ABIERTOS:
            t, a = total_doc[(pg, st)], alc[(pg, st)]
            ws.append([pg, st, t, a, t - a, a / t if t else 0])
            ws.cell(ws.max_row, 6).number_format = "0%"
    t, a = sum(total_doc.values()), sum(alc.values())
    ws.append(["TOTAL", "", t, a, t - a, a / t if t else 0])
    ws.cell(ws.max_row, 6).number_format = "0%"
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    ws.append([])

    ws.append(["Tipo de documento", "P1 vencido", "P1 en plazo", "P2 vencido", "P2 en plazo", "Total"])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True, color="FFFFFF"); c.fill = HEAD
    for k in [*CATS, "Otro"]:
        sub = [it for it in items if k in it["tipo_doc"].split(" + ")]
        cc = Counter((it["planta_gestion"], it["status_acciones"]) for it in sub)
        ws.append([NOMBRE_CAT[k], cc[("P1", ABIERTOS[0])], cc[("P1", ABIERTOS[1])],
                   cc[("P2", ABIERTOS[0])], cc[("P2", ABIERTOS[1])], len(sub)])
    ws.append(["(una acción puede tocar varios tipos, p. ej. «LM + VF»: por eso la suma supera el total)"])
    ws.append([])

    ws.append(["Responsable", "Vencidas", "En plazo", "Total"])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True, color="FFFFFF"); c.fill = HEAD
    rc = Counter()
    for it in items:
        rc[(it["responsable"] or "(sin responsable)", it["status_acciones"])] += 1
    for resp in sorted({k[0] for k in rc}, key=lambda x: -(rc[(x, ABIERTOS[0])] + rc[(x, ABIERTOS[1])])):
        v, p = rc[(resp, ABIERTOS[0])], rc[(resp, ABIERTOS[1])]
        ws.append([resp.replace("\n", " / "), v, p, v + p])
    ws.append([])
    notas = [
        "Criterio: ACCIONES CC con «SIN ESPACIOS» = DOC, STATUS DE ACCIONES abierto (vencido o en plazo) y PLANTA EN GESTIÓN P1/P2.",
        "Tipo según la descripción: LM (lista de materiales, LMat, lista de acondicionado), HR (hoja de ruta o receta SAP), VF (versión de fabricación, VFab), RMD (registro de manufactura); el resto, Otro.",
        "La sección del formato FASC-205 es siempre DOC. La sección donde aplica el cambio y el estado del CC se toman de REGISTRO CC (cruce por código del CC; las adendas se cruzan con su código base si no tienen fila propia).",
        "El status vencido/en plazo es el que trae el Excel (calculado al guardarlo).",
    ]
    if dups:
        notas.append(f"{len(dups)} fila(s) repetidas (mismo código y nº de acción) se cargaron una sola vez: "
                     + ", ".join(f"{d['codigo_cc']} #{d['num_accion']}" for d in dups))
    sin_cc = [it for it in items if not it["cc_encontrado"]]
    if sin_cc:
        notas.append(f"{len(sin_cc)} acción(es) sin código coincidente en REGISTRO CC (sin sección precargada): "
                     + ", ".join(sorted({it['codigo_cc'] for it in sin_cc})))
    for n_ in notas:
        ws.append([n_])
    ws.column_dimensions["A"].width = 34
    for col in "BCDEF":
        ws.column_dimensions[col].width = 20

    def rows_of(lst):
        out = []
        for it in sorted(lst, key=lambda x: (x["planta_gestion"], x["status_acciones"] != ABIERTOS[0], x["fecha"] or dt.date.max)):
            dias = (hoy - it["fecha"]).days if it["fecha"] else None
            out.append([it["planta_gestion"], it["status_acciones"], it["tipo_doc"], it["codigo_cc"], it["num_accion"],
                        it["descripcion"], it["responsable"], it["analista"], it["fecha_original"], it["nueva_fecha"],
                        dias if dias and dias > 0 else None, it["seccion_cc"], it["status"], it["prioridad"], it["comentario"]])
        return out

    hdr = ["Planta", "Status", "Tipo doc.", "Código CC", "N° acción", "Descripción de la acción", "Responsable",
           "Analista", "Fecha", "Nueva fecha", "Días de atraso", "Sección del CC (REG CC)", "Estado CC", "Prioridad", "Observación"]
    wid = [7, 17, 13, 20, 8, 70, 18, 14, 11, 11, 9, 14, 13, 10, 40]
    ws2 = wb.create_sheet("Acciones DOC abiertas")
    sheet_table(ws2, hdr, rows_of(items), wid)
    for row in ws2.iter_rows(min_row=2, max_row=ws2.max_row):
        row[1].fill = VENC if row[1].value == ABIERTOS[0] else PLAZO

    if not fuera:
        wb.save(out)
        return
    ws3 = wb.create_sheet("Otras DOC abiertas")
    ws3.append(["Acciones DOC abiertas que NO son LM / HR / VF / RMD (planos, SMF, códigos de material, tablas TCME, etc.). No se cargaron en la app."])
    ws3["A1"].font = Font(italic=True)
    sheet_table(ws3, hdr, rows_of(fuera), wid)
    wb.save(out)


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    src = sys.argv[1]
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    out_dir = sys.argv[2] if len(sys.argv) > 2 else os.path.join(root, "datos")
    os.makedirs(out_dir, exist_ok=True)
    acc, reg = load(src)
    items, fuera, dups = build(acc, reg)
    with open(os.path.join(root, "supabase", "setup.sql"), encoding="utf-8") as f:
        setup_sql = f.read()
    write_sql(items, setup_sql, os.path.join(out_dir, "levantar_bd.sql"))
    write_report(items, fuera, dups, src, os.path.join(out_dir, "DOC_pendientes_P1_P2.xlsx"))
    c = Counter((it["planta_gestion"], it["status_acciones"]) for it in items)
    print(f"En alcance: {len(items)}  {dict(c)}")
    print(f"DOC abiertas fuera de alcance: {len(fuera)} · repetidas: {len(dups)} · "
          f"sin CC en REGISTRO: {sum(not it['cc_encontrado'] for it in items)}")
    print(f"Salida en: {out_dir}")


if __name__ == "__main__":
    main()
