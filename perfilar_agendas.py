"""
Perfilador de planillas de agenda ambulatoria (HGGB) - v0.1

Lee un libro Excel con una hoja por profesional (formato "AGENDA PROFESIONAL
ATENCION AMBULATORIA-SINETSUR"), lo convierte a una tabla larga de bloques y
aplica chequeos de calidad de datos. Cada hallazgo queda trazado a una
dimension de calidad y, cuando existe, a la regla del catalogo de criterios
de agendamiento (A01, A03, A05, A11, A14, A17...).

Uso:
    python perfilar_agendas.py AGENDAS.xlsx CARPETA_SALIDA

Salidas (en CARPETA_SALIDA):
    bloques.csv     una fila por bloque horario (profesional, dia, actividad,
                    tipo, desde, hasta, cupos por categoria)
    cupos.csv       una fila por celda de cupo con valor (formato largo)
    profesionales.csv  metadatos del encabezado de cada hoja
    hallazgos.csv   una fila por hallazgo (hoja, celda, codigo, dimension,
                    severidad, detalle, regla del catalogo)
    resumen.json    conteos agregados
"""
import csv
import datetime as dt
import json
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl

# Columnas de cupos (fila de encabezado de dos niveles en la planilla)
CUPO_COLS = {
    6: "NUEVO_COMGES", 7: "NUEVO_PRIORIZADO", 8: "NUEVO_PREFERENTE",
    9: "CONTROL", 10: "URGENCIA", 11: "RECETA", 12: "CONTROL_ALTA",
    13: "NUEVO_GES", 14: "CONTROL_GES",
}
DIAS = ["LUNES", "MARTES", "MIERCOLES", "JUEVES", "VIERNES"]
# A14 (catalogo): boxes L-J 8:00-17:00, V 8:00-16:00
HORARIO_BOX = {d: (8 * 60, 17 * 60) for d in DIAS[:4]} | {"VIERNES": (8 * 60, 16 * 60)}

# Dimension de cada codigo de hallazgo y regla del catalogo que lo respalda
CODIGOS = {
    # codigo: (dimension, severidad, descripcion corta, regla catalogo)
    "E01": ("Estructura", "media", "Fila de encabezado de la tabla desplazada", ""),
    "E02": ("Estructura", "baja", "Nombre de hoja con espacios", ""),
    "E03": ("Completitud", "media", "Encabezado de columna vacio", ""),
    "H01": ("Completitud", "baja", "RUT vacio (esperado en datos anonimizados)", ""),
    "H02": ("Validez", "alta", "Horas contratadas no numericas", "A01"),
    "H03": ("Validez", "media", "Horas con formato no estandar (sin unidad o con cero inicial)", "A01"),
    "H04": ("Consistencia", "media", "Etiqueta de especialidad distinta al formato", ""),
    "H05": ("Validez", "media", "Campo PROFESION con una especialidad", ""),
    "H06": ("Actualidad", "media", "Nota de encabezado con fecha anterior al periodo", "A07"),
    "H07": ("Consistencia", "media", "Nota libre en el encabezado", ""),
    "B01": ("Formato", "baja", "Hora escrita como texto (otras son hora de Excel)", ""),
    "B02": ("Validez", "alta", "Bloque mayor a 1 hora", "A05"),
    "B03": ("Validez", "baja", "Bloque menor a 1 hora", "A05"),
    "B04": ("Validez", "alta", "Hora de termino no posterior al inicio", ""),
    "B05": ("Consistencia", "alta", "Bloques que se solapan el mismo dia", "A11"),
    "B06": ("Validez", "media", "Bloque fuera del horario de boxes", "A14"),
    "B07": ("Completitud", "media", "Bloque sin cupos", "A03"),
    "B08": ("Formato", "media", "Cupo con marca de cuaderno mezclada con la cantidad", "A17"),
    "B09": ("Formato", "alta", "Cupo no interpretable", ""),
    "B10": ("Exactitud", "media", "Cupos por hora sobre el rendimiento de referencia", "A03"),
    "B11": ("Completitud", "media", "Bloque sin TIPO", "A13"),
    "B12": ("Completitud", "alta", "Bloque sin hora de inicio o termino", ""),
    "C01": ("Consistencia", "media", "Variantes de escritura de una misma actividad", "A08"),
    "C02": ("Consistencia", "media", "Misma actividad con TIPO distinto", "A13"),
    "T01": ("Consistencia", "alta", "Horas de bloques distintas a horas ambulatorias declaradas", "A01, A19"),
    "T02": ("Validez", "alta", "Horas ambulatorias mayores que horas contratadas", "A01"),
    "AU1": ("Formato", "media", "Ausencias programadas en texto libre", "A18, E01"),
    "AU2": ("Consistencia", "media", "Instruccion mezclada en la columna de ausencias", "A20"),
}
RENDIMIENTO_MAX_MEDICO = 4  # A03: consulta nueva 1-4/h, control 2-4/h (medicos)


def norm(s):
    s = unicodedata.normalize("NFD", str(s).upper().strip())
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s)


def clave_actividad(s):
    """Clave para agrupar variantes: sin tildes, sin plural final, sin prefijo POLI."""
    s = norm(s)
    s = re.sub(r"[^A-Z0-9 ]", " ", s)
    palabras = [p for p in s.split() if p not in {"POLI", "C", "Y", "DE"}]
    palabras = [p[:-1] if len(p) > 4 and p.endswith("S") else p for p in palabras]
    palabras = [{"PLASTICA": "PLASTIC", "CIR": "CIRUGIA"}.get(p, p) for p in palabras]
    return " ".join(palabras)


def a_minutos(v):
    if v is None:
        return None, None
    if isinstance(v, dt.time):
        return v.hour * 60 + v.minute, "hora"
    if isinstance(v, dt.datetime):
        return v.hour * 60 + v.minute, "hora"
    m = re.fullmatch(r"\s*(\d{1,2})[:.](\d{2})\s*", str(v))
    if m:
        return int(m.group(1)) * 60 + int(m.group(2)), "texto"
    return None, "otro"


def fmt(m):
    return f"{m // 60:02d}:{m % 60:02d}" if m is not None else ""


def leer_cupo(v):
    """Devuelve (cantidad, marca_cuaderno, ok)."""
    if v is None:
        return None, False, True
    if isinstance(v, (int, float)):
        return float(v), False, True
    s = str(v).strip()
    m = re.fullmatch(r"(\d+(?:[.,]\d+)?)\s*(\((C|CUADERNO)\))?", s, re.I)
    if m:
        return float(m.group(1).replace(",", ".")), bool(m.group(2)), True
    return None, False, False


def numero_horas(texto):
    """Extrae horas de 'HORAS CONTRATADAS: 26,5 HORAS'. Devuelve (valor, estandar)."""
    t = texto.split(":", 1)[-1].strip()
    m = re.fullmatch(r"(\d+(?:[.,]\d+)?)\s*(HORAS)?", t, re.I)
    if m:
        estandar = bool(m.group(2)) and not re.match(r"0\d", t)
        return float(m.group(1).replace(",", ".")), estandar
    return None, False


MESES = {"ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4, "MAYO": 5, "JUNIO": 6, "JULIO": 7,
         "AGOSTO": 8, "SEPTIEMBRE": 9, "OCTUBRE": 10, "NOVIEMBRE": 11, "DICIEMBRE": 12}


def perfilar(ruta_xlsx, salida):
    salida = Path(salida)
    salida.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.load_workbook(ruta_xlsx)
    hallazgos, bloques, cupos, profesionales = [], [], [], []
    tipos_por_act = defaultdict(set)
    nombres_por_clave = defaultdict(Counter)

    def H(hoja, celda, codigo, detalle):
        dim, sev, desc, regla = CODIGOS[codigo]
        hallazgos.append(dict(hoja=hoja.strip(), celda=celda, codigo=codigo, dimension=dim,
                              severidad=sev, hallazgo=desc, detalle=detalle, regla_catalogo=regla))

    for ws in wb.worksheets:
        hoja = ws.title
        if hoja != hoja.strip():
            H(hoja, "", "E02", f"Nombre de hoja '{hoja}'")
        hr = next((r for r in range(1, 20) if norm(ws.cell(r, 1).value or "") == "DIA"), None)
        if hr is None:
            H(hoja, "", "E01", "No se encontro la fila 'DIA'")
            continue
        if hr != 9:
            H(hoja, f"A{hr}", "E01", f"La tabla empieza en la fila {hr} (la mayoria en la 9)")
        for c, esperado in [(3, "TIPO"), (2, "ACTIVIDAD AGENDABLE")]:
            if not ws.cell(hr, c).value:
                H(hoja, f"{openpyxl.utils.get_column_letter(c)}{hr}", "E03", f"Falta el encabezado '{esperado}'")

        # Encabezado de la hoja
        meta = {"hoja": hoja.strip()}
        notas = []
        for r in range(3, hr):
            for c in range(1, 16):
                v = ws.cell(r, c).value
                if v is None:
                    continue
                s = str(v).strip()
                u = norm(s)
                cel = f"{openpyxl.utils.get_column_letter(c)}{r}"
                if u.startswith("NOMBRE PROFESIONAL"):
                    meta["profesional"] = s.split(":", 1)[1].strip()
                elif u.startswith("RUT"):
                    meta["rut"] = s.split(":", 1)[1].strip()
                    if not meta["rut"]:
                        H(hoja, cel, "H01", "RUT en blanco")
                elif u.startswith("HORAS CONTRATADAS"):
                    val, est = numero_horas(s)
                    meta["horas_contratadas_texto"] = s.split(":", 1)[1].strip()
                    meta["horas_contratadas"] = val
                    if val is None:
                        H(hoja, cel, "H02", f"'{meta['horas_contratadas_texto']}'")
                    elif not est:
                        H(hoja, cel, "H03", f"'{meta['horas_contratadas_texto']}' (sin unidad o con cero inicial)")
                elif u.startswith("HORAS DE ATENCION AMBULATORIA"):
                    val, est = numero_horas(s)
                    meta["horas_amb_texto"] = s.split(":", 1)[1].strip()
                    meta["horas_amb_declaradas"] = val
                    if val is None:
                        H(hoja, cel, "H02", f"'{meta['horas_amb_texto']}'")
                    elif not est:
                        H(hoja, cel, "H03", f"'{meta['horas_amb_texto']}' (sin unidad o con cero inicial)")
                elif u.startswith("PROFESION"):
                    meta["profesion"] = s.split(":", 1)[1].strip()
                    if any(k in norm(meta["profesion"]) for k in ["CIRUJANO", "TRAUMATOLOGO", "PEDIATRA"]):
                        H(hoja, cel, "H05", f"PROFESION = '{meta['profesion']}'")
                elif u.startswith("SUBESPECIALIDAD") or u.startswith("ESPECIALIDAD"):
                    meta["especialidad"] = s.split(":", 1)[1].strip()
                    if not s.startswith("SUBESPECIALIDAD"):
                        H(hoja, cel, "H04", f"'{s.split(':')[0]}:' en vez de 'SUBESPECIALIDAD:'")
                elif u.startswith("POLICLINICO"):
                    meta["policlinico"] = s.split(":", 1)[1].strip()
                else:
                    notas.append((cel, s))
        for cel, s in notas:
            anios = [int(a) for a in re.findall(r"20\d\d", s)]
            if anios and max(anios) < 2026:
                H(hoja, cel, "H06", f"'{s}' (periodo de la agenda: abr-jun 2026)")
            else:
                H(hoja, cel, "H07", f"'{s}'")
        meta["notas_encabezado"] = " | ".join(s for _, s in notas)

        # Bloques
        dia = None
        por_dia = defaultdict(list)
        min_total = 0
        for r in range(hr + 2, ws.max_row + 1):
            a, b = ws.cell(r, 1).value, ws.cell(r, 2).value
            if any("FIRMA" in norm(x or "") for x in (a, b)):
                break
            if a and norm(a) in DIAS:
                dia = norm(a)
            d_raw, h_raw = ws.cell(r, 4).value, ws.cell(r, 5).value
            vals = [ws.cell(r, c).value for c in range(2, 15)]
            if all(v is None for v in vals):
                continue
            act = str(b).strip() if b else ""
            tipo = str(ws.cell(r, 3).value).strip() if ws.cell(r, 3).value else ""
            d_min, d_tipo = a_minutos(d_raw)
            h_min, h_tipo = a_minutos(h_raw)
            for cel_tipo, cel in ((d_tipo, f"D{r}"), (h_tipo, f"E{r}")):
                if cel_tipo == "texto":
                    H(hoja, cel, "B01", "Hora escrita como texto")
            if d_min is None or h_min is None:
                H(hoja, f"D{r}:E{r}", "B12", f"desde={d_raw!r} hasta={h_raw!r}")
            dur = (h_min - d_min) if (d_min is not None and h_min is not None) else None
            if dur is not None:
                if dur <= 0:
                    H(hoja, f"D{r}:E{r}", "B04", f"{fmt(d_min)}-{fmt(h_min)}")
                elif dur > 60:
                    H(hoja, f"D{r}:E{r}", "B02", f"{fmt(d_min)}-{fmt(h_min)} ({dur} min)")
                elif dur < 60:
                    H(hoja, f"D{r}:E{r}", "B03", f"{fmt(d_min)}-{fmt(h_min)} ({dur} min)")
                if dia in HORARIO_BOX:
                    ini, fin = HORARIO_BOX[dia]
                    if d_min < ini or h_min > fin:
                        H(hoja, f"D{r}:E{r}", "B06", f"{dia} {fmt(d_min)}-{fmt(h_min)}")
                if dur > 0:
                    min_total += dur
                    por_dia[dia].append((d_min, h_min, r))
            if not tipo:
                H(hoja, f"C{r}", "B11", f"Actividad '{act}'")
            fila = dict(hoja=hoja.strip(), fila=r, profesional=meta.get("profesional", ""),
                        profesion=meta.get("profesion", ""), dia=dia or "", actividad=act,
                        actividad_clave=clave_actividad(act) if act else "", tipo=tipo,
                        desde=fmt(d_min), hasta=fmt(h_min), minutos=dur if dur else "")
            total, cuaderno = 0.0, 0
            for c, nombre in CUPO_COLS.items():
                v = ws.cell(r, c).value
                q, flag, ok = leer_cupo(v)
                cel = f"{openpyxl.utils.get_column_letter(c)}{r}"
                if not ok:
                    H(hoja, cel, "B09", f"{v!r}")
                if flag:
                    H(hoja, cel, "B08", f"{v!r}")
                    cuaderno += 1
                fila[nombre] = q if q is not None else ""
                if q:
                    total += q
                    cupos.append(dict(hoja=hoja.strip(), fila=r, profesional=meta.get("profesional", ""),
                                      dia=dia or "", desde=fmt(d_min), hasta=fmt(h_min), actividad=act,
                                      categoria=nombre, cupos=q, cuaderno=flag, valor_original=str(v)))
            fila["cupos_total"] = total
            fila["celdas_cuaderno"] = cuaderno
            if total == 0:
                H(hoja, f"F{r}:N{r}", "B07", f"{dia} {fmt(d_min)}-{fmt(h_min)} {act}")
            elif dur and dur > 0 and norm(meta.get("profesion", "")) in ("MEDICO",) \
                    and total * 60 / dur > RENDIMIENTO_MAX_MEDICO:
                H(hoja, f"F{r}:N{r}", "B10", f"{total:g} cupos en {dur} min ({total * 60 / dur:g}/h) - {act}")
            bloques.append(fila)
            if act:
                tipos_por_act[clave_actividad(act)].add(tipo or "(vacio)")
                nombres_por_clave[clave_actividad(act)][act] += 1
            # Ausencias programadas (col O)
            v = ws.cell(r, 15).value
            if v:
                s = str(v)
                H(hoja, f"O{r}", "AU1", s.replace("\n", " / "))
                if re.search(r"NOTA|CITAR|NO TODOS", norm(s)):
                    H(hoja, f"O{r}", "AU2", s.replace("\n", " / "))
                meta["ausencias_texto"] = s.replace("\n", " / ")

        for d, lista in por_dia.items():
            lista.sort()
            for (a1, b1, r1), (a2, b2, r2) in zip(lista, lista[1:]):
                if a2 < b1:
                    H(hoja, f"D{r1}:E{r2}", "B05", f"{d} {fmt(a1)}-{fmt(b1)} y {fmt(a2)}-{fmt(b2)}")
        meta["horas_bloques"] = min_total / 60
        meta["n_bloques"] = sum(len(v) for v in por_dia.values())
        decl = meta.get("horas_amb_declaradas")
        if decl is not None and abs(decl - min_total / 60) > 0.01:
            H(hoja, "L5", "T01", f"declaradas {decl:g} h, suma de bloques {min_total / 60:g} h "
                                 f"(diferencia {min_total / 60 - decl:+g} h)")
        hc = meta.get("horas_contratadas")
        if hc is not None and decl is not None and decl > hc:
            H(hoja, "L5", "T02", f"ambulatorias {decl:g} h > contratadas {hc:g} h")
        profesionales.append(meta)

    # Chequeos transversales
    for clave, nombres in nombres_por_clave.items():
        if len(nombres) > 1:
            H("(todas)", "", "C01", f"{' / '.join(f'{n} ({k})' for n, k in nombres.most_common())}")
    for clave, tipos in tipos_por_act.items():
        if len(tipos) > 1:
            nombre = nombres_por_clave[clave].most_common(1)[0][0]
            H("(todas)", "", "C02", f"{nombre}: {' / '.join(sorted(tipos))}")

    def escribir(nombre, filas):
        if not filas:
            return
        campos = list(dict.fromkeys(k for f in filas for k in f))
        with open(salida / nombre, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.DictWriter(fh, fieldnames=campos)
            w.writeheader()
            w.writerows(filas)

    escribir("bloques.csv", bloques)
    escribir("cupos.csv", cupos)
    escribir("profesionales.csv", profesionales)
    escribir("hallazgos.csv", hallazgos)
    resumen = dict(
        hojas=len(wb.worksheets), bloques=len(bloques), celdas_cupo=len(cupos),
        cupos_semanales=sum(c["cupos"] for c in cupos),
        hallazgos=len(hallazgos),
        por_codigo=Counter(h["codigo"] for h in hallazgos),
        por_dimension=Counter(h["dimension"] for h in hallazgos),
        hojas_con_hallazgo_por_codigo={k: len({h["hoja"] for h in hallazgos if h["codigo"] == k})
                                       for k in CODIGOS},
    )
    (salida / "resumen.json").write_text(json.dumps(resumen, ensure_ascii=False, indent=2), encoding="utf-8")
    return resumen


if __name__ == "__main__":
    print(json.dumps(perfilar(sys.argv[1], sys.argv[2]), ensure_ascii=False, indent=2))
