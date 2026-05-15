"""
Actualizar maestro 'Ejemplo obra en curso.xlsx' con las altas del mes
desde 'Planning facturación.xlsx' y la K-F16 desde "OT's.xlsx".

Reglas:
- Una fila por OT única (col E del Planning), sumando G (Presupuesto) si hay duplicados.
- Para A, B, I, J del maestro se usa la PRIMERA entrada del Planning de cada OT.
- F (K) ← OT's!K cruzando por Nº OT (E). Si no hay match → vacío + log.
- D, G, H, M, Q, R, U, V, W, X, Y, AA, AC, AD, AE, AG: copiadas de la
  última fila preexistente (fila 14) y traducidas a la nueva fila.
- K, L, O, P, S, T: vacías (se rellenan en fases posteriores).
- La fila vacía (15), el TOTAL (16) y la fórmula auxiliar (17) se mueven
  hacia abajo para hacer hueco. Los SUM del TOTAL se reextienden al rango
  ampliado (8 → última fila nueva).
"""

import copy
from collections import OrderedDict
from copy import copy as shallowcopy

import openpyxl
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter

CARPETA = "/sessions/keen-festive-shannon/mnt/sesion3-mantenimiento/3"
MAESTRO_IN = f"{CARPETA}/Ejemplo obra en curso.xlsx"
MAESTRO_OUT = f"{CARPETA}/Ejemplo obra en curso - ACTUALIZADO.xlsx"
PLANNING = f"{CARPETA}/Planning facturación.xlsx"
OTS = f"{CARPETA}/OT's.xlsx"

# Columnas con fórmulas a propagar desde la última fila preexistente
COLS_FORMULA = ["D", "G", "H", "M", "Q", "R", "U", "V", "W", "X", "Y",
                "AA", "AC", "AD", "AE", "AG"]
# Columnas con valor directo desde el Planning (A, B, C, E, I, J) + F (lookup)
# K, L, O, P, S, T -> vacías


def norm_ot(v):
    """Normaliza Nº OT a string sin decimales para cruces robustos."""
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, int):
        return str(v)
    return str(v).strip()


def cargar_planning():
    wb = openpyxl.load_workbook(PLANNING, data_only=True)
    ws = wb.active
    entradas = []
    for r in range(3, ws.max_row + 1):
        ot = ws.cell(row=r, column=5).value  # E = PRY
        if ot is None:
            continue
        # Salta filas de totales (col A 'Total Obras', etc.)
        cli = ws.cell(row=r, column=1).value
        if cli and isinstance(cli, str) and cli.strip().lower().startswith("total"):
            continue
        entradas.append({
            "fila_planning": r,
            "cliente": cli,
            "referencia": ws.cell(row=r, column=2).value,
            "fecha": ws.cell(row=r, column=3).value,
            "dpt": ws.cell(row=r, column=4).value,
            "ot": ot,
            "ot_key": norm_ot(ot),
            "tec": ws.cell(row=r, column=6).value,
            "presupuesto": ws.cell(row=r, column=7).value or 0,
        })
    return entradas


def cargar_ots():
    """Devuelve dict {ot_key: K-F16}"""
    wb = openpyxl.load_workbook(OTS, data_only=True)
    ws = wb.active
    out = {}
    for r in range(5, ws.max_row + 1):
        ot = ws.cell(row=r, column=5).value  # E
        k = ws.cell(row=r, column=11).value  # K
        if ot is None:
            continue
        out[norm_ot(ot)] = k
    return out


def agrupar_por_ot(entradas):
    """Una entrada-resumen por OT. Suma Presupuesto, conserva primera fila
    para el resto de campos. Devuelve dict ordenado por orden de aparición."""
    grupos = OrderedDict()
    for e in entradas:
        k = e["ot_key"]
        if k not in grupos:
            grupos[k] = {
                "ot": e["ot"],
                "ot_key": k,
                "fecha": e["fecha"],
                "dpt": e["dpt"],
                "cliente": e["cliente"],
                "referencia": e["referencia"],
                "tec": e["tec"],
                "presupuesto_total": e["presupuesto"] or 0,
                "filas_planning": [e["fila_planning"]],
                "clientes_extra": [],
            }
        else:
            g = grupos[k]
            g["presupuesto_total"] += (e["presupuesto"] or 0)
            g["filas_planning"].append(e["fila_planning"])
            if e["cliente"] and e["cliente"] != g["cliente"]:
                g["clientes_extra"].append(e["cliente"])
    return grupos


def cargar_maestro_y_localizar():
    wb = openpyxl.load_workbook(MAESTRO_IN, data_only=False)
    ws = wb["Ejemplo Obra en curso"]
    # última fila de datos: la mayor con valor en C
    last_data = None
    for r in range(9, ws.max_row + 1):
        if ws.cell(row=r, column=3).value not in (None, ""):
            last_data = r
    # OTs ya presentes
    ots_existentes = set()
    for r in range(9, last_data + 1):
        ots_existentes.add(norm_ot(ws.cell(row=r, column=3).value))
    # localiza fila TOTAL (la que tiene SUM en col D)
    total_row = None
    for r in range(last_data + 1, ws.max_row + 1):
        v = ws.cell(row=r, column=4).value  # D
        if isinstance(v, str) and v.upper().startswith("=SUM"):
            total_row = r
            break
    return wb, ws, last_data, ots_existentes, total_row


def adjust_sum_to_last_row(formula, new_last):
    """En una fórmula tipo '=SUM(D8:D15)' o '=+E16/D16' reemplaza la última fila
    del rango con new_last. Solo afecta a SUM(...:...)."""
    import re
    def repl(m):
        col1, row1, col2, row2 = m.group(1), m.group(2), m.group(3), m.group(4)
        return f"{col1}{row1}:{col2}{new_last}"
    return re.sub(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", repl, formula)


def replace_row_ref(formula, old_row, new_row):
    """Sustituye cualquier referencia ColumnaXXold_row (sin dos puntos antes/después)
    por Columna_new_row. Útil para arreglar '=+S16-T16' → '=+S22-T22' después
    de mover una fila auxiliar que depende del TOTAL."""
    import re
    pattern = re.compile(r"(\$?[A-Z]+\$?)" + str(old_row) + r"(?!\d)")
    return pattern.sub(lambda m: f"{m.group(1)}{new_row}", formula)


def copiar_estilo(src_cell, dst_cell):
    if src_cell.has_style:
        dst_cell.font = shallowcopy(src_cell.font)
        dst_cell.fill = shallowcopy(src_cell.fill)
        dst_cell.border = shallowcopy(src_cell.border)
        dst_cell.alignment = shallowcopy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format
        dst_cell.protection = shallowcopy(src_cell.protection)


def main():
    log = []
    log.append("=== ACTUALIZACIÓN MAESTRO 'Ejemplo obra en curso' ===")

    # 1. Leer fuentes
    planning_entradas = cargar_planning()
    log.append(f"Planning: {len(planning_entradas)} entradas leídas.")
    catalogo_k = cargar_ots()
    log.append(f"OT's catálogo: {len(catalogo_k)} OTs.")

    grupos = agrupar_por_ot(planning_entradas)
    log.append(f"Planning agrupado: {len(grupos)} OTs únicas → "
               f"{', '.join(grupos.keys())}.")

    # 2. Maestro
    wb, ws, last_data, ots_exist, total_row = cargar_maestro_y_localizar()
    log.append(f"Maestro: última fila datos = {last_data} "
               f"(OT={ws.cell(last_data,3).value}). Fila TOTAL = {total_row}. "
               f"OTs ya presentes: {sorted(ots_exist)}.")

    # 3. Filtrar altas: las OTs no presentes en el maestro
    altas = []
    saltadas = []
    for k, g in grupos.items():
        if k in ots_exist:
            saltadas.append(k)
        else:
            altas.append(g)
    log.append(f"OTs candidatas no presentes en maestro → {len(altas)} altas.")
    if saltadas:
        log.append(f"OTs del Planning ya en maestro (saltadas): {saltadas}")

    n_alta = len(altas)
    if n_alta == 0:
        log.append("No hay altas que añadir. Termino sin tocar el maestro.")
        wb.save(MAESTRO_OUT)
        return log

    # 4. Hueco: mover bloque (separadora 15, TOTAL 16, fila 17) n_alta filas
    #    hacia abajo. Usamos translate=False para que las fórmulas internas
    #    NO se ajusten (queremos mantener `=SUM(D8:D15)` y luego solo cambiar
    #    el final). Después corregimos la fila auxiliar y reextendemos el TOTAL.
    primera_nueva = last_data + 1  # fila 15
    bloque_ini = primera_nueva     # 15
    bloque_fin = total_row + 1     # 17 (incluye fila auxiliar)
    desplaza = n_alta

    rng = f"A{bloque_ini}:AG{bloque_fin}"
    ws.move_range(rng, rows=desplaza, translate=False)
    log.append(f"Bloque {rng} desplazado {desplaza} filas hacia abajo "
               f"→ ahora en filas {bloque_ini+desplaza}..{bloque_fin+desplaza}.")
    nueva_total_row = total_row + desplaza
    fila_aux = total_row + 1 + desplaza         # antigua 17 -> 23 (si desplaza=6)
    ultima_nueva = primera_nueva + n_alta - 1   # última fila de datos tras altas
    nueva_fila_vacia = ultima_nueva + 1          # separadora

    # 5. Reextender los SUM del TOTAL al rango 8:ultima_nueva
    #    (la fórmula original era SUM(X8:X{total_row-1}), translate=False la deja igual).
    #    Y reapuntar las fórmulas autoreferenciadas (=+E16/D16, =+V16/U16, etc.)
    #    a la nueva fila del TOTAL.
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(row=nueva_total_row, column=c)
        if isinstance(cell.value, str) and cell.value.startswith("="):
            v = cell.value
            if v.upper().startswith("=SUM("):
                v = adjust_sum_to_last_row(v, ultima_nueva)
            else:
                # autoreferencias (F, H, X, Y) que apuntaban a total_row
                v = replace_row_ref(v, total_row, nueva_total_row)
            cell.value = v

    # 5b. Corregir referencias en la fila auxiliar (antigua 17 -> nueva fila_aux)
    #     `=+S{total_row}-T{total_row}` -> `=+S{nueva_total_row}-T{nueva_total_row}`
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(row=fila_aux, column=c)
        if isinstance(cell.value, str) and cell.value.startswith("="):
            cell.value = replace_row_ref(cell.value, total_row, nueva_total_row)

    # 6. Para cada alta, escribir fila nueva
    huerfanos = []
    altas_log = []
    for i, g in enumerate(altas):
        fila = primera_nueva + i
        ot_key = g["ot_key"]

        # Valores directos
        ws.cell(row=fila, column=1, value=g["fecha"])           # A
        ws.cell(row=fila, column=2, value=g["dpt"])             # B
        # C: Nº OT como entero (los preexistentes son int)
        try:
            ot_num = int(g["ot"])
        except Exception:
            ot_num = g["ot"]
        ws.cell(row=fila, column=3, value=ot_num)               # C
        ws.cell(row=fila, column=5, value=g["presupuesto_total"])  # E

        # F: lookup K-F16
        k = catalogo_k.get(ot_key)
        if k is None or k == "":
            huerfanos.append(ot_key)
            # dejar vacío
        else:
            ws.cell(row=fila, column=6, value=k)                # F

        # I: Cliente + " " + Referencia
        cli = (g["cliente"] or "").strip()
        ref = (g["referencia"] or "").strip() if g["referencia"] else ""
        ws.cell(row=fila, column=9, value=(cli + " " + ref).strip())  # I
        ws.cell(row=fila, column=10, value=g["tec"])             # J

        # Fórmulas: traducir desde fila 14 (origen)
        for col_letter in COLS_FORMULA:
            col_idx = openpyxl.utils.column_index_from_string(col_letter)
            src = ws.cell(row=last_data, column=col_idx)
            if src.value is None or not isinstance(src.value, str) or not src.value.startswith("="):
                continue
            origin = f"{col_letter}{last_data}"
            dest = f"{col_letter}{fila}"
            try:
                nueva = Translator(src.value, origin=origin).translate_formula(dest)
            except Exception as ex:
                log.append(f"  ⚠ No se pudo traducir {col_letter} de fila {last_data}→{fila}: {ex}")
                continue
            ws.cell(row=fila, column=col_idx, value=nueva)
            copiar_estilo(src, ws.cell(row=fila, column=col_idx))

        # Estilos para columnas de valor directo (copiar de fila 14)
        for c_idx in [1, 2, 3, 5, 6, 9, 10]:
            src = ws.cell(row=last_data, column=c_idx)
            copiar_estilo(src, ws.cell(row=fila, column=c_idx))

        # Alto de fila
        if last_data in ws.row_dimensions and ws.row_dimensions[last_data].height:
            ws.row_dimensions[fila].height = ws.row_dimensions[last_data].height

        # Log de alta
        clientes_extra = (
            f" (otros clientes en Planning: {', '.join(g['clientes_extra'])})"
            if g["clientes_extra"] else ""
        )
        altas_log.append(
            f"  Fila {fila}: OT={ot_num} | DPT={g['dpt']} | "
            f"Presupuesto sumado={g['presupuesto_total']} | "
            f"K-F16={k if k is not None else '(vacía, OT no en catálogo)'}"
            f"{clientes_extra} | filas_Planning={g['filas_planning']}"
        )

    # 7. Guardar
    wb.save(MAESTRO_OUT)
    log.append(f"Maestro guardado: {MAESTRO_OUT}")
    log.append("")
    log.append(f"=== ALTAS AÑADIDAS ({n_alta}) ===")
    log.extend(altas_log)
    log.append("")
    log.append(f"=== Nº OT de cada nueva fila ===")
    nums = []
    for i, g in enumerate(altas):
        try:
            nums.append(str(int(g["ot"])))
        except Exception:
            nums.append(str(g["ot"]))
    log.append(", ".join(nums))
    log.append("")
    log.append(f"=== OTs SIN MATCH en OT's (col F vacía) ===")
    if huerfanos:
        for h in huerfanos:
            log.append(f"  OT {h}")
        log.append(f"Total huérfanas: {len(huerfanos)}/{n_alta}")
    else:
        log.append("  (ninguna)")

    return log


if __name__ == "__main__":
    log = main()
    print("\n".join(log))
