import datetime
import os
import re
import unicodedata
import pythoncom
import win32com.client
import acciones

_ultimo_resumen_excel = ""
_ultimo_resumen_grafico = ""
_ultima_tabla_word = None
_ultima_tabla_excel_info = None
_bloque_tabla_excel_idx = 0


def _limpiar(texto):
    t = str(texto or "").lower().strip()
    return "".join(
        c for c in unicodedata.normalize("NFD", t)
        if unicodedata.category(c) != "Mn"
    )


def _excel_app(abrir_si_no_existe=False):
    try:
        return win32com.client.GetActiveObject("Excel.Application")
    except Exception:
        if not abrir_si_no_existe:
            return None
        app = win32com.client.DispatchEx("Excel.Application")
        app.Visible = True
        return app


def _word_app(abrir_si_no_existe=False):
    try:
        return win32com.client.GetActiveObject("Word.Application")
    except Exception:
        if not abrir_si_no_existe:
            return None
        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = True
        return app


def obtener_estado_office():
    pythoncom.CoInitialize()
    try:
        partes = []
        excel = _excel_app(abrir_si_no_existe=False)
        if excel and excel.Workbooks.Count > 0:
            try:
                partes.append(f"Excel abierto (libro '{excel.ActiveWorkbook.Name}', hoja '{excel.ActiveSheet.Name}')")
            except Exception:
                partes.append("Excel abierto")

        word = _word_app(abrir_si_no_existe=False)
        if word and word.Documents.Count > 0:
            try:
                partes.append(f"Word abierto (doc '{word.ActiveDocument.Name}')")
            except Exception:
                partes.append("Word abierto")

        return " ; ".join(partes) if partes else "Ningun Office abierto"
    except Exception:
        return "Estado Office no disponible"
    finally:
        pythoncom.CoUninitialize()


def _formato_numero_voz(val):
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return f"{val:.2f}".replace(".", ",")
    return str(val).strip()


def _es_numero(val):
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return True
    try:
        float(str(val).replace("$", "").replace(".", "").replace(",", ".").strip())
        return True
    except Exception:
        return False


def _a_numero(val):
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)
    limpio = str(val).replace("$", "").replace("CLP", "").replace("clp", "").replace(" ", "").strip()
    if "," in limpio and "." in limpio:
        limpio = limpio.replace(".", "").replace(",", ".")
    elif "," in limpio:
        limpio = limpio.replace(",", ".")
    return float(limpio)


def _limpiar_texto_celda(texto_crudo):
    return str(texto_crudo or "").replace("\r", "").replace("\x07", "").strip()


def _resolver_separador_excel(app):
    try:
        sep_list = app.International(5)
        if sep_list in (";", ","):
            return sep_list
    except Exception:
        pass
    return ";"


def _letra_columna(col_idx):
    resultado = ""
    n = int(col_idx)
    while n > 0:
        n, rem = divmod(n - 1, 26)
        resultado = chr(65 + rem) + resultado
    return resultado


def _obtener_listobject_activo(hoja):
    try:
        if hoja.ListObjects.Count > 0:
            return hoja.ListObjects.Item(1)
    except Exception:
        pass
    return None


def _coincide_encabezado(encabezado, filtro):
    e_lim = _limpiar(encabezado)
    f_lim = _limpiar(filtro)
    if not e_lim or not f_lim:
        return False
    if e_lim == f_lim or f_lim in e_lim or e_lim in f_lim:
        return True
    for suf in ("s", "es"):
        if e_lim.rstrip(suf) == f_lim.rstrip(suf) and len(f_lim.rstrip(suf)) >= 3:
            return True
    return False


def _convertir_a_tabla_real_excel(hoja, info):
    try:
        fila_enc = info["fila_encabezado"]
        col_ini = info["col_ini"]
        col_fin = max(col_ini, info.get("col_fin", col_ini))
        fila_fin = max(fila_enc + 1, info.get("fila_fin", fila_enc + 1))

        for c in range(col_ini, col_fin + 1):
            actual = hoja.Cells(fila_enc, c).Value
            if actual is None or str(actual).strip() == "":
                hoja.Cells(fila_enc, c).Value = f"Columna {c - col_ini + 1}"

        rango_tabla = hoja.Range(
            hoja.Cells(fila_enc, col_ini),
            hoja.Cells(fila_fin, col_fin)
        )

        lo_existente = _obtener_listobject_activo(hoja)
        if lo_existente is not None:
            try:
                lo_existente.Resize(rango_tabla)
                lo_existente.ShowAutoFilter = True
                lo_existente.TableStyle = "TableStyleMedium2"
                hoja.Columns.AutoFit()
                return lo_existente
            except Exception:
                pass

        lo = hoja.ListObjects.Add(1, rango_tabla, False, 1)
        try:
            lo.ShowAutoFilter = True
            lo.TableStyle = "TableStyleMedium2"
            hoja.Columns.AutoFit()
        except Exception:
            pass
        return lo
    except Exception as e:
        print(f"[Aviso crear ListObject Excel]: {e}")
        return None


def _sincronizar_limites_tabla_excel(hoja):
    global _ultima_tabla_excel_info
    lo = _obtener_listobject_activo(hoja)
    if lo is not None:
        try:
            rng = lo.Range
            fila_enc = rng.Row
            fila_ini_datos = fila_enc + 1
            col_ini = rng.Column
            col_fin = col_ini + rng.Columns.Count - 1
            fila_fin = max(fila_ini_datos, rng.Row + rng.Rows.Count - 1)
            encabezados = [
                str(hoja.Cells(fila_enc, c).Value or _letra_columna(c)).strip()
                for c in range(col_ini, col_fin + 1)
            ]
            info = {
                "hoja": hoja.Name,
                "nombre_tabla": str(lo.Name),
                "fila_titulo": 1 if fila_enc > 1 else None,
                "fila_encabezado": fila_enc,
                "fila_ini_datos": fila_ini_datos,
                "fila_fin": fila_fin,
                "col_ini": col_ini,
                "col_fin": col_fin,
                "encabezados": encabezados,
            }
            _ultima_tabla_excel_info = info
            return info
        except Exception:
            pass

    if not _ultima_tabla_excel_info or _ultima_tabla_excel_info.get("hoja") != hoja.Name:
        return None

    info = dict(_ultima_tabla_excel_info)
    fila_enc = info["fila_encabezado"]
    fila_ini_datos = info["fila_ini_datos"]
    col_ini = info["col_ini"]
    col_fin = max(col_ini, info.get("col_fin", col_ini))
    fila_fin = max(fila_ini_datos, info.get("fila_fin", fila_ini_datos))

    c = col_fin
    while c < col_ini + 40:
        val = hoja.Cells(fila_enc, c + 1).Value
        if val is not None and str(val).strip() != "":
            col_fin = c + 1
            c += 1
        else:
            break

    r = fila_fin
    while r < fila_ini_datos + 500:
        tiene_dato = False
        for col_check in range(col_ini, col_fin + 1):
            v = hoja.Cells(r + 1, col_check).Value
            if v is not None and str(v).strip() != "":
                tiene_dato = True
                break
        if tiene_dato:
            r += 1
            fila_fin = r
        else:
            break

    encabezados = [
        str(hoja.Cells(fila_enc, col_c).Value or _letra_columna(col_c)).strip()
        for col_c in range(col_ini, col_fin + 1)
    ]
    info["col_fin"] = col_fin
    info["fila_fin"] = fila_fin
    info["encabezados"] = encabezados
    _ultima_tabla_excel_info = info
    return info


def crear_columna_porcentajes_tabla_excel(nombre_columna="Porcentajes", columna_base="sueldo"):
    """
    Crea una columna nueva en la tabla (ej. 'Porcentajes') y calcula el porcentaje de cada fila
    respecto al total de la columna base (ej. 'sueldo' o 'sueldos'), usando formula segura.
    """
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta.")
            return

        hoja = app.ActiveSheet
        info = _sincronizar_limites_tabla_excel(hoja)
        rango_used = hoja.UsedRange

        if info:
            fila_enc = info["fila_encabezado"]
            fila_ini = info["fila_ini_datos"]
            fila_fin = info["fila_fin"]
            col_ini = info["col_ini"]
            col_fin = info["col_fin"]
            encabezados = info["encabezados"]
        elif rango_used:
            fila_enc = rango_used.Row
            fila_ini = fila_enc + 1
            fila_fin = max(fila_ini, rango_used.Row + rango_used.Rows.Count - 1)
            col_ini = rango_used.Column
            col_fin = rango_used.Column + rango_used.Columns.Count - 1
            encabezados = [
                str(hoja.Cells(fila_enc, c).Value or _letra_columna(c)).strip()
                for c in range(col_ini, col_fin + 1)
            ]
        else:
            acciones.hablar("No encontré una tabla con datos en la hoja activa.")
            return

        # Busca columna base (por defecto 'sueldo', o la ultima columna numerica si no coincide)
        col_base_idx = None
        for idx, enc in enumerate(encabezados):
            if _coincide_encabezado(enc, columna_base):
                col_base_idx = col_ini + idx
                break

        if col_base_idx is None:
            for c in range(col_fin, col_ini - 1, -1):
                for r in range(fila_ini, fila_fin + 1):
                    v = hoja.Cells(r, c).Value
                    if v is not None and _es_numero(v):
                        col_base_idx = c
                        break
                if col_base_idx is not None:
                    break

        if col_base_idx is None:
            acciones.hablar("No encontré una columna numérica de sueldos para calcular los porcentajes.")
            return

        # Revisa si la ultima fila de datos es una fila de 'Total' para no incluirla como trabajador
        ultima_fila_datos = fila_fin
        cel_primera_ultima = _limpiar(hoja.Cells(fila_fin, col_ini).Value)
        cel_base_ultima = _limpiar(hoja.Cells(fila_fin, col_base_idx).Value)
        ref_total_celda = None
        if any(k in cel_primera_ultima for k in ("total", "subtotal")) or any(k in cel_base_ultima for k in ("total", "subtotal")):
            if _es_numero(hoja.Cells(fila_fin, col_base_idx).Value):
                ref_total_celda = f"${_letra_columna(col_base_idx)}${fila_fin}"
                ultima_fila_datos = max(fila_ini, fila_fin - 1)

        if ultima_fila_datos < fila_ini:
            acciones.hablar("No hay filas de datos suficientes para calcular porcentajes.")
            return

        # Revisa si ya existe una columna con ese nombre; si no, crea la nueva a la derecha
        col_porc_idx = None
        for idx, enc in enumerate(encabezados):
            if _coincide_encabezado(enc, nombre_columna):
                col_porc_idx = col_ini + idx
                break

        if col_porc_idx is None:
            col_porc_idx = col_fin + 1
            col_fin = col_porc_idx

        nombre_col_limpio = str(nombre_columna or "Porcentajes").strip() or "Porcentajes"
        hoja.Cells(fila_enc, col_porc_idx).Value = nombre_col_limpio

        letra_base = _letra_columna(col_base_idx)
        letra_porc = _letra_columna(col_porc_idx)
        sep = _resolver_separador_excel(app)

        if ref_total_celda:
            denom_es = f"{ref_total_celda}"
        else:
            denom_es = f"SUMA(${letra_base}${fila_ini}:${letra_base}${ultima_fila_datos})"

        calculadas = 0
        for r in range(fila_ini, ultima_fila_datos + 1):
            cel_val = hoja.Cells(r, col_base_idx).Value
            if cel_val is None or str(cel_val).strip() == "":
                continue
            cel_porc = hoja.Cells(r, col_porc_idx)
            formula_es = f"=SI.ERROR({letra_base}{r}/{denom_es}{sep}0)"
            formula_en = f"=IFERROR({letra_base}{r}/{denom_es.replace('SUMA(', 'SUM(')},0)"
            try:
                cel_porc.FormulaLocal = formula_es
            except Exception:
                cel_porc.Formula = formula_en.replace(",", sep)
            try:
                cel_porc.NumberFormat = "0.0%"
            except Exception:
                pass
            calculadas += 1

        if ref_total_celda:
            cel_tot_porc = hoja.Cells(fila_fin, col_porc_idx)
            formula_tot_es = f"=SI.ERROR(SUMA({letra_porc}{fila_ini}:{letra_porc}{ultima_fila_datos}){sep}0)"
            formula_tot_en = f"=IFERROR(SUM({letra_porc}{fila_ini}:{letra_porc}{ultima_fila_datos}),0)"
            try:
                cel_tot_porc.FormulaLocal = formula_tot_es
            except Exception:
                cel_tot_porc.Formula = formula_tot_en.replace(",", sep)
            try:
                cel_tot_porc.NumberFormat = "0.0%"
            except Exception:
                pass

        info_actualizada = {
            "hoja": hoja.Name,
            "fila_titulo": 1 if fila_enc > 1 else None,
            "fila_encabezado": fila_enc,
            "fila_ini_datos": fila_ini,
            "fila_fin": fila_fin,
            "col_ini": col_ini,
            "col_fin": col_fin,
            "encabezados": [
                str(hoja.Cells(fila_enc, c).Value or _letra_columna(c)).strip()
                for c in range(col_ini, col_fin + 1)
            ],
        }
        _convertir_a_tabla_real_excel(hoja, info_actualizada)

        acciones.hablar(
            f"Listo, creé la columna {nombre_col_limpio} en la tabla y calculé el porcentaje "
            f"de {calculadas} {'fila' if calculadas == 1 else 'filas'} respecto al total de sueldos."
        )
    except Exception as e:
        print(f"[Error columna porcentajes Excel]: {e}")
        acciones.hablar("No pude crear la columna de porcentajes en la tabla.")
    finally:
        pythoncom.CoUninitialize()


def _extraer_matriz_tabla_excel(hoja):
    lo = _obtener_listobject_activo(hoja)
    if lo is not None:
        rng = lo.Range
        n_filas = rng.Rows.Count
        n_cols = rng.Columns.Count
        valores = rng.Value
        encabezados = []
        for c in range(n_cols):
            v = valores[0][c] if isinstance(valores, tuple) else valores
            encabezados.append(str(v).strip() if v is not None and str(v).strip() else f"Columna {c + 1}")
        filas_datos = []
        for r in range(1, n_filas):
            fila_vals = []
            for c in range(n_cols):
                cel = valores[r][c] if isinstance(valores, tuple) else None
                fila_vals.append(_formato_numero_voz(cel) if (cel is not None and str(cel).strip() != "") else "")
            if any(x != "" for x in fila_vals):
                filas_datos.append(fila_vals)
        return encabezados, filas_datos, str(lo.Name)

    rango = hoja.UsedRange
    if not rango:
        return [], [], hoja.Name

    n_filas = rango.Rows.Count
    n_cols = rango.Columns.Count
    col_ini = rango.Column
    valores = rango.Value
    if n_filas == 1 and n_cols == 1:
        return [_letra_columna(col_ini)], [[_formato_numero_voz(valores)]], hoja.Name

    encabezados = []
    for c in range(n_cols):
        v = valores[0][c]
        encabezados.append(str(v).strip() if v is not None and str(v).strip() else _letra_columna(col_ini + c))

    filas_datos = []
    for r in range(1, n_filas):
        fila_vals = []
        for c in range(n_cols):
            cel = valores[r][c]
            fila_vals.append(_formato_numero_voz(cel) if (cel is not None and str(cel).strip() != "") else "")
        if any(x != "" for x in fila_vals):
            filas_datos.append(fila_vals)

    return encabezados, filas_datos, hoja.Name


def _ordinal_es(idx_1_based):
    ordinales = {
        1: "primero", 2: "segundo", 3: "tercero", 4: "cuarto", 5: "quinto",
        6: "sexto", 7: "séptimo", 8: "octavo", 9: "noveno", 10: "décimo"
    }
    return ordinales.get(idx_1_based, f"número {idx_1_based}")


def _formatear_bloque_filas_excel(encabezados, filas_datos, inicio_idx, tamano_bloque=10):
    total = len(filas_datos)
    fin_idx = min(total, inicio_idx + tamano_bloque)
    lineas = []
    for pos in range(inicio_idx, fin_idx):
        num_fila = pos + 1
        fila = filas_datos[pos]
        if len(encabezados) >= 1:
            primer_enc = encabezados[0].lower()
            primer_val = fila[0] if len(fila) > 0 and fila[0] else "sin dato"
            campos = [f"{primer_enc}: {primer_val}"]
            for c in range(1, len(encabezados)):
                enc_nom = encabezados[c].lower()
                val_cel = fila[c] if c < len(fila) and fila[c] else "vacío"
                campos.append(f"{enc_nom}: {val_cel}")
            lineas.append(f"Fila {num_fila}: " + ", ".join(campos) + ".")
    restantes = total - fin_idx
    if restantes > 0:
        lineas.append(
            f"Leí hasta la fila {fin_idx} de {total}. "
            f"¿Le gustaría que continúe con las siguientes filas?"
        )
    else:
        lineas.append(f"Completamos la lectura hasta la fila {total}.")
    return " ".join(lineas), fin_idx


def explicar_tabla_excel_detallada(tamano_bloque=10):
    global _bloque_tabla_excel_idx
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta.")
            return

        encabezados, filas_datos, _ = _extraer_matriz_tabla_excel(app.ActiveSheet)
        if not encabezados:
            acciones.hablar("La hoja activa está vacía.")
            return

        intro = (
            f"La tabla tiene {len(encabezados)} columnas: {', '.join(encabezados)}; "
            f"y {len(filas_datos)} filas de datos."
        )

        if not filas_datos:
            _bloque_tabla_excel_idx = 0
            acciones.hablar(intro + " Por ahora no tiene filas de datos cargadas.", esperar=False)
            return

        _bloque_tabla_excel_idx = 0
        cuerpo, nuevo_idx = _formatear_bloque_filas_excel(encabezados, filas_datos, 0, tamano_bloque=tamano_bloque)
        _bloque_tabla_excel_idx = nuevo_idx
        acciones.hablar(intro + " " + cuerpo, esperar=False)
    except Exception as e:
        print(f"[Error explicar tabla Excel]: {e}")
        acciones.hablar("No pude leer la tabla.")
    finally:
        pythoncom.CoUninitialize()


def leer_siguientes_filas_tabla_excel(tamano_bloque=10):
    global _bloque_tabla_excel_idx
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta.")
            return

        encabezados, filas_datos, _ = _extraer_matriz_tabla_excel(app.ActiveSheet)
        if not filas_datos:
            acciones.hablar("No hay filas de datos para leer en la tabla.")
            return

        if _bloque_tabla_excel_idx >= len(filas_datos):
            _bloque_tabla_excel_idx = 0

        cuerpo, nuevo_idx = _formatear_bloque_filas_excel(
            encabezados, filas_datos, _bloque_tabla_excel_idx, tamano_bloque=tamano_bloque
        )
        _bloque_tabla_excel_idx = nuevo_idx
        acciones.hablar(cuerpo, esperar=False)
    except Exception as e:
        print(f"[Error siguientes filas Excel]: {e}")
        acciones.hablar("No pude leer las siguientes filas de la tabla.")
    finally:
        pythoncom.CoUninitialize()


def leer_columnas_tabla_excel():
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta.")
            return

        encabezados, _, _ = _extraer_matriz_tabla_excel(app.ActiveSheet)
        if not encabezados:
            acciones.hablar("No encontré encabezados de columnas en la tabla actual.")
            return

        if len(encabezados) == 1:
            acciones.hablar(f"La tabla tiene 1 columna: {encabezados[0]}.")
        else:
            acciones.hablar(
                f"La tabla tiene {len(encabezados)} columnas: {', '.join(encabezados)}."
            )
    except Exception as e:
        print(f"[Error leer columnas Excel]: {e}")
        acciones.hablar("No pude leer las columnas de la tabla.")
    finally:
        pythoncom.CoUninitialize()


def leer_columnas_filtradas_excel(columnas_pedidas):
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta.")
            return

        encabezados, filas_datos, _ = _extraer_matriz_tabla_excel(app.ActiveSheet)
        if not encabezados or not filas_datos:
            acciones.hablar("La tabla no tiene datos cargados para leer.")
            return

        filtros = [str(c).strip() for c in (columnas_pedidas or []) if str(c).strip()]
        indices_cols = []
        for f in filtros:
            for idx, enc in enumerate(encabezados):
                if _coincide_encabezado(enc, f) and idx not in indices_cols:
                    indices_cols.append(idx)

        if not indices_cols:
            indices_cols = list(range(len(encabezados)))

        limite_filas = 25 if len(filas_datos) > 25 else len(filas_datos)
        partes = []
        if len(indices_cols) == 2:
            c1, c2 = indices_cols[0], indices_cols[1]
            nombre_c2 = _limpiar(encabezados[c2]) or "valor"
            for i, fila in enumerate(filas_datos[:limite_filas], 1):
                v1 = fila[c1] if c1 < len(fila) and fila[c1] else "sin dato"
                v2 = fila[c2] if c2 < len(fila) and fila[c2] else "sin dato"
                ord_txt = _ordinal_es(i) if i <= 10 else f"número {i}"
                partes.append(f"el {ord_txt} {v1} con un {nombre_c2} de {v2}")
            cierre = (
                f" Mostré las primeras {limite_filas} de {len(filas_datos)} filas. ¿Desea que continúe?"
                if len(filas_datos) > limite_filas else "."
            )
            acciones.hablar(", ".join(partes) + cierre, esperar=False)
            return

        for i, fila in enumerate(filas_datos[:limite_filas], 1):
            trozos = []
            for c in indices_cols:
                val = fila[c] if c < len(fila) and fila[c] else "vacío"
                trozos.append(f"{encabezados[c]}: {val}")
            partes.append(f"En la fila {i}, " + "; ".join(trozos))
        cierre = (
            f" Mostré las primeras {limite_filas} de {len(filas_datos)} filas. ¿Desea que continúe?"
            if len(filas_datos) > limite_filas else "."
        )
        acciones.hablar(". ".join(partes) + cierre, esperar=False)
    except Exception as e:
        print(f"[Error leer columnas filtradas Excel]: {e}")
        acciones.hablar("No pude leer esos datos de la tabla.")
    finally:
        pythoncom.CoUninitialize()


def leer_dato_entidad_columna_excel(entidad_buscada, columna_buscada=None):
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta.")
            return

        encabezados, filas_datos, _ = _extraer_matriz_tabla_excel(app.ActiveSheet)
        if not encabezados or not filas_datos:
            acciones.hablar("No encontré datos en la tabla para buscar.")
            return

        ent_lim = _limpiar(entidad_buscada)
        if not ent_lim:
            acciones.hablar("¿De quién o de qué registro desea consultar el dato?")
            return

        col_target = None
        if columna_buscada:
            for idx, enc in enumerate(encabezados):
                if _coincide_encabezado(enc, columna_buscada):
                    col_target = idx
                    break

        fila_encontrada = None
        for fila in filas_datos:
            for cel in fila:
                if cel and ent_lim in _limpiar(cel):
                    fila_encontrada = fila
                    break
            if fila_encontrada is not None:
                break

        if fila_encontrada is None:
            acciones.hablar(f"No encontré a {entidad_buscada} en la tabla.")
            return

        if col_target is not None:
            val = fila_encontrada[col_target] if col_target < len(fila_encontrada) and fila_encontrada[col_target] else "vacío"
            acciones.hablar(
                f"El {encabezados[col_target].lower()} de {entidad_buscada} es {val}."
            )
            return

        resumen = [
            f"{encabezados[i]}: {fila_encontrada[i] or 'vacío'}"
            for i in range(len(encabezados))
        ]
        acciones.hablar(f"Datos de {entidad_buscada}: " + "; ".join(resumen) + ".")
    except Exception as e:
        print(f"[Error leer dato entidad Excel]: {e}")
        acciones.hablar("No pude consultar ese dato en la tabla.")
    finally:
        pythoncom.CoUninitialize()


def crear_grafico_desde_tabla_excel(titulo=None):
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta.")
            return

        hoja = app.ActiveSheet
        lo = _obtener_listobject_activo(hoja)
        rango_datos = lo.Range if lo is not None else hoja.UsedRange

        if not rango_datos or rango_datos.Rows.Count < 2 or rango_datos.Columns.Count < 2:
            acciones.hablar("No hay suficientes filas o columnas con datos para generar un gráfico.")
            return

        rango_datos.Select()
        forma = hoja.Shapes.AddChart2(201, 51)
        chart = forma.Chart
        if titulo and str(titulo).strip():
            try:
                chart.HasTitle = True
                chart.ChartTitle.Text = str(titulo).strip()
            except Exception:
                pass

        nombre_g = str(titulo).strip() if (titulo and str(titulo).strip()) else f"gráfico {hoja.ChartObjects().Count}"
        acciones.hablar(
            f"Listo, generé el {nombre_g} con los datos de la tabla. "
            "¿Desea que le explique lo que muestra este gráfico?"
        )
    except Exception as e:
        print(f"[Error crear grafico Excel]: {e}")
        acciones.hablar("No pude generar el gráfico con los datos de la tabla.")
    finally:
        pythoncom.CoUninitialize()


def _sincronizar_limites_tabla_excel_simple(hoja):
    return _sincronizar_limites_tabla_excel(hoja)


def crear_nuevo_excel():
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=True)
        app.Visible = True
        libro = app.Workbooks.Add()
        hoja = libro.ActiveSheet
        acciones.hablar(f"Listo, creé una nueva planilla de Excel en la hoja {hoja.Name}.")
    except Exception as e:
        print(f"[Error nuevo Excel]: {e}")
        acciones.hablar("No pude abrir una nueva planilla de Excel.")
    finally:
        pythoncom.CoUninitialize()


def guardar_excel_en_carpeta(carpeta, nombre_archivo=""):
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta para guardar.")
            return None

        destino_dir = carpeta or acciones.ESCRITORIO
        os.makedirs(destino_dir, exist_ok=True)

        limpio_nombre = re.sub(r'[\\/:*?"<>|]+', "", str(nombre_archivo or "")).strip()
        if not limpio_nombre:
            sello = datetime.datetime.now().strftime("%Y%m%d_%H%M")
            limpio_nombre = f"Planilla_Nova_{sello}"
        if not limpio_nombre.lower().endswith(".xlsx"):
            limpio_nombre += ".xlsx"

        ruta_final = os.path.abspath(os.path.join(destino_dir, limpio_nombre))
        libro = app.ActiveWorkbook

        try:
            libro.SaveAs(ruta_final, FileFormat=51)
        except Exception:
            libro.SaveAs(ruta_final)

        nombre_lugar = os.path.basename(destino_dir.rstrip("\\/")) or destino_dir
        acciones.hablar(
            f"Listo, guardé la planilla como {os.path.basename(ruta_final)} "
            f"en la carpeta {nombre_lugar}, ruta completa: {ruta_final}."
        )
        return ruta_final
    except Exception as e:
        print(f"[Error guardar Excel en carpeta]: {e}")
        acciones.hablar("No pude guardar la planilla de Excel en esa carpeta.")
        return None
    finally:
        pythoncom.CoUninitialize()


def iniciar_tabla_excel_paso_a_paso(titulo_encabezado=None, filas_datos_iniciales=5):
    global _ultima_tabla_excel_info
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=True)
        app.Visible = True
        if app.Workbooks.Count == 0:
            app.Workbooks.Add()

        hoja = app.ActiveSheet
        n_filas_datos = max(2, min(int(filas_datos_iniciales or 5), 50))
        col_ini = 1

        if titulo_encabezado and str(titulo_encabezado).strip():
            cel_tit = hoja.Cells(1, col_ini)
            cel_tit.Value = str(titulo_encabezado).strip()
            try:
                cel_tit.Font.Bold = True
                cel_tit.Font.Size = 13
            except Exception:
                pass
            fila_titulo = 1
            fila_enc = 2
        else:
            fila_titulo = None
            fila_enc = 1

        fila_ini_datos = fila_enc + 1
        fila_fin = fila_enc + n_filas_datos

        _ultima_tabla_excel_info = {
            "hoja": hoja.Name,
            "fila_titulo": fila_titulo,
            "fila_encabezado": fila_enc,
            "fila_ini_datos": fila_ini_datos,
            "fila_fin": fila_fin,
            "col_ini": col_ini,
            "col_fin": col_ini,
            "encabezados": [],
        }

        if titulo_encabezado and str(titulo_encabezado).strip():
            acciones.hablar(
                f"Listo, escribí el encabezado {str(titulo_encabezado).strip()} en Excel. "
                "¿Cuál será el nombre de la primera columna?"
            )
        else:
            acciones.hablar(
                "Empezamos a crear la tabla en Excel. ¿Cuál será el nombre de la primera columna?"
            )
    except Exception as e:
        print(f"[Error iniciar tabla Excel]: {e}")
        acciones.hablar("No pude iniciar la tabla en Excel.")
    finally:
        pythoncom.CoUninitialize()


def agregar_columna_tabla_excel(nombre_columna, es_primera=False):
    global _ultima_tabla_excel_info
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=True)
        app.Visible = True
        if app.Workbooks.Count == 0:
            app.Workbooks.Add()

        hoja = app.ActiveSheet
        if not _ultima_tabla_excel_info or _ultima_tabla_excel_info.get("hoja") != hoja.Name:
            _ultima_tabla_excel_info = {
                "hoja": hoja.Name,
                "fila_titulo": None,
                "fila_encabezado": 1,
                "fila_ini_datos": 2,
                "fila_fin": 6,
                "col_ini": 1,
                "col_fin": 0,
                "encabezados": [],
            }

        info = _ultima_tabla_excel_info
        fila_enc = info["fila_encabezado"]
        col_ini = info["col_ini"]

        if es_primera or not info["encabezados"]:
            col_destino = col_ini
            ordinal_txt = "primera"
        else:
            col_destino = max(col_ini, info["col_fin"]) + 1
            ordinal_txt = f"número {col_destino - col_ini + 1}"

        nombre_limpio = str(nombre_columna or "").strip() or f"Columna {col_destino - col_ini + 1}"
        cel = hoja.Cells(fila_enc, col_destino)
        cel.Value = nombre_limpio

        info["col_fin"] = max(info.get("col_fin", col_ini), col_destino)
        if col_destino - col_ini >= len(info["encabezados"]):
            while len(info["encabezados"]) < (col_destino - col_ini):
                info["encabezados"].append(f"Columna {len(info['encabezados']) + 1}")
            info["encabezados"].append(nombre_limpio)
        else:
            info["encabezados"][col_destino - col_ini] = nombre_limpio

        try:
            hoja.Columns.AutoFit()
        except Exception:
            pass
        hoja.Cells(info["fila_ini_datos"], col_destino).Select()

        acciones.hablar(
            f"Listo, creé la {ordinal_txt} columna llamada {nombre_limpio}. "
            "¿Quieres agregar otra columna?"
        )
    except Exception as e:
        print(f"[Error agregar columna Excel]: {e}")
        acciones.hablar("No pude agregar esa columna a la tabla.")
    finally:
        pythoncom.CoUninitialize()


def finalizar_columnas_tabla_excel():
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("Listo, no agregamos más columnas.")
            return

        hoja = app.ActiveSheet
        info = _sincronizar_limites_tabla_excel(hoja)
        if info and info.get("encabezados"):
            _convertir_a_tabla_real_excel(hoja, info)
            hoja.Cells(info["fila_ini_datos"], info["col_ini"]).Select()
            cols_txt = ", ".join(info["encabezados"])
            acciones.hablar(
                f"Perfecto, creé una tabla real de Excel con filtros y formato, "
                f"con las columnas: {cols_txt}. "
                "Ya puede rellenar datos, crear un correlativo o pedirme cálculos."
            )
        else:
            acciones.hablar("Perfecto, dejamos la tabla lista así.")
    except Exception as e:
        print(f"[Error finalizar tabla Excel]: {e}")
        acciones.hablar("Perfecto, dejamos la tabla lista.")
    finally:
        pythoncom.CoUninitialize()


def crear_correlativo_primera_columna_excel(cantidad=None):
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta.")
            return

        hoja = app.ActiveSheet
        info = _sincronizar_limites_tabla_excel(hoja)
        if not info:
            rango = hoja.UsedRange
            fila_ini = (rango.Row + 1) if rango else 2
            fila_fin = (rango.Row + rango.Rows.Count - 1) if (rango and rango.Rows.Count > 1) else (fila_ini + 4)
            col_primera = rango.Column if rango else 1
        else:
            fila_ini = info["fila_ini_datos"]
            fila_fin = max(fila_ini, info["fila_fin"])
            col_primera = info["col_ini"]

        if cantidad and int(cantidad) > 0:
            fila_fin = fila_ini + int(cantidad) - 1

        contador = 1
        for r in range(fila_ini, fila_fin + 1):
            hoja.Cells(r, col_primera).Value = contador
            contador += 1

        if _ultima_tabla_excel_info and _ultima_tabla_excel_info.get("hoja") == hoja.Name:
            _ultima_tabla_excel_info["fila_fin"] = max(_ultima_tabla_excel_info["fila_fin"], fila_fin)
            _convertir_a_tabla_real_excel(hoja, _ultima_tabla_excel_info)

        total_items = contador - 1
        col_letra = _letra_columna(col_primera)
        acciones.hablar(
            f"Listo, creé un correlativo del 1 al {total_items} en la primera columna, "
            f"desde {col_letra}{fila_ini} hasta {col_letra}{fila_fin}."
        )
    except Exception as e:
        print(f"[Error correlativo Excel]: {e}")
        acciones.hablar("No pude crear el correlativo en la primera columna.")
    finally:
        pythoncom.CoUninitialize()


def _resolver_referencia_relativa_excel(hoja, desc_col="", desc_fila=""):
    info = _sincronizar_limites_tabla_excel(hoja)
    rango_used = hoja.UsedRange

    if info:
        c_ini = info["col_ini"]
        c_fin = info["col_fin"]
        r_ini = info["fila_ini_datos"]
        r_fin = info["fila_fin"]
        encabezados = info["encabezados"]
    else:
        c_ini = rango_used.Column if rango_used else 1
        c_fin = (rango_used.Column + rango_used.Columns.Count - 1) if rango_used else 1
        r_ini = (rango_used.Row + 1) if (rango_used and rango_used.Rows.Count > 1) else 2
        r_fin = (rango_used.Row + rango_used.Rows.Count - 1) if rango_used else 2
        encabezados = [
            str(hoja.Cells(max(1, r_ini - 1), c).Value or _letra_columna(c)).strip()
            for c in range(c_ini, c_fin + 1)
        ]

    col_lim = _limpiar(desc_col)
    col_idx = None
    col_label = ""
    if "ultima columna" in col_lim or ("ultimo" in col_lim and "columna" in col_lim):
        col_idx = c_fin
        col_label = "última columna"
    elif "primera columna" in col_lim or ("primer" in col_lim and "columna" in col_lim):
        col_idx = c_ini
        col_label = "primera columna"
    elif col_lim:
        for i, enc in enumerate(encabezados):
            if _coincide_encabezado(enc, col_lim):
                col_idx = c_ini + i
                col_label = enc
                break

    fila_lim = _limpiar(desc_fila)
    fila_idx = None
    fila_label = ""
    if "ultima fila" in fila_lim or ("ultimo" in fila_lim and "fila" in fila_lim):
        fila_idx = r_fin
        fila_label = "última fila"
    elif "primera fila" in fila_lim or ("primer" in fila_lim and "fila" in fila_lim):
        fila_idx = r_ini
        fila_label = "primera fila"
    elif fila_lim.isdigit():
        offset = max(1, int(fila_lim))
        fila_idx = min(r_fin, r_ini + offset - 1)
        fila_label = f"fila {offset}"

    return col_idx, fila_idx, col_label, fila_label, r_ini, r_fin, c_ini, c_fin


def operar_rango_relativo_excel(operacion="suma", columna_ref="ultima columna", fila_inicio_ref="primera fila", fila_fin_ref="ultima fila", destino_ref=None):
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta.")
            return

        hoja = app.ActiveSheet
        col_idx, f_ini, col_lbl, _, r_ini_tabla, r_fin_tabla, _, _ = _resolver_referencia_relativa_excel(
            hoja, desc_col=columna_ref, desc_fila=fila_inicio_ref
        )
        _, f_fin, _, _, _, _, _, _ = _resolver_referencia_relativa_excel(
            hoja, desc_col=columna_ref, desc_fila=fila_fin_ref
        )

        col_final = col_idx or (hoja.UsedRange.Column + hoja.UsedRange.Columns.Count - 1)
        fila_1 = f_ini or r_ini_tabla
        fila_2 = f_fin or r_fin_tabla
        if fila_1 > fila_2:
            fila_1, fila_2 = fila_2, fila_1

        letra_col = _letra_columna(col_final)
        rango_str = f"{letra_col}{fila_1}:{letra_col}{fila_2}"

        if destino_ref and str(destino_ref).strip():
            dest_str = re.sub(r"[^A-Za-z0-9]", "", str(destino_ref)).upper()
        else:
            dest_str = f"{letra_col}{fila_2 + 1}"

        sep = _resolver_separador_excel(app)
        op = _limpiar(operacion)
        if op in ("promedio", "media"):
            formula = f"=PROMEDIO({rango_str})"
            formula_en = f"=AVERAGE({rango_str})"
            desc_op = "promedio"
        elif op in ("maximo", "max", "mayor"):
            formula = f"=MAX({rango_str})"
            formula_en = f"=MAX({rango_str})"
            desc_op = "máximo"
        elif op in ("minimo", "min", "menor"):
            formula = f"=MIN({rango_str})"
            formula_en = f"=MIN({rango_str})"
            desc_op = "mínimo"
        elif op in ("contar", "cuenta"):
            formula = f"=CONTAR({rango_str})"
            formula_en = f"=COUNT({rango_str})"
            desc_op = "conteo"
        else:
            formula = f"=SUMA({rango_str})"
            formula_en = f"=SUM({rango_str})"
            desc_op = "suma"

        cel_dest = hoja.Range(dest_str)
        try:
            cel_dest.FormulaLocal = formula.replace(";", sep)
        except Exception:
            cel_dest.Formula = formula_en.replace(";", sep)

        val_calc = cel_dest.Value
        rango_voz = f"{letra_col}{fila_1} hasta {letra_col}{fila_2}"
        desc_col_voz = col_lbl or f"columna {letra_col}"
        if val_calc is not None and _es_numero(val_calc):
            acciones.hablar(
                f"Listo, apliqué la {desc_op} de {desc_col_voz} ({rango_voz}) en la casilla {dest_str}. "
                f"El resultado es {_formato_numero_voz(val_calc)}."
            )
        else:
            acciones.hablar(f"Listo, puse la {desc_op} de {desc_col_voz} ({rango_voz}) en la casilla {dest_str}.")
    except Exception as e:
        print(f"[Error rango relativo Excel]: {e}")
        acciones.hablar("No pude calcular ese rango en la tabla de Excel.")
    finally:
        pythoncom.CoUninitialize()


def crear_tabla_excel(filas=3, columnas=3, encabezados=None):
    global _ultima_tabla_excel_info
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=True)
        app.Visible = True
        if app.Workbooks.Count == 0:
            app.Workbooks.Add()

        hoja = app.ActiveSheet
        lista_enc = [str(e).strip() for e in (encabezados or []) if str(e).strip()]
        n_cols = max(1, min(int(columnas or len(lista_enc) or 3), 20))
        if lista_enc and len(lista_enc) > n_cols:
            n_cols = min(len(lista_enc), 20)
        n_filas_datos = max(2, min(int(filas or 3) - 1 if int(filas or 3) > 2 else 3, 50))

        fila_enc = 1
        col_ini = 1

        for c in range(n_cols):
            titulo_col = lista_enc[c] if c < len(lista_enc) else f"Columna {c + 1}"
            celda = hoja.Cells(fila_enc, col_ini + c)
            celda.Value = titulo_col

        encabezados_reales = [
            str(hoja.Cells(fila_enc, col_ini + c).Value).strip()
            for c in range(n_cols)
        ]
        info = {
            "hoja": hoja.Name,
            "fila_titulo": None,
            "fila_encabezado": fila_enc,
            "fila_ini_datos": fila_enc + 1,
            "fila_fin": fila_enc + n_filas_datos,
            "col_ini": col_ini,
            "col_fin": col_ini + n_cols - 1,
            "encabezados": encabezados_reales,
        }
        lo = _convertir_a_tabla_real_excel(hoja, info)
        if lo is not None:
            info["nombre_tabla"] = str(lo.Name)
        _ultima_tabla_excel_info = info
        hoja.Cells(fila_enc + 1, col_ini).Select()

        acciones.hablar(
            f"Listo, creé una tabla real en Excel con filtros activos y {n_cols} columnas: "
            f"{', '.join(encabezados_reales)}."
        )
    except Exception as e:
        print(f"[Error crear tabla Excel]: {e}")
        acciones.hablar("No pude crear la tabla en Excel.")
    finally:
        pythoncom.CoUninitialize()


def rellenar_celda_excel_tabla(valor, fila_datos=1, columna=None, fuera_de_tabla=False):
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta.")
            return

        hoja = app.ActiveSheet
        info = _sincronizar_limites_tabla_excel(hoja)
        fila_enc = info["fila_encabezado"] if info else 1
        fila_ini_datos = info["fila_ini_datos"] if info else 2
        col_ini = info["col_ini"] if info else 1
        max_cols = info["col_fin"] if info else max(1, hoja.UsedRange.Column + hoja.UsedRange.Columns.Count - 1)

        col_idx = None
        etiqueta_col = ""

        if columna is not None and str(columna).strip() != "":
            col_lim = _limpiar(columna)
            if "ultima columna" in col_lim:
                col_idx = max_cols
            elif "primera columna" in col_lim:
                col_idx = col_ini
            elif isinstance(columna, int) or str(columna).strip().isdigit():
                col_idx = col_ini + int(columna) - 1
            else:
                for c in range(col_ini, max_cols + 1):
                    enc = hoja.Cells(fila_enc, c).Value
                    if _coincide_encabezado(enc, col_lim):
                        col_idx = c
                        etiqueta_col = str(enc).strip()
                        break

        if not col_idx:
            col_idx = app.ActiveCell.Column

        if not etiqueta_col:
            etiqueta_col = str(hoja.Cells(fila_enc, col_idx).Value or "").strip() or _letra_columna(col_idx)

        fila_lim = _limpiar(str(fila_datos))
        if fuera_de_tabla:
            num_f = int(re.sub(r"\D", "", fila_lim) or "1")
            fila_real = max(1, num_f)
            fila_mostrada = fila_real
        else:
            if "ultima fila" in fila_lim and info:
                fila_real = max(fila_ini_datos, info["fila_fin"])
            elif "primera fila" in fila_lim:
                fila_real = fila_ini_datos
            else:
                num_f = int(re.sub(r"\D", "", fila_lim) or "1")
                if num_f > fila_enc:
                    fila_real = num_f
                else:
                    fila_real = fila_ini_datos + max(0, num_f - 1)
            fila_mostrada = fila_real - fila_enc

        valor_final = _a_numero(valor) if _es_numero(valor) else str(valor).strip()
        celda = hoja.Cells(fila_real, col_idx)
        celda.Value = valor_final
        celda.Select()

        if info and not fuera_de_tabla:
            info["fila_fin"] = max(info["fila_fin"], fila_real)
            info["col_fin"] = max(info["col_fin"], col_idx)
            _convertir_a_tabla_real_excel(hoja, info)

        acciones.hablar(
            f"Listo, en la fila {fila_mostrada} de la tabla, columna {etiqueta_col}, "
            f"casilla {celda.Address(False, False)}, puse {_formato_numero_voz(valor_final)}."
        )
    except Exception as e:
        print(f"[Error rellenar tabla Excel]: {e}")
        acciones.hablar("No pude rellenar esa casilla en Excel.")
    finally:
        pythoncom.CoUninitialize()


def escribir_formula_rango_excel(destino, origen, operacion="suma"):
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta.")
            return

        hoja = app.ActiveSheet
        celda_dest = re.sub(r"[^A-Za-z0-9]", "", str(destino or "")).upper()
        rango_orig = re.sub(r"[^A-Za-z0-9:]", "", str(origen or "")).upper()
        if not celda_dest or not rango_orig:
            acciones.hablar("Indica la casilla destino y el rango de casillas, por ejemplo de C2 hasta C9.")
            return

        sep = _resolver_separador_excel(app)
        op = _limpiar(operacion)

        if op in ("promedio", "media"):
            formula = f"=PROMEDIO({rango_orig})"
            desc_op = "promedio"
        elif op in ("maximo", "max", "mayor"):
            formula = f"=MAX({rango_orig})"
            desc_op = "máximo"
        elif op in ("minimo", "min", "menor"):
            formula = f"=MIN({rango_orig})"
            desc_op = "mínimo"
        elif op in ("contar", "cuenta"):
            formula = f"=CONTAR({rango_orig})"
            desc_op = "conteo"
        else:
            formula = f"=SUMA({rango_orig})"
            desc_op = "suma"

        rango_obj = hoja.Range(celda_dest)
        try:
            rango_obj.FormulaLocal = formula
        except Exception:
            rango_obj.Formula = formula.replace("SUMA(", "SUM(").replace("PROMEDIO(", "AVERAGE(").replace(";", sep)

        valor_calc = rango_obj.Value
        rango_voz = rango_orig.replace(":", " hasta ")
        if valor_calc is not None and _es_numero(valor_calc):
            acciones.hablar(
                f"Listo, puse en la casilla {celda_dest} la {desc_op} desde {rango_voz}. "
                f"El resultado actual es {_formato_numero_voz(valor_calc)}."
            )
        else:
            acciones.hablar(f"Listo, puse en la casilla {celda_dest} la {desc_op} desde {rango_voz}.")
    except Exception as e:
        print(f"[Error formula Excel]: {e}")
        acciones.hablar("No pude escribir la fórmula en esa casilla de Excel.")
    finally:
        pythoncom.CoUninitialize()


def leer_celda_o_rango_excel(referencia=None):
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta.")
            return

        hoja = app.ActiveSheet
        if not referencia:
            leer_celda_actual()
            return

        ref_limpia = re.sub(r"[^A-Za-z0-9:]", "", str(referencia)).upper()
        rango = hoja.Range(ref_limpia)

        if ":" not in ref_limpia and rango.Count == 1:
            fila = rango.Row
            col = rango.Column
            valor = rango.Value
            enc_col = hoja.Cells(1, col).Value if fila > 1 else None
            enc_fila = hoja.Cells(fila, 1).Value if col > 1 else None
            ctx = []
            if enc_fila is not None and str(enc_fila).strip() and col > 1:
                ctx.append(f"fila {str(enc_fila).strip()}")
            if enc_col is not None and str(enc_col).strip() and fila > 1:
                ctx.append(f"columna {str(enc_col).strip()}")
            ctx_txt = f" ({', '.join(ctx)})" if ctx else ""

            if valor is None or str(valor).strip() == "":
                acciones.hablar(f"La casilla {ref_limpia}{ctx_txt} está vacía.")
            else:
                acciones.hablar(f"En la casilla {ref_limpia}{ctx_txt} el valor es {_formato_numero_voz(valor)}.")
            return

        valores = rango.Value
        if not isinstance(valores, tuple):
            acciones.hablar(f"En {ref_limpia}: {_formato_numero_voz(valores)}.")
            return

        elementos = []
        for fila_vals in valores:
            if isinstance(fila_vals, tuple):
                for v in fila_vals:
                    if v is not None and str(v).strip() != "":
                        elementos.append(_formato_numero_voz(v))
            elif fila_vals is not None and str(fila_vals).strip() != "":
                elementos.append(_formato_numero_voz(fila_vals))

        if not elementos:
            acciones.hablar(f"El rango {ref_limpia} está vacío.")
        else:
            rango_voz = ref_limpia.replace(":", " hasta ")
            acciones.hablar(f"Valores de {rango_voz}: " + ", ".join(elementos[:20]) + ".")
    except Exception as e:
        print(f"[Error leer referencia Excel]: {e}")
        acciones.hablar("No pude leer esa casilla o rango en Excel.")
    finally:
        pythoncom.CoUninitialize()


def resumen_general_excel():
    global _ultimo_resumen_excel
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta en este momento.")
            return

        hoja = app.ActiveSheet
        libro = app.ActiveWorkbook
        encabezados, filas_datos, nombre_origen = _extraer_matriz_tabla_excel(hoja)
        if not encabezados:
            acciones.hablar(f"La hoja {hoja.Name} está vacía.")
            return

        num_filas = len(filas_datos)
        num_cols = len(encabezados)
        partes = [
            f"Resumen de {nombre_origen} en {libro.Name}, hoja {hoja.Name}.",
            f"Tiene {num_cols} columnas y {num_filas} filas de datos.",
            f"Columnas: {', '.join(encabezados[:8])}{' y más' if num_cols > 8 else ''}."
        ]

        for c in range(num_cols):
            nums = []
            for fila in filas_datos:
                if c < len(fila) and fila[c] and _es_numero(fila[c]):
                    try:
                        nums.append(_a_numero(fila[c]))
                    except Exception:
                        pass
            if len(nums) >= 2:
                total_c = sum(nums)
                prom_c = total_c / len(nums)
                partes.append(
                    f"En {encabezados[c]}: suma total {_formato_numero_voz(total_c)}, "
                    f"promedio {_formato_numero_voz(prom_c)}, "
                    f"máximo {_formato_numero_voz(max(nums))} y mínimo {_formato_numero_voz(min(nums))}."
                )
                if len(partes) >= 7:
                    break

        num_graficos = hoja.ChartObjects().Count
        if num_graficos > 0:
            partes.append(f"Hay {num_graficos} {'gráfico' if num_graficos == 1 else 'gráficos'} en la hoja.")

        mensaje = " ".join(partes)
        _ultimo_resumen_excel = mensaje
        acciones.hablar(mensaje, esperar=False)
    except Exception as e:
        print(f"[Error Excel resumen]: {e}")
        acciones.hablar("No pude leer el resumen de la planilla de Excel.")
    finally:
        pythoncom.CoUninitialize()


def leer_celda_actual():
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta.")
            return

        hoja = app.ActiveSheet
        celda = app.ActiveCell
        fila = celda.Row
        col = celda.Column
        ref = celda.Address(False, False)
        valor = celda.Value

        enc_col = hoja.Cells(1, col).Value if fila > 1 else None
        enc_fila = hoja.Cells(fila, 1).Value if col > 1 else None

        contexto = []
        if enc_fila is not None and str(enc_fila).strip() and col > 1:
            contexto.append(f"fila {str(enc_fila).strip()}")
        if enc_col is not None and str(enc_col).strip() and fila > 1:
            contexto.append(f"columna {str(enc_col).strip()}")

        ctx_txt = f" ({', '.join(contexto)})" if contexto else ""
        if valor is None or str(valor).strip() == "":
            acciones.hablar(f"Celda {ref}{ctx_txt} está vacía.")
        else:
            acciones.hablar(f"Celda {ref}{ctx_txt}: {_formato_numero_voz(valor)}.")
    except Exception as e:
        print(f"[Error leer celda]: {e}")
        acciones.hablar("No pude leer la celda actual.")
    finally:
        pythoncom.CoUninitialize()


def mover_celda_excel(referencia=None, d_fila=0, d_col=0):
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta.")
            return

        hoja = app.ActiveSheet
        if referencia:
            ref_limpia = re.sub(r"[^A-Za-z0-9]", "", str(referencia)).upper()
            hoja.Range(ref_limpia).Select()
        else:
            actual = app.ActiveCell
            nueva_fila = max(1, actual.Row + int(d_fila))
            nueva_col = max(1, actual.Column + int(d_col))
            hoja.Cells(nueva_fila, nueva_col).Select()

        leer_celda_actual()
    except Exception as e:
        print(f"[Error mover celda]: {e}")
        acciones.hablar("No pude moverme a esa casilla en Excel.")
    finally:
        pythoncom.CoUninitialize()


def escribir_celda_excel(valor, referencia=None, fuera_de_tabla=False):
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta.")
            return

        hoja = app.ActiveSheet
        info = _sincronizar_limites_tabla_excel(hoja)

        if referencia:
            ref_limpia = re.sub(r"[^A-Za-z0-9]", "", str(referencia)).upper()
            celda = hoja.Range(ref_limpia)
            if info and not fuera_de_tabla and celda.Row == info["fila_encabezado"]:
                celda = hoja.Cells(info["fila_ini_datos"], celda.Column)
            celda.Select()
        else:
            celda = app.ActiveCell

        celda.Value = _a_numero(valor) if _es_numero(valor) else str(valor).strip()
        if info and not fuera_de_tabla:
            info["fila_fin"] = max(info["fila_fin"], celda.Row)
            info["col_fin"] = max(info["col_fin"], celda.Column)
            _convertir_a_tabla_real_excel(hoja, info)

        acciones.hablar(f"Escrito {_formato_numero_voz(celda.Value)} en la celda {celda.Address(False, False)}.")
    except Exception as e:
        print(f"[Error escribir celda]: {e}")
        acciones.hablar("No pude escribir en esa celda de Excel.")
    finally:
        pythoncom.CoUninitialize()


def analizar_graficos_excel():
    global _ultimo_resumen_grafico
    pythoncom.CoInitialize()
    try:
        app = _excel_app(abrir_si_no_existe=False)
        if not app or app.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta.")
            return

        hoja = app.ActiveSheet
        graficos = hoja.ChartObjects()
        total = graficos.Count
        if total == 0:
            acciones.hablar(f"No encontré gráficos en la hoja {hoja.Name}.")
            return

        descripciones = [f"En la hoja {hoja.Name} hay {total} {'gráfico' if total == 1 else 'gráficos'}."]
        for idx in range(1, total + 1):
            co = graficos.Item(idx)
            chart = co.Chart
            titulo = ""
            try:
                if chart.HasTitle and chart.ChartTitle and chart.ChartTitle.Text:
                    titulo = str(chart.ChartTitle.Text).strip()
            except Exception:
                titulo = ""

            etiqueta_g = f"Gráfico {idx}" + (f" titulado {titulo}" if titulo else "")
            series_resumen = []
            try:
                sc = chart.SeriesCollection()
                for s_idx in range(1, min(sc.Count, 4) + 1):
                    serie = sc.Item(s_idx)
                    nombre_s = str(serie.Name).strip() if serie.Name else f"Serie {s_idx}"
                    vals = list(serie.Values) if serie.Values is not None else []
                    nums = [float(v) for v in vals if v is not None and _es_numero(v)]
                    if nums:
                        mayor = max(nums)
                        menor = min(nums)
                        pos_max = nums.index(mayor) + 1
                        pos_min = nums.index(menor) + 1
                        series_resumen.append(
                            f"{nombre_s}: mayor valor {_formato_numero_voz(mayor)} en punto {pos_max}, "
                            f"y menor {_formato_numero_voz(menor)} en punto {pos_min}"
                        )
            except Exception:
                pass

            if series_resumen:
                descripciones.append(f"{etiqueta_g}. " + ". ".join(series_resumen) + ".")
            else:
                descripciones.append(f"{etiqueta_g} presente en la hoja.")

        texto = " ".join(descripciones)
        _ultimo_resumen_grafico = texto
        acciones.hablar(texto, esperar=False)
    except Exception as e:
        print(f"[Error graficos Excel]: {e}")
        acciones.hablar("No pude analizar los gráficos de la hoja.")
    finally:
        pythoncom.CoUninitialize()


def _obtener_tabla_word_objetivo(app, indice_tabla=1):
    doc = app.ActiveDocument
    if doc.Tables.Count == 0:
        return None
    if indice_tabla and 1 <= int(indice_tabla) <= doc.Tables.Count:
        return doc.Tables.Item(int(indice_tabla))
    return doc.Tables.Item(1)


def crear_tabla_word(filas=3, columnas=3, encabezados=None, titulo_encabezado=None):
    global _ultima_tabla_word
    pythoncom.CoInitialize()
    try:
        app = _word_app(abrir_si_no_existe=True)
        if app.Documents.Count == 0:
            app.Documents.Add()

        doc = app.ActiveDocument
        rango = app.Selection.Range

        if titulo_encabezado and str(titulo_encabezado).strip():
            rango.InsertAfter(str(titulo_encabezado).strip() + "\r")
            rango = doc.Paragraphs.Last.Range

        lista_enc = [str(e).strip() for e in (encabezados or []) if str(e).strip()]
        n_cols = max(1, min(int(columnas or len(lista_enc) or 3), 20))
        if lista_enc and len(lista_enc) > n_cols:
            n_cols = min(len(lista_enc), 20)

        n_filas = max(2, min(int(filas or 3), 50))

        tabla = doc.Tables.Add(Range=rango, NumRows=n_filas, NumColumns=n_cols)
        try:
            tabla.Borders.Enable = True
        except Exception:
            pass

        for c_idx, texto_enc in enumerate(lista_enc[:n_cols], 1):
            tabla.Cell(1, c_idx).Range.Text = texto_enc

        _ultima_tabla_word = tabla
        if lista_enc:
            acciones.hablar(
                f"Tabla creada en Word con {n_filas} filas y {n_cols} columnas. "
                f"Encabezados: {', '.join(lista_enc[:n_cols])}."
            )
        else:
            acciones.hablar(f"Tabla creada en Word con {n_filas} filas y {n_cols} columnas.")
    except Exception as e:
        print(f"[Error crear tabla Word]: {e}")
        acciones.hablar("No pude crear la tabla en Word.")
    finally:
        pythoncom.CoUninitialize()


def _buscar_columna_por_nombre(tabla, nombre_columna):
    objetivo = _limpiar(nombre_columna)
    if not objetivo:
        return None
    n_cols = tabla.Columns.Count
    for c in range(1, n_cols + 1):
        enc = _limpiar(_limpiar_texto_celda(tabla.Cell(1, c).Range.Text))
        if enc and (enc == objetivo or objetivo in enc or enc in objetivo):
            return c
    return None


def rellenar_celda_tabla_word(valor, fila_datos=1, columna=None, indice_tabla=1):
    pythoncom.CoInitialize()
    try:
        app = _word_app(abrir_si_no_existe=False)
        if not app or app.Documents.Count == 0:
            acciones.hablar("No hay ningún documento de Word abierto.")
            return

        tabla = _obtener_tabla_word_objetivo(app, indice_tabla=indice_tabla)
        if not tabla:
            acciones.hablar("No encontré ninguna tabla en el documento de Word.")
            return

        fila_real = max(2, int(fila_datos or 1) + 1)
        while tabla.Rows.Count < fila_real:
            tabla.Rows.Add()

        col_idx = None
        etiqueta_col = ""
        if columna is not None:
            if isinstance(columna, int) or str(columna).strip().isdigit():
                col_idx = int(columna)
            else:
                col_idx = _buscar_columna_por_nombre(tabla, columna)
                etiqueta_col = str(columna).strip()

        if not col_idx or not (1 <= col_idx <= tabla.Columns.Count):
            acciones.hablar(f"No encontré la columna {columna or ''} en la tabla.")
            return

        if not etiqueta_col:
            etiqueta_col = _limpiar_texto_celda(tabla.Cell(1, col_idx).Range.Text) or f"columna {col_idx}"

        texto_valor = str(valor).strip()
        tabla.Cell(fila_real, col_idx).Range.Text = texto_valor

        acciones.hablar(
            f"Listo, en la fila {fila_real - 1} de {etiqueta_col} puse: {texto_valor}."
        )
    except Exception as e:
        print(f"[Error rellenar celda Word]: {e}")
        acciones.hablar("No pude rellenar esa casilla de la tabla en Word.")
    finally:
        pythoncom.CoUninitialize()


def explicar_tabla_detallada_word(indice_tabla=1):
    pythoncom.CoInitialize()
    try:
        app = _word_app(abrir_si_no_existe=False)
        if not app or app.Documents.Count == 0:
            acciones.hablar("No hay ningún documento de Word abierto.")
            return

        doc = app.ActiveDocument
        total_tablas = doc.Tables.Count
        if total_tablas == 0:
            acciones.hablar("El documento actual de Word no tiene tablas.")
            return

        tabla = _obtener_tabla_word_objetivo(app, indice_tabla=indice_tabla)
        n_filas = tabla.Rows.Count
        n_cols = tabla.Columns.Count

        encabezados = []
        for c in range(1, n_cols + 1):
            txt = _limpiar_texto_celda(tabla.Cell(1, c).Range.Text)
            encabezados.append(txt if txt else f"columna {c}")

        partes = [
            f"La tabla en Word tiene {n_filas} filas en total y {n_cols} columnas.",
            f"Sus columnas son: {', '.join(encabezados)}."
        ]

        filas_de_datos = max(0, n_filas - 1)
        if filas_de_datos == 0:
            partes.append("Por ahora solo tiene la fila de encabezados y no tiene filas de datos cargadas.")
        else:
            partes.append(f"Tiene {filas_de_datos} {'fila de datos' if filas_de_datos == 1 else 'filas de datos'}:")
            for r in range(2, min(n_filas, 16) + 1):
                campos = []
                for c in range(1, n_cols + 1):
                    val = _limpiar_texto_celda(tabla.Cell(r, c).Range.Text)
                    val_voz = val if val else "vacío"
                    campos.append(f"{encabezados[c - 1]}: {val_voz}")
                partes.append(f"En la fila {r - 1}, " + "; ".join(campos) + ".")

            if n_filas - 1 > 15:
                partes.append(f"Hay {n_filas - 1 - 15} filas adicionales más abajo.")

        acciones.hablar(" ".join(partes), esperar=False)
    except Exception as e:
        print(f"[Error explicar tabla Word]: {e}")
        acciones.hablar("No pude explicar el detalle de la tabla en Word.")
    finally:
        pythoncom.CoUninitialize()


def guardar_documento_activo():
    pythoncom.CoInitialize()
    try:
        app_excel = _excel_app(abrir_si_no_existe=False)
        if app_excel and app_excel.Workbooks.Count > 0:
            libro = app_excel.ActiveWorkbook
            libro.Save()
            acciones.hablar(f"Planilla {libro.Name} guardada.")
            return

        app_word = _word_app(abrir_si_no_existe=False)
        if app_word and app_word.Documents.Count > 0:
            doc = app_word.ActiveDocument
            doc.Save()
            acciones.hablar(f"Documento {doc.Name} guardado.")
            return

        acciones.hablar("No encontré un documento abierto de Word o Excel para guardar.")
    except Exception as e:
        print(f"[Error guardar Office]: {e}")
        acciones.hablar("No pude guardar el archivo. Si es nuevo, guárdalo primero con un nombre.")
    finally:
        pythoncom.CoUninitialize()


def listar_ventanas_abiertas():
    """Lee en voz alta las ventanas visibles con título en Windows y las guarda en memoria."""
    pythoncom.CoInitialize()
    try:
        import win32gui
        ventanas = []

        def _enum_cb(hwnd, _):
            if win32gui.IsWindowVisible(hwnd):
                titulo = win32gui.GetWindowText(hwnd).strip()
                if titulo and titulo not in ("Program Manager", "Settings"):
                    ventanas.append((hwnd, titulo))
            return True

        win32gui.EnumWindows(_enum_cb, None)
        acciones.ultimas_ventanas = ventanas

        if not ventanas:
            acciones.hablar("No encontré ventanas abiertas con título.")
            return

        resumen = ", ".join(f"{i}: {t}" for i, (_, t) in enumerate(ventanas[:10], 1))
        extra = f" Hay {len(ventanas)} ventanas en total." if len(ventanas) > 10 else ""
        acciones.hablar(f"Tienes estas ventanas abiertas: {resumen}.{extra}", esperar=False)
    except Exception as e:
        print(f"[Error listar ventanas]: {e}")
        acciones.hablar("No pude consultar las ventanas abiertas en este momento.")
    finally:
        pythoncom.CoUninitialize()


def activar_ventana_por_texto(objetivo):
    """Trae al frente una ventana abierta por número de la lista anterior o por nombre/programa."""
    pythoncom.CoInitialize()
    try:
        import win32con
        import win32gui

        ventanas = getattr(acciones, "ultimas_ventanas", None)
        if not ventanas:
            listar_ventanas_abiertas()
            ventanas = getattr(acciones, "ultimas_ventanas", [])

        lim = _limpiar(objetivo)
        hwnd_elegido = None
        titulo_elegido = ""

        if lim.isdigit():
            idx = int(lim)
            if 1 <= idx <= len(ventanas):
                hwnd_elegido, titulo_elegido = ventanas[idx - 1]
        else:
            for hwnd, titulo in ventanas:
                if lim and lim in _limpiar(titulo):
                    hwnd_elegido, titulo_elegido = hwnd, titulo
                    break

        if not hwnd_elegido:
            acciones.hablar(f"No encontré una ventana abierta que coincida con {objetivo}.")
            return

        if win32gui.IsIconic(hwnd_elegido):
            win32gui.ShowWindow(hwnd_elegido, win32con.SW_RESTORE)
        win32gui.SetForegroundWindow(hwnd_elegido)
        acciones.hablar(f"Listo, pasé a {titulo_elegido}.")
    except Exception as e:
        print(f"[Error activar ventana]: {e}")
        acciones.hablar("No pude cambiar a esa ventana.")
    finally:
        pythoncom.CoUninitialize()


def minimizar_ventana_activa(objetivo=None):
    """Minimiza la ventana activa o una ventana indicada por nombre."""
    pythoncom.CoInitialize()
    try:
        import win32con
        import win32gui

        hwnd = None
        if objetivo and str(objetivo).strip():
            lim = _limpiar(objetivo)
            for h, t in getattr(acciones, "ultimas_ventanas", []):
                if lim in _limpiar(t):
                    hwnd = h
                    break
        if not hwnd:
            hwnd = win32gui.GetForegroundWindow()

        if hwnd:
            titulo = win32gui.GetWindowText(hwnd)
            win32gui.ShowWindow(hwnd, win32con.SW_MINIMIZE)
            acciones.hablar(f"Minimicé {titulo or 'la ventana'}.")
    except Exception as e:
        print(f"[Error minimizar ventana]: {e}")
        acciones.hablar("No pude minimizar la ventana.")
    finally:
        pythoncom.CoUninitialize()


def cerrar_ventana_objetivo(objetivo=None):
    """Cierra la ventana activa o una ventana indicada por nombre."""
    pythoncom.CoInitialize()
    try:
        import win32con
        import win32gui

        hwnd = None
        if objetivo and str(objetivo).strip():
            lim = _limpiar(objetivo)
            for h, t in getattr(acciones, "ultimas_ventanas", []):
                if lim in _limpiar(t):
                    hwnd = h
                    break
        if not hwnd:
            hwnd = win32gui.GetForegroundWindow()

        if hwnd:
            titulo = win32gui.GetWindowText(hwnd)
            win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
            acciones.hablar(f"Cerré {titulo or 'la ventana'}.")
    except Exception as e:
        print(f"[Error cerrar ventana]: {e}")
        acciones.hablar("No pude cerrar la ventana.")
    finally:
        pythoncom.CoUninitialize()


def copiar_tabla_excel_a_word(ajustar_al_ancho_pagina=True, orientacion_horizontal=False):
    """
    Selecciona la tabla o rango de datos de Excel, lo copia manteniendo formato y columnas,
    lo pega en Word y redimensiona la tabla para ajustarla al ancho de página.
    """
    pythoncom.CoInitialize()
    try:
        excel = _excel_app(abrir_si_no_existe=False)
        if not excel or excel.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta con una tabla para copiar.")
            return

        hoja = excel.ActiveSheet
        lo = _obtener_listobject_activo(hoja)
        rango_origen = lo.Range if lo is not None else hoja.UsedRange

        if not rango_origen or rango_origen.Rows.Count < 1 or rango_origen.Columns.Count < 1:
            acciones.hablar("No encontré datos o tabla en la hoja activa de Excel.")
            return

        rango_origen.Select()
        rango_origen.Copy()

        word = _word_app(abrir_si_no_existe=True)
        word.Visible = True
        if word.Documents.Count == 0:
            word.Documents.Add()

        doc = word.ActiveDocument
        if orientacion_horizontal:
            try:
                doc.PageSetup.Orientation = 1  # wdOrientLandscape
            except Exception:
                pass

        sel = word.Selection
        try:
            # wdPasteRTF = 1 conserva formato de celdas y columnas sin desfasar
            sel.PasteAndFormat(1)
        except Exception:
            sel.Paste()

        if ajustar_al_ancho_pagina and doc.Tables.Count > 0:
            tabla_pegada = doc.Tables.Item(doc.Tables.Count)
            try:
                tabla_pegada.AllowAutoFit = True
                # wdAutoFitWindow = 2 ajusta el ancho total al ancho de la página/márgenes
                tabla_pegada.AutoFitBehavior(2)
            except Exception as e:
                print(f"[Aviso redimensionar tabla Word]: {e}")

        acciones.hablar(
            "Listo, copié la tabla de Excel a Word conservando su formato y columnas, "
            "y ajusté su ancho para que encaje en el documento."
        )
    except Exception as e:
        print(f"[Error copiar tabla Excel a Word]: {e}")
        acciones.hablar("No pude copiar la tabla de Excel hacia Word.")
    finally:
        pythoncom.CoUninitialize()


def copiar_tabla_excel_a_word(ajustar_al_ancho_pagina=True, orientacion_horizontal=False):
    """
    Copia la tabla o rango de datos de Excel a Word manteniendo formato y columnas,
    poniendo la sección en horizontal si se solicita o si la tabla tiene 6 o más columnas.
    """
    pythoncom.CoInitialize()
    try:
        excel = _excel_app(abrir_si_no_existe=False)
        if not excel or excel.Workbooks.Count == 0:
            acciones.hablar("No hay ninguna planilla de Excel abierta con una tabla para copiar.")
            return

        hoja = excel.ActiveSheet
        lo = _obtener_listobject_activo(hoja)
        rango_origen = lo.Range if lo is not None else hoja.UsedRange

        if not rango_origen or rango_origen.Rows.Count < 1 or rango_origen.Columns.Count < 1:
            acciones.hablar("No encontré datos o tabla en la hoja activa de Excel.")
            return

        n_cols_origen = rango_origen.Columns.Count
        usar_horizontal = bool(orientacion_horizontal) or (n_cols_origen >= 6)

        rango_origen.Select()
        rango_origen.Copy()

        word = _word_app(abrir_si_no_existe=True)
        word.Visible = True
        if word.Documents.Count == 0:
            word.Documents.Add()

        doc = word.ActiveDocument
        sel = word.Selection

        if usar_horizontal:
            try:
                if len(sel.Range.Text.strip()) > 0:
                    # wdSectionBreakNextPage = 2
                    sel.InsertBreak(2)
                # wdOrientLandscape = 1
                sel.PageSetup.Orientation = 1
            except Exception as e:
                print(f"[Aviso orientación horizontal Word]: {e}")

        try:
            # wdPasteRTF = 1 conserva formato de celdas y columnas sin desfasar
            sel.PasteAndFormat(1)
        except Exception:
            sel.Paste()

        if ajustar_al_ancho_pagina and doc.Tables.Count > 0:
            tabla_pegada = doc.Tables.Item(doc.Tables.Count)
            try:
                tabla_pegada.AllowAutoFit = True
                # wdAutoFitWindow = 2 ajusta el ancho total al ancho disponible de la página
                tabla_pegada.AutoFitBehavior(2)
            except Exception as e:
                print(f"[Aviso redimensionar tabla Word]: {e}")

        orientacion_txt = "en hoja horizontal" if usar_horizontal else "en el documento de Word"
        acciones.hablar(
            f"Listo, copié la tabla de Excel {orientacion_txt} conservando su formato y columnas, "
            "y ajusté su ancho para que encaje bien."
        )
    except Exception as e:
        print(f"[Error copiar tabla Excel a Word]: {e}")
        acciones.hablar("No pude copiar la tabla de Excel hacia Word.")
    finally:
        pythoncom.CoUninitialize()

def insertar_cita_word(texto: str, fuente: str = "Georgia", tamano: float = 10.5):
    import win32com.client as win32

    word = win32.GetActiveObject("Word.Application")
    sel = word.Selection

    cita_limpia = texto.strip().strip('"').strip("\u201c").strip("\u201d")
    sel.TypeParagraph()
    rng = sel.Range
    rng.Text = f"\u201c{cita_limpia}\u201d"

    rng.Font.Name = fuente
    rng.Font.Size = tamano
    rng.Font.Italic = True
    rng.ParagraphFormat.LeftIndent = 24

    sel.SetRange(rng.End, rng.End)
    sel.TypeParagraph()
    sel.Font.Italic = False
    sel.ParagraphFormat.LeftIndent = 0
