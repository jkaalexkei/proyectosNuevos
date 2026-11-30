import io
import json
import os
import re
import shutil
import unicodedata
from datetime import datetime
import pandas as pd
from flask import (
    Flask, render_template, request, redirect, url_for,
    send_file, flash
)
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer

app = Flask(__name__)
app.secret_key = "clave-secreta-inventario-servidores"

JSON_FILE = "inventario.json"

COLUMNAS_ESPERADAS = [
    "N°", "Creado", "Modificado", "SERVIDOR", "CODIGO DE SERVICIO",
    "AMBIENTE", "DATACENTER", "DOMINIO", "ESTADO", "GERENCIA",
    "GRUPO OPERACION", "IP GESTION", "IP PRODUCCION", "IP SERVICIO",
    "MODELO", "MONITOREADO", "NUMERO ACUERDO", "PROVEEDOR",
    "RESPONSABLE", "SERIAL", "SERVICE PACK", "SISTEMA OPERATIVO",
    "TIPO", "TIPO SISTEMA OPERATIVO", "UBICACION FISICA"
]


def _canon(texto):
    s = unicodedata.normalize("NFKD", str(texto))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return "".join(ch for ch in s.upper() if ch.isalnum())


MAPA_CANONICO = {_canon(col): col for col in COLUMNAS_ESPERADAS}


def normalizar_registro(reg):
    """Normaliza un diccionario de registro para que tenga exactamente COLUMNAS_ESPERADAS."""
    mapeado = {}
    for k, v in (reg or {}).items():
        clave = _canon(k)
        col_destino = MAPA_CANONICO.get(clave, " ".join(str(k).split()).strip())
        val_str = "" if v is None else str(v)
        if col_destino not in mapeado or mapeado[col_destino].strip() == "":
            mapeado[col_destino] = val_str

    return {col: mapeado.get(col, "") for col in COLUMNAS_ESPERADAS}


def normalizar_columnas(df):
    """Normaliza un DataFrame (útil para importación desde Excel)."""
    registros = [normalizar_registro(r) for r in df.fillna("").to_dict(orient="records")]
    if not registros:
        return pd.DataFrame(columns=COLUMNAS_ESPERADAS)
    return pd.DataFrame(registros, columns=COLUMNAS_ESPERADAS)


def cargar_registros():
    """Carga los registros desde inventario.json."""
    if not os.path.exists(JSON_FILE):
        with open(JSON_FILE, "w", encoding="utf-8") as f:
            json.dump([], f, indent=2, ensure_ascii=False)
        return []

    with open(JSON_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)

    if isinstance(data, dict) and "servidores" in data:
        raw_items = data["servidores"]
    elif isinstance(data, list):
        raw_items = data
    else:
        raw_items = []

    limpios = []
    falto_n = False
    for idx, item in enumerate(raw_items, start=1):
        reg = normalizar_registro(item)
        if reg["N°"].strip() == "":
            reg["N°"] = str(idx)
            falto_n = True
        limpios.append(reg)

    if falto_n:
        guardar_registros(limpios)

    return limpios


def guardar_registros(registros):
    """Guarda la lista de registros en inventario.json de forma atómica."""
    limpios = [normalizar_registro(r) for r in registros]
    temp_file = JSON_FILE + ".tmp"
    with open(temp_file, "w", encoding="utf-8") as f:
        json.dump(limpios, f, indent=2, ensure_ascii=False)
    shutil.move(temp_file, JSON_FILE)


def cargar_df():
    registros = cargar_registros()
    if not registros:
        return pd.DataFrame(columns=COLUMNAS_ESPERADAS)
    return pd.DataFrame(registros, columns=COLUMNAS_ESPERADAS)


def parsear_fecha(serie):
    return pd.to_datetime(serie, errors="coerce", dayfirst=True)


def parsear_terminos_busqueda(q_raw):
    if not q_raw:
        return []
    return [t.strip().lower() for t in re.split(r"[,;]+", q_raw) if t.strip()]


def aplicar_filtros(df, args):
    if df.empty:
        return df.copy()

    q_raw = args.get("q", "").strip()
    terminos = parsear_terminos_busqueda(q_raw)
    ambiente = args.get("ambiente", "").strip()
    datacenter = args.get("datacenter", "").strip()
    estado = args.get("estado", "").strip()
    so = args.get("so", "").strip()
    monitoreado = args.get("monitoreado", "").strip()
    fecha_desde = args.get("fecha_desde", "").strip()
    fecha_hasta = args.get("fecha_hasta", "").strip()
    campo_fecha = args.get("campo_fecha", "Creado").strip()

    filtrado = df.copy()

    if terminos:
        mask = filtrado.apply(
            lambda row: any(
                termino in str(val).lower()
                for val in row
                for termino in terminos
            ),
            axis=1
        )
        filtrado = filtrado[mask]

    if ambiente:
        filtrado = filtrado[filtrado["AMBIENTE"] == ambiente]
    if datacenter:
        filtrado = filtrado[filtrado["DATACENTER"] == datacenter]
    if estado:
        filtrado = filtrado[filtrado["ESTADO"] == estado]
    if so:
        filtrado = filtrado[filtrado["SISTEMA OPERATIVO"] == so]
    if monitoreado:
        filtrado = filtrado[filtrado["MONITOREADO"] == monitoreado]

    if fecha_desde or fecha_hasta:
        col_target = campo_fecha if campo_fecha in ["Creado", "Modificado"] else "Creado"
        fechas = parsear_fecha(filtrado[col_target])
        if fecha_desde:
            f_ini = pd.to_datetime(fecha_desde, errors="coerce")
            if pd.notna(f_ini):
                filtrado = filtrado[fechas >= f_ini]
                fechas = parsear_fecha(filtrado[col_target])
        if fecha_hasta:
            f_fin = pd.to_datetime(fecha_hasta, errors="coerce")
            if pd.notna(f_fin):
                filtrado = filtrado[fechas <= f_fin + pd.Timedelta(days=1) - pd.Timedelta(seconds=1)]

    return filtrado


@app.route("/", methods=["GET"])
def dashboard():
    df = cargar_df()
    filtrado = aplicar_filtros(df, request.args)

    opciones = {
        "ambientes": sorted([x for x in df["AMBIENTE"].unique() if x]) if not df.empty else [],
        "datacenters": sorted([x for x in df["DATACENTER"].unique() if x]) if not df.empty else [],
        "estados": sorted([x for x in df["ESTADO"].unique() if x]) if not df.empty else [],
        "sos": sorted([x for x in df["SISTEMA OPERATIVO"].unique() if x]) if not df.empty else [],
        "monitoreados": sorted([x for x in df["MONITOREADO"].unique() if x]) if not df.empty else [],
    }

    total_servidores = len(filtrado)
    activos = int((filtrado["ESTADO"].str.upper().str.contains("ACTIVO", na=False)).sum()) if not filtrado.empty else 0
    monitoreados = int((filtrado["MONITOREADO"].str.upper().isin(["SI", "SÍ", "YES", "TRUE", "1"])).sum()) if not filtrado.empty else 0
    pct_monitoreo = round((monitoreados / total_servidores * 100), 1) if total_servidores > 0 else 0

    def top_counts(col, limit=8, excluir_vacios=False):
        if filtrado.empty:
            return {"labels": [], "values": []}
        s = filtrado[col].replace("", pd.NA).dropna()
        if not excluir_vacios:
            s = filtrado[col].replace("", "Sin definir")
        vc = s.value_counts().head(limit)
        return {"labels": vc.index.tolist(), "values": [int(v) for v in vc.values]}

    stats = {
        "ambiente": top_counts("AMBIENTE"),
        "datacenter": top_counts("DATACENTER"),
        "estado": top_counts("ESTADO"),
        "so": top_counts("SISTEMA OPERATIVO", limit=8, excluir_vacios=True),
        "tipo": top_counts("TIPO"),
        "tipo_so": top_counts("TIPO SISTEMA OPERATIVO", limit=8, excluir_vacios=True),
        "gerencia": top_counts("GERENCIA"),
        "proveedor": top_counts("PROVEEDOR"),
        "monitoreado": top_counts("MONITOREADO"),
    }

    if not filtrado.empty:
        fechas_creado = parsear_fecha(filtrado["Creado"]).dropna()
    else:
        fechas_creado = pd.Series(dtype="datetime64[ns]")

    if not fechas_creado.empty:
        evolucion_s = fechas_creado.dt.to_period("M").value_counts().sort_index()
        evolucion = {
            "labels": [str(p) for p in evolucion_s.index],
            "values": [int(v) for v in evolucion_s.values],
            "acumulado": [int(v) for v in evolucion_s.cumsum().values]
        }
    else:
        evolucion = {"labels": [], "values": [], "acumulado": []}

    registros = filtrado.fillna("").to_dict(orient="records")

    return render_template(
        "dashboard.html",
        registros=registros,
        columnas=COLUMNAS_ESPERADAS,
        opciones=opciones,
        filtros=request.args,
        total_global=len(df),
        total_servidores=total_servidores,
        activos=activos,
        monitoreados=monitoreados,
        pct_monitoreo=pct_monitoreo,
        stats=stats,
        evolucion=evolucion,
    )


@app.route("/consultas-masivas", methods=["GET"])
def consultas_masivas():
    registros = cargar_registros()
    return render_template(
        "consultas_masivas.html",
        registros=registros,
        columnas=COLUMNAS_ESPERADAS,
        total_global=len(registros),
    )


@app.route("/guardar", methods=["POST"])
def guardar_registro():
    try:
        registros = cargar_registros()
        modo = request.form.get("modo", "crear")
        ahora = datetime.now().strftime("%Y-%m-%d %H:%M")

        nuevo_dato = {col: request.form.get(col, "").strip() for col in COLUMNAS_ESPERADAS}

        if modo == "editar":
            num_id = request.form.get("N°", "").strip()
            encontrado = False
            for r in registros:
                if str(r.get("N°", "")).strip() == num_id:
                    nuevo_dato["Creado"] = r.get("Creado") or ahora
                    nuevo_dato["Modificado"] = ahora
                    r.update(normalizar_registro(nuevo_dato))
                    encontrado = True
                    break
            if encontrado:
                guardar_registros(registros)
                flash(f"Servidor '{nuevo_dato['SERVIDOR']}' actualizado en JSON.", "success")
            else:
                flash("No se encontró el registro a editar.", "danger")
        else:
            nums = [
                pd.to_numeric(r.get("N°", ""), errors="coerce")
                for r in registros
            ]
            nums_validos = [n for n in nums if pd.notna(n)]
            siguiente_n = 1 if not nums_validos else int(max(nums_validos)) + 1
            nuevo_dato["N°"] = str(siguiente_n)
            nuevo_dato["Creado"] = nuevo_dato["Creado"] or ahora
            nuevo_dato["Modificado"] = ahora
            registros.append(normalizar_registro(nuevo_dato))
            guardar_registros(registros)
            flash(f"Servidor '{nuevo_dato['SERVIDOR']}' agregado al JSON.", "success")
    except Exception as e:
        flash(f"Error al guardar: {e}", "danger")

    return redirect(url_for("dashboard"))


@app.route("/eliminar/<num_id>", methods=["POST"])
def eliminar_registro(num_id):
    try:
        registros = cargar_registros()
        nuevos = [r for r in registros if str(r.get("N°", "")).strip() != str(num_id).strip()]
        guardar_registros(nuevos)
        flash(f"Registro N° {num_id} eliminado del JSON.", "warning")
    except Exception as e:
        flash(f"Error al eliminar: {e}", "danger")
    return redirect(url_for("dashboard"))


@app.route("/importar", methods=["POST"])
def importar_excel():
    archivo = request.files.get("archivo_excel")
    accion = request.form.get("accion_importar", "anexar")

    if not archivo or not archivo.filename.endswith((".xlsx", ".xls")):
        flash("Selecciona un archivo Excel válido (.xlsx).", "danger")
        return redirect(url_for("dashboard"))

    try:
        df_nuevo = pd.read_excel(archivo, sheet_name=0, dtype=str, keep_default_na=False)
        nuevos_registros = normalizar_columnas(df_nuevo).to_dict(orient="records")

        if accion == "reemplazar":
            for idx, r in enumerate(nuevos_registros, start=1):
                r["N°"] = str(idx)
            guardar_registros(nuevos_registros)
            flash(f"Inventario JSON reemplazado con {len(nuevos_registros)} registros.", "success")
        else:
            actuales = cargar_registros()
            nums = [pd.to_numeric(r.get("N°", ""), errors="coerce") for r in actuales]
            nums_validos = [n for n in nums if pd.notna(n)]
            inicio = 1 if not nums_validos else int(max(nums_validos)) + 1
            for i, r in enumerate(nuevos_registros):
                r["N°"] = str(inicio + i)
            actuales.extend(nuevos_registros)
            guardar_registros(actuales)
            flash(f"Se anexaron {len(nuevos_registros)} registros nuevos al JSON.", "success")
    except Exception as e:
        flash(f"Error al importar archivo: {e}", "danger")

    return redirect(url_for("dashboard"))


@app.route("/exportar/<formato>", methods=["GET"])
def exportar_datos(formato):
    df = cargar_df()
    filtrado = aplicar_filtros(df, request.args).fillna("")
    timestamp = datetime.now().strftime("%Y%m%d_%H%M")

    if formato == "excel":
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            filtrado.to_excel(writer, index=False, sheet_name="Inventario")
        output.seek(0)
        return send_file(
            output,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=f"inventario_servidores_{timestamp}.xlsx",
        )

    elif formato == "json":
        registros_json = filtrado.to_dict(orient="records")
        payload = {
            "exportado_en": datetime.now().isoformat(),
            "total_registros": len(registros_json),
            "filtros_aplicados": dict(request.args),
            "servidores": registros_json,
        }
        contenido = json.dumps(payload, indent=2, ensure_ascii=False).encode("utf-8")
        output = io.BytesIO(contenido)
        output.seek(0)
        return send_file(
            output,
            mimetype="application/json",
            as_attachment=True,
            download_name=f"inventario_servidores_{timestamp}.json",
        )

    elif formato == "pdf":
        output = io.BytesIO()
        doc = SimpleDocTemplate(
            output, pagesize=letter,
            leftMargin=20, rightMargin=20, topMargin=25, bottomMargin=20
        )
        styles = getSampleStyleSheet()
        elementos = [
            Paragraph(f"Reporte de Inventario de Servidores ({len(filtrado)} registros)", styles["Title"]),
            Paragraph(f"Generado: {datetime.now().strftime('%Y-%m-%d %H:%M')}", styles["Normal"]),
            Spacer(1, 12),
        ]

        cols_pdf = [
            "N°", "SERVIDOR", "AMBIENTE", "DATACENTER", "ESTADO",
            "IP GESTION", "IP PRODUCCION", "SISTEMA OPERATIVO", "RESPONSABLE"
        ]
        data = [cols_pdf]
        for _, row in filtrado[cols_pdf].iterrows():
            data.append([str(row[c])[:24] for c in cols_pdf])

        tabla = Table(data, repeatRows=1)
        tabla.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1e293b")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 7),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#cbd5e1")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f8fafc")]),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("PADDING", (0, 0), (-1, -1), 4),
        ]))
        elementos.append(tabla)
        doc.build(elementos)
        output.seek(0)
        return send_file(
            output,
            mimetype="application/pdf",
            as_attachment=True,
            download_name=f"inventario_servidores_{timestamp}.pdf",
        )

    return redirect(url_for("dashboard"))


@app.route("/exportar-ficha/<num_id>/<formato>", methods=["GET"])
def exportar_ficha(num_id, formato):
    registros = cargar_registros()
    match = next(
        (r for r in registros if str(r.get("N°", "")).strip() == str(num_id).strip()),
        None
    )
    if not match:
        flash(f"No se encontró el servidor con N° {num_id}.", "danger")
        return redirect(url_for("dashboard"))

    fila_norm = normalizar_registro(match)
    fila_df = pd.DataFrame([fila_norm], columns=COLUMNAS_ESPERADAS)
    nombre_srv = re.sub(
        r"[^A-Za-z0-9_-]+", "_", str(fila_norm.get("SERVIDOR") or f"servidor_{num_id}")
    ).strip("_")
    timestamp = datetime.now().strftime("%Y%m%d_%H%M")

    if formato == "excel":
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            fila_df.to_excel(writer, index=False, sheet_name="Registro_Servidor")
        output.seek(0)
        return send_file(
            output,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=f"ficha_{nombre_srv}_{timestamp}.xlsx",
        )

    elif formato == "pdf":
        output = io.BytesIO()
        doc = SimpleDocTemplate(
            output, pagesize=letter,
            leftMargin=36, rightMargin=36, topMargin=36, bottomMargin=36
        )
        styles = getSampleStyleSheet()
        elementos = [
            Paragraph(f"Ficha Técnica de Servidor: {fila_norm.get('SERVIDOR') or 'Sin nombre'}", styles["Title"]),
            Paragraph(
                f"N° Registro: {fila_norm.get('N°', '')} | Generado: {datetime.now().strftime('%Y-%m-%d %H:%M')}",
                styles["Normal"]
            ),
            Spacer(1, 14),
        ]

        data = [["Campo", "Valor en Inventario"]]
        for col in COLUMNAS_ESPERADAS:
            data.append([col, str(fila_norm.get(col, ""))])

        tabla = Table(data, colWidths=[190, 350])
        tabla.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0f172a")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("BACKGROUND", (0, 1), (0, -1), colors.HexColor("#f1f5f9")),
            ("FONTNAME", (0, 1), (0, -1), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 8.5),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#cbd5e1")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("PADDING", (0, 0), (-1, -1), 5),
        ]))
        elementos.append(tabla)
        doc.build(elementos)
        output.seek(0)
        return send_file(
            output,
            mimetype="application/pdf",
            as_attachment=True,
            download_name=f"ficha_{nombre_srv}_{timestamp}.pdf",
        )

    return redirect(url_for("dashboard"))


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5050, debug=True)