"""
Masnet -> Excel
App Streamlit que permite subir un correo de notificaciones Masnet
("Nuevas en Mis productos") en formato .eml y descargar un Excel
(.xlsx) ordenado con licitaciones/cotizaciones y sus líneas de producto.
"""

import io
import re
from datetime import datetime
from email import policy
from email import message_from_bytes

import streamlit as st
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

MESES = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "octubre": 10, "noviembre": 11,
    "diciembre": 12,
}

FONT_NAME = "Arial"


# ---------------------------------------------------------------------------
# Parsing del .eml
# ---------------------------------------------------------------------------

def extraer_html(contenido_bytes: bytes) -> str:
    msg = message_from_bytes(contenido_bytes, policy=policy.default)
    if msg.is_multipart():
        for part in msg.walk():
            if part.get_content_type() == "text/html":
                return part.get_content()
        raise ValueError("No se encontró contenido HTML en el correo.")
    return msg.get_content()


def parse_fecha(txt: str):
    m = re.search(r"(\d{1,2}) (\w+), (\d{4}) (\d{1,2}):(\d{2}):(\d{2})", txt)
    if not m:
        return None
    day, mes_txt, year, h, mi, s = m.groups()
    mes = MESES.get(mes_txt.lower())
    if not mes:
        return None
    try:
        return datetime(int(year), mes, int(day), int(h), int(mi), int(s))
    except ValueError:
        return None


def encontrar_tabla_principal(soup: BeautifulSoup):
    for t in soup.find_all("table"):
        rows = t.find_all("tr", recursive=False)
        for r in rows[:3]:
            tds = r.find_all(["td", "th"], recursive=False)
            texts = [c.get_text(strip=True) for c in tds]
            if any("N° Licitación" in x for x in texts):
                return t
    raise ValueError("No se encontró la tabla principal de licitaciones en el correo.")


def parsear_correo(contenido_bytes: bytes):
    html = extraer_html(contenido_bytes)
    soup = BeautifulSoup(html, "lxml")
    t = encontrar_tabla_principal(soup)
    rows = t.find_all("tr", recursive=False)

    main_idxs = []
    for i, r in enumerate(rows):
        tds = r.find_all("td", recursive=False)
        if len(tds) == 5:
            first_text = tds[0].get_text(strip=True)
            if first_text and not first_text.startswith("N°"):
                main_idxs.append(i)

    records = []
    for i in main_idxs:
        r = rows[i]
        tds = r.find_all("td", recursive=False)

        cell0 = tds[0]
        a = cell0.find("a")
        codigo = a.get_text(strip=True) if a else cell0.get_text(strip=True)
        span = cell0.find("span")
        tipo = span.get_text(strip=True) if span else ""

        cell1_parts = list(tds[1].stripped_strings)
        organismo = cell1_parts[0] if len(cell1_parts) > 0 else ""
        rut = cell1_parts[1] if len(cell1_parts) > 1 else ""

        cell2 = tds[2]
        hr = cell2.find("hr")
        before, after = [], []
        found_hr = False
        for elem in cell2.contents:
            if elem == hr:
                found_hr = True
                continue
            txt = elem.get_text(strip=True) if hasattr(elem, "get_text") else str(elem).strip()
            if not txt:
                continue
            (after if found_hr else before).append(txt)
        nombre_oferta = " ".join(before)
        descripcion = " ".join(after)

        fecha_cierre_txt = tds[3].get_text(" ", strip=True)
        urgencia = ""
        m = re.match(r"^(Cierra hoy|Cierra mañana)\s*(.*)$", fecha_cierre_txt)
        if m:
            urgencia, fecha_cierre_txt = m.group(1), m.group(2).strip()

        fecha_pub_txt = tds[4].get_text(strip=True)

        subrow = rows[i + 1] if i + 1 < len(rows) else None
        sub = subrow.find("table") if subrow else None
        productos = []
        if sub:
            subrows = sub.find_all("tr", recursive=False)
            j = 0
            while j < len(subrows):
                item_tds = subrows[j].find_all("td", recursive=False)
                if len(item_tds) == 5:
                    num_item = item_tds[0].get_text(strip=True).replace("#", "").strip()
                    cat_parts = list(item_tds[1].stripped_strings)
                    categoria = cat_parts[0] if len(cat_parts) > 0 else ""
                    cod_categoria = cat_parts[1] if len(cat_parts) > 1 else ""
                    desc_producto = item_tds[2].get_text(" ", strip=True)
                    campo_extra = item_tds[3].get_text(" ", strip=True)
                    unidades_parts = list(item_tds[4].stripped_strings)
                    unidades = unidades_parts[-1] if unidades_parts else ""

                    codigo_interno, precio_unidad = "", ""
                    if j + 1 < len(subrows):
                        price_tds = subrows[j + 1].find_all("td", recursive=False)
                        if len(price_tds) == 1:
                            inner = price_tds[0].find("table")
                            if inner:
                                texts = [td.get_text(strip=True) for td in inner.find_all("td")]
                                if len(texts) >= 4:
                                    codigo_interno, precio_unidad = texts[1], texts[3]

                    precio_num = None
                    if precio_unidad:
                        pm = re.sub(r"[^\d,\.]", "", precio_unidad).replace(".", "").replace(",", ".")
                        try:
                            precio_num = float(pm) if pm else None
                        except ValueError:
                            precio_num = None

                    productos.append({
                        "item": num_item, "categoria": categoria, "cod_categoria": cod_categoria,
                        "descripcion_producto": desc_producto, "campo_extra": campo_extra,
                        "unidades": unidades, "codigo_interno": codigo_interno,
                        "precio_unidad_num": precio_num,
                    })
                    j += 2
                else:
                    j += 1

        base = {
            "Codigo": codigo, "Tipo": tipo, "Organismo": organismo, "RUT": rut,
            "Nombre Oferta": nombre_oferta, "Descripcion": descripcion,
            "Urgencia": urgencia,
            "Fecha Cierre DT": parse_fecha(fecha_cierre_txt),
            "Fecha Publicacion DT": parse_fecha(fecha_pub_txt),
        }

        if productos:
            for p in productos:
                rec = dict(base)
                rec.update({
                    "Item": p["item"], "Categoria": p["categoria"], "Cod Categoria": p["cod_categoria"],
                    "Descripcion Producto": p["descripcion_producto"], "Campo Extra": p["campo_extra"],
                    "Unidades": p["unidades"], "Codigo Interno": p["codigo_interno"],
                    "Precio Unidad Num": p["precio_unidad_num"],
                })
                records.append(rec)
        else:
            rec = dict(base)
            rec.update({
                "Item": "", "Categoria": "", "Cod Categoria": "", "Descripcion Producto": "",
                "Campo Extra": "", "Unidades": "", "Codigo Interno": "", "Precio Unidad Num": None,
            })
            records.append(rec)

    msg = message_from_bytes(contenido_bytes, policy=policy.default)
    asunto = msg["subject"] or ""
    destinatario = msg["to"] or ""
    fecha_correo = msg["date"] or ""

    return records, len(main_idxs), asunto, destinatario, fecha_correo


# ---------------------------------------------------------------------------
# Generación del Excel (en memoria)
# ---------------------------------------------------------------------------

def generar_excel(records, total_licitaciones, asunto, destinatario, fecha_correo) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Nuevas Publicaciones"

    headers = [
        "N° Licitación", "Tipo", "Organismo Demandante", "RUT",
        "Nombre Oferta", "Descripción Oferta",
        "Urgencia Cierre", "Fecha Cierre", "Fecha Publicación",
        "Item #", "Categoría", "Cód. Categoría",
        "Descripción Producto", "Campo Adicional / Especificación",
        "Unidades", "Código Interno", "Precio Unidad ($)",
    ]

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(name=FONT_NAME, bold=True, color="FFFFFF", size=10)
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=col, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border

    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 30

    today_fill = PatternFill("solid", fgColor="F8CBAD")
    urgent_fill = PatternFill("solid", fgColor="FFF2CC")

    row_i = 2
    for r in records:
        item_val = int(r["Item"]) if str(r["Item"]).isdigit() else r["Item"]
        try:
            unidades_val = int(r["Unidades"]) if r["Unidades"] else r["Unidades"]
        except ValueError:
            unidades_val = r["Unidades"]

        vals = [
            r["Codigo"], r["Tipo"], r["Organismo"], r["RUT"],
            r["Nombre Oferta"], r["Descripcion"],
            r["Urgencia"], r["Fecha Cierre DT"], r["Fecha Publicacion DT"],
            item_val, r["Categoria"], r["Cod Categoria"],
            r["Descripcion Producto"], r["Campo Extra"],
            unidades_val, r["Codigo Interno"], r["Precio Unidad Num"],
        ]
        for col, v in enumerate(vals, 1):
            c = ws.cell(row=row_i, column=col, value=v)
            c.font = Font(name=FONT_NAME, size=10)
            c.border = border
            c.alignment = Alignment(vertical="top", wrap_text=(col in (5, 6, 13, 14)))
            if col in (8, 9) and v is not None:
                c.number_format = "dd/mm/yyyy hh:mm"
            if col == 17 and v is not None:
                c.number_format = '"$"#,##0'
        fill = today_fill if r["Urgencia"] == "Cierra hoy" else (urgent_fill if r["Urgencia"] == "Cierra mañana" else None)
        if fill:
            for col in range(1, len(headers) + 1):
                ws.cell(row=row_i, column=col).fill = fill
        row_i += 1

    widths = [18, 12, 26, 14, 28, 34, 14, 18, 18, 8, 22, 12, 40, 26, 10, 14, 14]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    last_row = row_i - 1
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last_row}"

    ws2 = wb.create_sheet("Resumen")
    ws2["A1"] = "Resumen - Nuevas Publicaciones Masnet"
    ws2["A1"].font = Font(name=FONT_NAME, bold=True, size=14)
    ws2["A3"], ws2["B3"] = "Correo:", asunto
    ws2["A4"], ws2["B4"] = "Fecha correo:", fecha_correo
    ws2["A5"], ws2["B5"] = "Destinatario:", destinatario
    ws2["A7"], ws2["B7"] = "Total licitaciones/cotizaciones:", total_licitaciones
    ws2["A8"], ws2["B8"] = "Total líneas de producto:", f"=COUNTA('Nuevas Publicaciones'!A2:A{last_row})"
    ws2["A9"], ws2["B9"] = "Cierran hoy:", f'=COUNTIF(\'Nuevas Publicaciones\'!G2:G{last_row},"Cierra hoy")'
    ws2["A10"], ws2["B10"] = "Cierran mañana:", f'=COUNTIF(\'Nuevas Publicaciones\'!G2:G{last_row},"Cierra mañana")'
    for r in range(3, 11):
        ws2.cell(row=r, column=1).font = Font(name=FONT_NAME, bold=True, size=10)
        ws2.cell(row=r, column=2).font = Font(name=FONT_NAME, size=10)
    ws2.column_dimensions["A"].width = 30
    ws2.column_dimensions["B"].width = 50

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


# ---------------------------------------------------------------------------
# Interfaz Streamlit
# ---------------------------------------------------------------------------

st.set_page_config(page_title="Masnet a Excel", page_icon="📊", layout="centered")

st.title("📊 Masnet → Excel")
st.write(
    "Sube el correo de notificaciones **Masnet** (\"Nuevas en Mis productos\") "
    "en formato **.eml** y descarga un Excel ordenado con todas las "
    "licitaciones/cotizaciones y sus líneas de producto."
)

archivo = st.file_uploader("Selecciona el archivo .eml", type=["eml"])

if archivo is not None:
    try:
        contenido = archivo.read()
        with st.spinner("Procesando correo..."):
            records, total_licitaciones, asunto, destinatario, fecha_correo = parsear_correo(contenido)
            excel_bytes = generar_excel(records, total_licitaciones, asunto, destinatario, fecha_correo)

        st.success(f"Listo: {total_licitaciones} licitaciones/cotizaciones, {len(records)} líneas de producto.")

        col1, col2 = st.columns(2)
        col1.metric("Licitaciones/Cotizaciones", total_licitaciones)
        col2.metric("Líneas de producto", len(records))

        nombre_salida = archivo.name.rsplit(".", 1)[0] + ".xlsx"
        st.download_button(
            label="⬇️ Descargar Excel",
            data=excel_bytes,
            file_name=nombre_salida,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        with st.expander("Vista previa del asunto del correo"):
            st.write(f"**Asunto:** {asunto}")
            st.write(f"**Destinatario:** {destinatario}")
            st.write(f"**Fecha:** {fecha_correo}")

    except Exception as e:
        st.error(f"No se pudo procesar el correo: {e}")
        st.info(
            "Verifica que el archivo sea un correo Masnet de \"Nuevas en Mis productos\" "
            "en formato .eml sin modificar."
        )
else:
    st.info("Esperando que subas un archivo .eml para comenzar.")
