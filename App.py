import streamlit as st
import pdfplumber
import re
import io
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TEAL  = "FF006B6B"
LTEAL = "FFE0F4F4"
WHITE = "FFFFFFFF"
RED   = "FFC00000"

COLS = [
    "N° Reporte", "N° Póliza",
    "Vehículo", "Modelo (Año)",
    "Aplica Deducible", "Placas",
    "Nombre", "Teléfono", "E-mail",
    "Fecha", "Descripción de Daños",
    "Centro de Reparación",
]

MARCAS = (
    "HONDA|NISSAN|MAZDA|FORD|CHEVROLET|KIA|TOYOTA|VW|VOLKSWAGEN|CHRYSLER|DODGE|JEEP|"
    "RAM|SEAT|RENAULT|MITSUBISHI|SUZUKI|SUBARU|VOLVO|BMW|MERCEDES|AUDI|PEUGEOT|FIAT|"
    "ACURA|INFINITI|LEXUS|CADILLAC|BUICK|GMC|LINCOLN|HYUNDAI|CHERY|MG|BYD|MINI|LAND"
)
COLORES = (
    "NEGRO|BLANCO|ROJO|AZUL|GRIS|PLATA|PLATEADO|VERDE|AMARILLO|NARANJA|"
    "CAFE|CAFÉ|MORADO|BEIGE|VINO|DORADO|ROSA|GUINDA|BRONCE|PERLA"
)

def clean(txt):
    return re.sub(r"\s+", " ", txt or "").strip()

def first_match(pattern, text, group=1, flags=re.IGNORECASE):
    m = re.search(pattern, text, flags)
    return clean(m.group(group)) if m else ""

def limpiar_cdr(txt):
    """Deja solo el nombre del centro de reparación (sin teléfono, clave ni avisos)."""
    t = clean(txt)
    t = re.sub(r"\s*-*\s*NO DERIVAR GRUAS?-*\s*(ENVIAR A)?(\s*CLAVE\s*\d+-?)?.*$", "", t, flags=re.IGNORECASE)
    t = re.sub(r"\s+\(?\d{2}\)?\s?\d{4}\s?\d{4}(\s*ext\.?\s*\d+)?\s*$", "", t, flags=re.IGNORECASE)
    t = re.sub(r"\s*\d{10}\s*EXT\.?\s*\d+\s*$", "", t, flags=re.IGNORECASE)
    return t.strip()

def cdr_automoviles(lines):
    for i, l in enumerate(lines):
        if "CORPORATE NAME OF THE REPAIR" in l.upper() and i + 1 < len(lines):
            return limpiar_cdr(lines[i + 1])
    return ""

def cdr_express(lines):
    for l in lines:
        m = re.search(r"PRESENTARSE EN\s+\d+\s+(.+)$", l, re.IGNORECASE)
        if m:
            return limpiar_cdr(m.group(1))
    return ""

def extraer_vehiculo(lines):
    """Texto marca+tipo y año, tomados de la línea bajo el encabezado MARCA/TIPO/MODELO.
    No depende de una lista de marcas; tolera kilometraje al final y año pegado al tipo."""
    for i, l in enumerate(lines):
        u = l.upper()
        if "MARCA" in u and "TIPO" in u and "MODELO" in u and i + 1 < len(lines):
            m = re.match(r"^(.+?)\s*((?:19|20)\d{2})(?:\s+\d+)?\s*$", lines[i + 1].strip())
            if m:
                txt = re.sub(r"^(\S+)\s+SI\s+(?=\1\b)", "", clean(m.group(1)), flags=re.IGNORECASE)
                return txt, m.group(2)
            return clean(lines[i + 1]), ""
    return "", ""

def parse_automoviles(text, lines):
    fecha = hora = poliza = ""
    for line in lines:
        mf = re.search(r"(\d{2}/\d{2}/\d{4})", line)
        mh = re.search(r"(\d{1,2}:\d{2})\s*HRS", line, re.IGNORECASE)
        if mf and mh:
            fecha = mf.group(1)
            hora  = mh.group(1) + " HRS"
            mp = re.search(r"\s(\d{10})\s+\d{6}\s+\d{4}", line)
            if mp:
                poliza = mp.group(1)
            break

    reporte = first_match(r"N[°º]\.\s*REPORTE\s+(\d+)", text)

    nombre = tel = ""
    for i, line in enumerate(lines):
        if "NOMBRE O RAZ" in line.upper() and "CLIENTE" in line.upper():
            nxt = lines[i + 1] if i + 1 < len(lines) else ""
            mt = re.search(r"(\d{2}\s\d{3,4}\s\d{4})\s*$", nxt)
            if mt:
                tel    = re.sub(r"\s", "", mt.group(1))
                nombre = clean(nxt[:mt.start()])
            else:
                nombre = clean(nxt)
            break

    email = ""
    for i, line in enumerate(lines):
        if "E-MAIL" in line.upper() and i+1 < len(lines):
            nxt = lines[i+1].strip()
            m = re.search(r"([\w.\-+]+@[\w.\-]+\.\w+)", nxt)
            if m and "qualitas" not in m.group(1).lower():
                email = m.group(1)
                break

    tipo = color = ""
    marca, modelo = extraer_vehiculo(lines)

    for line in lines:
        if "COLOR" in line.upper():
            m = re.search(rf"COLOR\s+(?:/COLOR\s+)?({COLORES})\b", line, re.IGNORECASE)
            if m:
                color = m.group(1).upper()
                break

    # Frases de plantilla a excluir de la descripción
    EXCLUIR = (
        "IN CASE OF FLOOD", "EN CASO DE INUNDACIÓN", "NIVEL 1", "NIVEL 2", "NIVEL 3",
        "LEVEL 1", "LEVEL 2", "LEVEL 3", "VÁLIDO", "VALID", "HASTA EL ESTRIBO",
        "UP TO RUNNING", "POR DEBAJO", "BELOW THE CAR", "POR ARRIBA", "ABOVE THE CAR",
        "POSSIBLE WORSENING", "POSIBLE AGRAVAMIENTO", "ALFOMBRA", "CLASHBOARD",
        "TABLERO", "ESTRIBO", "DASHBOARD", "RUNNING BOARD",
    )
    desc = ""
    for i, line in enumerate(lines):
        if "DESCRIPCI" in line.upper() and "REPARAR" in line.upper():
            parts = []
            for j in range(i + 1, min(i + 8, len(lines))):
                l = re.sub(r"\*\*.*?\*\*", "", lines[j]).strip()
                if not l: continue
                if any(ex in l.upper() for ex in EXCLUIR): continue
                if re.match(r"^\(", l): continue  # líneas de aclaración entre paréntesis
                parts.append(l)
                if len(parts) >= 3: break
            desc = " ".join(parts)
            break

    # Placas Automóviles: "SERIE PLACAS /LICENSE PLATES XYZ123 AUTOMATIC MANUAL"
    placas = ""
    for line in lines:
        if "PLACAS" in line.upper() and "LICENSE" in line.upper():
            m = re.search(r"PLATES\s+([A-Z0-9]{1,10})\s", line, re.IGNORECASE)
            if m:
                placas = m.group(1).upper()
                break

    # Aplica Deducible — Automóviles: detectar por línea de monto
    # "$ 267,000 5.00 % $ 13350" → SI (monto + cantidad final)
    # "$ V. COM. 3.00 % $"       → SI (valor comercial con %)
    # "$ V. 5.00 % $"            → NO (valor factura sin cantidad)
    # "$ % $"                    → NO (vacío)
    aplica_ded = ""
    for line in lines:
        s = line.strip()
        if not s.startswith("$"): continue
        if re.match(r"^\$\s+\d[\d,\.]+\s+[\d,\.]+\s*%\s+\$\s+[\d,\.]+", s):
            aplica_ded = "SI"; break
        if re.search(r"V\.\s*COM\.?\s+[\d,\.]+\s*%", s):
            aplica_ded = "SI"; break
        if re.match(r"^\$\s+V[\.\s]", s) and re.search(r"%\s*\$\s*$", s):
            aplica_ded = "NO"; break
        if re.match(r"^\$\s+%\s+\$\s*$", s):
            aplica_ded = "NO"; break

    tipo = re.sub(r"^SI\s+", "", tipo, flags=re.IGNORECASE).strip()
    vehiculo = " ".join(filter(None, [marca, tipo, color])).strip()
    return {"Fecha": fecha, "Hora": hora, "N° Reporte": reporte,
            "N° Póliza": poliza, "Nombre": nombre, "Teléfono": tel,
            "E-mail": email, "Vehículo": vehiculo,
            "Modelo (Año)": modelo, "Placas": placas,
            "Aplica Deducible": aplica_ded, "Descripción de Daños": desc,
            "Centro de Reparación": cdr_automoviles(lines)}

def parse_express(text, lines):
    fecha = ""
    m = re.search(r"FECHA\s+(\d{4}-\d{2}-\d{2})", text)
    if m:
        p = m.group(1).split("-")
        fecha = f"{p[2]}/{p[1]}/{p[0]}"

    reporte = first_match(r"N[°º]\.\s*REPORTE\s+(\d+)", text)

    nombre = ""
    for i, line in enumerate(lines):
        if "FIRMA DEL CONDUCTOR" in line.upper():
            # El nombre está en la misma línea antes de la firma del ajustador
            # Formato: "DIANA RODRIGUEZ BERISTAIN CARLOS ALFREDO MARTINEZ MARTINEZ"
            # Tomamos la línea anterior que sea solo nombre del conductor
            cand = lines[i - 1] if i > 0 else ""
            # Si la línea tiene más de ~35 chars puede mezclar dos nombres
            # Intentar extraer solo el nombre del conductor de la misma línea "FIRMA DEL CONDUCTOR"
            # que no existe, así que buscamos en la línea anterior
            if re.search(r"[A-ZÁÉÍÓÚÑ]{3,}\s+[A-ZÁÉÍÓÚÑ]{3,}", cand):
                words = cand.strip().split()
                # Nombre típico mexicano: 3 palabras (nombre + 2 apellidos)
                nombre = " ".join(words[:3]) if len(words) > 3 else cand.strip()
            break

    # El volante Express no trae el teléfono del asegurado (el que aparece es el del CDR)
    tel = ""

    tipo = color = ""
    marca, modelo = extraer_vehiculo(lines)

    for line in lines:
        m3 = re.search(
            rf"[A-Z0-9]{{10,}}\s+({COLORES})\s+[A-Z0-9]+",
            line, re.IGNORECASE
        )
        if m3:
            color = m3.group(1).upper()
            break

    EXCLUIR_EX = (
        "IN CASE OF FLOOD", "EN CASO DE INUNDACIÓN", "NIVEL 1", "NIVEL 2", "NIVEL 3",
        "LEVEL 1", "LEVEL 2", "LEVEL 3", "VÁLIDO", "VALID",
    )
    desc = ""
    for i, line in enumerate(lines):
        if "DESCRIPCI" in line.upper() and "DA" in line.upper():
            parts = []
            for j in range(i + 1, min(i + 6, len(lines))):
                l = lines[j].strip()
                if not l or "PREEX" in l.upper(): break
                if any(ex in l.upper() for ex in EXCLUIR_EX): continue
                parts.append(l)
            desc = " ".join(parts)
            break

    # Placas Express: línea siguiente a "N°. DE SERIE COLOR PLACAS TRANSMISIÓN"
    placas = ""
    for i, line in enumerate(lines):
        if "PLACAS" in line.upper() and "SERIE" in line.upper() and i+1 < len(lines):
            data_line = lines[i+1]
            # Formato: "SERIE COLOR PLACAS TRANSMISION"
            # COLOR es 1 palabra, PLACAS es alfanumérico 5-8 chars, TRANSMISION al final
            m = re.search(
                rf"[A-Z0-9]{{10,}}\s+(?:{COLORES})\s+([A-Z0-9]{{1,10}})\s",
                data_line, re.IGNORECASE
            )
            if m:
                placas = m.group(1).upper()
            break

    # Aplica Deducible — Express: X explícita en texto
    # "NO SI X FIJO % ADM X" → SI aplica
    # "NO X SI FIJO % X ADM" → NO aplica
    aplica_ded = ""
    for line in lines:
        if ("NO" in line.upper() and "SI" in line.upper() and
                ("FIJO" in line.upper() or "ADM" in line.upper())):
            if re.search(r"NO\s+X\s+SI", line, re.IGNORECASE):
                aplica_ded = "NO"
            elif re.search(r"NO\s+SI\s+X", line, re.IGNORECASE):
                aplica_ded = "SI"
            break

    tipo = re.sub(r"^SI\s+", "", tipo, flags=re.IGNORECASE).strip()
    vehiculo = " ".join(filter(None, [marca, tipo, color])).strip()
    return {"Fecha": fecha, "Hora": "", "N° Reporte": reporte,
            "N° Póliza": "", "Nombre": nombre, "Teléfono": tel,
            "E-mail": "", "Vehículo": vehiculo,
            "Modelo (Año)": modelo, "Placas": placas,
            "Aplica Deducible": aplica_ded, "Descripción de Daños": desc,
            "Centro de Reparación": cdr_express(lines)}

def deducible_grafico(page):
    """Automóviles: el SI/NO es un recuadro negro (gráfico). Se ubica en la fila 'NO SI FIJO % ADM'
    y se compara su posición horizontal: caja NO (x≈57) o caja SI (x≈95)."""
    ws = page.extract_words()
    fila = None
    for w in ws:
        if w["text"] == "FIJO":
            fila = w["top"]
            break
    if fila is None:
        return ""
    negros = []
    for c in page.curves:
        col = c.get("non_stroking_color")
        if col in ((0.0, 0.0, 0.0), [0.0, 0.0, 0.0], (0,), [0], 0, (0.0,), [0.0]) \
           and abs(c["top"] - fila) < 12 and c["x0"] < 125:
            negros.append(c["x0"])
    if not negros:
        return ""
    return "NO" if min(negros) < 75 else "SI"


def extract_from_pdf(uploaded_file):
    with pdfplumber.open(uploaded_file) as pdf:
        text = "\n".join(p.extract_text() or "" for p in pdf.pages)
        grafico = deducible_grafico(pdf.pages[0])
    lines = text.split("\n")
    is_express = bool(re.search(r"AJUSTE\s*EXPRESS", text, re.IGNORECASE))
    data = parse_express(text, lines) if is_express else parse_automoviles(text, lines)
    if not is_express and grafico:
        data["Aplica Deducible"] = grafico
    etiqueta = "ORDEN EXPRESS" if is_express else "ORDEN NORMAL"
    desc = data.get("Descripción de Daños", "")
    data["Descripción de Daños"] = f"{etiqueta} - {desc}" if desc else etiqueta
    data["_tipo"] = "Express" if is_express else "Automóviles"
    return data

def make_excel(rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "Admisiones Quálitas"
    hdr_fill = PatternFill("solid", fgColor=TEAL)
    hdr_font = Font(bold=True, color="FFFFFFFF", name="Arial", size=10)
    row_even = PatternFill("solid", fgColor=LTEAL)
    row_odd  = PatternFill("solid", fgColor=WHITE)
    border   = Border(
        left=Side(style="thin", color="FFCCCCCC"),
        right=Side(style="thin", color="FFCCCCCC"),
        top=Side(style="thin", color="FFCCCCCC"),
        bottom=Side(style="thin", color="FFCCCCCC"),
    )
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left   = Alignment(horizontal="left",   vertical="center", wrap_text=True)

    ws.merge_cells("A1:L1")
    tc = ws["A1"]
    tc.value     = "Órdenes de Admisión — Quálitas"
    tc.font      = Font(bold=True, color="FFFFFFFF", name="Arial", size=13)
    tc.fill      = PatternFill("solid", fgColor=RED)
    tc.alignment = center
    ws.row_dimensions[1].height = 28

    for ci, col in enumerate(COLS, 1):
        c = ws.cell(row=2, column=ci, value=col)
        c.fill = hdr_fill; c.font = hdr_font
        c.alignment = center; c.border = border
    ws.row_dimensions[2].height = 22

    for ri, row in enumerate(rows, 3):
        fill = row_even if ri % 2 == 0 else row_odd
        for ci, col in enumerate(COLS, 1):
            c = ws.cell(row=ri, column=ci, value=row.get(col, ""))
            c.fill = fill; c.border = border
            c.font = Font(name="Arial", size=9)
            c.alignment = left if ci in (7, 9, 11) else center

    for i, w in enumerate([15,16,28,14,14,12,28,16,28,12,50,30], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

def make_html(rows):
    """Reporte HTML autocontenido (se abre en cualquier navegador, sin internet)."""
    import html as _h
    from datetime import datetime
    th = "".join(f"<th>{_h.escape(c)}</th>" for c in COLS)
    body = ""
    for r in rows:
        tds = ""
        for c in COLS:
            v = _h.escape(str(r.get(c, "") or ""))
            if c == "Aplica Deducible" and v:
                cls = "si" if v == "SI" else "no"
                v = f'<span class="chip {cls}">{v}</span>'
            tds += f"<td>{v}</td>"
        body += f"<tr>{tds}</tr>"
    ahora = datetime.now().strftime("%d/%m/%Y %H:%M")
    return f"""<!doctype html>
<html lang="es"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Órdenes de Admisión — Quálitas</title>
<style>
 body{{font-family:Arial,Helvetica,sans-serif;margin:0;background:#F5FAFA;color:#222}}
 header{{background:#C00000;color:#fff;padding:16px 24px}}
 header h1{{margin:0;font-size:20px}} header p{{margin:4px 0 0;font-size:12px;opacity:.9}}
 .bar{{padding:12px 24px}} input{{padding:8px 12px;width:320px;max-width:100%;border:1px solid #ccc;border-radius:6px}}
 .wrap{{overflow:auto;padding:0 24px 24px}}
 table{{border-collapse:collapse;width:100%;font-size:12px;background:#fff}}
 th{{background:#006B6B;color:#fff;padding:8px;text-align:center;position:sticky;top:0;white-space:nowrap}}
 td{{border:1px solid #ddd;padding:6px 8px;vertical-align:top}}
 tr:nth-child(even) td{{background:#E0F4F4}}
 .chip{{padding:2px 10px;border-radius:10px;font-weight:bold;color:#fff}}
 .si{{background:#C00000}} .no{{background:#2E7D32}}
 @media print{{.bar{{display:none}}}}
</style></head><body>
<header><h1>Órdenes de Admisión — Quálitas</h1><p>{len(rows)} orden(es) · generado {ahora}</p></header>
<div class="bar"><input id="q" placeholder="Buscar (reporte, nombre, placas, vehículo…)" oninput="f()"></div>
<div class="wrap"><table id="t"><thead><tr>{th}</tr></thead><tbody>{body}</tbody></table></div>
<script>
function f(){{var q=document.getElementById('q').value.toLowerCase();
document.querySelectorAll('#t tbody tr').forEach(function(r){{r.style.display=r.innerText.toLowerCase().indexOf(q)>-1?'':'none'}})}}
</script></body></html>"""


def boton_abrir_html(html_str):
    """Botón que abre el reporte HTML en una pestaña nueva, sin descargar archivo."""
    import json
    import streamlit.components.v1 as components
    payload = json.dumps(html_str).replace("</", "<\\/")
    components.html(f"""
<style>
 body{{margin:0}}
 button{{width:100%;height:38px;background:#006B6B;color:#fff;border:0;border-radius:6px;
        font:600 14px Arial,sans-serif;cursor:pointer}}
 button:hover{{background:#004F4F}}
</style>
<button id="b">🌐  Abrir reporte en nueva pestaña</button>
<script>
 const H = {payload};
 document.getElementById('b').onclick = function() {{
   const w = window.open('', '_blank');
   if (!w) {{ alert('El navegador bloqueó la ventana. Permite ventanas emergentes para este sitio.'); return; }}
   w.document.open(); w.document.write(H); w.document.close();
 }};
</script>""", height=42)


# ── UI ────────────────────────────────────────────────────────────────────────
import os
from pathlib import Path
def _buscar_logo():
    """Cualquier imagen en la carpeta de la app cuyo nombre contenga 'logo' (sin importar mayúsculas)."""
    for p in sorted(Path(__file__).resolve().parent.iterdir()):
        if p.is_file() and "logo" in p.name.lower() and p.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp", ".svg", ".gif"):
            return str(p)
    return None

_LOGO = _buscar_logo()

st.set_page_config(page_title="Admisiones Quálitas", page_icon=_LOGO or "🚗", layout="wide")
st.markdown("""
<style>
.main{background-color:#F5FAFA}h1{color:#006B6B}
.stButton>button{background-color:#006B6B;color:white;border-radius:6px;font-weight:bold;padding:.4rem 1.2rem}
.stButton>button:hover{background-color:#004F4F}.block-container{padding-top:2rem}
</style>""", unsafe_allow_html=True)

c1, c2 = st.columns([1,6], vertical_alignment="center")
with c1:
    if _LOGO:
        st.image(_LOGO, width=180)
    else:
        st.markdown("## 🚗")
with c2:
    st.title("Extractor de Órdenes de Admisión — Quálitas")
    st.caption("Sube una o más órdenes en PDF (Automóviles o Ajuste Express) y descarga los datos en Excel o ábrelos en el navegador")
st.divider()

uploaded = st.file_uploader(
    "Arrastra aquí tus PDFs de Quálitas", type=["pdf"],
    accept_multiple_files=True,
    help="Formato Orden de Admisión Automóviles y Ajuste Express"
)

if uploaded:
    rows, errors = [], []
    with st.spinner("Procesando PDFs…"):
        for f in uploaded:
            try:
                data = extract_from_pdf(f)
                tipo = data.pop("_tipo","")
                row  = {col: data.get(col,"") for col in COLS}
                row["_tipo"] = tipo
                rows.append(row)
            except Exception as e:
                errors.append(f"**{f.name}**: {e}")

    for err in errors: st.error(err)

    if rows:
        st.success(f"✅ {len(rows)} PDF(s) procesados correctamente")
        import pandas as pd
        df = pd.DataFrame(rows)
        tipo_col = df.pop("_tipo")
        st.markdown("#### Vista previa")
        st.dataframe(df, use_container_width=True, height=min(200+len(rows)*38,500))

        with st.expander("🔍 Ver detalle por orden"):
            for i, row in enumerate(rows):
                badge = "🔵 Automóviles" if tipo_col.iloc[i]=="Automóviles" else "🟣 Ajuste Express"
                st.markdown(f"**{badge} — Reporte {row.get('N° Reporte',i+1)}**")
                c3 = st.columns(3)
                for j,(k,v) in enumerate([(k,v) for k,v in row.items() if k!="_tipo"]):
                    c3[j%3].markdown(f"- **{k}:** {v or '—'}")
                st.divider()

        excel_buf = make_excel(rows)
        html_data = make_html(rows)
        b1, b2 = st.columns(2)
        with b1:
            st.download_button(
                label="⬇️  Descargar Excel", data=excel_buf,
                file_name="admisiones_qualitas.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        with b2:
            boton_abrir_html(html_data)
else:
    st.info("👆 Sube uno o más PDFs de Quálitas para comenzar.")
    st.markdown("""
**Formatos compatibles:**
- 📄 Orden de Admisión Automóviles
- 📄 Orden de Admisión Ajuste Express

**Campos extraídos:**
`N° Reporte · N° Póliza · Vehículo · Modelo · Aplica Deducible · Placas · Nombre · Teléfono · E-mail · Fecha · Descripción de Daños · Centro de Reparación`
""")

