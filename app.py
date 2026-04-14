import os
import re
import html as html_lib
from datetime import date
from typing import Optional, Tuple

import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import boto3
from botocore.client import Config
import matplotlib.pyplot as plt

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN

except Exception:
    Presentation = None
    Inches = None

# --- CONFIGURACIÓN DE PÁGINA ---
st.set_page_config(page_title="Dashboard Comercial y Operaciones | SEARS", layout="wide")
st.title("📊 Análisis de Inventario, Rotación y Ventas - Cliente A")

# --- CREDENCIALES MINIO ---
MINIO_USUARIO = "admin"
MINIO_CONTRASEÑA = "admin123"
def _default_minio_endpoint() -> str:
    """Si la app corre en Docker, localhost:9000 apunta al propio contenedor, no al MinIO del host."""
    if os.path.exists("/.dockerenv"):
        return "http://host.docker.internal:9000"
    return "http://127.0.0.1:9000"


# Prioridad: variable de entorno > detección Docker > localhost.
# En Windows/Mac con Docker Desktop, host.docker.internal alcanza los puertos publicados en el host (p. ej. MinIO -p 9000:9000).
MINIO_ENDPOINT = os.environ.get("MINIO_ENDPOINT_URL") or _default_minio_endpoint()

# Si el nombre de "Marca" en el CSV no coincide con el sufijo del bucket (ej. "HOKA ONE ONE" vs imagenes-hoka)
MINIO_BUCKET_SLUG_MAP = {
    "hoka": "hoka",
    "hoka one one": "hoka",
    "hokaoneone": "hoka",
}

# MinIO funciona bien con direccionamiento path-style
BOTOCORE_S3 = Config(signature_version="s3v4", s3={"addressing_style": "path"})

s3_client = boto3.client(
    "s3",
    endpoint_url=MINIO_ENDPOINT,
    aws_access_key_id=MINIO_USUARIO,
    aws_secret_access_key=MINIO_CONTRASEÑA,
    config=BOTOCORE_S3,
    region_name="us-east-1",
)

MESES_ES = {
    "ENERO": 1,
    "FEBRERO": 2,
    "MARZO": 3,
    "ABRIL": 4,
    "MAYO": 5,
    "JUNIO": 6,
    "JULIO": 7,
    "AGOSTO": 8,
    "SEPTIEMBRE": 9,
    "SETIEMBRE": 9,
    "OCTUBRE": 10,
    "NOVIEMBRE": 11,
    "DICIEMBRE": 12,
}

IMAGE_EXTS = (".jpg", ".jpeg", ".png", ".webp", ".gif", ".bmp")


def _is_image_key(key: str) -> bool:
    k = key.lower().strip()
    if not k or k.endswith("/"):
        return False
    return any(k.endswith(ext) for ext in IMAGE_EXTS)


def _norm_estilo_folder(estilo) -> str:
    s = str(estilo).strip()
    s = "".join(s.split())  # todos los espacios (incl. raros)
    return s.upper()


def _slug_marca_bucket(marca) -> str:
    """Sufijo del bucket imagenes-{slug}, alineado a nombres de bucket S3/MinIO."""
    raw = str(marca).strip().lower()
    raw = " ".join(raw.split())
    if raw in MINIO_BUCKET_SLUG_MAP:
        slug = MINIO_BUCKET_SLUG_MAP[raw]
    else:
        slug = raw
        slug = re.sub(r"\s+", "-", slug)
        slug = re.sub(r"[^a-z0-9.\-]", "", slug)
        slug = re.sub(r"-+", "-", slug).strip("-")
    return slug or "sin-marca"


def _list_image_keys(bucket: str, prefix: str):
    keys = []
    token = None
    while True:
        kwargs = {"Bucket": bucket, "Prefix": prefix, "MaxKeys": 1000}
        if token:
            kwargs["ContinuationToken"] = token
        response = s3_client.list_objects_v2(**kwargs)
        for obj in response.get("Contents", []):
            k = obj.get("Key", "")
            if _is_image_key(k):
                keys.append(k)
        if response.get("IsTruncated"):
            token = response.get("NextContinuationToken")
        else:
            break
    return keys


@st.cache_data(ttl=180)
def _cached_sorted_image_keys(bucket: str, prefix: str):
    """Evita listar MinIO en cada celda; se invalida al cambiar TTL o limpiar caché de Streamlit."""
    try:
        return tuple(sorted(_list_image_keys(bucket, prefix)))
    except Exception:
        return tuple()


def obtener_url_imagen(marca, estilo):
    """Primera imagen (por nombre de clave ordenada) bajo {ESTILO}/ en imagenes-{marca}."""
    bucket = f"imagenes-{_slug_marca_bucket(marca)}"
    carpeta = _norm_estilo_folder(estilo)
    prefix = f"{carpeta}/"
    try:
        keys = list(_cached_sorted_image_keys(bucket, prefix))
        if not keys:
            return None
        primer_archivo = keys[0]
        return s3_client.generate_presigned_url(
            "get_object",
            Params={"Bucket": bucket, "Key": primer_archivo},
            ExpiresIn=3600,
        )
    except Exception:
        return None

def _clasificar_capa(dias):
    if pd.isna(dias):
        return "0. Sin fecha de compra"
    if dias <= 180:
        return "1. 0-6 Meses (Precio Lleno)"
    elif dias <= 270:
        return "2. 6-9 Meses (30% Desc)"
    elif dias <= 360:
        return "3. 9-12 Meses (40% Desc)"
    else:
        return "4. +12 Meses (50% Desc)"

def _alerta_resurtido(dias, st_pct, inv):
    if pd.isna(dias): return "Sin datos"
    # ALERTA: Si el producto está entre 4 y 6 meses (a punto de caer a capa de descuento),
    # tiene pocas piezas (ej. menos de 50) y se ha estado vendiendo (ST > 20%),
    # resurtir refrescará el promedio de antigüedad y completará tallas.
    if 120 <= dias <= 180 and inv > 0 and inv < 30 and st_pct >= 60:
        return "⚠️ Resurtir para refrescar capa"
    elif dias > 180:
        return "🔴 En capa de descuento"
    return "✅ Sano (Precio Lleno)"


def _directorio_informe_ejecutivo() -> str:
    """
    Carpeta por fecha de ejecución; misma fecha = misma carpeta (sobrescribe archivos).
    Prioridad:
    1) session_state['reporte_output_dir']
    2) env REPORT_OUTPUT_DIR
    3) carpeta del script (contenedor, si aplica)
    """
    base_cfg = st.session_state.get("reporte_output_dir") or os.environ.get("REPORT_OUTPUT_DIR")
    if base_cfg:
        base = os.path.abspath(str(base_cfg))
    else:
        file_ref = globals().get("__file__", os.getcwd())
        base = os.path.dirname(os.path.abspath(file_ref))
    d = date.today().isoformat()
    out = os.path.join(base, "informes_ejecutivos", d)
    os.makedirs(out, exist_ok=True)
    return out


def _normaliza_texto_id(x) -> str:
    """
    Normaliza IDs de texto para evitar duplicados tipo 36 vs 36.0:
    - recorta espacios
    - si es numérico entero, elimina el .0
    """
    if pd.isna(x):
        return ""
    s = str(x).strip()
    if s == "":
        return ""
    num = pd.to_numeric(s, errors="coerce")
    if pd.notna(num):
        f = float(num)
        if f.is_integer():
            return str(int(f))
    return s


def _forecast_ventas_simple(serie_mensual: pd.Series) -> Tuple[str, Optional[float]]:
    """Tendencia lineal simple sobre los últimos meses; retorna texto y valor proyectado o (mensaje, None)."""
    s = pd.to_numeric(serie_mensual, errors="coerce").dropna()
    if len(s) < 3:
        return "Datos insuficientes para proyección (se requieren al menos 3 meses con ventas).", None
    y = s.values.astype(float)[-6:]
    n = len(y)
    x = np.arange(n, dtype=float)
    slope, intercept = np.polyfit(x, y, 1)
    next_x = float(n)
    proj = slope * next_x + intercept
    if slope > 0.5:
        tend = "al alza"
    elif slope < -0.5:
        tend = "a la baja"
    else:
        tend = "estable"
    return (
        f"Tendencia reciente ({n} meses) {tend}; proyección orientativa próximo mes ~{max(0, proj):,.0f} pzas "
        "(ajuste lineal simple, no sustituye planeación formal).",
        float(max(0, proj)),
    )


def _inventario_ultimo_corte(inv: pd.DataFrame) -> Tuple[pd.DataFrame, str]:
    """
    Retorna inventario filtrado al último corte disponible en inv.
    Si no existen columnas de corte válidas, regresa inv completo.
    """
    if inv.empty or "MES CORTE" not in inv.columns or "AÑO CORTE" not in inv.columns:
        return inv.copy(), "N/D"
    i = inv.copy()
    i["_mes_num"] = i["MES CORTE"].astype(str).str.strip().str.upper().map(MESES_ES)
    i["_anio"] = pd.to_numeric(i["AÑO CORTE"], errors="coerce")
    i["_fecha_corte"] = pd.to_datetime({"year": i["_anio"], "month": i["_mes_num"], "day": 1}, errors="coerce")
    i_ok = i.dropna(subset=["_fecha_corte"]).copy()
    if i_ok.empty:
        return inv.copy(), "N/D"
    max_fc = i_ok["_fecha_corte"].max()
    i_last = i_ok[i_ok["_fecha_corte"] == max_fc].copy()
    corte_txt = pd.Timestamp(max_fc).strftime("%Y-%m")
    return i_last, corte_txt


def _tabla_top_texto(df: pd.DataFrame, cols: list[str], max_rows: int = 8) -> str:
    if df.empty:
        return "Sin datos."
    dd = df[cols].head(max_rows).copy()
    out = []
    for _, r in dd.iterrows():
        parts = []
        for c in cols:
            v = r.get(c, "")
            if isinstance(v, (float, np.floating)):
                if "Días" in c or "dias" in c.lower():
                    txt = f"{v:,.1f}"
                elif "%" in c or "ST" in c:
                    txt = f"{v:,.1f}"
                else:
                    txt = f"{v:,.0f}"
            else:
                txt = str(v)
            parts.append(f"{c}: {txt}")
        out.append(" - " + " | ".join(parts))
    return "\n".join(out)


def _save_bar_chart(df: pd.DataFrame, label_col: str, value_col: str, title: str, out_path: str, color: str = "#1f77b4"):
    if df.empty:
        return False
    plt.figure(figsize=(10, 4.8))
    vals = pd.to_numeric(df[value_col], errors="coerce").fillna(0)
    plt.bar(df[label_col].astype(str), vals, color=color)
    plt.xticks(rotation=45, ha="right")
    plt.title(title)
    plt.tight_layout()
    plt.savefig(out_path, dpi=150)
    plt.close()
    return True


def generar_informe_ejecutivo(ventas: pd.DataFrame, inv: pd.DataFrame) -> Tuple[str, str]:
    """
    Genera informe por Marca y División en HTML y Markdown.
    Retorna (ruta_html, ruta_md).
    """
    out_dir = _directorio_informe_ejecutivo()
    path_html = os.path.join(out_dir, "informe_ejecutivo.html")
    path_md = os.path.join(out_dir, "informe_ejecutivo.md")

    v = ventas.copy()
    i = inv.copy()
    if "Descripcion" in v.columns and "Descripción" not in v.columns:
        v = v.rename(columns={"Descripcion": "Descripción"})
    v["Vtas Mes Pzas"] = pd.to_numeric(v.get("Vtas Mes Pzas", 0), errors="coerce").fillna(0)
    i["Inventario Piezas"] = pd.to_numeric(i.get("Inventario Piezas", 0), errors="coerce").fillna(0)
    i_last, corte_txt = _inventario_ultimo_corte(i)

    if "Mes Venta" in v.columns:
        vm = v["Mes Venta"].astype(str).str.strip().str.upper().map(MESES_ES)
        va = pd.to_numeric(v["Año Venta"], errors="coerce")
        v["Fecha_Real_Venta"] = pd.to_datetime({"year": va, "month": vm, "day": 1}, errors="coerce")

    div_col = "Division" if "Division" in v.columns else None
    marcas = sorted(v["Marca"].dropna().astype(str).unique().tolist()) if "Marca" in v.columns else []
    if not marcas:
        marcas = sorted(i["Marca"].dropna().astype(str).unique().tolist()) if "Marca" in i.columns else []

    blocks_html: list[str] = []
    blocks_md: list[str] = []
    hoy = date.today().strftime("%d/%m/%Y")

    blocks_html.append(
        f"""<!DOCTYPE html>
<html lang="es"><head><meta charset="utf-8"><title>Informe ejecutivo</title>
<style>
body {{ font-family: Segoe UI, Arial, sans-serif; margin: 24px; color: #222; }}
h1 {{ color: #1a5276; }}
h2 {{ color: #2874a6; border-bottom: 1px solid #aed6f1; padding-bottom: 4px; }}
h3 {{ color: #1e8449; }}
.pos {{ color: #1e8449; }}
.alert {{ color: #c0392b; }}
ul {{ line-height: 1.5; }}
.footer {{ margin-top: 48px; font-size: 12px; color: #666; }}
</style></head><body>
<h1>Informe ejecutivo — Inventario y ventas SEARS</h1>
<p>Generado: {html_lib.escape(hoy)}. Alcance: por marca y división (datos completos cargados en el dashboard).</p>
<p>Inventario usado para KPIs: <strong>último corte disponible ({html_lib.escape(corte_txt)})</strong>.</p>
"""
    )
    blocks_md.append(
        f"# Informe ejecutivo\n\n_Generado: {hoy}. Por marca y división._\n\n"
        f"_Inventario usado para KPIs: último corte disponible ({corte_txt})._\n\n"
    )

    if not marcas:
        blocks_html.append("<p>No hay columnas de marca o datos vacíos para generar el informe.</p>")
        blocks_md.append("_No hay datos de marca para informar._\n")

    for marca in marcas:
        vv = (
            v[v["Marca"].astype(str) == marca].copy()
            if "Marca" in v.columns and not v.empty
            else pd.DataFrame()
        )
        ii = (
            i_last[i_last["Marca"].astype(str) == marca].copy()
            if "Marca" in i_last.columns and not i_last.empty
            else pd.DataFrame()
        )
        d_ventas = set()
        d_inv = set()
        if div_col and div_col in vv.columns and not vv.empty:
            d_ventas = set(vv[div_col].dropna().astype(str).unique().tolist())
        if div_col and div_col in ii.columns and not ii.empty:
            d_inv = set(ii[div_col].dropna().astype(str).unique().tolist())
        divs = sorted(d_ventas | d_inv)
        if not divs:
            divs = ["(Sin división)"]

        blocks_html.append(f"<h2>{html_lib.escape(marca)}</h2>")
        blocks_md.append(f"## {marca}\n\n")

        for div in divs:
            if div == "(Sin división)":
                v_sub = vv
                i_sub = ii
            else:
                v_sub = (
                    vv[vv[div_col].astype(str) == div]
                    if div_col and div_col in vv.columns
                    else pd.DataFrame()
                )
                i_sub = (
                    ii[ii[div_col].astype(str) == div]
                    if div_col and div_col in ii.columns
                    else pd.DataFrame()
                )

            vtas_tot = (
                float(v_sub["Vtas Mes Pzas"].sum())
                if not v_sub.empty and "Vtas Mes Pzas" in v_sub.columns
                else 0.0
            )
            inv_tot = (
                float(i_sub["Inventario Piezas"].sum())
                if not i_sub.empty and "Inventario Piezas" in i_sub.columns
                else 0.0
            )
            sell_in = vtas_tot + inv_tot
            st_pct = (vtas_tot / sell_in * 100) if sell_in > 0 else 0.0

            positivos: list[str] = []
            alertas: list[str] = []
            if st_pct >= 35:
                positivos.append(f"Sell-through consolidado alto ({st_pct:.1f}%), buen flujo vs inventario.")
            elif st_pct >= 20:
                positivos.append(f"Sell-through moderado ({st_pct:.1f}%).")
            if inv_tot > 0 and vtas_tot > inv_tot * 0.4:
                positivos.append("Ventas recientes relevantes frente al stock actual.")
            if inv_tot > 5000 and st_pct < 15:
                alertas.append("Inventario elevado con sell-through bajo: revisar promociones, traslados o compras.")
            if inv_tot > 0 and vtas_tot == 0:
                alertas.append("Hay inventario sin ventas en el periodo de ventas del CSV: riesgo de obsolescencia.")

            forecast_txt = "Sin serie de ventas mensuales para esta división."
            if not v_sub.empty and "Fecha_Real_Venta" in v_sub.columns and v_sub["Fecha_Real_Venta"].notna().any():
                vs = v_sub.dropna(subset=["Fecha_Real_Venta"]).copy()
                vs["Mes_Año"] = vs["Fecha_Real_Venta"].dt.to_period("M")
                ser = vs.groupby("Mes_Año", dropna=False)["Vtas Mes Pzas"].sum().sort_index()
                forecast_txt, _proj = _forecast_ventas_simple(ser)

            div_esc = html_lib.escape(str(div))
            blocks_html.append(f"<h3>División: {div_esc}</h3>")
            blocks_html.append(
                "<ul>"
                f"<li><strong>Ventas (pzas en CSV / mes registrado):</strong> {vtas_tot:,.0f}</li>"
                f"<li><strong>Inventario (pzas):</strong> {inv_tot:,.0f}</li>"
                f"<li><strong>Sell-through aprox.:</strong> {st_pct:.1f}%</li>"
                "</ul>"
            )
            blocks_md.append(f"### División: {div}\n\n")
            blocks_md.append(
                f"- Ventas (pzas): {vtas_tot:,.0f}\n"
                f"- Inventario (pzas): {inv_tot:,.0f}\n"
                f"- Sell-through aprox.: {st_pct:.1f}%\n\n"
            )

            blocks_html.append("<p><strong>Puntos destacados</strong></p><ul>")
            if positivos:
                for p in positivos:
                    blocks_html.append(f'<li class="pos">{html_lib.escape(p)}</li>')
                    blocks_md.append(f"- **Positivo:** {p}\n")
            else:
                blocks_html.append("<li>Sin señales automáticas positivas fuertes con los umbrales actuales.</li>")
                blocks_md.append("- Sin señales positivas automáticas destacadas.\n")
            blocks_html.append("</ul>")

            blocks_html.append("<p><strong>Oportunidades / riesgos</strong></p><ul>")
            if alertas:
                for a in alertas:
                    blocks_html.append(f'<li class="alert">{html_lib.escape(a)}</li>')
                    blocks_md.append(f"- **Atención:** {a}\n")
            else:
                blocks_html.append("<li>Sin alertas automáticas críticas con los umbrales actuales.</li>")
                blocks_md.append("- Sin alertas críticas automáticas.\n")
            blocks_html.append("</ul>")

            blocks_html.append(
                f"<p><strong>Forecast / lectura de tendencia</strong></p><p>{html_lib.escape(forecast_txt)}</p>"
            )
            blocks_md.append(f"**Forecast / tendencia:** {forecast_txt}\n\n")
            blocks_md.append("---\n\n")

        blocks_html.append("<hr>")

    blocks_html.append(
        '<p class="footer">Documento generado por el dashboard. El forecast es orientativo (regresión lineal simple).</p></body></html>'
    )

    with open(path_html, "w", encoding="utf-8") as f:
        f.write("\n".join(blocks_html))
    with open(path_md, "w", encoding="utf-8") as f:
        f.write("\n".join(blocks_md))

    return path_html, path_md

def _configurar_celda(cell, texto, font_size=10, bold=False, color=None):
    """Aplica formato profesional a una celda de tabla."""
    paragraph = cell.text_frame.paragraphs[0]
    paragraph.text = str(texto)
    paragraph.font.size = Pt(font_size)
    paragraph.font.bold = bold
    if color:
        paragraph.font.color.rgb = color
    paragraph.alignment = PP_ALIGN.LEFT

def generar_presentacion_ejecutiva(ventas: pd.DataFrame, inv: pd.DataFrame) -> Optional[str]:
    """
    Genera una presentación ejecutiva PowerPoint con:
      - Portada
      - Resumen global (KPIs + tabla por marca)
      - Por cada marca × división: slide KPIs + Top-ST + Top-Inventario + Tiendas
      - Slide de Capas de Inventario consolidado
    """
    if Presentation is None or Inches is None:
        return None

    out_dir = _directorio_informe_ejecutivo()
    path_pptx = os.path.join(out_dir, "presentacion_ejecutiva.pptx")

    # ── Limpieza y preparación de datos ──────────────────────────────────────
    v = ventas.copy()
    i = inv.copy()
    if "Descripcion" in v.columns and "Descripción" not in v.columns:
        v = v.rename(columns={"Descripcion": "Descripción"})
    v["Vtas Mes Pzas"] = pd.to_numeric(v.get("Vtas Mes Pzas", 0), errors="coerce").fillna(0)
    i["Inventario Piezas"] = pd.to_numeric(i.get("Inventario Piezas", 0), errors="coerce").fillna(0)

    if "Mes Venta" in v.columns:
        vm = v["Mes Venta"].astype(str).str.strip().str.upper().map(MESES_ES)
        va = pd.to_numeric(v["Año Venta"], errors="coerce")
        v["Fecha_Real_Venta"] = pd.to_datetime({"year": va, "month": vm, "day": 1}, errors="coerce")

    if "Última Compra" in i.columns:
        i["Fecha_Ultima_Compra"] = pd.to_datetime(i["Última Compra"], dayfirst=True, errors="coerce")

    i_last, corte_txt = _inventario_ultimo_corte(i)

    div_col = "Division" if "Division" in v.columns else None
    marcas = sorted(v["Marca"].dropna().astype(str).unique().tolist()) if "Marca" in v.columns else []
    if not marcas:
        marcas = sorted(i_last["Marca"].dropna().astype(str).unique().tolist()) if "Marca" in i_last.columns else []

    hoy = date.today().strftime("%d/%m/%Y")

    # ── Helpers internos ─────────────────────────────────────────────────────
    def _fill_header(tbl, headers, bg_rgb):
        """Pinta encabezados de tabla con fondo de color y texto blanco."""
        for c, h in enumerate(headers):
            cell = tbl.cell(0, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg_rgb
            _configurar_celda(cell, h, 11, True, RGBColor(255, 255, 255))

    def _slide_solo_titulo(prs, title_text):
        """Agrega slide con layout 'Solo título' y retorna el objeto slide."""
        sl = prs.slides.add_slide(prs.slide_layouts[5])
        sl.shapes.title.text = title_text
        return sl

    def _add_kpi_box(sl, text, top_in=1.15):
        """Caja de texto con KPIs destacados."""
        txb = sl.shapes.add_textbox(Inches(0.3), Inches(top_in), Inches(9.4), Inches(0.65))
        tf = txb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = text
        p.font.bold = True
        p.font.size = Pt(14)
        p.font.color.rgb = RGBColor(31, 97, 141)

    def _add_note(sl, text, top_in=5.2):
        """Nota o texto de tendencia al pie de la diapositiva."""
        txb = sl.shapes.add_textbox(Inches(0.3), Inches(top_in), Inches(9.4), Inches(0.7))
        tf = txb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = text
        p.font.size = Pt(9)
        p.font.italic = True
        p.font.color.rgb = RGBColor(100, 100, 100)

    # ── Iniciar presentación ─────────────────────────────────────────────────
    prs = Presentation()

    # ── 1. PORTADA ────────────────────────────────────────────────────────────
    slide0 = prs.slides.add_slide(prs.slide_layouts[0])
    slide0.shapes.title.text = "Presentación Ejecutiva"
    slide0.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(26, 82, 118)
    slide0.placeholders[1].text = (
        f"Análisis de Inventario y Ventas por Canal\n"
        f"Corte de inventario: {corte_txt}\n"
        f"Generado el: {hoy}"
    )

    # ── 2. RESUMEN GLOBAL ────────────────────────────────────────────────────
    slide_res = _slide_solo_titulo(prs, "Resumen Global del Portafolio")

    total_vtas  = float(v["Vtas Mes Pzas"].sum())
    total_inv   = float(i_last["Inventario Piezas"].sum())
    total_si    = total_vtas + total_inv
    total_st    = (total_vtas / total_si * 100) if total_si > 0 else 0.0
    n_marcas    = len(marcas)
    col_tienda_g = "NOMBRE DE TIENDA" if "NOMBRE DE TIENDA" in i_last.columns else "Tienda"
    n_tiendas_g  = i_last[col_tienda_g].nunique() if col_tienda_g in i_last.columns else 0

    _add_kpi_box(
        slide_res,
        f"Marcas: {n_marcas}   |   Tiendas con inventario: {n_tiendas_g}   |   "
        f"Ventas totales: {total_vtas:,.0f} pzas   |   "
        f"Inventario: {total_inv:,.0f} pzas   |   "
        f"Sell-Through global: {total_st:.1f}%",
        top_in=1.1,
    )

    # Tabla resumen por marca
    marc_rows = []
    for m in marcas:
        vv_g = v[v["Marca"].astype(str) == m] if "Marca" in v.columns else pd.DataFrame()
        ii_g = i_last[i_last["Marca"].astype(str) == m] if "Marca" in i_last.columns else pd.DataFrame()
        mv = float(vv_g["Vtas Mes Pzas"].sum()) if not vv_g.empty else 0.0
        mi = float(ii_g["Inventario Piezas"].sum()) if not ii_g.empty else 0.0
        si = mv + mi
        st_m = (mv / si * 100) if si > 0 else 0.0
        marc_rows.append((m, mv, mi, st_m))

    if marc_rows:
        nr = len(marc_rows) + 1
        tbl_g = slide_res.shapes.add_table(
            nr, 4, Inches(0.5), Inches(2.0), Inches(9.0), Inches(min(0.42 * nr, 3.8))
        ).table
        _fill_header(tbl_g, ["Marca", "Ventas (pzas)", "Inventario (pzas)", "Sell-Through %"], RGBColor(26, 82, 118))
        for ri, (m, mv, mi, st_m) in enumerate(marc_rows, 1):
            _configurar_celda(tbl_g.cell(ri, 0), m, 10)
            _configurar_celda(tbl_g.cell(ri, 1), f"{mv:,.0f}", 10)
            _configurar_celda(tbl_g.cell(ri, 2), f"{mi:,.0f}", 10)
            _configurar_celda(tbl_g.cell(ri, 3), f"{st_m:.1f}%", 10)

    # ── 3. POR MARCA × DIVISIÓN ───────────────────────────────────────────────
    for marca in marcas:
        vv = v[v["Marca"].astype(str) == marca].copy() if "Marca" in v.columns else pd.DataFrame()
        ii = i_last[i_last["Marca"].astype(str) == marca].copy() if "Marca" in i_last.columns else pd.DataFrame()

        d_v = set(vv[div_col].dropna().astype(str).unique()) if div_col and div_col in vv.columns and not vv.empty else set()
        d_i = set(ii[div_col].dropna().astype(str).unique()) if div_col and div_col in ii.columns and not ii.empty else set()
        divs = sorted(d_v | d_i) or ["(Sin división)"]

        for div in divs:
            if div == "(Sin división)":
                v_sub = vv
                i_sub = ii
            else:
                v_sub = vv[vv[div_col].astype(str) == div] if div_col and div_col in vv.columns else pd.DataFrame()
                i_sub = ii[ii[div_col].astype(str) == div] if div_col and div_col in ii.columns else pd.DataFrame()

            vtot = float(v_sub["Vtas Mes Pzas"].sum()) if not v_sub.empty else 0.0
            itot = float(i_sub["Inventario Piezas"].sum()) if not i_sub.empty else 0.0
            sell_in = vtot + itot
            st = (vtot / sell_in * 100) if sell_in > 0 else 0.0

            # ── 3a. Slide: KPIs + Top Modelos ────────────────────────────────
            div_label = div if div != "(Sin división)" else "General"
            slide = _slide_solo_titulo(prs, f"{marca}  ·  División: {div_label}")
            _add_kpi_box(
                slide,
                f"Ventas: {vtot:,.0f} pzas   |   Inventario: {itot:,.0f} pzas   |   Sell-Through: {st:.1f}%",
            )

            # --- Top Modelos por Sell-Through ---
            top_st_s = pd.DataFrame()
            if not v_sub.empty and "Estilo" in v_sub.columns:
                agg_v = v_sub.groupby("Estilo", dropna=False)["Vtas Mes Pzas"].sum().reset_index()
                agg_i = (
                    i_sub.groupby("Estilo", dropna=False)["Inventario Piezas"].sum().reset_index()
                    if not i_sub.empty and "Estilo" in i_sub.columns
                    else pd.DataFrame(columns=["Estilo", "Inventario Piezas"])
                )
                agg_e = pd.merge(agg_v, agg_i, on="Estilo", how="outer").fillna(0)
                agg_e["_si"] = agg_e["Vtas Mes Pzas"] + agg_e["Inventario Piezas"]
                agg_e["ST%"] = np.where(
                    agg_e["_si"] > 5,
                    agg_e["Vtas Mes Pzas"] / agg_e["_si"] * 100,
                    0.0,
                )
                top_st_s = agg_e[agg_e["_si"] > 5].sort_values("ST%", ascending=False).head(6).reset_index(drop=True)

            # --- Top Modelos por Inventario ---
            top_inv_s = pd.DataFrame()
            if not i_sub.empty and "Estilo" in i_sub.columns:
                agg_inv = i_sub.groupby("Estilo", dropna=False)["Inventario Piezas"].sum().reset_index()
                if "Fecha_Ultima_Compra" in i_sub.columns:
                    dias_s = (
                        i_sub.groupby("Estilo", dropna=False)["Fecha_Ultima_Compra"]
                        .max()
                        .reset_index()
                    )
                    dias_s["Días"] = (
                        pd.Timestamp.now().normalize() - dias_s["Fecha_Ultima_Compra"].dt.normalize()
                    ).dt.days.fillna(0).clip(lower=0).astype(int)
                    agg_inv = agg_inv.merge(dias_s[["Estilo", "Días"]], on="Estilo", how="left")
                else:
                    agg_inv["Días"] = 0
                top_inv_s = agg_inv.sort_values("Inventario Piezas", ascending=False).head(6).reset_index(drop=True)

            # Tabla izquierda: Top ST
            if not top_st_s.empty:
                nr_st = len(top_st_s) + 1
                tbl_st = slide.shapes.add_table(
                    nr_st, 3, Inches(0.3), Inches(2.05), Inches(4.5), Inches(min(0.42 * nr_st, 2.9))
                ).table
                _fill_header(tbl_st, ["Estilo", "Ventas", "ST %"], RGBColor(39, 174, 96))
                for ri, row in top_st_s.iterrows():
                    _configurar_celda(tbl_st.cell(ri + 1, 0), str(row["Estilo"]), 10)
                    _configurar_celda(tbl_st.cell(ri + 1, 1), f"{row['Vtas Mes Pzas']:,.0f}", 10)
                    _configurar_celda(tbl_st.cell(ri + 1, 2), f"{row['ST%']:.1f}%", 10)

            # Tabla derecha: Top Inventario
            if not top_inv_s.empty:
                nr_inv = len(top_inv_s) + 1
                tbl_inv = slide.shapes.add_table(
                    nr_inv, 3, Inches(5.2), Inches(2.05), Inches(4.5), Inches(min(0.42 * nr_inv, 2.9))
                ).table
                _fill_header(tbl_inv, ["Estilo", "Stock", "Días Piso"], RGBColor(211, 84, 0))
                for ri, row in top_inv_s.iterrows():
                    _configurar_celda(tbl_inv.cell(ri + 1, 0), str(row["Estilo"]), 10)
                    _configurar_celda(tbl_inv.cell(ri + 1, 1), f"{row['Inventario Piezas']:,.0f}", 10)
                    _configurar_celda(tbl_inv.cell(ri + 1, 2), f"{row.get('Días', 0):,.0f}", 10)

            # Forecast / tendencia al pie
            forecast_txt = "Sin datos de serie mensual suficientes."
            if not v_sub.empty and "Fecha_Real_Venta" in v_sub.columns and v_sub["Fecha_Real_Venta"].notna().any():
                vs2 = v_sub.dropna(subset=["Fecha_Real_Venta"]).copy()
                vs2["_per"] = vs2["Fecha_Real_Venta"].dt.to_period("M")
                ser = vs2.groupby("_per", dropna=False)["Vtas Mes Pzas"].sum().sort_index()
                forecast_txt, _ = _forecast_ventas_simple(ser)
            _add_note(slide, f"📈 Tendencia: {forecast_txt}")

            # ── 3b. Slide: Desempeño por Tienda ──────────────────────────────
            slide_t = _slide_solo_titulo(prs, f"{marca}  ·  Tiendas  ·  Div: {div_label}")
            col_t  = "NOMBRE DE TIENDA" if "NOMBRE DE TIENDA" in i_sub.columns else "Tienda"
            col_tv = "NOMBRE DE TIENDA" if "NOMBRE DE TIENDA" in v_sub.columns else "Tienda"

            # Top tiendas por inventario (izquierda)
            if not i_sub.empty and col_t in i_sub.columns:
                top_t_inv = (
                    i_sub.groupby(col_t, dropna=False)["Inventario Piezas"]
                    .sum().reset_index()
                    .sort_values("Inventario Piezas", ascending=False)
                    .head(8).reset_index(drop=True)
                )
                nr_ti = len(top_t_inv) + 1
                tbl_ti = slide_t.shapes.add_table(
                    nr_ti, 2, Inches(0.3), Inches(1.3), Inches(4.5), Inches(min(0.42 * nr_ti, 3.8))
                ).table
                _fill_header(tbl_ti, ["Tienda (Top Inventario)", "Piezas"], RGBColor(26, 82, 118))
                for ri, row in top_t_inv.iterrows():
                    _configurar_celda(tbl_ti.cell(ri + 1, 0), str(row[col_t])[:38], 9)
                    _configurar_celda(tbl_ti.cell(ri + 1, 1), f"{row['Inventario Piezas']:,.0f}", 9)

            # Top tiendas por ventas (derecha)
            if not v_sub.empty and col_tv in v_sub.columns:
                top_t_vta = (
                    v_sub.groupby(col_tv, dropna=False)["Vtas Mes Pzas"]
                    .sum().reset_index()
                    .sort_values("Vtas Mes Pzas", ascending=False)
                    .head(8).reset_index(drop=True)
                )
                nr_tv = len(top_t_vta) + 1
                tbl_tv = slide_t.shapes.add_table(
                    nr_tv, 2, Inches(5.2), Inches(1.3), Inches(4.5), Inches(min(0.42 * nr_tv, 3.8))
                ).table
                _fill_header(tbl_tv, ["Tienda (Top Ventas)", "Piezas vendidas"], RGBColor(39, 174, 96))
                for ri, row in top_t_vta.iterrows():
                    _configurar_celda(tbl_tv.cell(ri + 1, 0), str(row[col_tv])[:38], 9)
                    _configurar_celda(tbl_tv.cell(ri + 1, 1), f"{row['Vtas Mes Pzas']:,.0f}", 9)

    # ── 4. SLIDE CAPAS DE INVENTARIO (GLOBAL) ────────────────────────────────
    i_cap = i_last.copy()
    if "Fecha_Ultima_Compra" not in i_cap.columns and "Última Compra" in i_cap.columns:
        i_cap["Fecha_Ultima_Compra"] = pd.to_datetime(i_cap["Última Compra"], dayfirst=True, errors="coerce")

    if "Fecha_Ultima_Compra" in i_cap.columns:
        slide_cap = _slide_solo_titulo(prs, "Análisis de Capas de Inventario — Global")
        i_cap["_dias_cap"] = (
            pd.Timestamp.now().normalize() - i_cap["Fecha_Ultima_Compra"].dt.normalize()
        ).dt.days.fillna(0).clip(lower=0)
        i_cap["Capa"] = i_cap["_dias_cap"].apply(_clasificar_capa)
        resumen_cap = (
            i_cap.groupby("Capa", dropna=False)["Inventario Piezas"]
            .sum().reset_index()
            .sort_values("Capa").reset_index(drop=True)
        )
        _add_kpi_box(slide_cap, "Distribución de piezas según antigüedad de compra (Precio Lleno → Descuento)", top_in=1.1)
        cap_colors_rgb = {
            "1. 0-6 Meses (Precio Lleno)": RGBColor(44, 160, 44),
            "2. 6-9 Meses (30% Desc)":     RGBColor(200, 160, 0),
            "3. 9-12 Meses (40% Desc)":    RGBColor(211, 84, 0),
            "4. +12 Meses (50% Desc)":     RGBColor(192, 57, 43),
            "0. Sin fecha de compra":       RGBColor(127, 140, 141),
        }
        if not resumen_cap.empty:
            total_cap = resumen_cap["Inventario Piezas"].sum()
            nr_cap = len(resumen_cap) + 1
            tbl_cap = slide_cap.shapes.add_table(
                nr_cap, 3, Inches(1.5), Inches(2.0), Inches(7.0), Inches(min(0.5 * nr_cap, 3.8))
            ).table
            _fill_header(tbl_cap, ["Capa de Inventario", "Piezas", "% del Total"], RGBColor(52, 73, 94))
            for ri, row in resumen_cap.iterrows():
                capa_name = str(row["Capa"])
                pct_cap = (row["Inventario Piezas"] / total_cap * 100) if total_cap > 0 else 0.0
                font_color = cap_colors_rgb.get(capa_name, RGBColor(50, 50, 50))
                _configurar_celda(tbl_cap.cell(ri + 1, 0), capa_name, 11, True, font_color)
                _configurar_celda(tbl_cap.cell(ri + 1, 1), f"{row['Inventario Piezas']:,.0f}", 11)
                _configurar_celda(tbl_cap.cell(ri + 1, 2), f"{pct_cap:.1f}%", 11)

    # ── Guardar ───────────────────────────────────────────────────────────────
    prs.save(path_pptx)
    return path_pptx


def _semaforo_rotacion(vtas: float, inv: float) -> str:
    if inv <= 0 and vtas > 0:
        return "🟢 Alta"
    if vtas > inv * 0.5:
        return "🟢 Alta"
    if inv > vtas * 3:
        return "🔴 Baja"
    return "🟡 Media"


@st.cache_data
def cargar_datos():
    ventas = pd.read_csv("bd_ventas_.csv")
    inv = pd.read_csv("bd_invt_.csv")
    ventas.columns = ventas.columns.str.strip()
    inv.columns = inv.columns.str.strip()

    if "Descripcion" in ventas.columns and "Descripción" not in ventas.columns:
        ventas = ventas.rename(columns={"Descripcion": "Descripción"})

    ventas["Vtas Mes Pzas"] = pd.to_numeric(ventas["Vtas Mes Pzas"], errors="coerce").fillna(0)
    ventas["Vtas Mes Pzas"] = ventas["Vtas Mes Pzas"].clip(lower=0)

    inv["Inventario Piezas"] = pd.to_numeric(inv["Inventario Piezas"], errors="coerce").fillna(0)
    inv["Inventario Piezas"] = inv["Inventario Piezas"].clip(lower=0)

    if "Mes Venta" in ventas.columns:
        vm = ventas["Mes Venta"].astype(str).str.strip().str.upper().map(MESES_ES)
        va = pd.to_numeric(ventas["Año Venta"], errors="coerce")
        ventas["Fecha_Real_Venta"] = pd.to_datetime(
            {"year": va, "month": vm, "day": 1}, errors="coerce"
        )

    if "Última Compra" in inv.columns:
        inv["Fecha_Ultima_Compra"] = pd.to_datetime(inv["Última Compra"], dayfirst=True, errors="coerce")

    if "Última Compra" in ventas.columns:
        ventas["Fecha_Ultima_Compra_Vta"] = pd.to_datetime(
            ventas["Última Compra"], dayfirst=True, errors="coerce"
        )

    for df in (ventas, inv):
        if "Gender" not in df.columns:
            df["Gender"] = "SIN GÉNERO"
        else:
            df["Gender"] = df["Gender"].fillna("SIN GÉNERO").astype(str).str.strip()

    # Homologa columnas de identidad para evitar duplicados por formato (ej. 36 vs 36.0).
    cols_homologar = ["Division", "SKU", "Estilo", "LINEA", "Marca", "Gender"]
    for c in cols_homologar:
        if c in ventas.columns:
            ventas[c] = ventas[c].apply(_normaliza_texto_id)
        if c in inv.columns:
            inv[c] = inv[c].apply(_normaliza_texto_id)

    return ventas, inv


ventas_df, inv_df = cargar_datos()
# Copias sin filtrar para informe ejecutivo (marca × división sobre todo el universo)
ventas_df_sin_filtro = ventas_df.copy()
inv_df_sin_filtro = inv_df.copy()

# --- BARRA LATERAL (FILTROS) ---
st.sidebar.header("Filtros Globales")
marcas_disponibles = sorted(ventas_df["Marca"].dropna().unique().tolist())
marca_seleccionada = st.sidebar.selectbox("Selecciona una Marca", ["Todas"] + marcas_disponibles)

if marca_seleccionada != "Todas":
    ventas_df = ventas_df[ventas_df["Marca"] == marca_seleccionada]
    inv_df = inv_df[inv_df["Marca"] == marca_seleccionada]

divis_col = "Division" if "Division" in ventas_df.columns else None
if divis_col:
    divisiones_disp = sorted(ventas_df[divis_col].dropna().astype(str).unique().tolist())
    division_sel = st.sidebar.selectbox("División", ["Todas"] + divisiones_disp)
    if division_sel != "Todas":
        ventas_df = ventas_df[ventas_df[divis_col].astype(str) == division_sel]
        if divis_col in inv_df.columns:
            inv_df = inv_df[inv_df[divis_col].astype(str) == division_sel]

lineas_disponibles = sorted(ventas_df["LINEA"].dropna().unique().tolist())
linea_seleccionada = st.sidebar.selectbox("Selecciona una Línea", ["Todas"] + lineas_disponibles)

if linea_seleccionada != "Todas":
    ventas_df = ventas_df[ventas_df["LINEA"] == linea_seleccionada]
    inv_df = inv_df[inv_df["LINEA"] == linea_seleccionada]

generos_disp = sorted(ventas_df["Gender"].dropna().unique().tolist())
gender_sel = st.sidebar.selectbox("Género", ["Todos"] + generos_disp)

if gender_sel != "Todos":
    ventas_df = ventas_df[ventas_df["Gender"] == gender_sel]
    inv_df = inv_df[inv_df["Gender"] == gender_sel]

_est_v = set(ventas_df["Estilo"].dropna().astype(str).str.strip().unique()) if "Estilo" in ventas_df.columns else set()
_est_i = set(inv_df["Estilo"].dropna().astype(str).str.strip().unique()) if "Estilo" in inv_df.columns else set()
estilos_disponibles = sorted(_est_v | _est_i, key=str.upper)
estilos_sel = st.sidebar.multiselect(
    "Estilos (vacío = todos; búsqueda en el desplegable)",
    options=estilos_disponibles,
    default=[],
    help="Selecciona uno o más estilos para acotar vistas y comparar modelos.",
)
if estilos_sel:
    ventas_df = ventas_df[ventas_df["Estilo"].astype(str).str.strip().isin(estilos_sel)]
    inv_df = inv_df[inv_df["Estilo"].astype(str).str.strip().isin(estilos_sel)]

with st.sidebar.expander("📄 Informe ejecutivo (dirección)", expanded=False):
    st.caption(
        "Genera HTML, Markdown y PowerPoint con KPIs, hallazgos, forecast y gráficas por marca/división. "
        "Usa todos los datos del CSV (sin filtros laterales)."
    )
    default_base = os.environ.get("REPORT_OUTPUT_DIR", "")
    out_base_ui = st.text_input(
        "Ruta base de salida (opcional)",
        value=default_base,
        help=(
            "Si la app corre en Docker, usa una ruta mapeada al host. "
            "Si se deja vacío, se usa la carpeta del contenedor/script."
        ),
        key="ui_out_dir",
    )
    st.session_state["reporte_output_dir"] = out_base_ui.strip()
    if st.button("Generar informe ahora", key="btn_informe_ejecutivo"):
        try:
            p_html, p_md = generar_informe_ejecutivo(ventas_df_sin_filtro, inv_df_sin_filtro)
            p_pptx = generar_presentacion_ejecutiva(ventas_df_sin_filtro, inv_df_sin_filtro)
            ok_html = os.path.exists(p_html)
            ok_md = os.path.exists(p_md)
            ok_pptx = bool(p_pptx and os.path.exists(p_pptx))
            size_html = os.path.getsize(p_html) if ok_html else 0
            size_md = os.path.getsize(p_md) if ok_md else 0
            size_pptx = os.path.getsize(p_pptx) if ok_pptx else 0
            st.success("Informe generado.")
            st.markdown(f"- Carpeta: `{os.path.dirname(p_html)}`")
            st.markdown(f"- HTML: `{p_html}` ({size_html:,} bytes)")
            st.markdown(f"- Markdown: `{p_md}` ({size_md:,} bytes)")
            if p_pptx:
                st.markdown(f"- PowerPoint: `{p_pptx}` ({size_pptx:,} bytes)")
            else:
                st.warning(
                    "No se generó PowerPoint porque falta la librería `python-pptx` en el entorno actual."
                )

            if str(os.path.dirname(p_html)).startswith("/app"):
                st.info(
                    "La app está guardando dentro del contenedor (`/app`). "
                    "Para verlo en Windows, configura un volumen Docker o usa los botones de descarga."
                )

            if ok_html:
                with open(p_html, "rb") as fh:
                    st.download_button(
                        "Descargar HTML",
                        data=fh.read(),
                        file_name=os.path.basename(p_html),
                        mime="text/html",
                        key="dl_html_informe",
                    )
            if ok_md:
                with open(p_md, "rb") as fm:
                    st.download_button(
                        "Descargar Markdown",
                        data=fm.read(),
                        file_name=os.path.basename(p_md),
                        mime="text/markdown",
                        key="dl_md_informe",
                    )
            if ok_pptx:
                with open(p_pptx, "rb") as fp:
                    st.download_button(
                        "Descargar PowerPoint",
                        data=fp.read(),
                        file_name=os.path.basename(p_pptx),
                        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                        key="dl_pptx_informe",
                    )
            if not ok_html or not ok_md:
                st.warning(
                    "La función terminó, pero no se encontraron todos los archivos esperados. "
                    "Revisa permisos de escritura en la carpeta del proyecto."
                )
        except Exception as ex:
            st.error(f"No se pudo generar el informe: {ex}")

AGG_KEYS_MODEL = ["Estilo", "Descripción", "Marca", "LINEA", "Gender"]
AGG_KEYS_INV = ["Estilo", "Marca", "LINEA", "Gender"]

# --- CÁLCULOS GLOBALES ---
# Inventario actual = último corte disponible (para KPIs operativos actuales).
inv_actual_df, corte_actual_txt = _inventario_ultimo_corte(inv_df)

ventas_agrupadas = (
    ventas_df.groupby(AGG_KEYS_MODEL, dropna=False)["Vtas Mes Pzas"].sum().reset_index()
)

if "Fecha_Ultima_Compra" in inv_actual_df.columns:
    inv_agrupado = inv_actual_df.groupby(AGG_KEYS_INV, dropna=False).agg(
        Inventario_Piezas=("Inventario Piezas", "sum"),
        Ultima_Compra_Max=("Fecha_Ultima_Compra", "max"),
    ).reset_index()
else:
    inv_agrupado = (
        inv_actual_df.groupby(AGG_KEYS_INV, dropna=False)
        .agg(Inventario_Piezas=("Inventario Piezas", "sum"))
        .reset_index()
    )

inv_agrupado = inv_agrupado.rename(columns={"Inventario_Piezas": "Inventario Piezas"})

df_master = pd.merge(ventas_agrupadas, inv_agrupado, on=AGG_KEYS_INV, how="outer").fillna(0)

df_master["Sell-Out"] = df_master["Vtas Mes Pzas"].clip(lower=0)
df_master["Sell-In"] = df_master["Sell-Out"] + df_master["Inventario Piezas"].clip(lower=0)
df_master["Sell-Through %"] = np.where(
    df_master["Sell-In"] > 0, (df_master["Sell-Out"] / df_master["Sell-In"]) * 100, 0.0
)
df_master["Sell-Through %"] = df_master["Sell-Through %"].clip(lower=0, upper=100).round(2)

if "Ultima_Compra_Max" in df_master.columns:
    fecha_actual = pd.Timestamp.now().normalize()
    df_master["Días en Piso"] = (
        fecha_actual - pd.to_datetime(df_master["Ultima_Compra_Max"])
    ).dt.days.fillna(0).astype(int)

# (Añadir esto después del cálculo de "Días en Piso" en df_master)
if "Días en Piso" in df_master.columns:
    df_master["Capa de Inventario"] = df_master["Días en Piso"].apply(_clasificar_capa)
    df_master["Alerta Capa"] = df_master.apply(
        lambda r: _alerta_resurtido(r["Días en Piso"], r["Sell-Through %"], r["Inventario Piezas"]), axis=1
    )

promedio_mensual_modelo = None
if not ventas_df.empty and "Fecha_Real_Venta" in ventas_df.columns:
    vm = ventas_df.dropna(subset=["Fecha_Real_Venta"]).copy()
    if not vm.empty:
        aux = vm.groupby(AGG_KEYS_INV, dropna=False).agg(
            Ventas_totales=("Vtas Mes Pzas", "sum"),
            Fecha_ini=("Fecha_Real_Venta", "min"),
        ).reset_index()
        hoy = pd.Timestamp.now().normalize()
        meses_activos = (
            (hoy.year - aux["Fecha_ini"].dt.year) * 12
            + (hoy.month - aux["Fecha_ini"].dt.month)
            + 1
        ).clip(lower=1)
        aux["Promedio mensual"] = aux["Ventas_totales"] / meses_activos
        promedio_mensual_modelo = aux[AGG_KEYS_INV + ["Promedio mensual"]]

# --- CREACIÓN DE PESTAÑAS ---
tab1, tab2, tab3, tab4, tab5 = st.tabs(
    [
        "📈 Top Modelos y Líneas",
        "🗺️ Geografía y Tiendas",
        "📅 Tendencias e Inventario",
        "📋 Inventario general",
	"⏱️ Capas de Inventario y Alertas"
    ]
)

with tab1:
    st.header(f"Rendimiento de Producto: {marca_seleccionada}")

    col_pie_linea, col_pie_gen = st.columns(2)

    with col_pie_linea:
        st.subheader("Participación por Línea (Ventas)")
        if not ventas_df.empty:
            ventas_por_linea = ventas_df.groupby("LINEA", dropna=False)["Vtas Mes Pzas"].sum().reset_index()
            fig_pie = px.pie(ventas_por_linea, names="LINEA", values="Vtas Mes Pzas", hole=0.4)
            st.plotly_chart(fig_pie, use_container_width=True)
        else:
            st.info("No hay datos para graficar.")

    with col_pie_gen:
        st.subheader("Participación por Género (Ventas)")
        if not ventas_df.empty:
            ventas_gen = ventas_df.groupby("Gender", dropna=False)["Vtas Mes Pzas"].sum().reset_index()
            fig_gen = px.pie(ventas_gen, names="Gender", values="Vtas Mes Pzas", hole=0.4)
            st.plotly_chart(fig_gen, use_container_width=True)
        else:
            st.info("No hay datos por género.")

    st.markdown("---")

    if len(estilos_sel) > 1:
        st.subheader("📊 Comparativo por Estilo (filtro actual)")
        comp_est = (
            df_master.groupby("Estilo", dropna=False)[["Sell-Out", "Inventario Piezas"]]
            .sum()
            .reset_index()
        )
        comp_est["Sell-In"] = comp_est["Sell-Out"] + comp_est["Inventario Piezas"].clip(lower=0)
        comp_est["Sell-Through %"] = np.where(
            comp_est["Sell-In"] > 0,
            (comp_est["Sell-Out"] / comp_est["Sell-In"]) * 100,
            0.0,
        ).round(2)
        c1, c2 = st.columns(2)
        with c1:
            fig_ce = px.bar(
                comp_est.sort_values("Sell-Through %", ascending=False),
                x="Estilo",
                y="Sell-Through %",
                title="Sell-Through % por Estilo",
                color="Sell-Through %",
                color_continuous_scale="Blues",
            )
            st.plotly_chart(fig_ce, use_container_width=True)
        with c2:
            fig_cv = px.bar(
                comp_est.sort_values("Sell-Out", ascending=False),
                x="Estilo",
                y="Sell-Out",
                title="Ventas (Sell-Out) por Estilo",
                color="Sell-Out",
                color_continuous_scale="Greens",
            )
            st.plotly_chart(fig_cv, use_container_width=True)
        st.dataframe(
            comp_est.rename(columns={"Inventario Piezas": "Inventario"}),
            use_container_width=True,
            hide_index=True,
        )
        st.markdown("---")

    col_metrics = st.columns(3)
    with col_metrics[0]:
        st.subheader("Métricas de Nivel Superior")
        st.metric("Total Sell-Out (Pzas)", f"{df_master['Sell-Out'].sum():,.0f}")
    with col_metrics[1]:
        st.metric(
            f"Total Inventario actual (Pzas) | Corte {corte_actual_txt}",
            f"{df_master['Inventario Piezas'].sum():,.0f}",
        )
    with col_metrics[2]:
        if promedio_mensual_modelo is not None and not promedio_mensual_modelo.empty:
            prom_ventas = float(promedio_mensual_modelo["Promedio mensual"].mean())
        else:
            prom_ventas = 0.0
        st.metric("Promedio mensual por modelo (Pzas)", f"{prom_ventas:,.1f}")

    st.markdown("---")

    st.subheader("🔥 Top 10 Modelos por Sell-Through % (con imagen)")
    top_st = df_master[df_master["Sell-In"] > 5].sort_values(by="Sell-Through %", ascending=False).head(10)

    if not top_st.empty:
        chunks = [top_st.iloc[i : i + 5] for i in range(0, len(top_st), 5)]
        for chunk in chunks:
            cols_st = st.columns(5)
            for j in range(len(chunk)):
                row = chunk.iloc[j]
                url_img = obtener_url_imagen(row["Marca"], row["Estilo"]) or ""
                with cols_st[j]:
                    st.write(f"**{row['Estilo']}**")
                    if url_img:
                        html_img = f'<img src="{url_img}" width="100%" style="border-radius: 8px;" onerror="this.onerror=null; this.src=\'https://via.placeholder.com/150?text=Sin+Foto\';">'
                    else:
                        html_img = '<img src="https://via.placeholder.com/150?text=Sin+Foto" width="100%" style="border-radius: 8px;">'
                    st.markdown(html_img, unsafe_allow_html=True)
                    st.metric(label="ST%", value=f"{row['Sell-Through %']}%")
                    st.caption(f"Sell-In: {row['Sell-In']:.0f} | Sell-Out: {row['Sell-Out']:.0f}")
    else:
        st.info("No hay suficientes datos para el Top 10.")

    st.markdown("---")

    st.subheader("📦 Top Modelos con Mayor Inventario")
    top_inv = df_master.sort_values(by="Inventario Piezas", ascending=False).head(10)
    cols_mostrar = ["Estilo", "Descripción", "Marca", "LINEA", "Inventario Piezas", "Sell-Out", "Sell-Through %"]
    if "Gender" in top_inv.columns:
        cols_mostrar.insert(4, "Gender")
    if "Días en Piso" in df_master.columns:
        cols_mostrar.append("Días en Piso")
    st.dataframe(top_inv[cols_mostrar], use_container_width=True)

with tab2:
    st.header("Análisis Geográfico y Rendimiento por Tienda")
    st.subheader("📍 Mapa de Concentración de Inventario")
    if "Latitud" in inv_actual_df.columns and "Longitud" in inv_actual_df.columns:
        inv_mapa = (
            inv_actual_df.groupby(["NOMBRE DE TIENDA", "CIUDAD", "ESTADO", "Latitud", "Longitud"], dropna=False)[
                "Inventario Piezas"
            ]
            .sum()
            .reset_index()
        )
        fig_mapa = px.scatter_mapbox(
            inv_mapa,
            lat="Latitud",
            lon="Longitud",
            hover_name="NOMBRE DE TIENDA",
            hover_data=["CIUDAD", "ESTADO", "Inventario Piezas"],
            size="Inventario Piezas",
            color="Inventario Piezas",
            color_continuous_scale=px.colors.sequential.Viridis,
            zoom=4,
            center={"lat": 23.6345, "lon": -102.5528},
            mapbox_style="carto-positron",
        )
        st.plotly_chart(fig_mapa, use_container_width=True)
    else:
        st.warning(
            "⚠️ Para el mapa, agrega columnas 'Latitud' y 'Longitud' en bd_invt.csv."
        )

    st.markdown("---")

    st.subheader("🏬 Relación Inventario vs Ventas por Tienda")
    columna_tienda_vta = "NOMBRE DE TIENDA" if "NOMBRE DE TIENDA" in ventas_df.columns else "Tienda"
    columna_tienda_inv = "NOMBRE DE TIENDA" if "NOMBRE DE TIENDA" in inv_actual_df.columns else "Tienda"

    vtas_tienda_total = (
        ventas_df.groupby(columna_tienda_vta, dropna=False)["Vtas Mes Pzas"]
        .sum()
        .reset_index(name="Ventas total")
        .rename(columns={columna_tienda_vta: "Tienda"})
    )

    vtas_tienda_ult_mes = pd.DataFrame(columns=["Tienda", "Ventas último mes"])
    if "Fecha_Real_Venta" in ventas_df.columns and ventas_df["Fecha_Real_Venta"].notna().any():
        vtmp = ventas_df.dropna(subset=["Fecha_Real_Venta"]).copy()
        vtmp["_periodo"] = vtmp["Fecha_Real_Venta"].dt.to_period("M")
        per_max = vtmp["_periodo"].max()
        vtas_tienda_ult_mes = (
            vtmp[vtmp["_periodo"] == per_max]
            .groupby(columna_tienda_vta, dropna=False)["Vtas Mes Pzas"]
            .sum()
            .reset_index(name="Ventas último mes")
            .rename(columns={columna_tienda_vta: "Tienda"})
        )

    ventas_tienda_year = pd.DataFrame(columns=["Tienda"])
    if "Año Venta" in ventas_df.columns and not ventas_df.empty:
        vy = ventas_df.copy()
        vy["_año"] = pd.to_numeric(vy["Año Venta"], errors="coerce")
        vy = vy.dropna(subset=["_año"]).copy()
        if not vy.empty:
            vy["_año"] = vy["_año"].astype(int)
            ylong = vy.groupby([columna_tienda_vta, "_año"], dropna=False)["Vtas Mes Pzas"].sum().reset_index()
            ypiv = ylong.pivot_table(index=columna_tienda_vta, columns="_año", values="Vtas Mes Pzas", fill_value=0).reset_index()
            year_cols = [c for c in ypiv.columns if isinstance(c, (int, np.integer))]
            ren_map = {y: f"Ventas {int(y)}" for y in year_cols}
            ren_map[columna_tienda_vta] = "Tienda"
            ypiv = ypiv.rename(columns=ren_map)
            ventas_tienda_year = ypiv

    inv_tienda = (
        inv_actual_df.groupby(columna_tienda_inv, dropna=False)["Inventario Piezas"]
        .sum()
        .reset_index()
        .rename(columns={columna_tienda_inv: "Tienda"})
    )

    tiendas_master = pd.merge(inv_tienda, vtas_tienda_ult_mes, on="Tienda", how="outer")
    tiendas_master = tiendas_master.merge(vtas_tienda_total, on="Tienda", how="outer")
    if not ventas_tienda_year.empty:
        tiendas_master = tiendas_master.merge(ventas_tienda_year, on="Tienda", how="left")
    tiendas_master = tiendas_master.fillna(0)

    prom_dias_tienda = None
    if "Fecha_Ultima_Compra" in inv_actual_df.columns:
        inv_t = inv_actual_df.copy()
        inv_t = inv_t[inv_t["Inventario Piezas"] > 0]
        if not inv_t.empty:
            inv_t["_dias"] = (
                pd.Timestamp.now().normalize() - inv_t["Fecha_Ultima_Compra"].dt.normalize()
            ).dt.days
            inv_t["_dias"] = inv_t["_dias"].fillna(0).clip(lower=0)

            inv_t["_wd"] = inv_t["_dias"] * inv_t["Inventario Piezas"]
            gsum = inv_t.groupby(columna_tienda_inv, dropna=False).agg(
                _sum_wd=("_wd", "sum"),
                _sum_w=("Inventario Piezas", "sum"),
            )
            prom_dias_tienda = (
                (gsum["_sum_wd"] / gsum["_sum_w"])
                .replace([np.inf, -np.inf], np.nan)
                .reset_index(name="Promedio días en piso")
                .rename(columns={columna_tienda_inv: "Tienda"})
            )

    if prom_dias_tienda is not None:
        tiendas_master = tiendas_master.merge(prom_dias_tienda, on="Tienda", how="left")
        tiendas_master["Promedio días en piso"] = tiendas_master["Promedio días en piso"].round(1)
    else:
        tiendas_master["Promedio días en piso"] = np.nan

    tiendas_master["Rotación"] = tiendas_master.apply(
        lambda r: _semaforo_rotacion(r["Ventas total"], r["Inventario Piezas"]), axis=1
    )
    tiendas_master = tiendas_master.sort_values(by="Inventario Piezas", ascending=False)
    st.dataframe(tiendas_master, use_container_width=True)

    st.markdown("---")
    st.subheader("🔥 Mapa de calor: concentración de ventas en México")
    if "Latitud" in ventas_df.columns and "Longitud" in ventas_df.columns:
        vtas_mapa = (
            ventas_df.groupby(
                ["NOMBRE DE TIENDA", "CIUDAD", "ESTADO", "Latitud", "Longitud"], dropna=False
            )["Vtas Mes Pzas"]
            .sum()
            .reset_index()
        )
        vtas_mapa = vtas_mapa.dropna(subset=["Latitud", "Longitud"])
        if vtas_mapa.empty:
            st.info("No hay coordenadas válidas para construir el mapa de calor de ventas.")
        else:
            fig_heat = px.scatter_mapbox(
                vtas_mapa,
                lat="Latitud",
                lon="Longitud",
                size="Vtas Mes Pzas",
                color="Vtas Mes Pzas",
		color_continuous_scale=px.colors.sequential.Plasma,
		size_max=35,
                center={"lat": 23.6345, "lon": -102.5528},
                zoom=4,
                mapbox_style="carto-positron",
                hover_name="NOMBRE DE TIENDA",
                hover_data={"CIUDAD": True, "ESTADO": True, "Vtas Mes Pzas": ":,.0f"},
                title="Concentración de ventas por zona (pzas)",
            )
            st.plotly_chart(fig_heat, use_container_width=True)
    else:
        st.warning(
            "⚠️ Para el mapa de calor de ventas, agrega columnas 'Latitud' y 'Longitud' en bd_ventas.csv."
        )

with tab3:
    st.header("Tendencias Históricas")
    st.caption("Vista histórica sin filtros/comparadores manuales.")

    st.subheader("📈 Ventas Mensuales")
    if "Fecha_Real_Venta" in ventas_df.columns and ventas_df["Fecha_Real_Venta"].notna().any():
        v = ventas_df.dropna(subset=["Fecha_Real_Venta"])
        v = v.copy()
        v["Mes_Año"] = v["Fecha_Real_Venta"].dt.to_period("M")
        tendencia_ventas = v.groupby("Mes_Año", dropna=False)["Vtas Mes Pzas"].sum().reset_index()
        tendencia_ventas["Mes_Año_Str"] = tendencia_ventas["Mes_Año"].astype(str)
        tendencia_ventas = tendencia_ventas.sort_values("Mes_Año")
        fig_tendencia = px.line(
            tendencia_ventas,
            x="Mes_Año_Str",
            y="Vtas Mes Pzas",
            markers=True,
            title="Ventas mensuales (suma de piezas por mes)",
        )
        fig_tendencia.update_xaxes(type="category")
        st.plotly_chart(fig_tendencia, use_container_width=True)

        if len(tendencia_ventas) >= 2:
            mes_actual = tendencia_ventas.iloc[-1]["Vtas Mes Pzas"]
            mes_anterior = tendencia_ventas.iloc[-2]["Vtas Mes Pzas"]
            delta_mom = mes_actual - mes_anterior
            st.metric(
                label="Último mes de la serie vs mes inmediato anterior",
                value=f"{mes_actual:,.0f} pzas",
                delta=f"{delta_mom:,.0f} pzas",
            )
    else:
        st.warning(
            "No se pudo armar la serie mensual. Verifica columnas 'Mes Venta' (texto mes) y 'Año Venta' en bd_ventas.csv."
        )

    st.subheader("📊 Histórico de Inventarios")
    if "MES CORTE" in inv_df.columns and "AÑO CORTE" in inv_df.columns:
        inv_df_copy = inv_df.copy()
        inv_df_copy["_mes_num"] = (
            inv_df_copy["MES CORTE"].astype(str).str.strip().str.upper().map(MESES_ES)
        )
        inv_df_copy["_anio"] = pd.to_numeric(inv_df_copy["AÑO CORTE"], errors="coerce")
        inv_df_copy["Mes_Año_Corte"] = pd.to_datetime(
            {"year": inv_df_copy["_anio"], "month": inv_df_copy["_mes_num"], "day": 1},
            errors="coerce",
        )
        ic = inv_df_copy.dropna(subset=["Mes_Año_Corte"]).copy()
        if ic.empty:
            st.info("No hay filas con MES CORTE / AÑO CORTE válidos para graficar inventario.")
        else:
            ic["Periodo"] = ic["Mes_Año_Corte"].dt.to_period("M")
            historico_inv = ic.groupby("Periodo", as_index=False)["Inventario Piezas"].sum()
            historico_inv["Mes_Año_Str"] = historico_inv["Periodo"].astype(str)
            historico_inv = historico_inv.sort_values("Periodo").reset_index(drop=True)
            fig_inv = px.bar(
                historico_inv,
                x="Mes_Año_Str",
                y="Inventario Piezas",
                text_auto=".2s",
                title="Evolución del nivel de inventario por mes de corte",
                color_discrete_sequence=["#ff7f0e"],
            )
            st.plotly_chart(fig_inv, use_container_width=True)
    else:
        st.info("No hay columnas MES CORTE / AÑO CORTE para histórico de inventario.")

with tab4:
    st.header("Inventario general")
    st.caption(
        "Vista consolidada por modelo (Estilo + Marca + Línea + Género). Las imágenes provienen de MinIO. "
        "Las columnas de ventas por año se calculan con 'Año Venta' del CSV de ventas."
    )

    año_calendario = pd.Timestamp.now().year
    grp = AGG_KEYS_INV
    col_sku = "SKU"
    inv_base = inv_actual_df
    col_desc = "Descripción" if "Descripción" in inv_base.columns or "Descripción" in ventas_df.columns else None
    if col_desc is None and "Descripcion" in ventas_df.columns:
        col_desc = "Descripcion"

    if ventas_df.empty and inv_base.empty:
        st.info("No hay datos con los filtros actuales.")
    else:
        inv_sum = (
            inv_base.groupby(grp, dropna=False)["Inventario Piezas"].sum().reset_index()
            if not inv_base.empty
            else pd.DataFrame(columns=grp + ["Inventario Piezas"])
        )

        repr_vtas = pd.DataFrame(columns=grp + [col_sku] + ([col_desc] if col_desc else []))
        if not ventas_df.empty:
            _cols_v = list(grp) + [col_sku]
            if col_desc and col_desc in ventas_df.columns:
                _cols_v.append(col_desc)
            _idx_v = ventas_df.groupby(grp, dropna=False)["Vtas Mes Pzas"].idxmax()
            repr_vtas = ventas_df.loc[_idx_v, _cols_v].copy().reset_index(drop=True)
            if col_sku in repr_vtas.columns:
                repr_vtas = repr_vtas.rename(columns={col_sku: "SKU_VTA"})
            if col_desc and col_desc in repr_vtas.columns:
                repr_vtas = repr_vtas.rename(columns={col_desc: "DESC_VTA"})

        if not inv_base.empty:
            idx_max = inv_base.groupby(grp, dropna=False)["Inventario Piezas"].idxmax()
            cols_repr = list(grp) + [col_sku]
            if col_desc:
                cols_repr.append(col_desc)
            repr_inv = inv_base.loc[idx_max, cols_repr].copy()
            repr_inv = repr_inv.reset_index(drop=True)
        else:
            if ventas_df.empty:
                repr_inv = pd.DataFrame(columns=grp + [col_sku] + ([col_desc] if col_desc else []))
            else:
                _cols = list(grp) + [col_sku]
                if col_desc and col_desc in ventas_df.columns:
                    _cols.append(col_desc)
                _idx = ventas_df.groupby(grp, dropna=False)["Vtas Mes Pzas"].idxmax()
                repr_inv = ventas_df.loc[_idx, _cols].copy().reset_index(drop=True)

        if not inv_base.empty and "Fecha_Ultima_Compra" in inv_base.columns:
            inv_uc = inv_base.groupby(grp, dropna=False)["Fecha_Ultima_Compra"].max().reset_index()
        else:
            inv_uc = pd.DataFrame(columns=grp + ["Fecha_Ultima_Compra"])

        if not inv_base.empty and "NOMBRE DE TIENDA" in inv_base.columns:
            n_tiendas = (
                inv_base[inv_base["Inventario Piezas"] > 0]
                .groupby(grp, dropna=False)["NOMBRE DE TIENDA"]
                .nunique()
                .reset_index(name="Tiendas con inventario")
            )
        else:
            n_tiendas = pd.DataFrame(columns=grp + ["Tiendas con inventario"])

        year_cols = []
        if not ventas_df.empty and "Año Venta" in ventas_df.columns:
            ventas_año_df = ventas_df.copy()
            ventas_año_df["_año"] = pd.to_numeric(ventas_año_df["Año Venta"], errors="coerce")
            ventas_año_df = ventas_año_df.dropna(subset=["_año"]).copy()
            if not ventas_año_df.empty:
                ventas_año_df["_año"] = ventas_año_df["_año"].astype(int)
                v_long = (
                    ventas_año_df.groupby(grp + ["_año"], dropna=False)["Vtas Mes Pzas"]
                    .sum()
                    .reset_index()
                )
                v_wide = (
                    v_long.pivot_table(
                        index=grp, columns="_año", values="Vtas Mes Pzas", aggfunc="sum", fill_value=0
                    )
                    .reset_index()
                )
                years_sorted = sorted([c for c in v_wide.columns if isinstance(c, (int, np.integer))])
                rename_map = {y: f"Ventas acumulado {int(y)}" for y in years_sorted}
                v_wide = v_wide.rename(columns=rename_map)
                year_cols = [rename_map[y] for y in years_sorted]
            else:
                v_wide = pd.DataFrame(columns=grp)
        else:
            v_wide = pd.DataFrame(columns=grp)

        uv = None
        if not ventas_df.empty and "Fecha_Real_Venta" in ventas_df.columns:
            uv = ventas_df.groupby(grp, dropna=False)["Fecha_Real_Venta"].max().reset_index()
            uv = uv.rename(columns={"Fecha_Real_Venta": "Ultima_venta_mes"})

        inv_pos = inv_base[inv_base["Inventario Piezas"] > 0].copy()
        dias_pond = None
        if not inv_pos.empty and "Fecha_Ultima_Compra" in inv_pos.columns:
            inv_pos["_dias_row"] = (
                pd.Timestamp.now().normalize() - inv_pos["Fecha_Ultima_Compra"].dt.normalize()
            ).dt.days.fillna(0).clip(lower=0)
            inv_pos["_wd_row"] = inv_pos["_dias_row"] * inv_pos["Inventario Piezas"]
            g2 = inv_pos.groupby(grp, dropna=False).agg(
                _sum_wd=("_wd_row", "sum"),
                _sum_w=("Inventario Piezas", "sum"),
            )
            dias_pond = (
                (g2["_sum_wd"] / g2["_sum_w"])
                .replace([np.inf, -np.inf], np.nan)
                .reset_index(name="Promedio días en piso")
            )

        base = pd.merge(inv_sum, v_wide, on=grp, how="outer")
        if not repr_inv.empty:
            base = base.merge(repr_inv, on=grp, how="left")
        if not repr_vtas.empty:
            base = base.merge(repr_vtas, on=grp, how="left")
        if not inv_uc.empty:
            base = base.merge(inv_uc, on=grp, how="left")
        if not n_tiendas.empty:
            base = base.merge(n_tiendas, on=grp, how="left")
        if uv is not None:
            base = base.merge(uv, on=grp, how="left")
        if dias_pond is not None:
            base = base.merge(dias_pond, on=grp, how="left")

        if "Ultima_venta_mes" not in base.columns:
            base["Ultima_venta_mes"] = pd.NaT

        base["Inventario Piezas"] = base["Inventario Piezas"].fillna(0)
        for yc in year_cols:
            base[yc] = pd.to_numeric(base.get(yc, 0), errors="coerce").fillna(0)
        base["Ventas totales"] = (
            base[year_cols].sum(axis=1) if year_cols else 0.0
        )
        if "Tiendas con inventario" not in base.columns:
            base["Tiendas con inventario"] = 0
        else:
            base["Tiendas con inventario"] = base["Tiendas con inventario"].fillna(0).astype(int)
        if "Promedio días en piso" not in base.columns:
            base["Promedio días en piso"] = np.nan
        if "Fecha_Ultima_Compra" not in base.columns:
            base["Fecha_Ultima_Compra"] = pd.NaT

        if col_sku not in base.columns:
            base[col_sku] = ""
        if "SKU_VTA" in base.columns:
            sku_base = base[col_sku].astype(str).replace({"nan": "", "None": ""}).str.strip()
            sku_vta = base["SKU_VTA"].astype(str).replace({"nan": "", "None": ""}).str.strip()
            base[col_sku] = np.where(sku_base == "", sku_vta, sku_base)
            base = base.drop(columns=["SKU_VTA"])

        if col_desc:
            if col_desc not in base.columns:
                base[col_desc] = ""
            if "DESC_VTA" in base.columns:
                desc_base = base[col_desc].astype(str).replace({"nan": "", "None": ""}).str.strip()
                desc_vta = base["DESC_VTA"].astype(str).replace({"nan": "", "None": ""}).str.strip()
                base[col_desc] = np.where(desc_base == "", desc_vta, desc_base)
                base = base.drop(columns=["DESC_VTA"])

        base["Sell-Out"] = base["Ventas totales"].clip(lower=0)
        base["Sell-In"] = base["Sell-Out"] + base["Inventario Piezas"].clip(lower=0)
        base["Sell-Through %"] = np.where(
            base["Sell-In"] > 0, (base["Sell-Out"] / base["Sell-In"]) * 100, 0.0
        )
        base["Sell-Through %"] = base["Sell-Through %"].clip(0, 100).round(2)

        uc_ok = pd.to_datetime(base["Fecha_Ultima_Compra"], errors="coerce")
        uv_ok = pd.to_datetime(base["Ultima_venta_mes"], errors="coerce")
        dias_sin_inv = (uv_ok.dt.normalize() - uc_ok.dt.normalize()).dt.days

        base["Promedio días en piso"] = np.where(
            base["Inventario Piezas"] > 0,
            base["Promedio días en piso"],
            np.where(uv_ok.notna() & uc_ok.notna(), dias_sin_inv, np.nan),
        )
        base["Promedio días en piso"] = pd.to_numeric(base["Promedio días en piso"], errors="coerce").round(1)

        base["Rotación (semáforo)"] = base.apply(
            lambda r: _semaforo_rotacion(r["Ventas totales"], r["Inventario Piezas"]), axis=1
        )

        base["Imagen"] = base.apply(
            lambda r: obtener_url_imagen(r["Marca"], r["Estilo"])
            or "https://via.placeholder.com/80?text=Sin+Foto",
            axis=1,
        )

        desc_col_name = col_desc if col_desc and col_desc in base.columns else "Descripción"
        if desc_col_name not in base.columns:
            base["Descripción"] = ""

        mostrar_cols = [
            "Imagen",
            "Estilo",
            col_sku,
            desc_col_name,
            "LINEA",
            "Gender",
            "Marca",
            "Inventario Piezas",
            *year_cols,
            "Ventas totales",
            "Sell-Through %",
            "Promedio días en piso",
            "Tiendas con inventario",
            "Rotación (semáforo)",
        ]
        mostrar = base[mostrar_cols].rename(
            columns={
                "Inventario Piezas": "Inventario",
                col_sku: "SKU",
                desc_col_name: "Descripción",
            }
        )

        st.dataframe(
            mostrar,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Imagen": st.column_config.ImageColumn("Imagen", width="small"),
            },
        )
with tab5:
    st.header("Gestión de Capas de Inventario (Resurtidos y acciones requeridas)")
    st.caption("Monitoreo de antigüedad para estrategias de Markdown y oportunidades de Resurtido.")

    if "Capa de Inventario" in df_master.columns:
        # 1. Gráfica de pastel para ver dónde está el dinero/inventario
        resumen_capas = df_master.groupby("Capa de Inventario", dropna=False).agg(
            Modelos=("Estilo", "nunique"),
            Inventario_Total=("Inventario Piezas", "sum"),
        ).reset_index()

        fig_capas = px.pie(
            resumen_capas, 
            names="Capa de Inventario", 
            values="Inventario_Total",
            title="Distribución de Piezas por Capa", 
            hole=0.4,
            color="Capa de Inventario",
            color_discrete_map={
                "1. 0-6 Meses (Precio Lleno)": "#2ca02c", # Verde
                "2. 6-9 Meses (30% Desc)": "#f1c40f",      # Amarillo
                "3. 9-12 Meses (40% Desc)": "#e67e22",     # Naranja
                "4. +12 Meses (50% Desc)": "#e74c3c",      # Rojo
                "0. Sin fecha de compra": "#95a5a6"        # Gris
            }
        )
        st.plotly_chart(fig_capas, use_container_width=True)

        st.markdown("---")

        cols_alerta = ["Estilo", "Descripción", "Marca", "Inventario Piezas", "Sell-Out", "Sell-Through %", "Días en Piso", "Capa de Inventario"]

        # 2. Modelos en Riesgo (Oportunidad de Resurtido)
        st.subheader("⚠️ Alertas de Resurtido Estratégico")
        st.info("Modelos que están por caer a su primer descuento (mes 4 a 6), con inventario bajo (< 50 pzas) y buena rotación. Resurtir completa la curva de tallas y promedia a la baja los 'Días en Piso'.")
        
        alertas_df = df_master[df_master["Alerta Capa"] == "⚠️ Resurtir para refrescar capa"]
        if not alertas_df.empty:
            st.dataframe(alertas_df[cols_alerta].sort_values("Sell-Through %", ascending=False), use_container_width=True, hide_index=True)
        else:
            st.success("Por el momento no hay modelos que cumplan los criterios críticos de resurtido para refresco de capa.")

        st.markdown("---")

        # 3. Modelos que ya cayeron en capas de descuento
        st.subheader("🔴 Inventario en Capas de Descuento (Acción Requerida)")
        riesgo_df = df_master[df_master["Capa de Inventario"].str.contains("Desc", na=False)]
        if not riesgo_df.empty:
            st.dataframe(riesgo_df[cols_alerta].sort_values("Días en Piso", ascending=False), use_container_width=True, hide_index=True)
        else:
            st.success("¡Excelente! No tienes inventario rezagado en capas de descuento.")

    else:
        st.warning("No se pudo calcular la capa de inventario. Verifica que bd_invt.csv contenga la fecha de 'Última Compra'.")