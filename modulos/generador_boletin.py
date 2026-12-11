import io
import unicodedata
import textwrap
from datetime import datetime
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

MESES_ES = [
    "", "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"
]
MESES_HIDRO = ["Oct", "Nov", "Dic", "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep"]


def _norm(s):
    s_nf = unicodedata.normalize("NFKD", str(s))
    return " ".join("".join(c for c in s_nf if not unicodedata.combining(c)).lower().split())


def _buscar_col(df, patrones):
    cols_norm = {_norm(c): c for c in df.columns}
    for p in patrones:
        pn = _norm(p)
        if pn in cols_norm:
            return cols_norm[pn]
    for p in patrones:
        pn = _norm(p)
        for cn, orig in cols_norm.items():
            if pn in cn:
                return orig
    return None


def clasificar_spi_omm(val):
    if val is None or pd.isna(val):
        return "Sin dato suficiente"
    v = float(val)
    if v >= 2.0:
        return "Extremadamente húmedo (SPI >= +2,00)"
    if v >= 1.5:
        return "Muy húmedo (+1,50 a +1,99)"
    if v >= 1.0:
        return "Moderadamente húmedo (+1,00 a +1,49)"
    if v > -1.0:
        return "Normalidad pluviométrica (-0,99 a +0,99)"
    if v > -1.5:
        return "Sequía moderada (-1,00 a -1,49)"
    if v > -2.0:
        return "Sequía severa (-1,50 a -1,99)"
    return "Sequía extrema (SPI <= -2,00)"


def preparar_datos_boletin(ruta_excel_grande, anio_sel, ambito_nombre="Cuenca del Ebro"):
    df = pd.read_excel(ruta_excel_grande)
    c_fecha = _buscar_col(df, ("Fecha",))
    c_ah = _buscar_col(df, ("Año_Hidrologico", "Ano_Hidrologico"))
    c_mh = _buscar_col(df, ("Mes_Hidrologico",))
    c_pcip = _buscar_col(df, ("Precipitación C.Ebro (mm)", "Precipitacion C.Ebro"))
    c_def_m = _buscar_col(df, ("Déficit/Superávit Mensual", "Superavit Mensual"))
    c_acum = _buscar_col(df, ("Pcip. Acumulada Año hidrologico", "Acumulada Ano"))
    c_prom_a = _buscar_col(df, ("PROMEDIO ACUMULADO AÑO HIDROLÓGICO", "PROMEDIO ACUMULADO"))
    c_def_a = _buscar_col(df, ("Déficit/Superávit Acumulado Año", "Superavit Acumulado"))
    c_pct_a = _buscar_col(df, ("Percentil Acumulado Año", "Percentil Acumulado"))
    c_s12 = _buscar_col(df, ("Suma Móvil 12 meses", "Suma Movil 12"))
    c_d12_p = _buscar_col(df, ("Déficit/Superávit Suma Móvil 12 meses (%)", "12 meses (%)"))
    c_spi1 = _buscar_col(df, ("SPI_1", "SPI-1", "SPI_01"))
    c_spi12 = _buscar_col(df, ("SPI_12", "SPI-12"))
    c_spi36 = _buscar_col(df, ("SPI_36", "SPI-36"))

    df[c_fecha] = pd.to_datetime(df[c_fecha])
    df = df.sort_values(c_fecha).reset_index(drop=True)
    ah_int = int(anio_sel)
    df_camp = df[df[c_ah] == ah_int].sort_values(c_mh).copy()
    fila = df_camp.iloc[-1] if not df_camp.empty else df.iloc[-1]

    f_ref = pd.to_datetime(fila[c_fecha])
    mes_nombre = f"{MESES_ES[f_ref.month]} {f_ref.year}"
    camp_txt = f"{ah_int-1}-{str(ah_int)[2:]}"

    val_pcip = float(fila[c_pcip]) if c_pcip and pd.notna(fila[c_pcip]) else 0.0
    val_def_m = float(fila[c_def_m]) if c_def_m and pd.notna(fila[c_def_m]) else 0.0
    val_acum = float(fila[c_acum]) if c_acum and pd.notna(fila[c_acum]) else 0.0
    val_prom_a = float(fila[c_prom_a]) if c_prom_a and pd.notna(fila[c_prom_a]) else 0.0
    val_def_a = float(fila[c_def_a]) if c_def_a and pd.notna(fila[c_def_a]) else 0.0
    pct_def_a = (val_def_a / val_prom_a * 100.0) if val_prom_a > 0 else 0.0
    val_pct_a = float(fila[c_pct_a]) if c_pct_a and pd.notna(fila[c_pct_a]) else None
    val_s12 = float(fila[c_s12]) if c_s12 and pd.notna(fila[c_s12]) else None
    val_d12_p = float(fila[c_d12_p]) if c_d12_p and pd.notna(fila[c_d12_p]) else None
    val_spi1 = float(fila[c_spi1]) if c_spi1 and pd.notna(fila[c_spi1]) else None
    val_spi12 = float(fila[c_spi12]) if c_spi12 and pd.notna(fila[c_spi12]) else None
    val_spi36 = float(fila[c_spi36]) if c_spi36 and pd.notna(fila[c_spi36]) else None

    reg_mes = "superávit" if val_def_m >= 0 else "déficit"
    p1 = (
        f"1. COMPORTAMIENTO PLUVIOMÉTRICO MENSUAL ({mes_nombre.upper()}): "
        f"En el ámbito de {ambito_nombre}, la precipitación media areal registrada durante {mes_nombre} "
        f"ha ascendido a {val_pcip:.1f} mm, lo que supone un {reg_mes} mensual de {val_def_m:+.1f} mm "
        f"respecto a la media climatológica del mes ({clasificar_spi_omm(val_spi1)})."
    )

    reg_acum = "por encima" if val_def_a >= 0 else "por debajo"
    txt_pct = f", situándose en el percentil {val_pct_a:.0f} de la serie histórica" if val_pct_a is not None else ""
    p2 = (
        f"2. BALANCE ACUMULADO DEL AÑO HIDROLÓGICO {camp_txt}: "
        f"Desde el inicio de la campaña (1 de octubre), la precipitación acumulada alcanza {val_acum:.1f} mm "
        f"frente a un promedio histórico acumulado de {val_prom_a:.1f} mm. Esto representa una desviación "
        f"de {val_def_a:+.1f} mm ({pct_def_a:+.1f}%, {reg_acum} de lo normal){txt_pct}."
    )

    txt_s12 = (
        f"La suma móvil de los últimos 12 meses totaliza {val_s12:.1f} mm ({val_d12_p:+.1f}% respecto a la media anual). "
        if (val_s12 is not None and val_d12_p is not None) else ""
    )
    s12_str = f"{val_spi12:+.2f}" if val_spi12 is not None else "N/D"
    s36_str = f"{val_spi36:+.2f}" if val_spi36 is not None else "N/D"
    p3 = (
        f"3. DIAGNÓSTICO DE SEQUÍA SEGÚN UMBRALES OMM (SPI-12 Y SPI-36): "
        f"{txt_s12}A escala interanual de 12 meses, el índice SPI-12 se sitúa en {s12_str} "
        f"({clasificar_spi_omm(val_spi12)}). A escala estructural plurianual de 36 meses, "
        f"el índice SPI-36 marca {s36_str} ({clasificar_spi_omm(val_spi36)})."
    )

    df_u6 = df[df[c_fecha] <= f_ref].tail(6).copy()
    filas_t = []
    for _, r in df_u6.iterrows():
        fr = pd.to_datetime(r[c_fecha])
        filas_t.append({
            "Mes": f"{MESES_ES[fr.month][:3]}-{str(fr.year)[2:]}",
            "Pcip (mm)": f"{r[c_pcip]:.1f}" if c_pcip and pd.notna(r[c_pcip]) else "-",
            "Anom. Mes": f"{r[c_def_m]:+.1f}" if c_def_m and pd.notna(r[c_def_m]) else "-",
            "Acum. Camp.": f"{r[c_acum]:.1f}" if c_acum and pd.notna(r[c_acum]) else "-",
            "SPI-12": f"{r[c_spi12]:+.2f}" if c_spi12 and pd.notna(r[c_spi12]) else "-",
            "SPI-36": f"{r[c_spi36]:+.2f}" if c_spi36 and pd.notna(r[c_spi36]) else "-",
        })

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.5, 4.6), dpi=300)
    fig.patch.set_facecolor("white")
    s_med_a = df.groupby(c_mh)[c_prom_a].mean().reindex(range(1, 13)) if c_prom_a else None
    if s_med_a is not None:
        ax1.plot(range(1, 13), s_med_a.values, "--", color="#666666", lw=1.7, label="Media Histórica Acum.")
    if not df_camp.empty and c_acum:
        ax1.bar(df_camp[c_mh], df_camp[c_pcip], color="#5DADE2", alpha=0.65, width=0.5, label="Pcip. Mensual (mm)")
        ax1.plot(df_camp[c_mh], df_camp[c_acum], "-o", color="#0B3C5D", lw=2.6, ms=5, label=f"Acumulada {camp_txt}")
    ax1.set_title(f"Seguimiento de Campaña {camp_txt} ({ambito_nombre})", fontsize=10, fontweight="bold", color="#0B3C5D")
    ax1.set_ylabel("Precipitación (mm)", fontsize=9)
    ax1.set_xticks(range(1, 13))
    ax1.set_xticklabels(MESES_HIDRO, fontsize=8)
    ax1.grid(True, linestyle=":", alpha=0.5)
    ax1.legend(loc="upper left", fontsize=7.5)

    df_24 = df[df[c_fecha] <= f_ref].tail(24).copy()
    ax2.axhspan(-3.5, -1.5, color="#E34A33", alpha=0.13, label="Sequía Severa/Extrema")
    ax2.axhspan(-1.5, -1.0, color="#F39C12", alpha=0.15, label="Sequía Moderada")
    ax2.axhline(0, color="#27AE60", lw=1.0, ls="--")
    if c_spi12 and not df_24.empty:
        ax2.plot(df_24[c_fecha], df_24[c_spi12], "-o", ms=3.5, lw=2.0, color="#0B3C5D", label="SPI-12 (1 año)")
    if c_spi36 and not df_24.empty:
        ax2.plot(df_24[c_fecha], df_24[c_spi36], "-s", ms=3.2, lw=1.8, color="#8E44AD", label="SPI-36 (3 años)")
    ax2.set_title("Evolución Reciente Índices SPI-12 y SPI-36 (24 meses)", fontsize=10, fontweight="bold", color="#0B3C5D")
    ax2.set_ylabel("Índice SPI (OMM)", fontsize=9)
    ax2.set_ylim(-3.0, 2.5)
    ax2.tick_params(axis="x", rotation=30, labelsize=7.5)
    ax2.grid(True, linestyle=":", alpha=0.5)
    ax2.legend(loc="lower left", fontsize=7.5)
    plt.tight_layout()
    buf_img = io.BytesIO()
    fig.savefig(buf_img, format="png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    kpis = [
        ("Precipitación Mensual", f"{val_pcip:.1f} mm ({val_def_m:+.1f} mm)"),
        ("Acumulado Campaña", f"{val_acum:.1f} mm ({pct_def_a:+.1f}%)"),
        ("Percentil Acumulado", f"P{val_pct_a:.0f}" if val_pct_a is not None else "N/D"),
        ("Suma Móvil 12M", f"{val_s12:.1f} mm ({val_d12_p:+.1f}%)" if val_s12 is not None else "N/D"),
        ("Índice SPI-12 (OMM)", f"{s12_str} — {clasificar_spi_omm(val_spi12)}"),
        ("Índice SPI-36 (OMM)", f"{s36_str} — {clasificar_spi_omm(val_spi36)}")
    ]
    return {
        "ambito": ambito_nombre,
        "mes_nombre": mes_nombre,
        "camp_txt": camp_txt,
        "fecha_emision": datetime.now().strftime("%d/%m/%Y"),
        "prefijo": f"{f_ref.year}_{f_ref.month:02d}",
        "kpis": kpis,
        "parrafos": [p1, p2, p3],
        "tabla_6m": pd.DataFrame(filas_t),
        "img_bytes": buf_img.getvalue()
    }


def generar_boletin_docx(datos, parrafos_editados=None):
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.6)
        sec.bottom_margin = Inches(0.6)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)

    p_ent = doc.add_paragraph()
    r_ent = p_ent.add_run("CONFEDERACIÓN HIDROGRÁFICA DEL EBRO  |  SISTEMA AUTOMÁTICO DE INFORMACIÓN HIDROLÓGICA (SAD EBRO)")
    r_ent.font.size = Pt(8.5)
    r_ent.font.bold = True
    r_ent.font.color.rgb = RGBColor(0x1F, 0x4E, 0x78)

    p_tit = doc.add_paragraph()
    r_tit = p_tit.add_run(f"BOLETÍN HIDROLÓGICO DE SEGUIMIENTO PLUVIOMÉTRICO\n{datos['ambito'].upper()} — {datos['mes_nombre'].upper()}")
    r_tit.font.size = Pt(13.5)
    r_tit.font.bold = True
    r_tit.font.color.rgb = RGBColor(0x0B, 0x3C, 0x5D)

    p_sub = doc.add_paragraph()
    r_sub = p_sub.add_run(f"Año Hidrológico: {datos['camp_txt']}   |   Fecha de emisión: {datos['fecha_emision']}   |   Fuente: Red SAIH Ebro / WISKI")
    r_sub.font.size = Pt(9)
    r_sub.font.italic = True
    r_sub.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    t_kpi = doc.add_table(rows=len(datos["kpis"]), cols=2)
    t_kpi.style = "Light List Accent 1"
    t_kpi.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx, (k, v) in enumerate(datos["kpis"]):
        c0 = t_kpi.cell(idx, 0).paragraphs[0].add_run(k)
        c0.font.bold = True
        c0.font.size = Pt(9.5)
        c1 = t_kpi.cell(idx, 1).paragraphs[0].add_run(v)
        c1.font.size = Pt(9.5)

    p_dh = doc.add_paragraph()
    p_dh.paragraph_format.space_before = Pt(8)
    rdh = p_dh.add_run("DIAGNÓSTICO HIDROLÓGICO EJECUTIVO")
    rdh.font.bold = True
    rdh.font.size = Pt(10)

    textos = parrafos_editados if parrafos_editados else datos["parrafos"]
    for par in textos:
        if par.strip():
            p = doc.add_paragraph(par.strip())
            p.paragraph_format.space_after = Pt(4)
            for run in p.runs:
                run.font.size = Pt(9.5)

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.add_run().add_picture(io.BytesIO(datos["img_bytes"]), width=Inches(6.6))

    df_t = datos["tabla_6m"]
    if not df_t.empty:
        p_t6 = doc.add_paragraph()
        r_t6 = p_t6.add_run("EVOLUCIÓN DE LOS ÚLTIMOS 6 MESES")
        r_t6.font.bold = True
        r_t6.font.size = Pt(9.5)
        t6 = doc.add_table(rows=len(df_t) + 1, cols=len(df_t.columns))
        t6.style = "Light Grid Accent 1"
        for j, col in enumerate(df_t.columns):
            run = t6.cell(0, j).paragraphs[0].add_run(str(col))
            run.font.bold = True
            run.font.size = Pt(8.5)
        for i, row in df_t.iterrows():
            for j, val in enumerate(row):
                run = t6.cell(i + 1, j).paragraphs[0].add_run(str(val))
                run.font.size = Pt(8.5)

    p_f = doc.add_paragraph()
    p_f.paragraph_format.space_before = Pt(10)
    rf = p_f.add_run("Documento generado automáticamente por el Sistema Pluviométrico SAD Ebro (v2.0). Válido para revisión técnica y firma.")
    rf.font.size = Pt(8)
    rf.font.italic = True
    rf.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def generar_boletin_pdf(datos, parrafos_editados=None):
    buf_pdf = io.BytesIO()
    textos = parrafos_editados if parrafos_editados else datos["parrafos"]
    with PdfPages(buf_pdf) as pdf:
        fig = plt.figure(figsize=(8.27, 11.69), dpi=300)
        fig.patch.set_facecolor("white")
        ax = fig.add_axes([0.06, 0.04, 0.88, 0.92])
        ax.axis("off")
        ax.set_xlim(0, 100)
        ax.set_ylim(0, 100)

        ax.text(0, 98.5, "CONFEDERACIÓN HIDROGRÁFICA DEL EBRO  |  SAD EBRO", fontsize=8.5, fontweight="bold", color="#1F4E78")
        ax.text(0, 95.5, "BOLETÍN HIDROLÓGICO DE SEGUIMIENTO PLUVIOMÉTRICO", fontsize=13.5, fontweight="bold", color="#0B3C5D")
        ax.text(0, 93.0, f"{datos['ambito']}  —  {datos['mes_nombre']}  (Campaña {datos['camp_txt']})", fontsize=10.5, fontweight="bold", color="#2C3E50")
        ax.text(0, 90.8, f"Fecha de emisión: {datos['fecha_emision']}   |   Fuente: Red SAIH Ebro / WISKI", fontsize=8, style="italic", color="#555555")
        ax.plot([0, 100], [89.8, 89.8], color="#0B3C5D", lw=1.5)

        y = 87.2
        for idx, (k, v) in enumerate(datos["kpis"]):
            x_col = 0 if idx % 2 == 0 else 51
            if idx > 0 and idx % 2 == 0:
                y -= 4.2
            ax.add_patch(plt.Rectangle((x_col, y - 2.6), 48, 3.6, facecolor="#F4F8FB", edgecolor="#D0DCE5", lw=0.7))
            ax.text(x_col + 1.2, y - 0.5, f"{k}:", fontsize=7.8, fontweight="bold", color="#0B3C5D")
            ax.text(x_col + 1.2, y - 2.1, v, fontsize=7.8, color="#222222")

        y -= 6.5
        ax.text(0, y, "DIAGNÓSTICO HIDROLÓGICO EJECUTIVO", fontsize=9.5, fontweight="bold", color="#0B3C5D")
        y -= 2.2
        for par in textos:
            if not par.strip():
                continue
            for lw_txt in textwrap.wrap(par.strip(), width=102):
                ax.text(0, y, lw_txt, fontsize=8.0, color="#222222")
                y -= 1.65
            y -= 0.9

        img_arr = plt.imread(io.BytesIO(datos["img_bytes"]))
        ax_img = fig.add_axes([0.06, 0.21, 0.88, 0.29])
        ax_img.imshow(img_arr)
        ax_img.axis("off")

        df_t = datos["tabla_6m"]
        if not df_t.empty:
            ax.text(0, 18.2, "RESUMEN DE LOS ÚLTIMOS 6 MESES", fontsize=9.0, fontweight="bold", color="#0B3C5D")
            ax_t = fig.add_axes([0.06, 0.06, 0.88, 0.13])
            ax_t.axis("off")
            tbl = ax_t.table(cellText=df_t.values, colLabels=df_t.columns, loc="center", cellLoc="center")
            tbl.auto_set_font_size(False)
            tbl.set_fontsize(7.5)
            tbl.scale(1, 1.25)
            for (r_i, c_i), cell in tbl.get_celld().items():
                cell.set_edgecolor("#CBD5E1")
                if r_i == 0:
                    cell.set_facecolor("#EBF2F7")
                    cell.get_text().set_weight("bold")
                    cell.get_text().set_color("#0B3C5D")
                else:
                    cell.set_facecolor("white")

        ax.text(0, 0.5, "Sistema Pluviométrico SAD Ebro (v2.0) — Documento generado automáticamente listo para revisión y firma.", fontsize=7.2, style="italic", color="#666666")
        pdf.savefig(fig)
        plt.close(fig)
    return buf_pdf.getvalue()
