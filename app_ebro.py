# -*- coding: utf-8 -*-
import os
import re
import sys
import io
import zipfile
import datetime
import unicodedata
from pathlib import Path
from unittest.mock import MagicMock

import pandas as pd
import nbformat
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import streamlit as st

st.set_page_config(
    page_title='SAIH Ebro - Monitorizacion Pluviometrica',
    page_icon='💧',
    layout='wide'
)


def verificar_acceso():
    if 'autenticado' not in st.session_state:
        st.session_state['autenticado'] = False

    if not st.session_state['autenticado']:
        st.markdown('## Acceso Restringido - Cuenca del Ebro')
        with st.form('form_login'):
            usuario = st.text_input('Usuario')
            clave = st.text_input('Contrasena', type='password')
            if st.form_submit_button('Entrar'):
                u_ok = st.secrets['APP_USER']
                p_ok = st.secrets['APP_PASS']
                if usuario == u_ok and clave == p_ok:
                    st.session_state['autenticado'] = True
                    st.rerun()
                else:
                    st.error('Usuario o contrasena incorrectos.')
        st.stop()


verificar_acceso()

BASE_DIR = Path(__file__).resolve().parent
MODULOS_DIR = BASE_DIR / 'modulos'
TEMP_DIR = BASE_DIR / 'workspace_temp'
TEMP_DIR.mkdir(exist_ok=True)

MODULOS_GRAFICOS = (
    ('3. Años Análogos', 'SuperGraf_Anos_Analogos.ipynb', 'Campaña'),
    ('4. Gráfica Percentil Acum.', 'Evol.Prcnt.PAcumY_EligeYear_Table.ipynb', 'Campaña'),
    ('5. Mensual y Acumulada', 'SuperGraf_Pcip_1-2_EligeYear.ipynb', 'Campaña'),
    ('6. Rain Stripes Semestral', 'SuperGraf_RainStripes_EligeYear.ipynb', 'Campaña'),
    ('7. Histórico Anual', 'SuperGraf_Pcip_HistAnual.ipynb', 'Histórico'),
    ('8. Histórico Semestral', 'SuperGraf_Pcip_HistSemestral.ipynb', 'Histórico'),
    ('9. SPI 12-36 (Últ. 12M)', 'SuperGraf_SPI12-36_1year.ipynb', 'Sequías SPI'),
    ('10. SPI 36 Histórico', 'SuperGraf_SPI36_Historico.ipynb', 'Sequías SPI'),
    ('11. BoxPlot Mensual', 'SuperGraf_BoxPlot_Mes.ipynb', 'Campaña'),
    ('12. Matriz SPI-12', 'SuperGraf_SPI-12_Matriz.ipynb', 'Sequías SPI'),
    ('13. Matriz SPI-1', 'SuperGraf_SPI-01_Matriz.ipynb', 'Sequías SPI'),
    ('14. Cadenas Markov SPI-12', 'SuperGraf_MarkovChain_SPI-12.ipynb', 'Diagnóstico'),
    ('15. Persistencia SPI 12-36', 'SuperGraf_Persistencia_spi12_spi36.ipynb', 'Diagnóstico'),
    ('16. Catálogo de Sequías', 'SuperGraf_Catalogo_Sequias.ipynb', 'Diagnóstico'),
    ('17. Rango Suma 12M', 'SuperGraf_RangoSuma12m.ipynb', 'Histórico'),
    ('18. Tendencia Mann-Kendall', 'SuperGraf_MannKendall.ipynb', 'Histórico'),
    ('19. Diagnóstico Cuadrantes', 'SuperGraf_Diagnostico_Cuadrantes_Ebro.ipynb', 'Diagnóstico'),
    ('20. Lluvia Recuperación', 'SuperGraf_Lluvia_Recuperacion.ipynb', 'Diagnóstico'),
    ('21. Anomalías Estacionales', 'SuperGraf_Anomalias_Estacionales.ipynb', 'Campaña'),
    ('22. Proyección Monte Carlo', 'SuperGraf_MonteCarlo_Cierre.ipynb', 'Diagnóstico'),
    ('23. Markov Estacional', 'SuperGraf_Markov_Estacional.ipynb', 'Diagnóstico'),
    ('24. PCI y Estacionalidad', 'SuperGraf_PCI_Estacionalidad.ipynb', 'Histórico'),
    ('25. Curvas SDF y EDI', 'SuperGraf_SDF_Sequias_EDI.ipynb', 'Sequías SPI'),
    ('25b. SDF y EDI (Pooling)', 'SuperGraf_SDF_Sequias_EDI_Pooling_v2.ipynb', 'Sequías SPI'),
    ('26. Pettitt y Teleconex.', 'SuperGraf_Pettitt_Teleconexiones.ipynb', 'Histórico'),
)



def ejecutar_notebook(nombre_nb, ruta_excel_base=None,
                      ruta_excel_grande=None, anio_objetivo=None):
    ruta_nb = MODULOS_DIR / nombre_nb
    mock_colab = MagicMock()
    mock_colab.files.upload.return_value = {}
    mock_colab.files.download = lambda x: None
    sys.modules['google'] = MagicMock()
    sys.modules['google.colab'] = mock_colab

    import ipywidgets as widgets
    widgets._ebro_hooks = []
    if not getattr(widgets.Widget, '_ebro_obs_patched', False):
        orig_obs = widgets.Widget.observe

        def nuevo_obs(self, handler, names=None, type='change'):
            orig_obs(self, handler, names=names, type=type)
            if names == 'value' or (
                isinstance(names, (list, tuple)) and 'value' in names
            ):
                widgets._ebro_hooks.append((self, handler))

        widgets.Widget.observe = nuevo_obs
        widgets.Widget._ebro_obs_patched = True

    plt.close('all')
    figuras_png = []
    plt_show_orig = plt.show
    plt_close_orig = plt.close

    def cerrar_seguro(*a, **kw):
        capturar()
        return plt_close_orig(*a, **kw)

    plt.close = cerrar_seguro

    def capturar(*args, **kwargs):
        for n in plt.get_fignums():
            fig = plt.figure(n)
            if not getattr(fig, '_cap_ebro', False):
                b = io.BytesIO()
                fig.savefig(b, format='png', dpi=300, bbox_inches='tight')
                figuras_png.append(b.getvalue())
                fig._cap_ebro = True

    plt.show = capturar
    ctx = {
        '__name__': '__main__',
        'RUTA_EXCEL_BASE_PANEL': str(ruta_excel_base or ''),
        'RUTA_EXCEL_GRANDE_PANEL': str(ruta_excel_grande or ''),
        'BARRA_SUPERIOR_PANEL': True,
        'ANIO_HIDRO_PANEL': int(anio_objetivo) if anio_objetivo else None,
    }
    cwd_orig = os.getcwd()
    os.chdir(TEMP_DIR)
    buf_out = io.StringIO()
    sys_out_orig = sys.stdout
    sys.stdout = buf_out

    try:
        excels_antes = set(TEMP_DIR.glob('*.xlsx'))
        with open(ruta_nb, encoding='utf-8') as f_nb:
            nb = nbformat.read(f_nb, as_version=4)

        for celda in nb.cells:
            if celda.cell_type != 'code':
                continue
            lineas = []
            for l in celda.source.splitlines():
                sl = l.strip()
                if sl.startswith(('%', '!')):
                    continue
                if 'files.upload(' in sl or 'files.download(' in sl:
                    lineas.append(l[:len(l) - len(l.lstrip())] + 'pass')
                    continue
                lineas.append(l)
            cod = '\n'.join(lineas)
            if cod.strip():
                exec(compile(cod, nombre_nb, 'exec'), ctx)

        n_ini = len(figuras_png)
        if anio_objetivo is not None and widgets._ebro_hooks:
            a_int = int(anio_objetivo)
            s_camp = f'{a_int - 1}-{str(a_int)[-2:]}'
            for w_obj, fn_cb in widgets._ebro_hooks:
                if isinstance(w_obj, widgets.Dropdown) and w_obj.options:
                    for opt in w_obj.options:
                        if isinstance(opt, (tuple, list)):
                            et, vl = opt
                        else:
                            et, vl = opt, opt
                        if (vl == a_int or str(vl) == str(a_int)
                                or str(et) == s_camp):
                            plt.close('all')
                            w_obj.value = vl
                            capturar()
                            break
                elif (isinstance(w_obj, widgets.IntRangeSlider)
                      and isinstance(w_obj.value, (tuple, list))):
                    a_c = min(max(a_int, w_obj.min), w_obj.max)
                    ini, _ = w_obj.value
                    v_new = (min(ini, a_c), a_c)
                    plt.close('all')
                    w_obj.value = v_new
                    capturar()

        capturar()
        if (anio_objetivo is not None and widgets._ebro_hooks
                and n_ini > 0 and len(figuras_png) > n_ini):
            figuras_png = figuras_png.__getitem__(slice(-n_ini, None))
        plt.close('all')
        nuevos_xlsx = sorted(
            list(set(TEMP_DIR.glob('*.xlsx')) - excels_antes),
            key=lambda p: p.stat().st_mtime,
            reverse=True
        )
    finally:
        plt.show = plt_show_orig
        plt.close = plt_close_orig
        sys.stdout = sys_out_orig
        os.chdir(cwd_orig)

    return figuras_png, buf_out.getvalue(), nuevos_xlsx, ctx


def clasificar_estado_spi(val_spi):
    if pd.isna(val_spi):
        return 'Sin dato', '#BDC3C7'
    if val_spi >= 1.0:
        return 'Húmedo (OMM)', '#3182BD'
    if val_spi > -1.0:
        return 'Normalidad (OMM)', '#27AE60'
    if val_spi > -1.5:
        return 'Sequía Moderada', '#E67E22'
    return 'Sequía Severa / Extrema', '#E34A33'


NOMBRES_ZONAS = {
    '01A': '01A - Ebro | Canal Imperial',
    '01B': '01B - Ebro | Emb. Ebro',
    '02A': '02A - Najerilla | Regadío Tirón-Najerilla',
    '02B': '02B - Najerilla | Emb. Mansilla',
    '03A': '03A - Iregua | Regadío Iregua',
    '03B': '03B - Iregua | Emb. del Iregua',
    '04A': '04A - Leza a Huecha | Regadíos Leza-Huecha',
    '04B': '04B - Leza a Huecha | Emb. Leza a Huecha',
    '05A': '05A - Jalón | Regadíos Jalón',
    '05B': '05B - Jalón | Embalses Jalón',
    '06A': '06A - Huerva | Regadíos Huerva',
    '06B': '06B - Huerva | Embalses Huerva',
    '07A': '07A - Aguas Vivas | Regadíos Aguas Vivas',
    '07B': '07B - Aguas Vivas | Embalses Aguas Vivas',
    '08A': '08A - Martín | Regadíos Martín',
    '08B': '08B - Martín | Embalses del Martín',
    '09A': '09A - Guadalope | Regadíos Guadalope Bajo',
    '09B': '09B - Guadalope | Cuenca del Guadalope',
    '10A': '10A - Matarraña | Regadíos Matarraña',
    '10B': '10B - Matarraña | Embalse de Pena',
    '11A': '11A - Bajo Ebro | Regadíos tramo bajo del Ebro',
    '11B': '11B - Bajo Ebro | Embalse de Guiamets',
    '12A': '12A - Segre | Regadíos tramo bajo Segre',
    '12B': '12B - Segre | Segre y Pallaresa hasta Rialb y Camarasa',
    '13A': '13A - Ésera y Ribagorzana | Regadíos Aragón y Cat.',
    '13B': '13B - Ésera y Ribagorzana | Cuencas embalses Barasona y Sta. Ana',
    '14A': '14A - Gállego y Cinca | Regadíos Alto Aragón',
    '14B': '14B - Gállego y Cinca | Embalses Sistema Alto Aragón',
    '15A': '15A - Aragón y Arba | Bardenas',
    '15B': '15B - Aragón y Arba | Embalse de Yesa',
    '16A': '16A - Irati, Arga y Ega | Riegos Navarra',
    '16B': '16B - Irati, Arga y Ega | Embalses Riegos Navarra',
    '17A': '17A - Bayas, Zadorra e Inglares | Regadíos Zadorra-Ayuda',
    '17B': '17B - Bayas, Zadorra e Inglares | Sistema Zadorra',
    '18':  '18 - Garona | Garona'
}

for k in ('ruta_excel_wiski', 'ruta_excel_grande',
          'modulo_activo', 'ultimo_wiski', 'ambito_sel', 'zona_sel'):
    st.session_state.setdefault(k, None)

st.session_state.setdefault('cache_graficas', {})
st.session_state.setdefault('ultimo_log', '')

with st.sidebar:
    st.title('💧 Cuenca del Ebro')
    st.caption('Sistema Pluviométrico y Sequías (SAIH / WISKI)')
    st.divider()
    st.subheader('1. Ámbito Espacial y Datos')
    ambito = st.radio(
        'Seleccionar ámbito de análisis:',
        ['Total Cuenca del Ebro', 'Subcuencas / Zonas Explotación'],
        key='radio_ambito'
    )
    if ambito == 'Total Cuenca del Ebro':
        st.session_state.zona_sel = 'Cuenca del Ebro'
        up = st.file_uploader(
            'Cargar Excel histórico (Fecha, Precipitación C.Ebro)',
            type=['xlsx', 'xls'],
            key='up_ebro'
        )
        if up is not None:
            clave_id = f'EBRO_{up.name}'
            if st.session_state.ultimo_wiski != clave_id:
                for f_old in TEMP_DIR.glob('*.xlsx'):
                    f_old.unlink(missing_ok=True)
                st.session_state.ruta_excel_grande = None
                st.session_state.cache_graficas.clear()
                st.session_state.modulo_activo = None
                st.session_state.ultimo_wiski = clave_id
            dest = TEMP_DIR / up.name
            dest.write_bytes(up.getbuffer())
            st.session_state.ruta_excel_wiski = dest
            st.success(f'Base cargada: {up.name}')
    else:
        up_z = st.file_uploader(
            'Cargar Excel de Zonas (Fecha, 01A, 01B...)',
            type=['xlsx', 'xls', 'csv'],
            key='up_zonas'
        )
        if up_z is not None:
            df_z = pd.read_csv(up_z, sep=None, engine='python') if up_z.name.lower().endswith('.csv') else pd.read_excel(up_z)
            col_f_z = df_z.columns[0]
            zonas_disp = [str(c).strip() for c in df_z.columns[1:]]
            zona_elegida = st.selectbox(
                'Elige la Zona / Subcuenca:',
                zonas_disp,
                format_func=lambda z: NOMBRES_ZONAS.get(z, z),
                key='sel_zona_box'
            )
            nombre_completo_z = NOMBRES_ZONAS.get(zona_elegida, f'Zona {zona_elegida}')
            st.session_state.zona_sel = nombre_completo_z
            clave_id = f'ZONA_{up_z.name}_{zona_elegida}'
            if st.session_state.ultimo_wiski != clave_id:
                for f_old in TEMP_DIR.glob('*.xlsx'):
                    f_old.unlink(missing_ok=True)
                st.session_state.ruta_excel_grande = None
                st.session_state.cache_graficas.clear()
                st.session_state.modulo_activo = None
                st.session_state.ultimo_wiski = clave_id
            df_sub = df_z[[col_f_z, zona_elegida]].copy()
            df_sub.columns = ['Fecha', 'Precipitación C.Ebro (mm)']
            df_sub['Fecha'] = pd.to_datetime(df_sub['Fecha'], format='ISO8601', errors='coerce').fillna(pd.to_datetime(df_sub['Fecha'], dayfirst=True, errors='coerce'))
            df_sub['Precipitación C.Ebro (mm)'] = pd.to_numeric(df_sub['Precipitación C.Ebro (mm)'].astype(str).str.replace(',', '.', regex=False), errors='coerce')
            df_sub = df_sub.dropna(subset=['Fecha', 'Precipitación C.Ebro (mm)']).reset_index(drop=True)
            dest = TEMP_DIR / f'Base_Zona_{zona_elegida}.xlsx'
            df_sub.to_excel(dest, index=False)
            st.session_state.ruta_excel_wiski = dest
            st.success(f'{nombre_completo_z} lista ({len(df_sub)} meses válidos)')

    st.subheader('2. Motor de Cálculo')
    if st.button('⚙️ 2. Calcular Excel Grande', use_container_width=True,
                 type='primary',
                 disabled=(st.session_state.ruta_excel_wiski is None)):
        with st.spinner('Calculando bloques mensual, acumulado, 12M y SPI...'):
            _, logs, nuevos, ctx = ejecutar_notebook(
                'SuperExcel_Pcip.ipynb',
                ruta_excel_base=st.session_state.ruta_excel_wiski
            )
            st.session_state.ultimo_log = logs
            st.session_state.ruta_excel_grande = (
                next(iter(nuevos), None)
                or Path(ctx.get('RUTA_EXCEL_GRANDE_PANEL', ''))
            )
            st.session_state.cache_graficas.clear()
            st.success('¡Excel Grande calculado correctamente!')

    if (st.session_state.ruta_excel_grande
            and st.session_state.ruta_excel_grande.exists()):
        reg = st.session_state.ruta_excel_grande
        st.info(f'📊 Activo: `{reg.name}`')
        st.download_button(
            '⬇️ Descargar Excel Procesado',
            reg.read_bytes(),
            file_name=reg.name,
            use_container_width=True
        )

    st.divider()
    st.subheader('Parámetros de Visualización')
    hoy = datetime.date.today()
    anio_def = hoy.year + 1 if hoy.month >= 10 else hoy.year
    anio_sel = st.number_input(
        'Campaña Hidrológica (Ej. 2026 = 2025-26)',
        1950, 2100, anio_def, 1
    )

    st.divider()
    st.subheader('Exportación Informe')
    n_tot_mod = len(MODULOS_GRAFICOS)
    if st.button('📦 EXPORTAR TODAS LAS GRÁFICAS (.ZIP 300 DPI)',
                 use_container_width=True,
                 disabled=(st.session_state.ruta_excel_grande is None)):
        bar = st.progress(0)
        zbuf = io.BytesIO()
        with zipfile.ZipFile(zbuf, 'w', zipfile.ZIP_DEFLATED) as zf:
            for i, (tit, nbf, _) in enumerate(MODULOS_GRAFICOS):
                bar.progress(
                    (i + 1) / n_tot_mod,
                    text=f'Renderizando ({i + 1}/{n_tot_mod}): {tit}'
                )
                imgs, _, _, _ = ejecutar_notebook(
                    nbf,
                    ruta_excel_grande=st.session_state.ruta_excel_grande,
                    anio_objetivo=anio_sel
                )
                st.session_state.cache_graficas[tit] = imgs
                nl = re.sub(r'[^a-zA-Z0-9_-]', '_', tit)
                for j, pb in enumerate(imgs):
                    zf.writestr(
                        f'{nl}_{j + 1}.png' if len(imgs) > 1 else f'{nl}.png',
                        pb
                    )
        bar.empty()
        z_tag = re.sub(r'[^a-zA-Z0-9_-]', '_', str(st.session_state.get('zona_sel') or 'Ebro'))
        nz = f"Graficas_{z_tag}_{hoy.strftime('%Y-%m')}.zip"
        st.download_button(
            f'⬇️ Descargar {nz}',
            zbuf.getvalue(),
            file_name=nz,
            mime='application/zip',
            use_container_width=True,
            type='primary'
        )

    st.divider()
    if st.button('🔒 Cerrar sesión', use_container_width=True):
        st.session_state['autenticado'] = False
        st.rerun()




amb_hdr = st.session_state.get('zona_sel') or 'Cuenca del Ebro'
st.header(f'Panel de Control Hidrológico y Sequías — {amb_hdr}')
if not st.session_state.ruta_excel_grande:
    st.warning(
        '👈 Sube el fichero Excel base de WISKI en el menú lateral y pulsa '
        '**2. Calcular Excel Grande** para empezar.'
    )
else:
    tabs = st.tabs([
        '🎯 Dashboard Ejecutivo',
        '📋 Todos (3-26 + Pooling)',
        '🌧️ Campaña',
        '📈 Histórico',
        '🌵 Sequías SPI',
        '⏳ Comparador Sequías',
        '📰 Boletín Mensual'
    ])

    with tabs.__getitem__(0):
        def norm_txt(s):
            s_nf = unicodedata.normalize('NFKD', str(s))
            s_sin = ''.join(c for c in s_nf if not unicodedata.combining(c))
            return ' '.join(s_sin.lower().split())

        def buscar_col(df_obj, patrones):
            mapa = {norm_txt(c): c for c in df_obj.columns}
            for pat in patrones:
                p_n = norm_txt(pat)
                if p_n in mapa:
                    return mapa.get(p_n)
            for pat in patrones:
                p_n = norm_txt(pat)
                for k_n, orig in mapa.items():
                    if p_n in k_n:
                        return orig
            return None

        def val_seguro(fila, col_nom, defecto=0.0):
            if col_nom and col_nom in fila.index and pd.notna(fila.get(col_nom)):
                return float(fila.get(col_nom))
            return float(defecto)

        df_dash = pd.read_excel(st.session_state.ruta_excel_grande)
        c_fecha = buscar_col(df_dash, ('Fecha',))
        c_ah = buscar_col(df_dash, ('Año_Hidrologico', 'Ano_Hidrologico'))
        c_mh = buscar_col(df_dash, ('Mes_Hidrologico',))
        c_pcip = buscar_col(df_dash, ('Precipitación C.Ebro (mm)', 'Precipitacion C.Ebro'))
        c_def_m = buscar_col(df_dash, ('Déficit/Superávit Mensual', 'Superavit Mensual'))
        c_acum = buscar_col(df_dash, ('Pcip. Acumulada Año hidrologico', 'Acumulada Ano'))
        c_prom_a = buscar_col(df_dash, ('PROMEDIO ACUMULADO AÑO HIDROLÓGICO', 'PROMEDIO ACUMULADO'))
        c_def_a = buscar_col(df_dash, ('Déficit/Superávit Acumulado Año', 'Superavit Acumulado'))
        c_pct_a = buscar_col(df_dash, ('Percentil Acumulado Año', 'Percentil Acumulado'))
        c_s12 = buscar_col(df_dash, ('Suma Móvil 12 meses', 'Suma Movil 12'))
        c_d12_p = buscar_col(df_dash, ('Déficit/Superávit Suma Móvil 12 meses (%)', '12 meses (%)'))
        c_spi12 = buscar_col(df_dash, ('SPI_12', 'SPI-12'))
        c_spi36 = buscar_col(df_dash, ('SPI_36', 'SPI-36'))

        df_dash[c_fecha] = pd.to_datetime(df_dash[c_fecha])
        df_dash = df_dash.sort_values(c_fecha).reset_index(drop=True)

        df_camp = df_dash[df_dash[c_ah] == int(anio_sel)]
        fila_ref = df_camp.iloc[-1] if not df_camp.empty else df_dash.iloc[-1]
        fecha_corte = fila_ref[c_fecha].strftime('%Y-%m')
        ah_corte = int(fila_ref[c_ah])

        pcip_mes = val_seguro(fila_ref, c_pcip)
        def_mes = val_seguro(fila_ref, c_def_m)
        pcip_acum = val_seguro(fila_ref, c_acum)
        def_acum = val_seguro(fila_ref, c_def_a)
        pct_acum = val_seguro(fila_ref, c_pct_a)
        suma_12m = val_seguro(fila_ref, c_s12)
        def_12m_pct = val_seguro(fila_ref, c_d12_p)
        spi12_val = val_seguro(fila_ref, c_spi12, float('nan'))
        spi36_val = val_seguro(fila_ref, c_spi36, float('nan'))

        est12, col12 = clasificar_estado_spi(spi12_val)
        est36, col36 = clasificar_estado_spi(spi36_val)

        st.subheader(
            f'Resumen Ejecutivo de Situación Hidrológica — '
            f'Campaña {ah_corte - 1}/{str(ah_corte)[-2:]} (Corte: {fecha_corte})'
        )
        k1, k2, k3, k4 = st.columns(4)
        k1.metric(
            f'Pcip. Último Mes ({fecha_corte})',
            f'{pcip_mes:.1f} mm',
            f'{def_mes:+.1f} mm vs media 20a'
        )
        k2.metric(
            'Acumulado Año Hidrológico',
            f'{pcip_acum:.1f} mm',
            f'{def_acum:+.1f} mm (Percentil {pct_acum:.0f}%)'
        )
        k3.metric(
            'Suma Móvil 12 Meses',
            f'{suma_12m:.1f} mm',
            f'{def_12m_pct:+.1f}% respecto a normal'
        )
        k4.metric(
            'Índices Sequía OMM (SPI)',
            f'SPI-12: {spi12_val:+.2f}',
            f'SPI-36: {spi36_val:+.2f}',
            delta_color='off'
        )

        c_izq, c_der = st.columns((1.65, 1.0))
        with c_izq:
            df_ah = df_dash[df_dash[c_ah] == ah_corte].copy()
            fig_d, ax_d = plt.subplots(figsize=(9.5, 4.2), dpi=120)
            fig_d.patch.set_facecolor('#FFFFFF')
            meses_lbl = (
                'Oct', 'Nov', 'Dic', 'Ene', 'Feb', 'Mar',
                'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep'
            )
            if c_prom_a and c_mh:
                prom_ref = (
                    df_dash.groupby(c_mh)[c_prom_a]
                    .last().reindex(range(1, 13))
                )
                ax_d.plot(
                    range(1, 13), prom_ref.values, color='#34495E',
                    linestyle='--', linewidth=2.0, label='Promedio Histórico Acum.'
                )
            if c_acum and c_mh:
                ax_d.plot(
                    df_ah[c_mh], df_ah[c_acum],
                    color='#1F77B4', marker='o', linewidth=3.6,
                    label=f'Campaña {ah_corte - 1}/{str(ah_corte)[-2:]}'
                )
            ax_d.set_xticks(range(1, 13))
            ax_d.set_xticklabels(meses_lbl)
            ax_d.set_ylabel('Precipitación acumulada (mm)', fontsize=9.5)
            ax_d.set_title(
                f'Seguimiento Acumulado Año Hidrológico {ah_corte}',
                fontsize=11.0, fontweight='bold', color='#1E293B'
            )
            ax_d.grid(True, linestyle=':', alpha=0.6, color='#BDC3C7')
            ax_d.legend(loc='upper left', frameon=True)
            st.pyplot(fig_d)
            plt.close(fig_d)

        with c_der:
            st.markdown('#### Diagnóstico Sintético OMM')
            st.markdown(
                f"<div style='padding:12px;border-radius:8px;"
                f"background-color:#F0F9FF;border-left:6px solid {col12};'>"
                f"<b>Estado Medio Plazo (SPI-12):</b> {est12} "
                f"(<code>{spi12_val:+.2f}</code>)</div>",
                unsafe_allow_html=True
            )
            st.write('')
            st.markdown(
                f"<div style='padding:12px;border-radius:8px;"
                f"background-color:#F0F9FF;border-left:6px solid {col36};'>"
                f"<b>Estado Estructural (SPI-36):</b> {est36} "
                f"(<code>{spi36_val:+.2f}</code>)</div>",
                unsafe_allow_html=True
            )
            st.write('')
            st.markdown('**Últimos 6 registros mensuales:**')
            cols_res = [c for c in (c_fecha, c_pcip, c_def_m, c_spi12, c_spi36) if c]
            df_tab = df_dash[cols_res].tail(6).copy()
            df_tab[c_fecha] = df_tab[c_fecha].dt.strftime('%Y-%m')
            df_tab.columns = ['Mes', 'Pcip (mm)', 'Anom. (mm)', 'SPI-12', 'SPI-36'][:len(cols_res)]
            st.dataframe(df_tab, hide_index=True, use_container_width=True)

    cats = (None, 'Campaña', 'Histórico', ('Sequías SPI', 'Diagnóstico'))
    for idx_t, fc in enumerate(cats):
        with tabs.__getitem__(idx_t + 1):
            if fc is None:
                mods = MODULOS_GRAFICOS
            elif isinstance(fc, tuple):
                mods = [
                    m for m in MODULOS_GRAFICOS if m.__getitem__(2) in fc
                ]
            else:
                mods = [
                    m for m in MODULOS_GRAFICOS if m.__getitem__(2) == fc
                ]
            cols = st.columns(4)
            for idx, (tit, nbf, _) in enumerate(mods):
                if cols.__getitem__(idx % 4).button(
                    tit, key=f'b_{fc}_{tit}', use_container_width=True
                ):
                    st.session_state.modulo_activo = (tit, nbf)
                    st.session_state.ultimo_anio = anio_sel
                    with st.spinner(f'Ejecutando {tit}...'):
                        imgs, logs, _, _ = ejecutar_notebook(
                            nbf,
                            ruta_excel_grande=st.session_state.ruta_excel_grande,
                            anio_objetivo=anio_sel
                        )
                        st.session_state.cache_graficas[tit] = imgs
                        st.session_state.ultimo_log = logs

    with tabs[5]:
        st.subheader('⏳ Comparador Interactivo de Campañas Históricas Críticas')
        df_cmp = pd.read_excel(st.session_state.ruta_excel_grande)
        cf_c = buscar_col(df_cmp, ('Fecha',))
        cah_c = buscar_col(df_cmp, ('Año_Hidrologico', 'Ano_Hidrologico'))
        cmh_c = buscar_col(df_cmp, ('Mes_Hidrologico',))
        cp_c = buscar_col(df_cmp, ('Precipitación C.Ebro (mm)', 'Precipitacion C.Ebro'))
        ca_c = buscar_col(df_cmp, ('Pcip. Acumulada Año hidrologico', 'Acumulada Ano'))
        cpa_c = buscar_col(df_cmp, ('PROMEDIO ACUMULADO AÑO HIDROLÓGICO', 'PROMEDIO ACUMULADO'))
        cspi_c = buscar_col(df_cmp, ('SPI_12', 'SPI-12'))
        df_cmp[cf_c] = pd.to_datetime(df_cmp[cf_c])
        df_cmp = df_cmp.sort_values(cf_c).reset_index(drop=True)
        ah_act = int(anio_sel)
        todos_ah = sorted([int(x) for x in df_cmp[cah_c].dropna().unique() if int(x) != ah_act])
        fmt_camp = lambda y: f'{y} ({y-1}-{str(y)[2:]})'
        criticos_ref = [1949, 1990, 2005, 2012, 2018, 2023]
        def_crit = [y for y in criticos_ref if y in todos_ah]
        if not def_crit and todos_ah:
            def_crit = todos_ah[-3:]
        sel_hist = st.multiselect(
            'Selecciona las sequías históricas o campañas a superponer frente a ' + fmt_camp(ah_act) + ':',
            options=todos_ah,
            default=def_crit,
            format_func=fmt_camp,
            key='ms_comp_sequias'
        )
        df_act_c = df_cmp[df_cmp[cah_c] == ah_act].sort_values(cmh_c)
        mes_corte = int(df_act_c[cmh_c].max()) if not df_act_c.empty else 12
        meses_lbl = ['Oct', 'Nov', 'Dic', 'Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep']
        paleta_cmp = ['#E34A33', '#E67E22', '#8E44AD', '#16A085', '#D35400', '#2980B9', '#7F8C8D', '#C0392B']
        fig_cmp, (ax1, ax2) = plt.subplots(1, 2, figsize=(14, 5.4), dpi=300)
        fig_cmp.patch.set_facecolor('white')
        if cpa_c and not df_cmp.empty:
            s_med = df_cmp.groupby(cmh_c)[cpa_c].mean().reindex(range(1, 13))
            ax1.plot(range(1, 13), s_med.values, '--', color='#555555', lw=1.8, label='Media Histórica Acum.')
        for i_h, yh in enumerate(sel_hist):
            col_l = paleta_cmp[i_h % len(paleta_cmp)]
            df_h = df_cmp[df_cmp[cah_c] == yh].sort_values(cmh_c)
            ax1.plot(df_h[cmh_c], df_h[ca_c], '-o', ms=3.5, lw=1.6, alpha=0.85, color=col_l, label=fmt_camp(yh))
            if cspi_c:
                ax2.plot(df_h[cmh_c], df_h[cspi_c], '-o', ms=3.5, lw=1.6, alpha=0.85, color=col_l, label=fmt_camp(yh))
        if not df_act_c.empty:
            ax1.plot(df_act_c[cmh_c], df_act_c[ca_c], '-o', ms=6, lw=3.0, color='#0B3C5D', zorder=10, label=f'ACTUAL: {fmt_camp(ah_act)}')
            if cspi_c:
                ax2.plot(df_act_c[cmh_c], df_act_c[cspi_c], '-o', ms=6, lw=3.0, color='#0B3C5D', zorder=10, label=f'ACTUAL: {fmt_camp(ah_act)}')
        ax1.set_title(f'Precipitación Acumulada de Campaña ({st.session_state.zona_sel})', fontsize=10.5, fontweight='bold', color='#0B3C5D')
        ax1.set_ylabel('Precipitación acumulada (mm)', fontsize=9.5)
        ax1.set_xticks(range(1, 13))
        ax1.set_xticklabels(meses_lbl, fontsize=8.5)
        ax1.grid(True, linestyle=':', alpha=0.5)
        ax1.legend(loc='upper left', fontsize=8, frameon=True)
        ax2.axhspan(-3.5, -1.5, color='#E34A33', alpha=0.14, label='Sequía Severa/Extrema (<= -1,5)')
        ax2.axhspan(-1.5, -1.0, color='#F39C12', alpha=0.16, label='Sequía Moderada (-1,0 a -1,5)')
        ax2.axhline(0, color='#27AE60', lw=1.0, ls='--')
        ax2.axhline(-1.0, color='#E67E22', lw=1.0, ls=':')
        ax2.axhline(-1.5, color='#E34A33', lw=1.0, ls=':')
        ax2.set_title(f'Trayectoria Mensual SPI-12 ({st.session_state.zona_sel})', fontsize=10.5, fontweight='bold', color='#0B3C5D')
        ax2.set_ylabel('Índice SPI-12 (OMM)', fontsize=9.5)
        ax2.set_xticks(range(1, 13))
        ax2.set_xticklabels(meses_lbl, fontsize=8.5)
        ax2.set_ylim(-3.0, 2.5)
        ax2.grid(True, linestyle=':', alpha=0.5)
        ax2.legend(loc='lower left', fontsize=7.8, frameon=True)
        plt.tight_layout()
        buf_cmp = io.BytesIO()
        fig_cmp.savefig(buf_cmp, format='png', dpi=300, bbox_inches='tight')
        plt.close(fig_cmp)
        st.image(buf_cmp.getvalue(), use_container_width=True)
        st.download_button('⬇️ Descargar Comparativa de Sequías (PNG 300 DPI)', buf_cmp.getvalue(), file_name=f'Comparador_Sequias_{ah_act}.png', mime='image/png', key='dl_comp_seq')
        filas_cmp = []
        acum_act_corte = float(df_act_c[df_act_c[cmh_c] == mes_corte][ca_c].iloc[0]) if not df_act_c[df_act_c[cmh_c] == mes_corte].empty else None
        for yh in [ah_act] + list(sel_hist):
            df_y = df_cmp[df_cmp[cah_c] == yh].sort_values(cmh_c)
            if df_y.empty:
                continue
            r_corte = df_y[df_y[cmh_c] == mes_corte]
            ac_corte = float(r_corte[ca_c].iloc[0]) if not r_corte.empty else None
            spi_corte = float(r_corte[cspi_c].iloc[0]) if (cspi_c and not r_corte.empty and pd.notna(r_corte[cspi_c].iloc[0])) else None
            tot_sep = float(df_y[ca_c].iloc[-1]) if int(df_y[cmh_c].max()) == 12 else None
            spi_min = float(df_y[cspi_c].min()) if (cspi_c and df_y[cspi_c].notna().any()) else None
            dif_mm = (acum_act_corte - ac_corte) if (acum_act_corte is not None and ac_corte is not None and yh != ah_act) else 0.0
            dif_pct = ((dif_mm / ac_corte) * 100.0) if (ac_corte and ac_corte > 0 and yh != ah_act) else 0.0
            filas_cmp.append({
                'Campaña': ('▶ ' + fmt_camp(yh)) if yh == ah_act else fmt_camp(yh),
                f'Acum. a {meses_lbl[mes_corte-1]} (mm)': round(ac_corte, 1) if ac_corte is not None else None,
                'Dif. Campaña Actual (mm)': '-' if yh == ah_act else f'{dif_mm:+.1f} mm ({dif_pct:+.1f}%)',
                f'SPI-12 ({meses_lbl[mes_corte-1]})': round(spi_corte, 2) if spi_corte is not None else None,
                'Cierre Total Sep (mm)': round(tot_sep, 1) if tot_sep is not None else 'En curso',
                'SPI-12 Mín. Campaña': round(spi_min, 2) if spi_min is not None else None
            })
        if filas_cmp:
            st.markdown(f'**Tabla Comparativa al corte de {meses_lbl[mes_corte-1]} (Mes Hidrológico {mes_corte})**')
            st.dataframe(pd.DataFrame(filas_cmp), hide_index=True, use_container_width=True)

    with tabs[6]:
        st.subheader('📰 Boletín Hidrológico Mensual Automático (Word y PDF)')
        from modulos.generador_boletin import preparar_datos_boletin, generar_boletin_docx, generar_boletin_pdf
        datos_bol = preparar_datos_boletin(st.session_state.ruta_excel_grande, anio_sel, st.session_state.zona_sel)
        st.info(f'Ámbito: **{datos_bol["ambito"]}** | Mes de referencia: **{datos_bol["mes_nombre"]}** | Campaña: **{datos_bol["camp_txt"]}**')
        st.markdown('**Revisa o edita el texto de diagnóstico antes de generar los documentos:**')
        txt_edit = st.text_area('Diagnóstico Hidrológico Ejecutivo (editable):', value='\n\n'.join(datos_bol['parrafos']), height=210, key='txt_bol_edit')
        parrafos_fin = [p.strip() for p in txt_edit.split('\n\n') if p.strip()]
        st.image(datos_bol['img_bytes'], caption='Lámina ejecutiva a 300 DPI incluida en el boletín', use_container_width=True)
        c_b1, c_b2 = st.columns(2)
        docx_bytes = generar_boletin_docx(datos_bol, parrafos_fin)
        pdf_bytes = generar_boletin_pdf(datos_bol, parrafos_fin)
        nom_base = f'Boletin_Pluvio_{datos_bol["prefijo"]}_{re.sub(r"[a-zA-Z0-9_-]", "_", datos_bol["ambito"])[:25]}'
        c_b1.download_button('📄 Descargar Boletín Word (.docx)', docx_bytes, file_name=f'{nom_base}.docx', mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document', use_container_width=True)
        c_b2.download_button('📕 Descargar Boletín PDF (.pdf)', pdf_bytes, file_name=f'{nom_base}.pdf', mime='application/pdf', use_container_width=True)

    st.divider()
    if st.session_state.modulo_activo:
        tit_a, nb_a = st.session_state.modulo_activo
        if st.session_state.get('ultimo_anio') != anio_sel:
            st.session_state.ultimo_anio = anio_sel
            with st.spinner(f'Actualizando {tit_a} para {anio_sel}...'):
                imgs, logs, _, _ = ejecutar_notebook(
                    nb_a,
                    ruta_excel_grande=st.session_state.ruta_excel_grande,
                    anio_objetivo=anio_sel
                )
                st.session_state.cache_graficas[tit_a] = imgs
                st.session_state.ultimo_log = logs

        st.subheader(f'Resultado: {tit_a}')
        for idx_i, ib in enumerate(
            st.session_state.cache_graficas.get(tit_a, [])
        ):
            st.image(ib, use_container_width=True)
            np_clean = re.sub(r'[^a-zA-Z0-9_-]', '_', tit_a)
            st.download_button(
                f'⬇️ Descargar Gráfica {idx_i + 1} (PNG 300 DPI)',
                ib,
                file_name=f'{np_clean}_{idx_i + 1}.png',
                mime='image/png',
                key=f'd_{tit_a}_{idx_i}'
            )
        if st.session_state.ultimo_log.strip():
            with st.expander('📄 Ver salida de consola del cuaderno'):
                st.text(st.session_state.ultimo_log)