# -*- coding: utf-8 -*-
"""
==============================================================
  RESEGUIMIENTOS AMGEN — Página web
==============================================================
Permite subir BD pacientes, Interacciones y Aplicaciones, ejecuta la
consolidación + validación de seguimientos y descarga el Excel.

Ejecutar:  streamlit run app.py      (o ejecutar_web.bat)
"""

import sys
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st

sys.path.insert(0, str(Path(__file__).parent / "scripts"))
import asignacion as asg      # noqa: E402
import consolidar_data as cd  # noqa: E402
import validaciones as val    # noqa: E402

st.set_page_config(page_title="Reseguimientos Amgen", page_icon="🩺", layout="wide")

st.markdown("""
<style>
  .block-container { padding-top: 2rem; }
  div[data-testid="stMetricValue"] { font-size: 1.8rem; }
  .nota { color: #9aa7b8; font-size: .9rem; }
</style>
""", unsafe_allow_html=True)

MANUAL = Path(__file__).parent / "Manual_de_usuario_Reseguimientos.pdf"

COLOR_SEVERIDAD = {val.ALTA: "#f8cbad", val.MEDIA: "#ffe699", val.BAJA: "#ddebf7"}  # celdas
COLOR_GRAFICO   = {val.ALTA: "#d9603b", val.MEDIA: "#e3b23c", val.BAJA: "#6b9bd1"}  # barras

# Filas máximas por tabla en pantalla. Con archivos grandes las tablas completas pesan
# cientos de MB y la página deja de responder; el Excel y el CSV siempre van completos.
MAX_FILAS_PANTALLA = 20_000


def limitar_filas(df: pd.DataFrame) -> pd.DataFrame:
    if len(df) > MAX_FILAS_PANTALLA:
        st.caption(f"Se muestran las primeras {MAX_FILAS_PANTALLA:,} de {len(df):,} filas. "
                   "Usa los filtros o descarga el Excel para ver todo.".replace(",", "."))
        return df.head(MAX_FILAS_PANTALLA)
    return df

# ─────────────────────────────────────────────────────────────────────────────
#  PARÁMETROS (barra lateral)
# ─────────────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.header("Parámetros")

    alcance = st.radio(
        "Seguimientos a validar",
        ["Último seguimiento de cada paciente", "Todos los seguimientos del archivo"],
        help="El último seguimiento se compara contra la Razón del estado actual del paciente. "
             "Con 'Todos' se auditan además las notas anteriores (más hallazgos, tarda más).",
    )

    corte_auto = st.checkbox("Fecha de corte automática", value=True,
                             help="Usa la fecha de la última llamada que aparece en Interacciones.")
    fecha_corte = None if corte_auto else st.date_input("Fecha de corte", value=date.today(),
                                                        format="DD/MM/YYYY")

    st.subheader("Tolerancias (días)")
    tol_llamada = st.number_input("Llamada vs fecha programada", 0, 30, 3,
                                  help="Días de diferencia aceptados entre el próximo contacto "
                                       "programado y la llamada real.")
    tol_apl = st.number_input("Fecha de aplicación nota vs registro", 0, 15, 3,
                              help="Días de diferencia aceptados entre la fecha de aplicación "
                                   "escrita en la nota y la registrada en Aplicaciones.")
    ventana_apl = st.number_input("Ventana para aplicación sin fecha", 7, 120, 35,
                                  help="Si la nota confirma una aplicación sin fecha, se busca una "
                                       "aplicación registrada en estos días previos a la llamada.")

    st.subheader("Gestión de cita")
    estados_cita = st.multiselect(
        "Razones del estado que se consideran 'en gestión de cita'",
        options=sorted({*val.ESTADOS_GESTION_CITA_DEFECTO, "Pendiente definición de Conducta Médica",
                        "Decisión Médica - Exámenes", "Problemas administrativos (EPS)",
                        "Aprobación en estudio"}),
        default=list(val.ESTADOS_GESTION_CITA_DEFECTO),
    )

    st.divider()
    st.subheader("Ayuda")
    if MANUAL.exists():
        st.download_button("📘 Descargar manual de usuario", MANUAL.read_bytes(),
                           file_name=MANUAL.name, mime="application/pdf", width="stretch")

params = val.ParametrosValidacion(
    fecha_corte=pd.Timestamp(fecha_corte) if fecha_corte else None,
    tolerancia_llamada_dias=int(tol_llamada),
    tolerancia_aplicacion_dias=int(tol_apl),
    ventana_aplicacion_dias=int(ventana_apl),
    solo_ultimo_seguimiento=alcance.startswith("Último"),
    estados_gestion_cita=tuple(estados_cita),
)

# ─────────────────────────────────────────────────────────────────────────────
#  CARGA DE ARCHIVOS
# ─────────────────────────────────────────────────────────────────────────────
st.title("Reseguimientos Amgen")
st.markdown(
    '<p class="nota">Sube los reportes, valida la calidad de los seguimientos y descarga el '
    'consolidado con los hallazgos. Los archivos se procesan en memoria y no se guardan.</p>',
    unsafe_allow_html=True,
)

with st.expander("¿Qué se valida?", expanded=False):
    st.markdown("""
1. **Nota vs Razón del estado** — el estado escrito en la nota (campo *ESTADO DESPUÉS DE CONTACTO*
   o inicio del *DETALLE*) coincide con la *Razón del estado* del paciente; el campo y el detalle no
   se contradicen; una interacción exitosa no puede quedar como *No contactable*.
2. **Fecha de la llamada vs fecha programada** — la llamada se hizo en la *fecha de próximo
   contacto* que dejó la nota anterior (± tolerancia); la nota deja próximo contacto y no es anterior
   a la llamada; en pacientes activos el próximo contacto no está vencido a la fecha de corte.
3. **Aplicación registrada** — si la nota indica una fecha de última aplicación o confirma que se
   aplicó el medicamento, esa aplicación existe en *Aplicaciones* como aplicada.
4. **Información de cita** — si el paciente está en gestión de cita, la nota documenta la
   especialidad/médico y la fecha de la cita (o el motivo por el que aún no está agendada).
""")

# Debe coincidir con las reglas de scripts/validaciones.py
with st.expander("¿Cómo se asigna la severidad?", expanded=False):
    st.markdown("""
Cada tipo de error tiene una severidad fija:

- 🔴 **Alta** — el seguimiento está mal o falta un dato clave. Hay que corregirlo.
- 🟡 **Media** — la nota es confusa, contradictoria o incompleta.
- 🔵 **Baja** — la información está, pero en otro campo o incompleta. Solo hay que revisarla.

**1. Nota vs Razón del estado**

| Severidad | Cuándo |
|---|---|
| 🔴 Alta | El seguimiento no tiene nota |
| 🔴 Alta | La *Razón del estado* no coincide con el estado de la nota |
| 🟡 Media | La nota no registra un estado reconocible |
| 🟡 Media | El campo de estado y el detalle se contradicen |
| 🟡 Media | El paciente no tiene *Razón del estado* |
| 🟡 Media | Interacción exitosa con nota *No contactable*, o sin contacto con otro estado |
| 🔵 Baja | La nota registra una inactivación con otra razón (verificar la razón) |

**2. Fecha de la llamada vs fecha programada**

| Severidad | Cuándo |
|---|---|
| 🔴 Alta | Llamada **después** de la fecha programada (más allá de la tolerancia) |
| 🔴 Alta | La nota no registra *Fecha de próximo contacto* |
| 🔴 Alta | La *Fecha de próximo contacto* es anterior a la llamada |
| 🔴 Alta | Seguimiento vencido: paciente activo sin llamada después de la fecha programada |
| 🟡 Media | Llamada **antes** de la fecha programada |

**3. Aplicación registrada**

| Severidad | Cuándo |
|---|---|
| 🔴 Alta | La aplicación de la nota no está en *Aplicaciones* o figura como NO aplicada |
| 🔴 Alta | La *Fecha de última aplicación* es posterior a la llamada |
| 🔵 Baja | La aplicación sí está registrada, pero la nota no diligencia *Fecha de última aplicación* |

**4. Información de cita**

| Severidad | Cuándo |
|---|---|
| 🔴 Alta | Dice que la cita está agendada pero no da la fecha |
| 🔴 Alta | No documenta el estado de la cita (ni fecha ni motivo) |
| 🟡 Media | No indica la especialidad o el médico (o deja la plantilla *ESPECIALIDAD* sin llenar) |
| 🔵 Baja | Solo indica el mes de la cita, no el día |
| 🔵 Baja | La fecha está en el detalle pero no en *Fecha de control con especialista* |
| 🔵 Baja | La fecha de control ya pasó: validar el resultado de la cita |
""")

c1, c2, c3 = st.columns(3)
tipos = ["xlsx", "xls", "csv"]
with c1:
    f_pac = st.file_uploader("1 · BD pacientes", type=tipos)
with c2:
    f_int = st.file_uploader("2 · Interacciones", type=tipos)
with c3:
    f_apl = st.file_uploader("3 · Aplicaciones", type=tipos,
                             help="Opcional, pero sin este archivo no se ejecuta la validación 3 "
                                  "ni el cálculo de próxima aplicación.")

def refrescar_pantalla():
    """
    En la versión web (stlite, Python dentro del navegador) la pantalla no se
    actualiza mientras Python está ocupado. Esta pausa corta le cede el control
    al navegador para que se vea la barra de avance. Localmente no hace nada.
    """
    if sys.platform != "emscripten":
        return
    try:
        import asyncio
        from pyodide.ffi import can_run_sync, run_sync
        if can_run_sync():
            run_sync(asyncio.sleep(0.1))
    except Exception:  # noqa: BLE001 — si no se puede, solo no se ve el avance
        pass


def avance(barra, fraccion, mensaje):
    barra.progress(fraccion, text=mensaje)
    refrescar_pantalla()


listo = f_pac is not None and f_int is not None
if st.button("Procesar", type="primary", disabled=not listo, width="stretch"):
    barra = st.progress(0.0, text="Iniciando...")
    refrescar_pantalla()
    try:
        reporte = cd.generar_reporte(
            f_pac, f_int, f_apl, params,
            progreso=lambda f, m: avance(barra, min(f * 0.8, 0.8), m),
        )
        avance(barra, 0.85, "Generando Excel...")
        reporte["excel"] = cd.exportar_excel(reporte)
        barra.progress(1.0, text="Listo")
        st.session_state["reporte"] = reporte
        # Un análisis nuevo invalida el cruce anterior
        for clave in ("cruce", "excel_cruce"):
            st.session_state.pop(clave, None)
    except ValueError as e:
        barra.empty()
        st.error(f"No se pudo procesar: {e}. Revisa que subiste cada archivo en su casilla.")
        st.stop()
    except Exception as e:  # noqa: BLE001 — mostrar cualquier fallo al usuario
        barra.empty()
        st.exception(e)
        st.stop()
elif not listo:
    st.info("Sube al menos **BD pacientes** e **Interacciones** para comenzar.")

# ─────────────────────────────────────────────────────────────────────────────
#  RESULTADOS
# ─────────────────────────────────────────────────────────────────────────────
reporte = st.session_state.get("reporte")
if not reporte:
    st.stop()

t = reporte["totales"]
df_h = reporte["hallazgos"]

st.divider()
cab1, cab2 = st.columns([3, 1])
with cab1:
    st.subheader("Resultados")
    st.caption(f"Fecha de corte: {reporte['fecha_corte']:%d/%m/%Y} · "
               f"{t['seguimientos']:,} seguimientos leídos · {t['pacientes']:,} pacientes".replace(",", "."))
with cab2:
    st.download_button(
        "⬇ Descargar Excel", data=reporte["excel"],
        file_name=f"Reseguimientos_{reporte['fecha_corte']:%Y%m%d}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary", width="stretch",
    )

if not t["con_aplicaciones"]:
    st.warning("No se cargó Aplicaciones: la validación 3 no se ejecutó.")

m1, m2, m3, m4 = st.columns(4)
pct = t["casos_con_hallazgos"] / t["casos_validados"] * 100 if t["casos_validados"] else 0
m1.metric("Casos validados", f"{t['casos_validados']:,}".replace(",", "."))
m2.metric("Casos con hallazgos", f"{t['casos_con_hallazgos']:,}".replace(",", "."), f"{pct:.1f}%",
          delta_color="off")
m3.metric("Hallazgos", f"{t['hallazgos']:,}".replace(",", "."))
m4.metric("Severidad alta", f"{int((df_h['Severidad'] == val.ALTA).sum()):,}".replace(",", "."))

# key + on_change="rerun": la pestaña elegida se conserva al usar los filtros
tab_res, tab_hall, tab_pers, tab_cons = st.tabs(
    ["Resumen", "Hallazgos", "Por persona", "Consolidado"], key="pestana", on_change="rerun")

with tab_res:
    st.dataframe(reporte["resumen"], hide_index=True, width="stretch")
    if not df_h.empty:
        conteo = (df_h.groupby(["Validación", "Severidad"]).size().unstack(fill_value=0)
                       .reindex(columns=[val.ALTA, val.MEDIA, val.BAJA], fill_value=0))
        st.bar_chart(conteo, color=[COLOR_GRAFICO[s] for s in conteo.columns],
                     horizontal=True, height=260)
        st.markdown("**Hallazgos más frecuentes**")
        tipos_h = (df_h.assign(Tipo=df_h["Hallazgo"]
                               .str.replace(r"\d{1,2}/\d{2}/\d{4}", "dd/mm/aaaa", regex=True)
                               .str.replace(r"\d+ días", "N días", regex=True)
                               .str.replace(r"'[^']*'", "'…'", regex=True))
                       .groupby(["Validación", "Severidad", "Tipo"]).size()
                       .rename("Cantidad").reset_index()
                       .sort_values("Cantidad", ascending=False))
        st.dataframe(limitar_filas(tipos_h), hide_index=True, width="stretch")

with tab_hall:
    if df_h.empty:
        st.success("No se encontraron hallazgos.")
    else:
        f1, f2, f3, f4 = st.columns([2, 1, 2, 1])
        sel_val = f1.multiselect("Validación", val.VALIDACIONES, default=val.VALIDACIONES)
        sel_sev = f2.multiselect("Severidad", [val.ALTA, val.MEDIA, val.BAJA],
                                 default=[val.ALTA, val.MEDIA, val.BAJA])
        personas = sorted(df_h[val.COL_CREADO_POR].dropna().unique()) if val.COL_CREADO_POR in df_h else []
        sel_per = f3.multiselect("Registrado por", personas)
        buscar = f4.text_input("Buscar caso / texto")

        vista = df_h[df_h["Validación"].isin(sel_val) & df_h["Severidad"].isin(sel_sev)]
        if sel_per:
            vista = vista[vista[val.COL_CREADO_POR].isin(sel_per)]
        if buscar:
            patron = buscar.strip()
            vista = vista[vista[cd.COL_CASO].str.contains(patron, case=False, regex=False)
                          | vista["Hallazgo"].str.contains(patron, case=False, regex=False)
                          | vista["DETALLE"].fillna("").str.contains(patron, case=False, regex=False)]

        st.caption(f"{len(vista):,} hallazgos".replace(",", "."))
        en_pantalla = limitar_filas(vista)
        st.dataframe(
            en_pantalla.style.map(lambda s: f"background-color: {COLOR_SEVERIDAD.get(s, '')}; color: #1B2430",
                                  subset=["Severidad"]),
            hide_index=True, width="stretch", height=520,
            column_config={
                "Fecha llamada": st.column_config.DatetimeColumn(format="DD/MM/YYYY HH:mm"),
                "Hallazgo": st.column_config.TextColumn(width="large"),
                "DETALLE": st.column_config.TextColumn(width="large"),
            },
        )
        st.download_button("⬇ Descargar hallazgos filtrados (CSV)",
                           vista.to_csv(index=False).encode("utf-8-sig"),
                           file_name="hallazgos_filtrados.csv", mime="text/csv")

with tab_pers:
    por_persona = cd.hallazgos_por_persona(df_h)
    if por_persona.empty:
        st.info("Sin hallazgos para agrupar.")
    else:
        st.caption("Hallazgos por la persona que registró la nota (Interacción: Creado por).")
        st.dataframe(por_persona, hide_index=True, width="stretch", height=520)

with tab_cons:
    df_c = reporte["consolidado"]
    solo_err = st.checkbox("Mostrar solo pacientes con hallazgos")
    if solo_err:
        df_c = df_c[df_c[val.COL_N_HALLAZGOS].fillna(0) > 0]
    st.caption(f"{len(df_c):,} pacientes".replace(",", "."))
    st.dataframe(limitar_filas(df_c), hide_index=True, width="stretch", height=520)

# ─────────────────────────────────────────────────────────────────────────────
#  CRUCE CON LA BASE DE ASIGNACIÓN
# ─────────────────────────────────────────────────────────────────────────────
ARCHIVO_ASIGNACION = Path(__file__).parent / "data" / "asignacion.enc"


def fmt_num(n) -> str:
    return f"{int(n):,}".replace(",", ".")


st.divider()
st.subheader("Cruce con asignación")
st.markdown(
    '<p class="nota">Une el resultado anterior con la base de asignación de enfermeros por '
    'número de caso, para ver el informe por mes, programa y enfermero(a) asignado.</p>',
    unsafe_allow_html=True,
)

if not ARCHIVO_ASIGNACION.exists():
    st.info("La página todavía no tiene la base de asignación. Se carga con **actualizar_asignacion.bat**.")
    st.stop()

base_asig = st.session_state.get("asignacion")
with st.form("form_cruce", border=False):
    clave = None
    if base_asig is None:
        clave = st.text_input("Contraseña de la base de asignación", type="password",
                              help="La base está cifrada porque contiene números de caso. "
                                   "Se pide una sola vez por sesión.")
    cruzar = st.form_submit_button("🔗 Cruzar con asignación", type="primary", width="stretch")

if cruzar:
    with st.spinner("Cruzando con la base de asignación..."):
        try:
            if base_asig is None:
                base_asig = asg.descifrar(ARCHIVO_ASIGNACION.read_bytes(), clave or "")
                st.session_state["asignacion"] = base_asig
            st.session_state["cruce"] = asg.cruzar(reporte, base_asig)
            st.session_state.pop("excel_cruce", None)
        except ValueError as e:
            st.error(str(e))
            st.stop()
    st.rerun()  # oculta el campo de contraseña ya usado

cruce = st.session_state.get("cruce")
if not cruce:
    st.stop()

det_total = cruce["detalle"]
periodos = sorted(det_total[asg.COL_PERIODO].unique())
st.caption(f"Base de asignación: {fmt_num(len(det_total))} asignaciones · periodos "
           f"{periodos[0]} a {periodos[-1]}. El resultado de cada caso es el de su último "
           f"seguimiento (fecha de corte {reporte['fecha_corte']:%d/%m/%Y}).")

# Filtros: año → mes → programa → enfermero (cada uno limita las opciones del siguiente)
c1, c2, c3, c4 = st.columns([1, 2, 2, 2])
anos = sorted(det_total[asg.COL_ANO].unique(), reverse=True)
sel_ano = c1.selectbox("Año", anos, key="f_ano")
meses_ano = sorted(det_total.loc[det_total[asg.COL_ANO] == sel_ano, asg.COL_MES].unique())
sel_meses = c2.multiselect("Mes de asignación", meses_ano, default=[meses_ano[-1]],
                           format_func=asg.nombre_mes, key=f"f_meses_{sel_ano}", placeholder="Todos")
base_f = asg.filtrar({"d": det_total}, sel_ano, sel_meses)["d"]
sel_prog = c3.multiselect("Programa", sorted(base_f[asg.COL_PROGRAMA].dropna().unique()),
                          key="f_programas", placeholder="Todos")
base_f = asg.filtrar({"d": base_f}, programas=sel_prog)["d"]
sel_enf = c4.multiselect("Enfermero(a)", sorted(base_f[asg.COL_ENFERMERO].dropna().unique()),
                         key="f_enfermeros", placeholder="Todos")

vista_c = asg.filtrar(cruce, sel_ano, sel_meses, sel_prog, sel_enf)
det_c, hall_c = vista_c["detalle"], vista_c["hallazgos"]
informe = asg.por_enfermero(det_c, hall_c)

if det_c.empty:
    st.warning("No hay asignaciones con estos filtros.")
    st.stop()

resultado = det_c[asg.COL_RESULTADO]
validados = resultado.isin([asg.RES_SIN_HALL, asg.RES_CON_HALL]).sum()
con_hall = (resultado == asg.RES_CON_HALL).sum()
k1, k2, k3, k4, k5, k6 = st.columns(6)
k1.metric("Casos asignados", fmt_num(len(det_c)))
k2.metric("Casos validados", fmt_num(validados))
k3.metric("Con hallazgos", fmt_num(con_hall),
          f"{con_hall / validados * 100:.1f}%" if validados else None, delta_color="off")
k4.metric("Hallazgos", fmt_num(len(hall_c)))
k5.metric("Severidad alta", fmt_num((hall_c["Severidad"] == val.ALTA).sum()))
k6.metric("Sin seguimiento / no en BD",
          f"{fmt_num((resultado == asg.RES_SIN_SEG).sum())} / {fmt_num((resultado == asg.RES_NO_BD).sum())}")
if len(sel_meses) != 1:
    st.caption("Con varios meses, un caso cuenta una vez por cada mes en que estuvo asignado.")

COLOR_RESULTADO = {asg.RES_CON_HALL: "#f8cbad", asg.RES_SIN_SEG: "#ffe699",
                   asg.RES_NO_BD: "#d9d9d9", asg.RES_SIN_HALL: "#c6efce"}
t_enf, t_casos, t_hall = st.tabs(["Por enfermero", "Casos asignados", "Hallazgos"],
                                 key="pestana_cruce", on_change="rerun")
with t_enf:
    st.dataframe(informe, hide_index=True, width="stretch",
                 column_config={"% con hallazgos": st.column_config.NumberColumn(format="%.1f%%")})
with t_casos:
    ver_res = st.multiselect("Resultado", list(COLOR_RESULTADO), key="f_resultado", placeholder="Todos")
    det_v = det_c[det_c[asg.COL_RESULTADO].isin(ver_res)] if ver_res else det_c
    st.caption(f"{fmt_num(len(det_v))} casos")
    st.dataframe(
        limitar_filas(det_v).style.map(
            lambda s: f"background-color: {COLOR_RESULTADO.get(s, '')}; color: #1B2430",
            subset=[asg.COL_RESULTADO]),
        hide_index=True, width="stretch", height=520,
        column_config={"Fecha asignado": st.column_config.DateColumn(format="DD/MM/YYYY"),
                       "Último seguimiento": st.column_config.TextColumn()},
    )
with t_hall:
    if hall_c.empty:
        st.success("Los casos filtrados no tienen hallazgos.")
    else:
        st.caption(f"{fmt_num(len(hall_c))} hallazgos")
        st.dataframe(
            limitar_filas(hall_c).style.map(
                lambda s: f"background-color: {COLOR_SEVERIDAD.get(s, '')}; color: #1B2430",
                subset=["Severidad"]),
            hide_index=True, width="stretch", height=520,
            column_config={
                "Fecha llamada": st.column_config.DatetimeColumn(format="DD/MM/YYYY HH:mm"),
                "Hallazgo": st.column_config.TextColumn(width="large"),
                "DETALLE": st.column_config.TextColumn(width="large"),
            },
        )

# El Excel del cruce se genera a pedido (con los filtros actuales)
firma = (sel_ano, tuple(sel_meses), tuple(sel_prog), tuple(sel_enf))
excel_c = st.session_state.get("excel_cruce")
if excel_c is None or excel_c[0] != firma:
    if st.button("Preparar Excel del cruce (con los filtros actuales)", width="stretch"):
        with st.spinner("Generando Excel..."):
            st.session_state["excel_cruce"] = (firma, asg.exportar_excel(informe, det_c, hall_c))
        st.rerun()
else:
    st.download_button("⬇ Descargar Excel del cruce", data=excel_c[1],
                       file_name=asg.nombre_archivo_excel(sel_ano, sel_meses),
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       type="primary", width="stretch")
