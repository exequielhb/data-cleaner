"""
Limpiador de Excel - app Streamlit.

Ejecutar:  streamlit run app.py
"""
import io
import re
import traceback
from collections import Counter
from pathlib import Path

import pandas as pd
import streamlit as st

import limpiar_excel as le

AQUI = Path(__file__).parent
EJEMPLO = AQUI / "ejemplos" / "ventas_clientes_sucio.xlsx"

st.set_page_config(page_title="Limpiador de Excel", page_icon="🧹", layout="wide")


# ----------------------------------------------------------------------------
# Procesamiento (cacheado: si el archivo y la configuración no cambian, no se recalcula)
# ----------------------------------------------------------------------------
@st.cache_data(show_spinner="Limpiando datos…")
def procesar(datos: bytes, umbral: int, tol: float, fuzzy: float) -> dict:
    limpios, crudos, rep = le.limpiar_libro(io.BytesIO(datos), umbral, tol, fuzzy)
    buf = io.BytesIO()
    le.escribir_excel(limpios, rep, buf)
    return {
        "limpios": limpios,
        "crudos": crudos,
        "acciones": rep.acciones,
        "resumen": rep.resumen,
        "excel": buf.getvalue(),
    }


def flags_de(texto: str) -> list[str]:
    """'cantidad_atipica(>50); precio_vacio' -> ['cantidad_atipica', 'precio_vacio']"""
    return [f.split("(")[0].strip() for f in texto.split(";") if f.strip()]


def config_columnas(df: pd.DataFrame) -> dict:
    cfg = {}
    for c in df.columns:
        if "fecha" in c:
            cfg[c] = st.column_config.DateColumn(c, format="DD/MM/YYYY")
        elif c == "descuento":
            cfg[c] = st.column_config.NumberColumn(c, format="percent")
        elif c.startswith(("precio", "total")):
            cfg[c] = st.column_config.NumberColumn(c, format="%.2f")
    return cfg


def vista_cruda(df: pd.DataFrame) -> pd.DataFrame:
    """El 'antes' se muestra como texto para ver los datos tal cual venían."""
    return df.astype(str).replace({"nan": "", "None": "", "NaT": ""})


# ----------------------------------------------------------------------------
# Barra lateral
# ----------------------------------------------------------------------------
with st.sidebar:
    st.header("1. Cargá tu archivo")
    subido = st.file_uploader("Excel (.xlsx)", type=["xlsx"], help="Podés subir un libro con varias hojas.")
    if st.button("Usar archivo de ejemplo", width="stretch", disabled=not EJEMPLO.exists()):
        st.session_state["ejemplo"] = True
    if subido is not None:
        st.session_state["ejemplo"] = False

    st.header("2. Ajustes")
    with st.expander("Parámetros de limpieza"):
        umbral = st.number_input("Cantidad atípica a partir de", 1, 10_000, le.UMBRAL_CANTIDAD,
                                 help="Las cantidades mayores se marcan para revisión.")
        tol = st.slider("Tolerancia del total (%)", 0.0, 10.0, le.TOL_TOTAL * 100, 0.5,
                        help="Diferencia permitida entre el total informado y cantidad × precio × (1 − descuento).") / 100
        fuzzy = st.slider("Similitud para corregir productos", 0.5, 1.0, le.FUZZY_PRODUCTO, 0.05,
                          help="Más alto = más estricto al corregir errores de tipeo en nombres de producto.")

# ----------------------------------------------------------------------------
# Origen de los datos
# ----------------------------------------------------------------------------
datos, nombre = None, None
if subido is not None:
    datos, nombre = subido.getvalue(), subido.name
elif st.session_state.get("ejemplo") and EJEMPLO.exists():
    datos, nombre = EJEMPLO.read_bytes(), EJEMPLO.name

st.title("🧹 Limpiador de Excel")

if datos is None:
    st.write("Subí una planilla de ventas, clientes o productos desordenada y obtené una versión limpia, "
             "con un reporte de todo lo que se corrigió y una lista de filas para revisar.")
    c1, c2, c3 = st.columns(3)
    c1.markdown("**Estructura**\n\n- Detecta encabezados\n- Quita filas vacías, subtotales y totales\n- Normaliza nombres de columnas")
    c2.markdown("**Valores**\n\n- Fechas en 5 formatos\n- Números guardados como texto\n- Categorías, ciudades y typos\n- Emails y teléfonos")
    c3.markdown("**Consistencia**\n\n- Elimina duplicados\n- Cruza ventas con clientes y productos\n- Recalcula totales\n- Marca lo dudoso en `revisar`")
    st.info("Empezá desde la barra lateral: subí un `.xlsx` o probá con el archivo de ejemplo.")
    st.stop()

try:
    r = procesar(datos, int(umbral), float(tol), float(fuzzy))
except Exception:
    st.error("No pude procesar el archivo. Verificá que sea un .xlsx válido con datos en forma de tabla.")
    with st.expander("Detalle técnico"):
        st.code(traceback.format_exc())
    st.stop()

limpios, crudos = r["limpios"], r["crudos"]
resumen = pd.DataFrame(r["resumen"])
acciones = pd.DataFrame(r["acciones"], columns=["Hoja", "Acción", "Cantidad"])

cab, boton = st.columns([4, 1])
cab.caption(f"Archivo: **{nombre}**  ·  {len(limpios)} hoja(s) procesada(s)")
boton.download_button(
    "⬇️ Descargar Excel limpio", r["excel"],
    file_name=Path(nombre).stem.replace("_sucio", "") + "_limpio.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary", width="stretch",
)

tab_res, tab_dif, tab_rev, tab_rep = st.tabs(["📊 Resumen", "🔍 Antes y después", "⚠️ Para revisar", "📋 Reporte"])

# ---------------------------- Resumen --------------------------------------
with tab_res:
    leidas, finales = int(resumen["Filas leídas"].sum()), int(resumen["Filas finales"].sum())
    alertas = int(resumen["Filas con alerta (revisar)"].sum())
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Filas leídas", f"{leidas:,}")
    m2.metric("Filas finales", f"{finales:,}")
    m3.metric("Descartadas (basura/duplicados)", f"{leidas - finales:,}")
    m4.metric("Filas con alertas", f"{alertas:,}", help="Datos dudosos que conviene revisar a mano.")
    st.dataframe(resumen, hide_index=True, width="stretch")

    correcciones = acciones[~acciones["Acción"].str.startswith("MARCADAS")]
    marcadas = acciones[acciones["Acción"].str.startswith("MARCADAS")].copy()
    marcadas["Acción"] = marcadas["Acción"].str.replace("MARCADAS para revisar -> ", "", regex=False)

    def top(df, n=10):
        d = df.assign(Etiqueta="[" + df["Hoja"] + "] " + df["Acción"]).nlargest(n, "Cantidad")
        return d.set_index("Etiqueta")["Cantidad"]

    g1, g2 = st.columns(2)
    with g1:
        st.subheader("Correcciones más frecuentes")
        if correcciones.empty:
            st.write("Sin correcciones.")
        else:
            st.bar_chart(top(correcciones), horizontal=True)
    with g2:
        st.subheader("Alertas más frecuentes")
        if marcadas.empty:
            st.write("Sin alertas.")
        else:
            st.bar_chart(top(marcadas), horizontal=True)

# ---------------------------- Antes y después ------------------------------
with tab_dif:
    hoja = st.selectbox("Hoja", list(limpios), key="hoja_dif")
    filas = st.slider("Filas a mostrar", 10, 300, 50, 10)
    a, d = st.columns(2)
    with a:
        st.subheader("Antes")
        st.caption(f"{len(crudos[hoja])} filas (con títulos ya recortados)")
        st.dataframe(vista_cruda(crudos[hoja].head(filas)), width="stretch", height=520)
    with d:
        st.subheader("Después")
        st.caption(f"{len(limpios[hoja])} filas")
        st.dataframe(limpios[hoja].head(filas), width="stretch", height=520,
                     column_config=config_columnas(limpios[hoja]))

# ---------------------------- Para revisar ---------------------------------
with tab_rev:
    hojas_con_alerta = [n for n, df in limpios.items() if (df["revisar"] != "").any()]
    if not hojas_con_alerta:
        st.success("No hay filas para revisar. 🎉")
    else:
        hoja_r = st.selectbox("Hoja", hojas_con_alerta, key="hoja_rev")
        df = limpios[hoja_r]
        con_alerta = df[df["revisar"] != ""]
        conteo = Counter(f for t in con_alerta["revisar"] for f in flags_de(t))
        elegidas = st.multiselect(
            "Filtrar por tipo de alerta", sorted(conteo, key=conteo.get, reverse=True),
            format_func=lambda f: f"{f} ({conteo[f]})",
            help="Sin selección se muestran todas las filas con alerta.",
        )
        if elegidas:
            con_alerta = con_alerta[con_alerta["revisar"].map(lambda t: any(f in flags_de(t) for f in elegidas))]
        st.caption(f"{len(con_alerta)} fila(s)")
        orden = ["revisar"] + [c for c in con_alerta.columns if c != "revisar"]
        st.dataframe(con_alerta[orden], width="stretch", height=520,
                     column_config=config_columnas(con_alerta))
        st.download_button("⬇️ Descargar estas filas (CSV)",
                           con_alerta[orden].to_csv(index=False).encode("utf-8-sig"),
                           file_name=f"{hoja_r}_para_revisar.csv", mime="text/csv")

# ---------------------------- Reporte --------------------------------------
with tab_rep:
    filtro = st.multiselect("Hojas", list(limpios), default=list(limpios))
    ver = acciones[acciones["Hoja"].isin(filtro)].sort_values("Cantidad", ascending=False)
    st.dataframe(ver, hide_index=True, width="stretch", height=560)
