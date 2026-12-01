#!/usr/bin/env python3
"""
limpiar_excel.py - Limpia planillas de ventas / clientes / productos desordenadas.

Uso:
    python limpiar_excel.py ventas_clientes_sucio.xlsx
    python limpiar_excel.py entrada.xlsx -o salida.xlsx

Requisitos:  pip install pandas openpyxl

Qué hace (resumen):
  - Detecta la fila de encabezados (ignora títulos y notas arriba).
  - Elimina filas vacías, subtotales, totales y encabezados repetidos.
  - Normaliza nombres de columnas (snake_case, sin tildes).
  - Convierte fechas de varios formatos y números guardados como texto.
  - Unifica categorías, ciudades, provincias, medios de pago, estados, etc.
  - Valida emails y normaliza teléfonos.
  - Elimina duplicados exactos y marca IDs repetidos.
  - Cruza Ventas con Clientes y Productos (IDs, nombres, precios de catálogo).
  - Recalcula totales y marca todo lo dudoso en una columna "revisar".
  - Genera un Excel limpio + una hoja "Reporte" con cada cambio realizado.

Las hojas se reconocen por su nombre: que contenga "venta", "client" o "product".
Cualquier otra hoja recibe una limpieza genérica.
Los catálogos y umbrales de la sección CONFIGURACIÓN se pueden adaptar.
"""
import argparse
import datetime as dt
import difflib
import re
import unicodedata
from collections import Counter
from pathlib import Path

import numpy as np
import pandas as pd

# ============================================================================
# CONFIGURACIÓN (adaptá esto a tu negocio)
# ============================================================================
NULOS = {"", "s/d", "sd", "n/a", "na", "null", "none", "nan", "-", "--", "x", "?", "sin dato"}

CIUDADES = {  # ciudad canónica -> provincia
    "Resistencia": "Chaco",
    "Presidencia Roque Sáenz Peña": "Chaco",
    "Villa Ángela": "Chaco",
    "Charata": "Chaco",
    "Corrientes": "Corrientes",
    "Formosa": "Formosa",
}
PROVINCIAS = ["Chaco", "Corrientes", "Formosa"]
CATEGORIAS = ["Almacén", "Bebidas", "Limpieza", "Higiene", "Snacks"]

UMBRAL_CANTIDAD = 50      # cantidades mayores se marcan como atípicas
TOL_TOTAL = 0.01          # tolerancia (1%) entre total informado y cantidad*precio
FUZZY_CIUDAD = 0.80       # similitud mínima para corregir typos
FUZZY_PRODUCTO = 0.85

MESES = {"enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6, "julio": 7,
         "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10, "noviembre": 11, "diciembre": 12}

# nombre normalizado de columna -> nombre final
RENOMBRAR = {
    "cod_cliente": "id_cliente", "cliente": "id_cliente", "nombre_y_apellido": "nombre",
    "e_mail": "email", "mail": "email", "precio_unit": "precio_unitario", "desc": "descuento",
    "medio_de_pago": "medio_pago", "cod": "id_producto", "descripcion": "producto",
    "activo": "activo", "tipo": "tipo_cliente",
}


# ============================================================================
# UTILIDADES
# ============================================================================
class Reporte:
    def __init__(self):
        self.acciones = []   # (hoja, accion, cantidad)
        self.resumen = []    # dicts por hoja

    def add(self, hoja, accion, n):
        if n:
            self.acciones.append((hoja, accion, int(n)))


def quitar_tildes(s):
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def norm_key(s):
    """Clave de comparación: minúsculas, sin tildes ni signos, espacios simples."""
    s = quitar_tildes(str(s).lower())
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9]+", " ", s)).strip()


def norm_col(s):
    return re.sub(r"\s+", "_", norm_key(s)).strip("_")


def _isna(v):
    try:
        return bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def _cmp(v):
    if _isna(v):
        return None
    if isinstance(v, (dt.datetime, dt.date, pd.Timestamp)):
        return pd.Timestamp(v).date().isoformat()
    if isinstance(v, (bool, int, float, np.number)):
        return float(v)
    return str(v)


def clean_text(v):
    if _isna(v):
        return np.nan
    if not isinstance(v, str):
        return v
    s = re.sub(r"\s+", " ", v).strip()
    return np.nan if s.lower() in NULOS else s


def smart_title(s):
    if _isna(s):
        return s
    chicas = {"de", "del", "la", "las", "los", "y", "e"}
    pal = str(s).lower().split(" ")
    return " ".join(p if (i and p in chicas) else p.capitalize() for i, p in enumerate(pal))


def match_canon(valor, canon, cutoff):
    """Devuelve el valor canónico más parecido (o None)."""
    claves = {norm_key(c): c for c in canon}
    k = norm_key(valor)
    if k in claves:
        return claves[k]
    m = difflib.get_close_matches(k, list(claves), n=1, cutoff=cutoff)
    return claves[m[0]] if m else None


def parse_fecha(v):
    if _isna(v):
        return pd.NaT
    if isinstance(v, (dt.datetime, dt.date, pd.Timestamp)):
        return pd.Timestamp(v).normalize()
    s = str(v).strip().lower()
    y = mth = d = None
    if m := re.fullmatch(r"(\d{1,2}) de ([a-záéíóú]+) de (\d{4})", s):
        d, mth, y = int(m[1]), MESES.get(quitar_tildes(m[2])), int(m[3])
    elif m := re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})(?:[ t].*)?", s):
        y, mth, d = int(m[1]), int(m[2]), int(m[3])
    elif m := re.fullmatch(r"(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})", s):  # dd/mm/aaaa (día primero)
        d, mth, y = int(m[1]), int(m[2]), int(m[3])
        y = y + 2000 if y < 100 else y
    if None in (y, mth, d):
        return pd.NaT
    try:
        return pd.Timestamp(dt.date(y, mth, d))
    except ValueError:
        return pd.NaT


def parse_num(v):
    """Convierte '$4.200', '4200,00', '$12,345.67', '5 u.' a float."""
    if _isna(v) or isinstance(v, bool):
        return np.nan
    if isinstance(v, (int, float, np.number)):
        return float(v)
    s = re.sub(r"[^\d,.\-]", "", str(v))
    if s in ("", "-", ".", ","):
        return np.nan
    if "," in s and "." in s:                      # el último separador es el decimal
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:                                 # solo coma -> decimal (formato AR)
        s = s.replace(",", ".")
    elif "." in s and re.fullmatch(r"-?\d{1,3}(\.\d{3})+", s):   # 4.200 -> miles
        s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return np.nan


def parse_pct(v):
    """'10%', 0.1, 10 -> 0.10"""
    if _isna(v):
        return np.nan
    x = parse_num(v)
    if _isna(x):
        return np.nan
    return x / 100 if (isinstance(v, str) and "%" in v) or x > 1 else x


def parse_bool(v):
    if _isna(v):
        return np.nan
    k = norm_key(v)
    if k in {"si", "true", "1", "s", "yes"} or v is True:
        return True
    if k in {"no", "false", "0", "n"} or v is False:
        return False
    return np.nan


def clean_tel(v):
    if _isna(v):
        return np.nan
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    d = re.sub(r"\D", "", str(v))
    if not d:
        return np.nan
    if d.startswith("549"):
        d = d[3:]
    elif d.startswith("54"):
        d = d[2:]
    d = d.lstrip("0")
    if len(d) == 11 and d[3:5] == "15":           # (0364) 15-xxxxxx
        d = d[:3] + d[5:]
    return f"{d[:4]}-{d[4:]}" if len(d) == 10 else d


def clean_email(v):
    if _isna(v):
        return np.nan
    s = str(v).strip().lower()
    return s if re.fullmatch(r"[\w.+\-]+@[\w\-]+(\.[\w\-]+)+", s) else np.nan


def categoria(v):
    if _isna(v):
        return v
    k = norm_key(v)
    for c in CATEGORIAS:
        if k.startswith(norm_key(c)[:4]):
            return c
    return smart_title(v)


def medio_pago(v):
    if _isna(v):
        return v
    k = norm_key(v).replace(" ", "")
    if "efectivo" in k or k == "cash":
        return "Efectivo"
    if "debito" in k:
        return "Tarjeta Débito"
    if "credito" in k:
        return "Tarjeta Crédito"
    if "transf" in k:
        return "Transferencia"
    if "mercado" in k or k == "mp":
        return "Mercado Pago"
    return smart_title(v)


def estado(v):
    if _isna(v):
        return v
    k = norm_key(v)
    if k.startswith("pag") or k == "ok":
        return "Pagado"
    if k.startswith("pend"):
        return "Pendiente"
    if k.startswith("anul"):
        return "Anulado"
    return smart_title(v)


def tipo_cliente(v):
    if _isna(v):
        return v
    k = norm_key(v)
    return "Minorista" if k.startswith("min") else "Mayorista" if k.startswith("may") else smart_title(v)


def ciudad(v):
    if _isna(v):
        return v
    k = norm_key(v)
    if "saenz" in k:
        return "Presidencia Roque Sáenz Peña"
    return match_canon(v, CIUDADES, FUZZY_CIUDAD) or smart_title(v)


def provincia(v):
    if _isna(v):
        return v
    k = norm_key(v)
    if k.startswith("cha"):
        return "Chaco"
    if k.startswith("cor") or k == "ctes":
        return "Corrientes"
    if k.startswith("for") or k == "fsa":
        return "Formosa"
    return match_canon(v, PROVINCIAS, 0.8) or smart_title(v)


def aplicar(df, col, func, rep, hoja, desc):
    """Aplica func a una columna y cuenta cuántos valores cambiaron."""
    if col not in df:
        return
    antes = df[col]
    despues = antes.map(func)
    n = sum(_cmp(a) != _cmp(b) for a, b in zip(antes, despues) if not _isna(a))
    rep.add(hoja, f"{col}: {desc}", n)
    df[col] = despues


def marcar(df, mask, texto, rep, hoja):
    mask = pd.Series(mask, index=df.index).fillna(False).astype(bool)
    df.loc[mask, "revisar"] = df.loc[mask, "revisar"].map(lambda x: f"{x}; {texto}" if x else texto)
    rep.add(hoja, f"MARCADAS para revisar -> {texto}", mask.sum())


# ============================================================================
# LECTURA Y ESTRUCTURA
# ============================================================================
def leer_hoja(xls, nombre, rep):
    raw = pd.read_excel(xls, sheet_name=nombre, header=None, dtype=object)
    raw = raw.dropna(how="all").dropna(how="all", axis=1).reset_index(drop=True)
    if raw.empty:
        return pd.DataFrame()
    ncols = raw.notna().sum(axis=1)
    hdr = 0
    for i in range(min(15, len(raw))):
        fila = raw.iloc[i].dropna()
        if ncols.iloc[i] >= 0.6 * ncols.max() and all(isinstance(v, str) for v in fila):
            hdr = i
            break
    rep.add(nombre, "filas de título/notas sobre el encabezado ignoradas", hdr)

    cols, vistos = [], Counter()
    for j, v in enumerate(raw.iloc[hdr]):
        c = norm_col(v) if not _isna(v) else f"col_{j + 1}"
        vistos[c] += 1
        cols.append(c if vistos[c] == 1 else f"{c}_{vistos[c]}")
    df = raw.iloc[hdr + 1:].copy()
    df.columns = cols
    return df.reset_index(drop=True)


def quitar_relleno(df, rep, hoja):
    n0 = len(df)
    df = df.dropna(how="all")
    primera = df.iloc[:, 0].astype(str).str.lower()
    subtotal = primera.str.startswith("---") | primera.str.contains("subtotal")
    rep.add(hoja, "filas de subtotal eliminadas", subtotal.sum())
    df = df[~subtotal]

    encabezados = set(df.columns)

    def es_header(fila):
        vals = [norm_col(v) for v in fila.dropna() if isinstance(v, str)]
        return len(vals) >= 2 and sum(v in encabezados for v in vals) >= max(2, 0.5 * fila.notna().sum())

    rep_hdr = df.apply(es_header, axis=1)
    rep.add(hoja, "encabezados repetidos eliminados", rep_hdr.sum())
    df = df[~rep_hdr]

    pocos = df.notna().sum(axis=1) < 3
    rep.add(hoja, "filas casi vacías / totales sueltos eliminadas", pocos.sum())
    df = df[~pocos]
    return df.reset_index(drop=True), n0


def preparar(df, rep, hoja):
    df, n0 = quitar_relleno(df, rep, hoja)
    df = df.rename(columns={c: RENOMBRAR.get(c, c) for c in df.columns})
    for c in df.columns:
        aplicar(df, c, clean_text, rep, hoja, "espacios sobrantes / vacíos falsos (s/d, N/A...) normalizados")
    df["revisar"] = ""
    return df, n0


def deduplicar(df, rep, hoja, subset=None, detalle="duplicados exactos eliminados"):
    n = len(df)
    df = df.drop_duplicates(subset=subset).reset_index(drop=True)
    rep.add(hoja, detalle, n - len(df))
    return df


# ============================================================================
# HOJAS ESPECÍFICAS
# ============================================================================
def limpiar_clientes(df, rep, hoja):
    df, n0 = preparar(df, rep, hoja)

    def id_c(v):
        if _isna(v):
            return v
        m = re.fullmatch(r"[cC]?\s*-?\s*0*(\d+)(?:\.0)?", str(v).strip())
        return f"C-{int(m[1]):04d}" if m else str(v).upper()

    aplicar(df, "id_cliente", id_c, rep, hoja, "ID unificado a formato C-0001")
    aplicar(df, "nombre", smart_title, rep, hoja, "nombres a formato Título")
    aplicar(df, "ciudad", ciudad, rep, hoja, "ciudades unificadas / typos corregidos")
    aplicar(df, "provincia", provincia, rep, hoja, "provincias unificadas")
    # la provincia se deriva de la ciudad cuando se la reconoce
    if {"ciudad", "provincia"} <= set(df.columns):
        derivada = df["ciudad"].map(CIUDADES)
        cambia = derivada.notna() & (derivada != df["provincia"])
        rep.add(hoja, "provincia: corregida según la ciudad", cambia.sum())
        df.loc[derivada.notna(), "provincia"] = derivada[derivada.notna()]
    antes = df["email"].copy() if "email" in df else None
    aplicar(df, "email", clean_email, rep, hoja, "emails en minúscula")
    if antes is not None:
        marcar(df, antes.notna() & df["email"].isna(), "email_invalido", rep, hoja)
        df.loc[antes.notna() & df["email"].isna(), "email_original"] = antes
    antes_t = df["telefono"].copy() if "telefono" in df else None
    aplicar(df, "telefono", clean_tel, rep, hoja, "teléfonos a formato 0000-000000")
    if antes_t is not None:
        dudoso = df["telefono"].notna() & ~df["telefono"].astype(str).str.fullmatch(r"\d{4}-\d{6}")
        marcar(df, dudoso, "telefono_formato_dudoso", rep, hoja)
    aplicar(df, "fecha_alta", parse_fecha, rep, hoja, "fechas convertidas a fecha real")
    if "fecha_alta" in df:
        df["fecha_alta"] = pd.to_datetime(df["fecha_alta"])
    aplicar(df, "tipo_cliente", tipo_cliente, rep, hoja, "tipo unificado (Minorista/Mayorista)")

    df = deduplicar(df, rep, hoja)
    # mismo ID repetido con datos distintos: conservar la fila más completa
    df["_completos"] = df.drop(columns="revisar").notna().sum(axis=1)
    n = len(df)
    df = (df.sort_values("_completos", ascending=False, kind="stable")
            .drop_duplicates(subset="id_cliente", keep="first")
            .drop(columns="_completos").sort_values("id_cliente").reset_index(drop=True))
    rep.add(hoja, "casi-duplicados (mismo ID) fusionados, se conserva la fila más completa", n - len(df))
    return df, n0


def limpiar_productos(df, rep, hoja, display):
    df, n0 = preparar(df, rep, hoja)
    aplicar(df, "id_producto", lambda v: v if _isna(v) else str(v).upper(), rep, hoja, "IDs en mayúscula")
    aplicar(df, "producto", lambda v: v if _isna(v) else display.get(norm_key(v), smart_title(v)),
            rep, hoja, "nombres con mayúsculas/minúsculas unificadas")
    aplicar(df, "categoria", categoria, rep, hoja, "categorías unificadas")
    aplicar(df, "precio_lista", parse_num, rep, hoja, "precios convertidos a número")
    marcar(df, df["precio_lista"].isna(), "precio_lista_vacio", rep, hoja)
    aplicar(df, "activo", parse_bool, rep, hoja, "Sí/No/1/0 convertido a verdadero/falso")
    df = deduplicar(df, rep, hoja)
    return df, n0


def limpiar_ventas(df, rep, hoja, clientes, productos, display,
                   umbral_cantidad=None, tol_total=None, fuzzy_producto=None):
    umbral_cantidad = UMBRAL_CANTIDAD if umbral_cantidad is None else umbral_cantidad
    tol_total = TOL_TOTAL if tol_total is None else tol_total
    fuzzy_producto = FUZZY_PRODUCTO if fuzzy_producto is None else fuzzy_producto
    df, n0 = preparar(df, rep, hoja)

    # --- fechas
    aplicar(df, "fecha", parse_fecha, rep, hoja, "fechas convertidas a fecha real")
    orig_fecha = df["fecha"].copy()
    df["fecha"] = pd.to_datetime(df["fecha"])
    marcar(df, df["fecha"].isna(), "fecha_vacia_o_invalida", rep, hoja)

    # --- clientes (ID o nombre -> ID)
    nombre_a_id = {}
    if clientes is not None and "nombre" in clientes:
        tmp = clientes.dropna(subset=["nombre", "id_cliente"]).assign(k=lambda d: d["nombre"].map(norm_key))
        for k, g in tmp.groupby("k"):
            if g["id_cliente"].nunique() == 1:
                nombre_a_id[k] = g["id_cliente"].iloc[0]
    ids_validos = set(clientes["id_cliente"]) if clientes is not None else set()
    n_nombre = [0]

    def resolver(v):
        if _isna(v):
            return v
        s = str(v).strip()
        if m := re.fullmatch(r"[cC]?\s*-?\s*0*(\d+)", s):
            return f"C-{int(m[1]):04d}"
        n_nombre[0] += 1
        return nombre_a_id.get(norm_key(s), np.nan)

    antes = df["id_cliente"].copy()
    aplicar(df, "id_cliente", resolver, rep, hoja, "ID unificado (C-0001); nombres convertidos a ID")
    marcar(df, antes.notna() & df["id_cliente"].isna(), "cliente_no_resuelto(nombre desconocido/ambiguo)", rep, hoja)
    marcar(df, df["id_cliente"].isna() & antes.isna(), "cliente_vacio", rep, hoja)
    if ids_validos:
        marcar(df, df["id_cliente"].notna() & ~df["id_cliente"].isin(ids_validos), "cliente_inexistente", rep, hoja)

    # --- productos
    claves_cat = list(productos["producto"].dropna()) if productos is not None else []

    def resolver_prod(v):
        if _isna(v):
            return v
        k = norm_key(v)
        if k in display and display[k] in claves_cat:
            return display[k]
        m = match_canon(v, claves_cat, fuzzy_producto) if claves_cat else None
        return m or display.get(k, smart_title(v))

    aplicar(df, "producto", resolver_prod, rep, hoja, "nombres unificados / typos corregidos según catálogo")
    marcar(df, df["producto"].notna() & ~df["producto"].isin(claves_cat), "producto_fuera_de_catalogo", rep, hoja)
    marcar(df, df["producto"].isna(), "producto_vacio", rep, hoja)

    # --- cantidad / precio / descuento
    aplicar(df, "cantidad", parse_num, rep, hoja, "cantidades convertidas a número")
    marcar(df, df["cantidad"].isna(), "cantidad_vacia", rep, hoja)
    marcar(df, df["cantidad"] <= 0, "cantidad_negativa_o_cero", rep, hoja)
    marcar(df, df["cantidad"] > umbral_cantidad, f"cantidad_atipica(>{umbral_cantidad})", rep, hoja)

    aplicar(df, "precio_unitario", parse_num, rep, hoja, "precios convertidos a número")
    precio_cat = (productos.set_index("producto")["precio_lista"].to_dict() if productos is not None else {})
    faltan = (df["precio_unitario"].isna() | (df["precio_unitario"] <= 0)) & df["producto"].map(precio_cat).notna()
    df.loc[faltan, "precio_unitario"] = df.loc[faltan, "producto"].map(precio_cat)
    marcar(df, faltan, "precio_imputado_desde_catalogo", rep, hoja)
    marcar(df, df["precio_unitario"].isna() | (df["precio_unitario"] <= 0), "precio_vacio", rep, hoja)

    aplicar(df, "descuento", parse_pct, rep, hoja, "descuentos unificados a fracción (10% = 0.10)")
    # --- total (se recalcula cuando los datos base son confiables)
    aplicar(df, "total", parse_num, rep, hoja, "totales convertidos a número ('ERROR' -> vacío)")

    # descuento vacío: se infiere desde el total si coincide con un descuento habitual; si no, se asume 0
    base = df["cantidad"] * df["precio_unitario"]
    implicito = (1 - df["total"] / base).where((base > 0) & df["total"].notna())
    habituales = np.array([0.0, 0.05, 0.10, 0.15, 0.20, 0.25, 0.30])
    cercano = implicito.map(lambda x: habituales[np.abs(habituales - x).argmin()] if pd.notna(x) else np.nan)
    inferible = df["descuento"].isna() & cercano.notna() & ((implicito - cercano).abs() < 0.005)
    df.loc[inferible, "descuento"] = cercano[inferible]
    rep.add(hoja, "descuento vacío -> inferido desde el total", inferible.sum())
    rep.add(hoja, "descuento vacío -> se asume 0", df["descuento"].isna().sum())
    df["descuento"] = df["descuento"].fillna(0.0)
    calc = (df["cantidad"] * df["precio_unitario"] * (1 - df["descuento"])).round(2)
    confiable = (df["cantidad"] > 0) & (df["cantidad"] <= umbral_cantidad) & (df["precio_unitario"] > 0)
    vacio = df["total"].isna() & confiable
    incons = (df["total"].notna() & confiable & ((df["total"] - calc).abs() > tol_total * calc.abs()))
    df.loc[vacio | incons, "total_original"] = df.loc[vacio | incons, "total"]
    df.loc[vacio | incons, "total"] = calc
    marcar(df, vacio, "total_recalculado(estaba vacio)", rep, hoja)
    marcar(df, incons, "total_corregido(no coincidia con cant*precio*(1-desc))", rep, hoja)
    dudoso = df["total"].isna() | (~confiable & df["total"].notna())
    marcar(df, dudoso, "total_no_verificable", rep, hoja)

    # --- categóricas
    if "vendedor" in df:
        df["vendedor"] = normalizar_vendedores(df["vendedor"], rep, hoja)
    aplicar(df, "medio_pago", medio_pago, rep, hoja, "medios de pago unificados")
    marcar(df, df["medio_pago"].isna(), "medio_pago_vacio", rep, hoja)
    aplicar(df, "estado", estado, rep, hoja, "estados unificados")
    if "observaciones" in df:
        obs = df["observaciones"].fillna("").map(norm_key)
        marcar(df, obs.str.contains("revisar|no usar"), "observaciones_piden_revision", rep, hoja)

    # --- duplicados
    df = deduplicar(df, rep, hoja)
    rep_id = df["id_venta"].notna() & df["id_venta"].duplicated(keep=False)
    marcar(df, rep_id, "id_venta_repetido(filas distintas)", rep, hoja)
    df = df.sort_values(["fecha", "id_venta"], na_position="last").reset_index(drop=True)
    if "cantidad" in df:
        df["cantidad"] = df["cantidad"].round().astype("Int64")
    return df, n0


def normalizar_vendedores(serie, rep, hoja):
    """Canónicos = nombres completos más frecuentes; los demás se asignan por similitud o nombre de pila."""
    limpio = serie.map(lambda v: v if _isna(v) else re.sub(r"\s+", " ", str(v)).strip())
    completos = Counter(norm_key(v) for v in limpio.dropna() if len(norm_key(v).split()) >= 2)
    canon = {}
    for k, _ in completos.most_common():
        canon.setdefault(k, smart_title(k))
    # reponer tildes: elegir variante original con más tildes entre las que comparten clave
    for v in limpio.dropna():
        k = norm_key(v)
        if k in canon and len(v) and v != v.upper() and v != v.lower():
            if sum(c != quitar_tildes(c) for c in v) >= sum(c != quitar_tildes(c) for c in canon[k]) and v.istitle():
                canon[k] = v

    def resolver(v):
        if _isna(v):
            return v
        k = norm_key(v)
        if k in canon:
            return canon[k]
        cands = [c for kk, c in canon.items() if kk.split()[0] == k.split()[0]]
        if len(cands) == 1:
            return cands[0]
        m = difflib.get_close_matches(k, list(canon), n=1, cutoff=0.8)
        return canon[m[0]] if m else smart_title(v)

    nueva = limpio.map(resolver)
    rep.add(hoja, "vendedor: nombres unificados", sum(_cmp(a) != _cmp(b) for a, b in zip(serie, nueva) if not _isna(a)))
    return nueva


def limpiar_generica(df, rep, hoja):
    df, n0 = preparar(df, rep, hoja)
    for c in [c for c in df.columns if c != "revisar" and (pd.api.types.is_object_dtype(df[c])
                                                     or pd.api.types.is_string_dtype(df[c]))]:
        serie = df[c].dropna()
        if serie.empty:
            continue
        if sum(not _isna(parse_fecha(v)) for v in serie) >= 0.8 * len(serie):
            aplicar(df, c, parse_fecha, rep, hoja, "convertida a fecha")
            df[c] = pd.to_datetime(df[c])
        elif sum(not _isna(parse_num(v)) for v in serie) >= 0.8 * len(serie):
            aplicar(df, c, parse_num, rep, hoja, "convertida a número")
    df = deduplicar(df, rep, hoja)
    return df, n0


# ============================================================================
# ORQUESTACIÓN Y SALIDA
# ============================================================================
def construir_nombres_canonicos(crudos):
    """Para cada nombre de producto elige la variante 'bien escrita' más frecuente (no TODO MAYÚS ni todo minús)."""
    votos = {}
    for df in crudos:
        if df is not None and "producto" in df:
            for v in df["producto"].dropna():
                s = re.sub(r"\s+", " ", str(v)).strip()
                if s != s.upper() and s != s.lower():
                    votos.setdefault(norm_key(s), Counter())[s] += 1
    return {k: c.most_common(1)[0][0] for k, c in votos.items()}


def tipo_hoja(nombre):
    k = norm_key(nombre)
    return "ventas" if "venta" in k else "clientes" if "client" in k else "productos" if "product" in k else "otra"


def formatear(writer, nombre, df):
    from openpyxl.styles import Alignment, Font, PatternFill
    ws = writer.sheets[nombre]
    ws.freeze_panes = "A2"
    for j, col in enumerate(df.columns, 1):
        c = ws.cell(row=1, column=j)
        c.font = Font(name="Arial", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(horizontal="center")
        ancho = max([len(str(col))] + [len(str(v)) for v in df[col].head(200).dropna()]) + 2
        ws.column_dimensions[ws.cell(row=1, column=j).column_letter].width = min(max(ancho, 10), 60)
        fmt = ("DD/MM/YYYY" if "fecha" in col else "0%" if col == "descuento"
               else "#,##0.00" if col.startswith(("precio", "total")) else None)
        for r in range(2, len(df) + 2):
            cell = ws.cell(row=r, column=j)
            cell.font = Font(name="Arial", size=10)
            if fmt:
                cell.number_format = fmt
            if col == "revisar" and cell.value:
                cell.fill = PatternFill("solid", fgColor="FFF2CC")
    ws.auto_filter.ref = ws.dimensions


def limpiar_libro(origen, umbral_cantidad=None, tol_total=None, fuzzy_producto=None):
    """
    Limpia todas las hojas de un libro Excel.
    `origen` puede ser una ruta, un archivo subido (BytesIO / UploadedFile de Streamlit) o un pd.ExcelFile.
    Devuelve (limpios, crudos, rep): dicts {hoja: DataFrame} con el resultado y el 'antes', y el Reporte.
    """
    rep = Reporte()
    xls = origen if isinstance(origen, pd.ExcelFile) else pd.ExcelFile(origen)
    crudos = {n: leer_hoja(xls, n, rep) for n in xls.sheet_names}
    tipos = {n: tipo_hoja(n) for n in crudos}

    # nombres canónicos de producto a partir de todo lo que haya
    tmp = [df.rename(columns={"descripcion": "producto"}) for n, df in crudos.items()
           if tipos[n] in ("ventas", "productos")]
    display = construir_nombres_canonicos(tmp)

    limpios, n0s = {}, {}
    orden = sorted(crudos, key=lambda n: {"clientes": 0, "productos": 1, "ventas": 2, "otra": 3}[tipos[n]])
    clientes = productos = None
    for n in orden:
        t = tipos[n]
        if crudos[n].empty:
            continue
        if t == "clientes":
            limpios[n], n0s[n] = limpiar_clientes(crudos[n], rep, n)
            clientes = limpios[n]
        elif t == "productos":
            limpios[n], n0s[n] = limpiar_productos(crudos[n], rep, n, display)
            productos = limpios[n]
        elif t == "ventas":
            limpios[n], n0s[n] = limpiar_ventas(crudos[n], rep, n, clientes, productos, display,
                                                umbral_cantidad, tol_total, fuzzy_producto)
        else:
            limpios[n], n0s[n] = limpiar_generica(crudos[n], rep, n)

    # conservar el orden original de las hojas
    limpios = {n: limpios[n] for n in crudos if n in limpios}
    for n, df in limpios.items():
        rep.resumen.append({"Hoja": n, "Filas leídas": n0s[n], "Filas finales": len(df),
                            "Filas con alerta (revisar)": int((df["revisar"] != "").sum())})
    return limpios, crudos, rep


def escribir_excel(limpios, rep, destino):
    """Escribe el libro limpio. `destino` puede ser una ruta o un BytesIO."""
    nombres = {n: (n.strip().replace(" ", "_") + "_limpio")[:31] for n in limpios}
    with pd.ExcelWriter(destino, engine="openpyxl") as w:
        for n, df in limpios.items():
            out = df.astype(object).where(df.notna(), None)
            out.to_excel(w, sheet_name=nombres[n], index=False)
            formatear(w, nombres[n], out)
        pd.DataFrame(rep.resumen).to_excel(w, sheet_name="Reporte", index=False, startrow=0)
        acc = pd.DataFrame(rep.acciones, columns=["Hoja", "Acción", "Cantidad"])
        acc.to_excel(w, sheet_name="Reporte", index=False, startrow=len(rep.resumen) + 3)
        formatear_reporte(w, len(rep.resumen), len(acc))


def limpiar_archivo(entrada, salida=None):
    """Atajo para uso por consola: lee un .xlsx y escribe <nombre>_limpio.xlsx."""
    entrada = Path(entrada)
    salida = Path(salida) if salida else entrada.with_name(entrada.stem.replace("_sucio", "") + "_limpio.xlsx")
    limpios, _, rep = limpiar_libro(entrada)
    escribir_excel(limpios, rep, salida)
    return salida, rep


def formatear_reporte(w, n_res, n_acc):
    from openpyxl.styles import Font, PatternFill
    ws = w.sheets["Reporte"]
    for fila in (1, n_res + 4):
        for c in ws[fila]:
            if c.value:
                c.font = Font(name="Arial", bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="1F4E78")
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 80
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 26


def main():
    ap = argparse.ArgumentParser(description="Limpia un Excel de ventas/clientes/productos desordenado.")
    ap.add_argument("entrada", help="archivo .xlsx a limpiar")
    ap.add_argument("-o", "--salida", help="archivo .xlsx de salida (por defecto <nombre>_limpio.xlsx)")
    args = ap.parse_args()
    salida, rep = limpiar_archivo(args.entrada, args.salida)
    print(f"\nArchivo limpio: {salida}\n")
    for r in rep.resumen:
        print(f"  {r['Hoja']:<18} leídas={r['Filas leídas']:<5} finales={r['Filas finales']:<5} con alerta={r['Filas con alerta (revisar)']}")
    print("\nPrincipales acciones:")
    for hoja, accion, n in sorted(rep.acciones, key=lambda x: -x[2])[:15]:
        print(f"  [{hoja}] {accion}: {n}")


if __name__ == "__main__":
    main()
