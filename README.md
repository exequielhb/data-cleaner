# 🧹 Limpiador de Excel

App en **Streamlit** (y herramienta de consola) que limpia planillas desordenadas de ventas, clientes y
productos: fechas en distintos formatos, números guardados como texto, categorías inconsistentes,
duplicados, typos, filas basura, etc.

## Estructura

```
limpiador_excel/
├── app.py                 # Interfaz Streamlit
├── limpiar_excel.py       # Motor de limpieza (también funciona por consola)
├── requirements.txt
├── ejemplos/
│   └── ventas_clientes_sucio.xlsx   # Archivo de práctica (ventas, clientes y productos)
└── .streamlit/config.toml # Tema y tamaño máximo de subida
```

## Instalación y uso

```bash
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt

streamlit run app.py
```

Se abre en <http://localhost:8501>. Subí un `.xlsx` (o usá el botón **Usar archivo de ejemplo**) y vas a ver:

| Pestaña | Qué muestra |
|---|---|
| 📊 Resumen | Filas leídas/finales/descartadas, alertas y gráficos de las correcciones más frecuentes |
| 🔍 Antes y después | Comparación lado a lado de cada hoja |
| ⚠️ Para revisar | Filas dudosas, filtrables por tipo de alerta, descargables en CSV |
| 📋 Reporte | Lista completa de cada acción aplicada y su cantidad |

El botón **Descargar Excel limpio** entrega un libro con una hoja `_limpio` por cada hoja original
más una hoja `Reporte`.

### Uso por consola (sin interfaz)

```bash
python limpiar_excel.py ejemplos/ventas_clientes_sucio.xlsx -o salida.xlsx
```

### Uso como librería

```python
import limpiar_excel as le

limpios, crudos, rep = le.limpiar_libro("mi_archivo.xlsx")
limpios["Ventas"].head()                     # DataFrame limpio
le.escribir_excel(limpios, rep, "salida.xlsx")
```

## Qué limpia

- **Estructura:** detecta el encabezado; quita títulos, filas vacías, subtotales, totales y encabezados repetidos.
- **Fechas:** `15/03/2024`, `2024-03-15`, `15-03-24`, `15 de marzo de 2024`, fechas reales. Se asume **día/mes/año**.
- **Números:** `$4.200`, `4200,00`, `$12,345.67`, `5 u.`, `10%`.
- **Texto:** ciudades, provincias, categorías, medios de pago, estados, tipo de cliente y vendedores
  unificados; typos corregidos por similitud.
- **Contacto:** emails validados y teléfonos normalizados.
- **Duplicados:** exactos eliminados; clientes con el mismo ID fusionados (queda la fila más completa).
- **Cruce entre hojas:** clientes por nombre → ID, clientes inexistentes, precios vacíos completados con el
  catálogo, descuentos inferidos desde el total y totales recalculados.

Lo dudoso **no se borra**: queda marcado en la columna `revisar` (por ejemplo `cantidad_atipica`,
`cliente_inexistente`, `id_venta_repetido`, `email_invalido`). Los totales corregidos conservan el valor
original en `total_original`.

## Cómo adaptarlo a tus datos

Todo lo específico del negocio está al inicio de `limpiar_excel.py`, en **CONFIGURACIÓN**:
`CIUDADES`, `PROVINCIAS`, `CATEGORIAS`, umbrales y tolerancias. Las hojas se reconocen por nombre
(deben contener "venta", "client" o "product"); cualquier otra recibe una limpieza genérica que detecta
columnas de fecha y de números.

Para agregar una regla nueva, escribí una función `valor -> valor_limpio` y aplicala con:

```python
aplicar(df, "columna", mi_funcion, rep, hoja, "descripción de lo que hace")
```

Así queda registrada automáticamente en el reporte.

## Publicar en Streamlit Community Cloud

1. Subí esta carpeta a un repositorio de GitHub.
2. Entrá a <https://share.streamlit.io>, elegí **New app** y seleccioná el repositorio.
3. Archivo principal: `app.py`. Streamlit instala las dependencias de `requirements.txt`.

> ⚠️ Si tus planillas tienen datos reales de clientes, no uses una app pública: subí el proyecto como
> app privada o ejecutalo solo en tu equipo.

## Límites conocidos

- Las reglas de normalización de texto (ciudades, medios de pago, estados) están pensadas para el ejemplo;
  para otros rubros hay que ajustar la configuración.
- Los datos dudosos se marcan, no se adivinan: la revisión final es manual.
- Tamaño máximo de subida: 50 MB (editable en `.streamlit/config.toml`).
