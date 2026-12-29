from io import BytesIO
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Comparador de Precios - Escandallo", layout="wide")
st.title("Buscador y Comparativa por Categoría (precios.xlsx)")

uploaded = st.file_uploader("Subí precios.xlsx", type=["xlsx"])
if not uploaded:
    st.info("Subí tu archivo precios.xlsx para empezar.")
    st.stop()

excel = pd.ExcelFile(uploaded, engine="openpyxl")
sheet = st.selectbox("Hoja", excel.sheet_names)
raw = pd.read_excel(excel, sheet_name=sheet, engine="openpyxl")

if raw.empty:
    st.warning("La hoja seleccionada está vacía.")
    st.stop()

# Limpiar columnas totalmente vacías
unnamed_empty = [c for c in raw.columns if str(
    c).startswith("Unnamed:") and raw[c].isna().all()]
df = raw.drop(columns=unnamed_empty).copy()

# Agrupar bloques de producto (cada producto empieza en una fila con 'Producto' no nulo)
df["bloque_id"] = df["Producto"].notna().cumsum()
df["Producto_limpio"] = df["Producto"].ffill()


def inferir_categoria(nombre: str) -> str:
    n = str(nombre).lower()
    if "libreta" in n:
        return "Libretas"
    if "agenda" in n:
        return "Agendas"
    if "sticker" in n:
        return "Stickers"
    if "foto" in n or "polaroid" in n:
        return "Fotos"
    if "tarjeta" in n:
        return "Tarjetas"
    if "caja" in n:
        return "Cajas"
    if "cuaderno" in n:
        return "Cuadernos"
    if "iman" in n:
        return "Imanes"
    if "hoja" in n:
        return "Hojas"
    return "Otros"


# Armar tabla resumen por producto (tomando la primera fila de cada bloque)
resumen_cols = [
    c for c in ["bloque_id", "Producto_limpio", "Total de insumos", "Precio Venta", "Precio acordado"]
    if c in df.columns
]
productos_df = df.groupby("bloque_id", as_index=False).first()[
    resumen_cols].copy()
productos_df["Categoria"] = productos_df["Producto_limpio"].apply(
    inferir_categoria)

for col in ["Total de insumos", "Precio Venta"]:
    if col in productos_df.columns:
        productos_df[col] = pd.to_numeric(productos_df[col], errors="coerce")

# Filtros y buscador
c1, c2 = st.columns([2, 2])
buscar = c1.text_input("Buscar producto o insumo")
cats = sorted(productos_df["Categoria"].unique().tolist())
cats_sel = c2.multiselect("Filtrar categorías", options=cats, default=cats)

prod_filtrado = productos_df[productos_df["Categoria"].isin(cats_sel)].copy()

if buscar.strip():
    term = buscar.strip().lower()
    bloques_match = set(
        df[
            df.apply(lambda r: term in " ".join(r.astype(str)).lower(), axis=1)
        ]["bloque_id"].unique()
    )
    prod_filtrado = prod_filtrado[prod_filtrado["bloque_id"].isin(
        bloques_match)]

# Tabla comparativa entre categorías
st.subheader("Comparativa por categoría")
if not prod_filtrado.empty:
    comp = (
        prod_filtrado.groupby("Categoria", as_index=False)
        .agg(
            productos=("bloque_id", "count"),
            insumos_prom=("Total de insumos", "mean"),
            venta_min=("Precio Venta", "min"),
            venta_prom=("Precio Venta", "mean"),
            venta_max=("Precio Venta", "max"),
        )
    )
    for col in ["insumos_prom", "venta_min", "venta_prom", "venta_max"]:
        comp[col] = comp[col].round(2)
    st.dataframe(comp.sort_values("venta_prom", ascending=False),
                 use_container_width=True, hide_index=True)

# Productos filtrados (editable)
st.subheader(f"Productos ({len(prod_filtrado)})")
edited_prod = st.data_editor(
    prod_filtrado,
    num_rows="dynamic",
    use_container_width=True,
    hide_index=True,
)

# Detalle de insumos de un producto
if not prod_filtrado.empty:
    st.subheader("Detalle de insumos del producto")
    opciones = dict(
        zip(prod_filtrado["Producto_limpio"], prod_filtrado["bloque_id"]))
    prod_sel = st.selectbox("Elegí un producto", list(opciones.keys()))
    detalle = df[df["bloque_id"] == opciones[prod_sel]].drop(
        columns=["bloque_id", "Producto_limpio"])
    st.dataframe(detalle, use_container_width=True, hide_index=True)

# Descarga a Excel
buffer = BytesIO()
with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
    edited_prod.drop(columns=["bloque_id"], errors="ignore").to_excel(
        writer, index=False, sheet_name="Resumen_Filtrado"
    )
    if not prod_filtrado.empty:
        comp.to_excel(writer, index=False, sheet_name="Comparativa_Categorias")
buffer.seek(0)

st.download_button(
    label="Descargar Excel filtrado",
    data=buffer,
    file_name="precios_filtrado.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)
