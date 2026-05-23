import os
import pandas as pd


def cargar_datos(ruta_actual, ruta_proveedor):
    """Carga los archivos Excel en DataFrames de Pandas."""
    if not os.path.exists(ruta_actual) or not os.path.exists(ruta_proveedor):
        raise FileNotFoundError(
            "Asegurate de que ambos archivos Excel existan en la ruta."
        )

    df_actual = pd.read_excel(ruta_actual)
    df_proveedor = pd.read_excel(ruta_proveedor)
    return df_actual, df_proveedor


def procesar_actualizacion(df_actual, df_proveedor):
    """Cruza los datos, calcula aumentos y actualiza precios."""

    # 1. Cruzamos los datos usando la columna común 'Codigo' (un 'Left Join' en SQL)
    # Esto mantiene todo lo del stock actual y le pega el precio nuevo del proveedor
    df_merge = pd.merge(df_actual, df_proveedor, on="Codigo", how="left")

    # 2. Si el proveedor no tiene el producto, mantenemos el precio viejo
    df_merge["Precio_Nuevo"] = df_merge["Precio_Nuevo"].fillna(
        df_merge["Precio_Viejo"]
    )

    # 3. Calculamos el porcentaje de aumento para que el cliente vea el impacto
    # Manejamos el caso de división por cero por si un precio viejo era 0
    df_merge["Porcentaje_Aumento"] = (
        (df_merge["Precio_Nuevo"] - df_merge["Precio_Viejo"])
        / df_merge["Precio_Viejo"]
    ) * 100
    df_merge["Porcentaje_Aumento"] = (
        df_merge["Porcentaje_Aumento"].fillna(0).round(2)
    )

    return df_merge


def exportar_reporte_formateado(df_final, ruta_salida):
    """Exporta el resultado a un Excel con formato profesional utilizando XlsxWriter."""

    # Creamos un escritor de Excel con el motor xlsxwriter
    with pd.ExcelWriter(ruta_salida, engine="xlsxwriter") as writer:
        df_final.to_excel(writer, sheet_name="Reporte Precios", index=False)

        # Accedemos a los objetos de xlsxwriter para darle estilo
        workbook = writer.book
        worksheet = writer.sheets["Reporte Precios"]

        # Definimos formatos
        formato_moneda = workbook.add_format({"num_format": "$#,##0.00"})
        formato_porcentaje = workbook.add_format({"num_format": "0.00'%'"})
        formato_alerta = workbook.add_format(
            {"bg_color": "#FFC7CE", "font_color": "#9C0006"}
        )  # Rojo suave

        # Aplicamos formatos a las columnas específicas (las columnas en Excel son Base 0)
        # Asumiendo las columnas: Codigo(0), Producto(1), Stock(2), Precio_Viejo(3), Precio_Nuevo(4), Porcentaje_Aumento(5)
        worksheet.set_column("D:E", 15, formato_moneda)
        worksheet.set_column("F:F", 20, formato_porcentaje)

        # Ajustar automáticamente el ancho de todas las columnas para que se lea bien
        for i, col in enumerate(df_final.columns):
            max_len = max(df_final[col].astype(str).map(len).max(), len(col)) + 3
            worksheet.set_column(i, i, max_len)

        # Regla de formato condicional: Si el aumento es mayor al 15%, pintar la celda de rojo
        num_filas = len(df_final)
        worksheet.conditional_format(
            1,
            5,
            num_filas,
            5,
            {
                "type": "cell",
                "criteria": ">",
                "value": 15,
                "format": formato_alerta,
            },
        )


if __name__ == "__main__":
    # Nombres de los archivos simulados
    archivo_actual = "stock_actual.xlsx"
    archivo_proveedor = "lista_proveedor.xlsx"
    archivo_salida = "reporte_actualizado.xlsx"

    print("🚀 Iniciando proceso de automatización...")

    try:
        # Nota: Para probarlo, necesitamos que crees estos dos archivos primero en la misma carpeta
        actual, prov = cargar_datos(archivo_actual, archivo_proveedor)
        resultado = procesar_actualizacion(actual, prov)
        exportar_reporte_formateado(resultado, archivo_salida)

        print(f"✨ ¡Éxito! Reporte generado y formateado en: '{archivo_salida}'")

    except FileNotFoundError as e:
        print(f"❌ Error: {e}")
    except Exception as e:
        print(f"❌ Ocurrió un error inesperado: {e}")