import numpy as np
import pandas as pd

print("📦 Generando archivos de prueba masivos...")

# Configuramos una semilla para que los datos aleatorios sean repetibles
np.random.seed(42)
num_productos = 500

# 1. Crear códigos de producto únicos (ej: PROD001, PROD002...)
codigos = [f"PROD{str(i).zfill(3)}" for i in range(1, num_productos + 1)]

# 2. Generar datos para el Stock Actual
productos = [f"Repuesto Mecánico Tipo {i}" for i in range(1, num_productos + 1)]
stock = np.random.randint(0, 100, size=num_productos)
precios_viejos = np.random.uniform(1000, 50000, size=num_productos).round(2)

df_stock = pd.DataFrame(
    {
        "Codigo": codigos,
        "Producto": productos,
        "Stock": stock,
        "Precio_Viejo": precios_viejos,
    }
)
df_stock.to_excel("stock_actual.xlsx", index=False)

# 3. Generar datos para la Lista del Proveedor (con aumentos aleatorios)
# Simulamos que algunos precios suben entre un 0% y un 30%
porcentajes_aumento = np.random.uniform(1.0, 1.3, size=num_productos)
precios_nuevos = (precios_viejos * porcentajes_aumento).round(2)

df_proveedor = pd.DataFrame({"Codigo": codigos, "Precio_Nuevo": precios_nuevos})
df_proveedor.to_excel("lista_proveedor.xlsx", index=False)

print(
    "✨ ¡Listo! Se crearon 'stock_actual.xlsx' y 'lista_proveedor.xlsx' con 500 registros."
)