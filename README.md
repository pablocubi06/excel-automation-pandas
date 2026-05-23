# 🚀 Automatizador de Conciliación de Stock y Precios (Python & Pandas)

Este proyecto resuelve un problema crítico y cotidiano para comercios y distribuidoras: la actualización masiva de precios cuando un proveedor envía una nueva lista de costos, cruzándola automáticamente con el inventario actual de la empresa.

## 💡 El Problema Real
Las PyMEs suelen perder horas cruzando filas a mano en Excel para detectar qué productos aumentaron, cuáles se mantuvieron y calcular el impacto en sus márgenes, con un alto riesgo de cometer errores humanos.

## 🛠️ La Solución Automatizada
Este script en Python procesa y unifica los datos en segundos:
- **Fusión de Datos Eficiente:** Utiliza `Pandas` para realizar un join indexado por código de producto, manejando el volumen de datos de forma óptima.
- **Lógica de Negocio Inteligente:** Calcula automáticamente el porcentaje exacto de aumento y previene errores de datos nulos o divisiones por cero.
- **Reporte Profesional Automatizado:** Exporta un archivo `.xlsx` final formateado mediante `XlsxWriter`, aplicando anchos de columna dinámicos, formatos de moneda y **formato condicional** para resaltar en rojo suave los productos con aumentos superiores al 15%.

## 📦 Requisitos e Instalación
El proyecto cuenta con un entorno virtual aislado para asegurar la compatibilidad:

```bash
pip install pandas openpyxl xlsxwriter

🚀 Cómo Probarlo
Ejecuta python generar_datos_prueba.py para simular bases de datos de 500 productos en tiempo real.

Ejecuta python automatizador_precios.py para correr el motor de análisis y conciliación.

Abre reporte_actualizado.xlsx para ver los resultados formateados listos para la toma de decisiones.