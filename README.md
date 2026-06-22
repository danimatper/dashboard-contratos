# Dashboard de contratos

Herramienta en Python que convierte el Excel de contratos de una empresa en un panel HTML interactivo, con filtros, búsqueda y exportación a CSV. Se ejecuta con doble clic y abre el panel en el navegador, sin necesidad de conocimientos técnicos.

> Herramienta interna desarrollada para una empresa real y en uso. Se publica solo el código; el Excel de contratos, la caché y el panel generado contienen datos reales y no se incluyen.

## El problema

Es una empresa tradicional que trabaja con Excel y, por ahora, no quiere migrar a una base de datos: así es como gestionan su información y prefieren mantener ese flujo. El inconveniente era el volumen: muchas pestañas, con muchísimas líneas cada una. Responder a preguntas del día a día como "¿cuánto stock de cereal nos queda?" o "¿cuántos contratos activos hay?" obligaba a filtrar y revisar a mano durante un buen rato.

## La idea

En lugar de cambiarles la forma de trabajar, la herramienta se adapta a ella. La empresa sigue actualizando su Excel como siempre, y el script simplemente lo lee y lo presenta de forma dinámica: tarjetas de resumen, filtros y búsqueda para sacar esa información en segundos.

El detalle clave es cómo distingue los contratos activos: en su Excel, los contratos activos se marcan en **verde** y los cerrados en **gris**. El script detecta el color de las celdas y se queda con los verdes, replicando exactamente el criterio que ya usa la empresa, sin pedirles ningún campo nuevo ni cambio de plantilla.

## Qué hace

- `generar_dashboard.py`: lee todas las pestañas del Excel, identifica los contratos activos por su color, y genera un panel HTML (`DASHBOARD_CONTRATOS.html`) con:
  - Tarjetas de resumen (por ejemplo, pendiente por producto).
  - Filtros por proveedor, estado y fecha, y búsqueda.
  - Exportación de lo filtrado a CSV.
  - Una caché para no reprocesar el Excel entero si no ha cambiado.
- `generar_pendientes.py`: genera un Excel (`RESUMEN_PENDIENTES.xlsx`) con los contratos que tienen mercancía pendiente de retirar, con formato listo para imprimir o compartir.

## Uso

1. Instala la dependencia:

   ```
   pip install -r requirements.txt
   ```

2. Coloca el script en la misma carpeta que el Excel de contratos y ejecútalo (en Windows, doble clic en `GENERAR_DASHBOARD.bat`, que comprueba Python, instala `openpyxl` si falta y lanza el generador).

3. Se abre el panel en el navegador.

## Stack

- Python
- openpyxl (lectura del Excel, incluido el color de las celdas)
- HTML, CSS y JavaScript generados desde el propio script (panel autocontenido, sin dependencias externas)
