# Horse_GL

Horse_GL es una aplicación web de Streamlit para consultar y visualizar flujos activos de transporte de Horse Global Logistics. Permite explorar los flujos por tipo y filtrarlos por país de origen (POL), país de destino (POD) y origen/proveedor. Muestra información logística, pero no datos de costes.

## Tipos de flujo y fuentes de datos

### Airfreight

- Carga los datos en vivo de la hoja `1_Consolidated_AIR` del archivo [Airfreights Rates Calculator v2 Tender 2026.xlsm](../AirCalc/Airfreights%20Rates%20Calculator%20v2%20Tender%202026.xlsm).
- Agrupa las filas para mostrar una entrada por ruta, sin duplicarlas por los niveles Economy, Normal y Express. Para el tiempo de tránsito utiliza Normal cuando está disponible y, en caso contrario, el menor tiempo registrado.
- Solo muestra rutas con `Lane Type` igual a `Main` y una línea por flujo (proveedor, país de origen, país de destino y planta), conservando la de menor tiempo de tránsito.
- Clasifica los flujos como Inbound, Emergency y Parts. Utiliza el país de destino para asignar la planta receptora cuando existe una correspondencia configurada.
- Consulta la hoja `AIRFREIGHTS Invoice flow` de [Flows Cartography.xlsx](Flows%20Cartography.xlsx) y muestra el enlace de cartografía asociado al eje país de origen > país de destino. Si hay varios enlaces para un eje, utiliza el proveedor/origen y la planta de destino para resolver la coincidencia. Si no puede determinar un enlace único, lo deja sin asignar e indica cuántos flujos no tienen un enlace inequívoco.

### Overseas

Carga los datos de la hoja `budget 2026-2027` de [Overseas.xlsx](Overseas.xlsx). Descarta las filas sin Flow, POL o POD y adapta algunos nombres de columnas al formato común de la aplicación.

### Inland

Todavía no está conectado a una base de datos y no devuelve registros. Los valores POL/POD para este tipo están previstos como `N/A`.

## Uso de la aplicación

1. Los flujos disponibles de Airfreight y Overseas se cargan juntos.
2. Elegir opcionalmente un país de origen y/o de destino. Los códigos de país de Airfreight se normalizan a nombres para que coincidan con los de Overseas; la opción `All` no limita ese filtro.
3. Consultar los flujos coincidentes, incluido el tiempo de tránsito en días cuando está disponible. La tabla se ordena por país de origen, país de destino y origen/proveedor. El encabezado indica el número de resultados.

## Caché y disponibilidad

Los datos de Airfreight y Overseas se almacenan en caché con Streamlit para evitar recargarlos en cada interacción. Si no se encuentra el archivo de datos de una fuente, esta devuelve una tabla vacía y la aplicación muestra un aviso indicando que no hay datos disponibles para el tipo seleccionado.

El código de la aplicación está en [Horse_GL.py](Horse_GL.py).
