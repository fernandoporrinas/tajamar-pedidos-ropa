# Pedidos de ropa - CD Tajamar (2026/27)

Generación de los dos Excel de pedido a proveedores a partir de la hoja `PEDIDOS ROPA`
de la escuela de baloncesto, repartiendo las prendas entre **John Smith** y **Joma**.

## Estructura

- `motor_pedidos_ropa/` - motor de negocio: lee el origen (Drive o Excel local), filtra por
  estado, reparte por proveedor y rellena las plantillas reales conservando el formato.
  Ver `motor_pedidos_ropa/README.md` para el detalle de esquema, alias de columnas y mapeo
  de `ITEM` a bloques de plantilla.
- `agente/` - script que ejecuta el agente (`generar_pedidos_ropa.py`) y sus salidas de
  verificación.

## Salidas

- `pedido_john_smith_DD-MM-AAAA.xlsx`
- `pedido_joma_DD-MM-AAAA.xlsx`

Los Excel generados no se versionan (ver `.gitignore`); sí se versionan el código, las
configuraciones y los informes de texto/JSON.

## Ejecución del motor

```bash
python3 pedidos_motor.py --source drive --output-dir salida --config-dir config --estado-permitido Pedir
```

## Subida a Google Drive

Con `subir_drive="Sí"` el agente sube los dos Excel a la carpeta `PEDIDOS ROPA` de Drive, dentro de
una subcarpeta con la fecha en formato `YYYYMMDD`. Si la subcarpeta ya existe se reutiliza.

- `carpeta_destino` por defecto: `1hjATjSexgjFClTyyNgWL4ayvPIY2LReS` (`PEDIDOS ROPA`).
- Devuelve en `subida` el enlace de la carpeta y los nombres subidos.

## Marcado como PEDIDO

El marcado de la hoja de entrada es un **segundo paso**, nunca automático:

1. `Generar pedidos (revisión)` — crea los dos Excel y **no escribe** en Drive.
2. Se revisan los Excel.
3. `Marcar como PEDIDO` — escribe `PEDIDO` en `ESTADO` y la fecha en `FECHA PEDIDO TIENDA`
   solo en las líneas que entraron en los pedidos.

Las líneas en `Pedir` que no se mapearon se quedan sin marcar, para no perderlas.

## Nota de portabilidad

`drive_access.py` y `agente/generar_pedidos_ropa.py` resuelven el token OAuth desde una ruta
fija de Linux (`/home/ubuntu/.config/abacusai_auth_secrets.json`). Para ejecutarlos en otro
entorno hay que ajustar esa ruta.
