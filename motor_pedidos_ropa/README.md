# Motor de pedidos de ropa - CD Tajamar (2026/27)

Este proyecto genera dos Excel oficiales para proveedores, rellenando las plantillas reales y conservando formato:

- `salida/pedido_john_smith.xlsx`
- `salida/pedido_joma.xlsx`

También genera:

- `salida/informe_procesado.txt`
- `salida/verificacion_openpyxl.txt`
- `salida/inventario_drive.txt`

## Esquema real de la hoja de origen (Google Drive)

Origen por defecto en `config/origen_drive.json`:

- Archivo ID: `1Tij31hikNuOkAhc3nyIOrZFWk5deIntHKbivn7tQ51k`
- Nombre: `ESCUELA DEPORTIVA BALONCESTO TAJAMAR 26/27`
- Hoja: `PEDIDOS ROPA`

Estructura real esperada (cabecera fila 1, datos desde fila 2):

- `ID PEDIDO`
- `FECHA`
- `NOMBRE`
- `EQUIPO`
- `ITEM`
- `TALLA`
- `NÚMERO`
- `ESTADO`
- `IMPORTE`
- `FECHA PEDIDO TIENDA`
- `FECHA PAGO`
- `ESTADO PAGO`

## Alias de columnas soportados

`config/columnas.json` mapea alias reales a campos internos:

- `equipo_categoria`: incluye `EQUIPO`
- `jugador`: incluye `NOMBRE`
- `dorsal`: incluye `NÚMERO`
- `prenda`: incluye `ITEM`
- `estado`: incluye `ESTADO`

### Cantidad por defecto

Si no existe columna de cantidad en origen, **cada línea vale 1 unidad** (sin inventar valores adicionales).

## Filtro por estado

Por defecto el motor procesa solo líneas con `ESTADO = Pedir`.

- Aceptadas por estado
- Descartadas por estado distinto
- Descartadas sin estado

Todo queda reflejado en `salida/informe_procesado.txt`.

## Mapeo real de ITEM a plantillas

El mapeo es editable en JSON.

### John Smith (`config/plantilla_john_smith.json`)

ITEM asociados:

- `EQUIPACIONES`
- `EQUIPACIÓN BLANCA`
- `EQUIPACIÓN ROJA`
- `CAMISETAS EQUIPACIÓN`
- `PANTALÓN EQUIPACIÓN BLANCO`
- `PANTALÓN EQUIPACIÓN ROJO`
- `CUBRE DE CALENTAMIENTO`

Lógica:

- Equipaciones agrupadas por dorsal en bloque principal/alternativo.
- Cubres enviados a bloque con/sin serigrafía según equipo.

### Joma (`config/plantilla_joma.json`)

ITEM asociados:

- `REVERSIBLE` → bloque camiseta reversible
- `SUDADERA` → bloque sudadera
- `PANTALÓN ENTRENAMIENTO` → bloque pantalón entrenamiento
- `PANTALÓN LARGO` → bloque pantalón largo
- `ANORAK` → bloque anorak
- `MOCHILA` → bloque mochila

### ITEM no mapeado

Cualquier `ITEM` no mapeado:

- aparece como aviso en informe,
- se cuenta en `Líneas descartadas por prenda no mapeada`,
- **nunca se pierde en silencio**.

## Ejecución

### Modo Drive (real)

```bash
TMPDIR=/home/ubuntu/.tmp python3 pedidos_motor.py \
  --source drive \
  --output-dir salida \
  --config-dir config \
  --estado-permitido Pedir
```

### Cambiar archivo/hoja por parámetro

```bash
TMPDIR=/home/ubuntu/.tmp python3 pedidos_motor.py \
  --source drive \
  --drive-file-id "<otro_id>" \
  --drive-sheet "<otra_hoja>" \
  --output-dir salida \
  --config-dir config
```

## Subida a Google Drive

Los Excel se pueden subir a la carpeta `PEDIDOS ROPA` de Drive, dentro de una subcarpeta con la
fecha del pedido en formato `YYYYMMDD` (la convención que ya usa esa carpeta).

```bash
python3 pedidos_motor.py --source drive --output-dir salida --config-dir config \
  --subir-drive --prefijo-fecha-archivo
```

- `--drive-carpeta-destino` admite un id o un nombre. Por defecto:
  `1hjATjSexgjFClTyyNgWL4ayvPIY2LReS` (`PEDIDOS ROPA`).
- `--formato-carpeta-fecha` cambia el formato de la subcarpeta (por defecto `%Y%m%d`).
- `--prefijo-fecha-archivo` antepone la fecha al nombre, como en
  `20261204 pedido_john_smith_04-12-2026.xlsx`.
- Si la subcarpeta ya existe se reutiliza; si un fichero con ese nombre ya está dentro, se
  actualiza su contenido en vez de duplicarlo.

## Marcar las líneas como PEDIDO (solo tras el visto bueno)

El marcado es un **segundo paso**, nunca automático: primero se generan los Excel, se revisan
y solo después se marcan las líneas incluidas.

```bash
# 1) Simulación: dice qué se marcaría, sin escribir nada
python3 pedidos_motor.py --source drive --output-dir salida --config-dir config --marcar-pedido

# 2) Escritura real
python3 pedidos_motor.py --source drive --output-dir salida --config-dir config \
  --marcar-pedido --confirmar-escritura --fecha-pedido 04/12/2026
```

- Escribe `PEDIDO` en la columna `ESTADO` y la fecha en `FECHA PEDIDO TIENDA`.
- Solo marca las líneas que entraron en algún pedido. Las que estaban en `Pedir` pero no se
  mapearon se quedan como estaban, para no perderlas.
- Sin `--confirmar-escritura` no se escribe nada.

## Cómo añadir una prenda nueva

1. Identifica proveedor (John Smith o Joma).
2. Añade un bloque nuevo o amplía `palabras_clave` de un bloque existente en el JSON de plantilla.
3. Define columnas/rango reales (`columna_cantidad`, `columna_talla`, `fila_inicial`, `fila_final`).
4. Si no lleva talla, marca `sin_talla: true`.
5. Ejecuta y revisa `salida/verificacion_openpyxl.txt`.
