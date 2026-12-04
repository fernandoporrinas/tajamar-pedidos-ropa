#!/usr/bin/env python3
"""Motor de conversión de pedidos de ropa a Excel por proveedor."""

from __future__ import annotations

import argparse
import csv
import json
import re
from collections import defaultdict
from copy import copy
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from drive_access import DriveAccessError, GoogleDriveSheetsClient, parse_iso_datetime

CLUB_NOMBRE = "BALONCESTO TAJAMAR"
CAMPOS_CANONICOS = [
    "equipo_categoria",
    "jugador",
    "dorsal",
    "prenda",
    "talla",
    "cantidad",
    "nombre_estampar",
    "observaciones",
    "estado",
    "fecha",
]


@dataclass
class ResultadoLectura:
    filas_validas: List[Dict[str, Any]]
    avisos: List[str]
    total_filas_entrada: int = 0
    filas_descartadas_estado: int = 0
    filas_descartadas_sin_estado: int = 0
    filas_procesadas_estado: int = 0
    filtro_estado_activo: bool = True
    estados_permitidos: List[str] | None = None


def normalizar_texto(valor: Any) -> str:
    if valor is None:
        return ""
    return str(valor).strip()


def normalizar_clave(valor: str) -> str:
    reemplazos = {
        "á": "a",
        "é": "e",
        "í": "i",
        "ó": "o",
        "ú": "u",
        "ü": "u",
        "ñ": "n",
        "/": " ",
        "-": " ",
        "_": " ",
        ".": " ",
    }
    salida = valor.lower().strip()
    for origen, destino in reemplazos.items():
        salida = salida.replace(origen, destino)
    salida = " ".join(salida.split())
    return salida


def normalizar_talla(valor: Any, mapa_tallas: Dict[str, str] | None = None) -> str:
    talla = normalizar_texto(valor).upper().replace(" ", "")
    if not talla:
        return ""
    mapa = {k.upper().replace(" ", ""): v.upper().replace(" ", "") for k, v in (mapa_tallas or {}).items()}
    return mapa.get(talla, talla)


def cargar_json(path: Path) -> Dict[str, Any]:
    with path.open("r", encoding="utf-8") as fh:
        return json.load(fh)


def guardar_json(path: Path, payload: Dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as fh:
        json.dump(payload, fh, ensure_ascii=False, indent=2)
        fh.write("\n")


def detectar_columnas(headers: List[str], aliases_config: Dict[str, List[str]]) -> Tuple[Dict[str, int], List[str]]:
    avisos: List[str] = []
    headers_norm = [normalizar_clave(h) for h in headers]
    header_index = {h: idx for idx, h in enumerate(headers_norm)}
    resultado: Dict[str, int] = {}

    campos_opcionales_sin_aviso = {"cantidad", "nombre_estampar", "observaciones"}

    for campo in CAMPOS_CANONICOS:
        aliases = aliases_config.get(campo, [])
        posibles = [normalizar_clave(campo)] + [normalizar_clave(alias) for alias in aliases]
        encontrado = None
        for key in posibles:
            if key in header_index:
                encontrado = header_index[key]
                break
        if encontrado is not None:
            resultado[campo] = encontrado
        elif campo not in campos_opcionales_sin_aviso:
            avisos.append(f"Columna no encontrada para '{campo}'. Se rellenará vacío.")

    return resultado, avisos


def _cargar_rows(path: Path) -> List[List[Any]]:
    if path.suffix.lower() == ".csv":
        with path.open("r", encoding="utf-8-sig", newline="") as fh:
            reader = csv.reader(fh)
            return list(reader)
    if path.suffix.lower() == ".xlsx":
        wb = load_workbook(path, data_only=True)
        ws = wb.active
        return [[cell for cell in row] for row in ws.iter_rows(values_only=True)]
    raise ValueError("Formato no soportado. Usa .xlsx o .csv")


def entrada_pedidos_utilizable(path: Path, aliases_config: Dict[str, List[str]]) -> Tuple[bool, List[str]]:
    rows = _cargar_rows(path)
    if not rows:
        return False, ["El archivo está vacío"]

    headers = [normalizar_texto(h) for h in rows[0]]
    mapeo, avisos = detectar_columnas(headers, aliases_config)

    clave = ["equipo_categoria", "prenda", "talla"]
    faltan = [k for k in clave if k not in mapeo]
    if faltan:
        return False, avisos + [f"Faltan columnas clave: {faltan}"]
    return True, avisos


def leer_tabla(
    path: Path,
    aliases_config: Dict[str, List[str]],
    aplicar_filtro_estado: bool,
    estados_permitidos: List[str],
) -> ResultadoLectura:
    rows = _cargar_rows(path)

    if not rows:
        return ResultadoLectura([], ["El archivo de entrada está vacío."], 0, 0, 0, 0, aplicar_filtro_estado, estados_permitidos)

    headers = [normalizar_texto(h) for h in rows[0]]
    data_rows = rows[1:]

    mapeo, avisos = detectar_columnas(headers, aliases_config)
    validas: List[Dict[str, Any]] = []

    estados_norm = {normalizar_clave(x) for x in estados_permitidos}
    descartadas_estado = 0
    descartadas_sin_estado = 0
    procesadas_estado = 0
    hay_columna_cantidad = "cantidad" in mapeo

    for idx, row in enumerate(data_rows, start=2):
        item = {campo: "" for campo in CAMPOS_CANONICOS}
        item["_fila"] = idx
        for campo, col_idx in mapeo.items():
            valor = row[col_idx] if col_idx < len(row) else ""
            item[campo] = normalizar_texto(valor)

        if aplicar_filtro_estado:
            estado_raw = normalizar_texto(item.get("estado", ""))
            estado_norm = normalizar_clave(estado_raw)
            if not estado_raw:
                descartadas_sin_estado += 1
                continue
            if estado_norm not in estados_norm:
                descartadas_estado += 1
                continue
            procesadas_estado += 1

        if hay_columna_cantidad:
            try:
                item["cantidad"] = int(float(item["cantidad"])) if item["cantidad"] else 0
            except ValueError:
                avisos.append(f"Fila {idx}: cantidad inválida '{item['cantidad']}'. Se descarta la fila.")
                continue
        else:
            item["cantidad"] = 1

        faltan = [
            campo
            for campo in ("equipo_categoria", "prenda", "talla")
            if not normalizar_texto(item.get(campo, ""))
        ]
        if faltan:
            avisos.append(f"Fila {idx}: faltan campos clave {faltan}. Se descarta la fila.")
            continue

        if item["cantidad"] <= 0:
            avisos.append(f"Fila {idx}: cantidad <= 0. Se descarta la fila.")
            continue

        validas.append(item)

    return ResultadoLectura(
        filas_validas=validas,
        avisos=avisos,
        total_filas_entrada=len(data_rows),
        filas_descartadas_estado=descartadas_estado,
        filas_descartadas_sin_estado=descartadas_sin_estado,
        filas_procesadas_estado=procesadas_estado,
        filtro_estado_activo=aplicar_filtro_estado,
        estados_permitidos=estados_permitidos,
    )


def repartir_por_proveedor(filas: List[Dict[str, Any]], config_reparto: Dict[str, Any]) -> Dict[str, List[Dict[str, Any]]]:
    proveedores_cfg = config_reparto.get("proveedores", {})
    proveedor_defecto = config_reparto.get("proveedor_por_defecto", "Joma")
    salida: Dict[str, List[Dict[str, Any]]] = defaultdict(list)

    reglas = []
    for proveedor, cfg in proveedores_cfg.items():
        for palabra in cfg.get("palabras_clave_prenda", []):
            reglas.append((normalizar_clave(palabra), proveedor))

    for fila in filas:
        prenda_norm = normalizar_clave(fila.get("prenda", ""))
        proveedor = proveedor_defecto
        for regla, nombre_prov in reglas:
            if regla and regla in prenda_norm:
                proveedor = nombre_prov
                break
        salida[proveedor].append(fila)

    for proveedor in proveedores_cfg:
        salida.setdefault(proveedor, [])

    for proveedor, items in salida.items():
        items.sort(key=lambda x: (x["equipo_categoria"], x["prenda"], x["jugador"], str(x["dorsal"])))

    return dict(salida)


def autoajustar_columnas(ws, max_col: int) -> None:
    for col_idx in range(1, max_col + 1):
        letra = get_column_letter(col_idx)
        ancho = 10
        for row in ws.iter_rows(min_col=col_idx, max_col=col_idx, values_only=True):
            valor = "" if row[0] is None else str(row[0])
            if len(valor) > ancho:
                ancho = min(len(valor) + 2, 45)
        ws.column_dimensions[letra].width = ancho


def _copiar_estilo_fila(ws, fila_referencia: int, fila_destino: int, max_cols: int) -> None:
    if fila_destino == fila_referencia:
        return
    for col_idx in range(1, max_cols + 1):
        origen = ws.cell(row=fila_referencia, column=col_idx)
        destino = ws.cell(row=fila_destino, column=col_idx)
        destino._style = copy(origen._style)
        destino.number_format = origen.number_format
        destino.protection = copy(origen.protection)
        destino.alignment = copy(origen.alignment)


def _limpiar_columna_rango(ws, columna: str, fila_inicial: int, fila_final: int) -> None:
    if not columna:
        return
    for fila in range(fila_inicial, fila_final + 1):
        ws[f"{columna}{fila}"] = None


def _obtener_fila_por_talla(ws, bloque: Dict[str, Any], talla: str, mapa_tallas: Dict[str, str]) -> int | None:
    col_talla = bloque.get("columna_talla", "")
    if not col_talla:
        return None
    fila_inicio = int(bloque.get("fila_inicial", 1))
    fila_fin = int(bloque.get("fila_final", fila_inicio))
    talla_norm = normalizar_talla(talla, mapa_tallas)

    for fila in range(fila_inicio, fila_fin + 1):
        valor = ws[f"{col_talla}{fila}"].value
        if normalizar_talla(valor, mapa_tallas) == talla_norm:
            return fila
    return None


def _seleccionar_bloque_equipacion(prenda_norm: str, cfg_equipacion: Dict[str, Any]) -> str:
    for regla in cfg_equipacion.get("selector_prenda", []):
        texto = normalizar_clave(regla.get("si_contiene", ""))
        if texto and texto in prenda_norm:
            return regla.get("bloque", cfg_equipacion.get("bloque_por_defecto", "principal"))
    return cfg_equipacion.get("bloque_por_defecto", "principal")


def _es_prenda_tipo(prenda_norm: str, palabras: List[str]) -> bool:
    for palabra in palabras:
        if normalizar_clave(palabra) in prenda_norm:
            return True
    return False


def _equipo_tiene_serigrafia(equipo: str, regla_cfg: Dict[str, Any]) -> bool:
    equipo_norm = normalizar_clave(equipo)
    exactos = [normalizar_clave(x) for x in regla_cfg.get("equipos_con_serigrafia", [])]
    aliases = [normalizar_clave(x) for x in regla_cfg.get("alias_equipos_con_serigrafia", [])]

    if equipo_norm in exactos:
        return True
    for alias in aliases:
        if alias and alias in equipo_norm:
            return True
    return False


def agregar_hoja_totales(wb: Workbook, proveedor: str, filas: List[Dict[str, Any]], fecha: str) -> None:
    if "Totales" in wb.sheetnames:
        wb.remove(wb["Totales"])

    ws = wb.create_sheet("Totales")
    ws["A1"] = CLUB_NOMBRE
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"Proveedor: {proveedor}"
    ws["A3"] = f"Fecha: {fecha}"

    ws["A5"] = "Prenda"
    ws["B5"] = "Talla"
    ws["C5"] = "Cantidad"
    for celda in ("A5", "B5", "C5"):
        ws[celda].font = Font(bold=True)
        ws[celda].fill = PatternFill("solid", fgColor="D9E1F2")

    acumulado: Dict[Tuple[str, str], int] = defaultdict(int)
    for fila in filas:
        prenda = normalizar_texto(fila.get("prenda"))
        talla = normalizar_texto(fila.get("talla"))
        cantidad = int(fila.get("cantidad", 0) or 0)
        acumulado[(prenda, talla)] += cantidad

    total_unidades = 0
    fila_actual = 6
    for (prenda, talla), cantidad in sorted(acumulado.items(), key=lambda x: (x[0][0], x[0][1])):
        ws.cell(row=fila_actual, column=1, value=prenda)
        ws.cell(row=fila_actual, column=2, value=talla)
        ws.cell(row=fila_actual, column=3, value=cantidad)
        total_unidades += cantidad
        fila_actual += 1

    ws.cell(row=fila_actual + 1, column=1, value="Total unidades").font = Font(bold=True)
    ws.cell(row=fila_actual + 1, column=3, value=total_unidades).font = Font(bold=True)
    autoajustar_columnas(ws, 3)


def rellenar_plantilla_john_smith(wb: Workbook, ws, cfg: Dict[str, Any], filas: List[Dict[str, Any]]) -> List[str]:
    avisos: List[str] = []
    mapa_tallas = cfg.get("normalizacion_tallas", {})

    cfg_equip = cfg.get("equipacion", {})
    fila_ini_equip = int(cfg_equip.get("fila_inicial", 4))
    fila_fin_equip = int(cfg_equip.get("fila_final", ws.max_row))
    col_dorsal = cfg_equip.get("columna_dorsal", "A")

    bloque_map = {b.get("id"): b for b in cfg_equip.get("bloques", [])}
    bloque_principal = bloque_map.get("principal")
    bloque_alternativa = bloque_map.get("alternativa")
    if not bloque_principal or not bloque_alternativa:
        raise ValueError("Faltan bloques de equipación principal/alternativa en config de John Smith")

    for col in [
        col_dorsal,
        bloque_principal.get("columna_camiseta", ""),
        bloque_principal.get("columna_pantalon", ""),
        bloque_alternativa.get("columna_camiseta", ""),
        bloque_alternativa.get("columna_pantalon", ""),
    ]:
        _limpiar_columna_rango(ws, col, fila_ini_equip, fila_fin_equip)

    bloques_generales = cfg.get("bloques", [])
    for bloque in bloques_generales:
        _limpiar_columna_rango(
            ws,
            bloque.get("columna_cantidad", ""),
            int(bloque.get("fila_inicial", 1)),
            int(bloque.get("fila_final", 1)),
        )

    palabras_set_completo = cfg_equip.get("palabras_set_completo", ["equipaciones"])
    palabras_camiseta = cfg_equip.get("palabras_camiseta", ["camiseta juego"])
    palabras_pantalon = cfg_equip.get("palabras_pantalon", ["pantalon juego", "pantalón juego"])

    equip_por_dorsal: Dict[str, Dict[str, int]] = defaultdict(lambda: defaultdict(int))
    cubres_por_bloque: Dict[str, Dict[str, int]] = defaultdict(lambda: defaultdict(int))

    regla_serigrafia = cfg.get("regla_serigrafia_cubres", {})
    bloque_con_serigrafia = regla_serigrafia.get("bloque_con_serigrafia_id", "cubres_con_serigrafia")
    bloque_sin_serigrafia = regla_serigrafia.get("bloque_sin_serigrafia_id", "cubres_sin_serigrafia")

    for fila in filas:
        prenda_raw = normalizar_texto(fila.get("prenda", ""))
        prenda_norm = normalizar_clave(prenda_raw)
        talla_norm = normalizar_talla(fila.get("talla"), mapa_tallas)
        cantidad = int(fila.get("cantidad", 0) or 0)

        if "cubre" in prenda_norm:
            equipo = normalizar_texto(fila.get("equipo_categoria", ""))
            bloque_destino = (
                bloque_con_serigrafia if _equipo_tiene_serigrafia(equipo, regla_serigrafia) else bloque_sin_serigrafia
            )
            cubres_por_bloque[bloque_destino][talla_norm] += cantidad
            continue

        es_set_completo = _es_prenda_tipo(prenda_norm, palabras_set_completo)
        es_camiseta = _es_prenda_tipo(prenda_norm, palabras_camiseta)
        es_pantalon = _es_prenda_tipo(prenda_norm, palabras_pantalon)

        if not (es_set_completo or es_camiseta or es_pantalon):
            avisos.append(f"[NO_MAPEADO] John Smith: ITEM sin mapeo -> '{prenda_raw}'")
            continue

        dorsal = normalizar_texto(fila.get("dorsal", "")) or "SIN_DORSAL"
        bloque_id = _seleccionar_bloque_equipacion(prenda_norm, cfg_equip)

        if es_set_completo or es_camiseta:
            equip_por_dorsal[dorsal][f"{bloque_id}_camiseta"] = talla_norm
        if es_set_completo or es_pantalon:
            equip_por_dorsal[dorsal][f"{bloque_id}_pantalon"] = talla_norm

    dorsales_ordenados = sorted(
        equip_por_dorsal.keys(),
        key=lambda d: (0, int(float(d))) if d.replace(".", "", 1).isdigit() else (1, d),
    )

    fila_destino = fila_ini_equip
    max_cols = ws.max_column
    for dorsal in dorsales_ordenados:
        if fila_destino > fila_fin_equip:
            avisos.append(f"John Smith: sin espacio para dorsal {dorsal} en rango de equipación.")
            break
        if fila_destino > fila_ini_equip:
            _copiar_estilo_fila(ws, fila_destino - 1, fila_destino, max_cols)

        ws[f"{col_dorsal}{fila_destino}"] = dorsal if dorsal != "SIN_DORSAL" else ""

        datos = equip_por_dorsal[dorsal]
        for sufijo in ("camiseta", "pantalon"):
            for bloque in (bloque_principal, bloque_alternativa):
                col = bloque.get(f"columna_{sufijo}", "")
                if not col:
                    continue
                ws[f"{col}{fila_destino}"] = datos.get(f"{bloque.get('id')}_{sufijo}") or "-"
        fila_destino += 1

    if bloques_generales:
        bloques_por_id = {b.get("id", ""): b for b in bloques_generales}
        for bloque_id, tallas in cubres_por_bloque.items():
            cubres_cfg = bloques_por_id.get(bloque_id)
            if not cubres_cfg:
                avisos.append(f"John Smith: bloque de cubres '{bloque_id}' no definido en configuración.")
                continue

            col_talla = cubres_cfg.get("columna_talla", "")
            col_cant = cubres_cfg.get("columna_cantidad", "")
            fila_ini_cubres = int(cubres_cfg.get("fila_inicial", 4))
            fila_fin_cubres = int(cubres_cfg.get("fila_final", ws.max_row))

            for talla, cantidad in tallas.items():
                fila_talla = _obtener_fila_por_talla(ws, cubres_cfg, talla, mapa_tallas)
                if fila_talla is None:
                    fila_talla = None
                    for fila in range(fila_ini_cubres, fila_fin_cubres + 1):
                        if normalizar_texto(ws[f"{col_talla}{fila}"].value) == "":
                            fila_talla = fila
                            break
                    if fila_talla is None:
                        avisos.append(
                            f"John Smith: sin hueco para talla de cubre '{talla}' en bloque '{bloque_id}'."
                        )
                        continue
                    if fila_talla > fila_ini_cubres:
                        _copiar_estilo_fila(ws, fila_talla - 1, fila_talla, ws.max_column)
                    ws[f"{col_talla}{fila_talla}"] = talla

                celda = ws[f"{col_cant}{fila_talla}"]
                actual = int(celda.value or 0)
                celda.value = actual + cantidad

    return avisos


def rellenar_plantilla_joma(wb: Workbook, ws, cfg: Dict[str, Any], filas: List[Dict[str, Any]]) -> List[str]:
    avisos: List[str] = []
    mapa_tallas = cfg.get("normalizacion_tallas", {})
    bloques = cfg.get("bloques", [])

    for bloque in bloques:
        _limpiar_columna_rango(
            ws,
            bloque.get("columna_cantidad", ""),
            int(bloque.get("fila_inicial", 1)),
            int(bloque.get("fila_final", 1)),
        )

    def encontrar_bloque(prenda: str) -> Dict[str, Any] | None:
        prenda_norm = normalizar_clave(prenda)
        for bloque in bloques:
            for clave in bloque.get("palabras_clave", []):
                if normalizar_clave(clave) in prenda_norm:
                    return bloque
        return None

    acumulado_talla: Dict[str, Dict[str, int]] = defaultdict(lambda: defaultdict(int))
    acumulado_sin_talla: Dict[str, int] = defaultdict(int)

    for fila in filas:
        prenda = fila.get("prenda", "")
        talla = fila.get("talla", "")
        cantidad = int(fila.get("cantidad", 0) or 0)

        bloque = encontrar_bloque(prenda)
        if bloque is None:
            avisos.append(f"[NO_MAPEADO] Joma: ITEM sin bloque en plantilla -> '{prenda}'")
            continue

        bloque_id = bloque.get("id", bloque.get("nombre_producto", "sin_id"))
        if bool(bloque.get("sin_talla", False)):
            acumulado_sin_talla[bloque_id] += cantidad
        else:
            talla_norm = normalizar_talla(talla, mapa_tallas)
            acumulado_talla[bloque_id][talla_norm] += cantidad

    bloque_por_id = {b.get("id", b.get("nombre_producto", "")): b for b in bloques}

    for bloque_id, cantidad in acumulado_sin_talla.items():
        bloque = bloque_por_id.get(bloque_id)
        if bloque is None:
            continue
        fila = int(bloque.get("fila_inicial", 1))
        col = bloque.get("columna_cantidad", "")
        ws[f"{col}{fila}"] = cantidad

    for bloque_id, tallas in acumulado_talla.items():
        bloque = bloque_por_id.get(bloque_id)
        if bloque is None:
            continue
        for talla, cantidad in tallas.items():
            fila_talla = _obtener_fila_por_talla(ws, bloque, talla, mapa_tallas)
            if fila_talla is None:
                avisos.append(f"Joma: talla '{talla}' no encontrada en bloque '{bloque.get('nombre_producto', bloque_id)}'")
                continue
            col = bloque.get("columna_cantidad", "")
            ws[f"{col}{fila_talla}"] = cantidad

    return avisos


def construir_desde_plantilla(
    plantilla_cfg: Dict[str, Any], proveedor: str, filas: List[Dict[str, Any]], fecha: str
) -> Tuple[Workbook, List[str]]:
    ruta_plantilla = Path(plantilla_cfg.get("ruta_plantilla", ""))
    if not ruta_plantilla.exists():
        raise FileNotFoundError(f"No existe la plantilla: {ruta_plantilla}")

    wb = load_workbook(ruta_plantilla)
    hoja_nombre = plantilla_cfg.get("hoja")
    if hoja_nombre not in wb.sheetnames:
        raise ValueError(f"La hoja '{hoja_nombre}' no existe en la plantilla {ruta_plantilla}")
    ws = wb[hoja_nombre]

    if normalizar_clave(proveedor) == normalizar_clave("John Smith"):
        avisos = rellenar_plantilla_john_smith(wb, ws, plantilla_cfg, filas)
    elif normalizar_clave(proveedor) == normalizar_clave("Joma"):
        avisos = rellenar_plantilla_joma(wb, ws, plantilla_cfg, filas)
    else:
        avisos = []

    agregar_hoja_totales(wb, proveedor, filas, fecha)
    ws["A1"] = f"Fecha: {fecha}"
    ws["A1"].font = Font(bold=True, size=10)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    return wb, avisos


def _score_nombre(nombre: str, keywords: List[str]) -> int:
    n = normalizar_clave(nombre)
    return sum(1 for kw in keywords if normalizar_clave(kw) in n)


def _elegir_hoja_preferida(sheet_names: List[str]) -> str:
    if not sheet_names:
        return ""

    prioridades = ["pedidos ropa", "pedido ropa", "pedidos", "pedido", "ropa"]
    puntajes = []
    for hoja in sheet_names:
        hn = normalizar_clave(hoja)
        score = 0
        for i, token in enumerate(prioridades):
            if token in hn:
                score += (len(prioridades) - i)
        puntajes.append((score, hoja))

    puntajes.sort(reverse=True)
    if puntajes[0][0] > 0:
        return puntajes[0][1]
    return sheet_names[0]


def generar_inventario_drive(
    client: GoogleDriveSheetsClient,
    output_dir: Path,
    keywords: List[str],
    limit: int,
) -> Dict[str, Any]:
    archivos = client.list_recent_spreadsheets(limit=limit)
    inventario: List[Dict[str, Any]] = []
    for item in archivos:
        sheets: List[str] = []
        try:
            sheets_info = client.list_sheets(item["id"])
            sheets = [x.get("title", "") for x in sheets_info]
        except Exception:
            sheets = ["<error al leer hojas>"]

        inventario.append(
            {
                "id": item.get("id", ""),
                "name": item.get("name", ""),
                "modifiedTime": item.get("modifiedTime", ""),
                "sheets": sheets,
                "score": _score_nombre(item.get("name", ""), keywords),
            }
        )

    inventario.sort(
        key=lambda x: (
            x.get("score", 0),
            parse_iso_datetime(x.get("modifiedTime", "")) or datetime.min,
        ),
        reverse=True,
    )

    candidato_claro: Dict[str, Any] | None = None
    if inventario:
        top = inventario[0]
        segundo = inventario[1] if len(inventario) > 1 else None
        if top.get("score", 0) >= 2 and (
            segundo is None or top.get("score", 0) >= segundo.get("score", 0) + 1
        ):
            candidato_claro = top

    out_path = output_dir / "inventario_drive.txt"
    output_dir.mkdir(parents=True, exist_ok=True)
    with out_path.open("w", encoding="utf-8") as fh:
        fh.write("Inventario de hojas de cálculo candidatas en Google Drive\n")
        fh.write(f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}\n\n")
        for i, item in enumerate(inventario, start=1):
            fh.write(f"{i}. {item['name']}\n")
            fh.write(f"   ID: {item['id']}\n")
            fh.write(f"   Modificado: {item['modifiedTime']}\n")
            fh.write(f"   Score keywords: {item['score']}\n")
            fh.write(f"   Hojas: {', '.join(item['sheets']) if item['sheets'] else '<sin hojas>'}\n\n")

        if candidato_claro:
            fh.write("Candidato claro detectado:\n")
            fh.write(f"- Nombre: {candidato_claro['name']}\n")
            fh.write(f"- ID: {candidato_claro['id']}\n")
            hoja_sugerida = _elegir_hoja_preferida(candidato_claro.get('sheets', []))
            fh.write(f"- Hoja sugerida: {hoja_sugerida}\n")

    return {
        "inventario": inventario,
        "candidato_claro": candidato_claro,
        "inventario_path": out_path,
    }


def _resolver_spreadsheet_por_nombre(client: GoogleDriveSheetsClient, nombre: str) -> Dict[str, Any] | None:
    candidatos = client.search_files_by_name(nombre, limit=10)
    if not candidatos:
        return None
    candidatos.sort(
        key=lambda x: parse_iso_datetime(x.get("modifiedTime", "")) or datetime.min,
        reverse=True,
    )
    return candidatos[0]


def resolver_origen_entrada(
    args: argparse.Namespace,
    config_dir: Path,
    output_dir: Path,
    input_local: Path,
) -> Tuple[Path, Dict[str, Any], List[str]]:
    avisos: List[str] = []
    meta: Dict[str, Any] = {
        "origen": "local",
        "input_resuelto": str(input_local),
        "drive": {},
    }

    origen_cfg_path = config_dir / "origen_drive.json"
    origen_cfg = cargar_json(origen_cfg_path) if origen_cfg_path.exists() else {}

    try:
        client = GoogleDriveSheetsClient()
    except DriveAccessError as exc:
        client = None
        avisos.append(f"Google Drive no disponible en esta ejecución: {exc}")

    inventario = None
    if client:
        keywords = origen_cfg.get("buscar_keywords", ["pedido", "ropa", "basket", "tajamar", "temporada"])
        inventario = generar_inventario_drive(client, output_dir, keywords, limit=int(args.inventario_drive_limit))
        candidato = inventario.get("candidato_claro")
        if candidato:
            hoja_sugerida = _elegir_hoja_preferida(candidato.get("sheets", []))
            meta["drive"]["candidato_claro"] = {
                "archivo_id": candidato.get("id", ""),
                "archivo_nombre": candidato.get("name", ""),
                "hoja": hoja_sugerida,
            }
            if not origen_cfg.get("archivo_id") and not origen_cfg.get("archivo_nombre"):
                origen_cfg["archivo_id"] = candidato.get("id", "")
                origen_cfg["archivo_nombre"] = candidato.get("name", "")
                if hoja_sugerida and not origen_cfg.get("hoja"):
                    origen_cfg["hoja"] = hoja_sugerida
                guardar_json(origen_cfg_path, origen_cfg)
                avisos.append(
                    "Se detectó un candidato claro en Drive y se propuso como valor por defecto en config/origen_drive.json."
                )

    source = args.source
    if source == "local":
        return input_local, meta, avisos

    archivo_id = args.drive_file_id or origen_cfg.get("archivo_id", "")
    archivo_nombre = args.drive_file_name or origen_cfg.get("archivo_nombre", "")
    hoja = args.drive_sheet or origen_cfg.get("hoja", "")

    if source == "drive" and not archivo_id and not archivo_nombre:
        avisos.append(
            "Modo Drive solicitado, pero config/origen_drive.json no tiene archivo_id/archivo_nombre por defecto. Se usa entrada local."
        )
        return input_local, meta, avisos

    if source == "auto" and not archivo_id and not archivo_nombre:
        candidato = (inventario or {}).get("candidato_claro")
        if candidato:
            archivo_id = candidato.get("id", "")
            archivo_nombre = candidato.get("name", "")
            if not hoja:
                hoja = _elegir_hoja_preferida(candidato.get("sheets", []))

    if not client:
        return input_local, meta, avisos

    try:
        if not archivo_id and archivo_nombre:
            item = _resolver_spreadsheet_por_nombre(client, archivo_nombre)
            if item is None:
                raise DriveAccessError(f"No se encontró en Drive ningún archivo por nombre: {archivo_nombre}")
            archivo_id = item.get("id", "")
            archivo_nombre = item.get("name", archivo_nombre)

        if not archivo_id:
            if source == "drive":
                avisos.append("No se pudo resolver archivo de Drive. Se usa entrada local.")
            return input_local, meta, avisos

        sheets = client.list_sheets(archivo_id)
        if not sheets:
            raise DriveAccessError(f"El spreadsheet {archivo_id} no contiene hojas.")

        sheet_names = [s.get("title", "") for s in sheets]
        if hoja and hoja not in sheet_names:
            avisos.append(f"La hoja '{hoja}' no existe en Drive. Se usará la primera hoja disponible.")
            hoja = ""
        if not hoja:
            hoja = sheet_names[0]

        tmp_dir = Path("/home/ubuntu/.tmp")
        input_drive = client.download_sheet_as_xlsx(archivo_id, hoja, tmp_dir)

        aliases_cfg = cargar_json(config_dir / "columnas.json") if (config_dir / "columnas.json").exists() else {}
        utilizable, motivos = entrada_pedidos_utilizable(input_drive, aliases_cfg)
        if not utilizable:
            avisos.append(
                "Se encontró un archivo candidato en Drive, pero no parece una tabla de pedidos utilizable. Se usa entrada local."
            )
            for motivo in motivos[:3]:
                avisos.append(f"Drive no utilizable: {motivo}")
            return input_local, meta, avisos

        meta["origen"] = "drive"
        meta["input_resuelto"] = str(input_drive)
        meta["drive"]["archivo_id"] = archivo_id
        meta["drive"]["archivo_nombre"] = archivo_nombre
        meta["drive"]["hoja"] = hoja
        meta["drive"]["sheets"] = sheet_names
        return input_drive, meta, avisos

    except Exception as exc:
        avisos.append(f"Fallo leyendo origen Drive ({exc}). Se usa entrada local.")
        return input_local, meta, avisos


def generar_archivos(
    input_path: Path,
    output_dir: Path,
    config_dir: Path,
    aplicar_filtro_estado: bool,
    estados_permitidos: List[str],
    origen_meta: Dict[str, Any],
    avisos_origen: List[str],
    club_nombre: str = CLUB_NOMBRE,
) -> Dict[str, Any]:
    global CLUB_NOMBRE
    CLUB_NOMBRE = club_nombre

    output_dir.mkdir(parents=True, exist_ok=True)

    aliases_cfg = cargar_json(config_dir / "columnas.json")
    reparto_cfg = cargar_json(config_dir / "reparto_proveedores.json")

    lectura = leer_tabla(input_path, aliases_cfg, aplicar_filtro_estado, estados_permitidos)
    por_proveedor = repartir_por_proveedor(lectura.filas_validas, reparto_cfg)

    avisos = lectura.avisos.copy()
    fecha = datetime.now().strftime("%d/%m/%Y")

    map_plantillas = {
        "John Smith": config_dir / "plantilla_john_smith.json",
        "Joma": config_dir / "plantilla_joma.json",
    }
    map_salidas = {
        "John Smith": "pedido_john_smith_{fecha}.xlsx",
        "Joma": "pedido_joma_{fecha}.xlsx",
    }
    fecha_archivo = datetime.now().strftime("%d-%m-%Y")

    lineas_no_mapeadas = 0
    salidas: List[Path] = []

    for proveedor, filas in por_proveedor.items():
        cfg_path = map_plantillas.get(proveedor)
        if cfg_path is None or not cfg_path.exists():
            avisos.append(f"Sin config de plantilla para '{proveedor}'. Se usa libro limpio.")
            wb = Workbook()
            wb.active.title = "Pedido"
            agregar_hoja_totales(wb, proveedor, filas, fecha)
        else:
            cfg_plantilla = cargar_json(cfg_path)
            usar_plantilla = bool(cfg_plantilla.get("usar_plantilla", False))
            if usar_plantilla:
                try:
                    wb, avisos_plantilla = construir_desde_plantilla(cfg_plantilla, proveedor, filas, fecha)
                    avisos.extend(avisos_plantilla)
                    lineas_no_mapeadas += sum(1 for a in avisos_plantilla if a.startswith("[NO_MAPEADO]"))
                except Exception as exc:
                    avisos.append(f"No se pudo usar plantilla de '{proveedor}' ({exc}).")
                    wb = Workbook()
                    wb.active.title = "Pedido"
                    agregar_hoja_totales(wb, proveedor, filas, fecha)
            else:
                wb = Workbook()
                wb.active.title = "Pedido"
                agregar_hoja_totales(wb, proveedor, filas, fecha)

        salida_path = output_dir / map_salidas[proveedor].format(fecha=fecha_archivo)
        wb.save(salida_path)
        salidas.append(salida_path)

    informe_path = output_dir / "informe_procesado.txt"
    with informe_path.open("w", encoding="utf-8") as fh:
        fh.write("Informe de generación de pedidos\n")
        fh.write(f"Fecha: {fecha}\n")
        fh.write(f"Origen usado: {origen_meta.get('origen', 'local')}\n")
        fh.write(f"Entrada resuelta: {origen_meta.get('input_resuelto', input_path)}\n")
        drive = origen_meta.get("drive", {})
        if origen_meta.get("origen") == "drive":
            fh.write(f"Archivo Drive: {drive.get('archivo_nombre', '')}\n")
            fh.write(f"Archivo ID: {drive.get('archivo_id', '')}\n")
            fh.write(f"Hoja: {drive.get('hoja', '')}\n")

        candidato = drive.get("candidato_claro") if isinstance(drive, dict) else None
        if candidato:
            fh.write("Candidato claro detectado en Drive:\n")
            fh.write(f"- Nombre: {candidato.get('archivo_nombre', '')}\n")
            fh.write(f"- ID: {candidato.get('archivo_id', '')}\n")
            fh.write(f"- Hoja sugerida: {candidato.get('hoja', '')}\n")

        fh.write("\n")

        fh.write("Filtro de estado\n")
        fh.write(f"- Activo: {'sí' if lectura.filtro_estado_activo else 'no'}\n")
        fh.write(f"- Estados permitidos: {', '.join(lectura.estados_permitidos or [])}\n")
        fh.write(f"- Líneas leídas (sin cabecera): {lectura.total_filas_entrada}\n")
        if lectura.filtro_estado_activo:
            descartadas_estado_total = lectura.filas_descartadas_estado + lectura.filas_descartadas_sin_estado
            fh.write(f"- Líneas aceptadas por estado: {lectura.filas_procesadas_estado}\n")
            fh.write(f"- Líneas descartadas por estado: {descartadas_estado_total}\n")
            fh.write(f"  · Por estado distinto: {lectura.filas_descartadas_estado}\n")
            fh.write(f"  · Sin estado: {lectura.filas_descartadas_sin_estado}\n")
        fh.write(f"- Líneas descartadas por prenda no mapeada: {lineas_no_mapeadas}\n")
        fh.write("\n")

        if avisos_origen:
            fh.write("Avisos de origen/inventario Drive:\n")
            for aviso in avisos_origen:
                fh.write(f"- {aviso}\n")
            fh.write("\n")

        if avisos:
            fh.write("Avisos detectados:\n")
            for aviso in avisos:
                fh.write(f"- {aviso}\n")
        else:
            fh.write("Sin avisos de mapeo/plantilla.\n")

    return {
        "avisos": avisos,
        "lectura": lectura,
        "informe_path": informe_path,
        "input_path": input_path,
        "lineas_no_mapeadas": lineas_no_mapeadas,
        "salidas": salidas,
    }


def _letra_columna(indice: int) -> str:
    from openpyxl.utils import get_column_letter

    return get_column_letter(indice + 1)


def marcar_pedido(
    client: Any,
    spreadsheet_id: str,
    sheet_name: str,
    filas: List[int],
    columna_estado: int,
    columna_fecha: int | None,
    fecha_pedido: str,
    estado_nuevo: str = "PEDIDO",
    simular: bool = True,
) -> Dict[str, Any]:
    """Marca como pedidas las filas indicadas: estado nuevo y fecha del pedido."""
    letra_estado = _letra_columna(columna_estado)
    updates: List[Dict[str, Any]] = [
        {"range": f"'{sheet_name}'!{letra_estado}{fila}", "values": [[estado_nuevo]]}
        for fila in filas
    ]
    if columna_fecha is not None:
        letra_fecha = _letra_columna(columna_fecha)
        updates.extend(
            {"range": f"'{sheet_name}'!{letra_fecha}{fila}", "values": [[fecha_pedido]]}
            for fila in filas
        )

    if simular:
        return {"simulado": True, "filas": len(filas), "celdas": len(updates), "updates": updates}

    respuesta = client.update_values(spreadsheet_id, updates)
    return {
        "simulado": False,
        "filas": len(filas),
        "celdas": len(updates),
        "celdas_actualizadas": respuesta.get("totalUpdatedCells", 0),
    }


def _ejecutar_marcado(
    args: argparse.Namespace,
    resultado: Dict[str, Any],
    config_dir: Path,
    origen_meta: Dict[str, Any],
    input_resuelto: Path,
) -> Dict[str, Any]:
    """Marca como pedidas las líneas que entraron en el pedido."""
    aliases_cfg = cargar_json(config_dir / "columnas.json")
    rows = _cargar_rows(input_resuelto)
    if not rows:
        return {"error": "El origen está vacío; no hay nada que marcar."}
    headers = [normalizar_texto(h) for h in rows[0]]
    mapeo, _ = detectar_columnas(headers, aliases_cfg)
    if "estado" not in mapeo:
        return {"error": "La hoja no tiene columna ESTADO; no se puede marcar."}

    filas = sorted({int(f["_fila"]) for f in resultado["lectura"].filas_validas})
    if not filas:
        return {"error": "No hay líneas válidas que marcar."}

    fecha_pedido = args.fecha_pedido or datetime.now().strftime("%d/%m/%Y")
    col_estado = mapeo["estado"]
    col_fecha = mapeo.get("fecha")

    if origen_meta.get("origen") == "drive":
        drive = origen_meta.get("drive", {}) or {}
        spreadsheet_id = drive.get("archivo_id", "")
        hoja = drive.get("hoja", "")
        if not spreadsheet_id or not hoja:
            return {"error": "No se pudo resolver el archivo/hoja de Drive para marcar."}
        client = GoogleDriveSheetsClient()
        return marcar_pedido(
            client=client,
            spreadsheet_id=spreadsheet_id,
            sheet_name=hoja,
            filas=filas,
            columna_estado=col_estado,
            columna_fecha=col_fecha,
            fecha_pedido=fecha_pedido,
            estado_nuevo=args.estado_nuevo,
            simular=not args.confirmar_escritura,
        )

    from openpyxl import load_workbook

    wb = load_workbook(input_resuelto)
    hoja = origen_meta.get("drive", {}).get("hoja") or wb.sheetnames[0]
    ws = wb[hoja] if hoja in wb.sheetnames else wb.worksheets[0]
    celdas = 0
    for fila in filas:
        ws.cell(row=fila, column=col_estado + 1, value=args.estado_nuevo)
        celdas += 1
        if col_fecha is not None:
            ws.cell(row=fila, column=col_fecha + 1, value=fecha_pedido)
            celdas += 1
    if not args.confirmar_escritura:
        return {"simulado": True, "filas": len(filas), "celdas": celdas, "destino": str(input_resuelto)}
    wb.save(input_resuelto)
    return {"simulado": False, "filas": len(filas), "celdas": celdas, "destino": str(input_resuelto)}


def _subir_a_drive(
    args: argparse.Namespace,
    resultado: Dict[str, Any],
    fecha_archivo: str,
) -> Dict[str, Any]:
    """Sube los Excel generados a <carpeta destino>/<fecha>/."""
    salidas = resultado.get("salidas") or []
    if not salidas:
        return {"error": "No se ha generado ningún Excel que subir."}

    client = GoogleDriveSheetsClient()
    destino = args.drive_carpeta_destino
    es_id = bool(re.fullmatch(r"[A-Za-z0-9_-]{20,}", destino or ""))
    if not es_id:
        # Se ha pasado un nombre, no un id: se resuelve dentro de la raíz.
        destino = client.ensure_folder(destino, "")

    nombre_carpeta = datetime.now().strftime(args.formato_carpeta_fecha)
    carpeta_id = client.ensure_folder(nombre_carpeta, destino)

    subidos = []
    for ruta in salidas:
        nombre = ruta.name
        if args.prefijo_fecha_archivo:
            nombre = f"{nombre_carpeta} {nombre}"
        datos = client.upload_file(ruta.read_bytes(), nombre, carpeta_id)
        subidos.append(
            {
                "nombre": datos.get("name", nombre),
                "id": datos.get("id", ""),
                "enlace": datos.get("webViewLink", ""),
                "actualizado": datos.get("actualizado", False),
            }
        )

    return {
        "carpeta": nombre_carpeta,
        "carpeta_id": carpeta_id,
        "enlace_carpeta": f"https://drive.google.com/drive/folders/{carpeta_id}",
        "ficheros": subidos,
    }


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Convierte una tabla de pedido en Excel por proveedor (John Smith/Joma)."
    )
    parser.add_argument("--input", default="datos/pedido_ejemplo_tajamar.xlsx", help="Ruta de entrada local (.xlsx/.csv)")
    parser.add_argument("--output-dir", default="salida", help="Carpeta de salida")
    parser.add_argument("--config-dir", default="config", help="Carpeta de configuración")
    parser.add_argument("--club", default=CLUB_NOMBRE, help="Nombre del club")

    parser.add_argument("--source", choices=["auto", "local", "drive"], default="auto", help="Origen de datos")
    parser.add_argument("--drive-file-id", default="", help="ID del archivo en Google Drive")
    parser.add_argument("--drive-file-name", default="", help="Nombre del archivo en Google Drive")
    parser.add_argument("--drive-sheet", default="", help="Nombre de la hoja en Drive")
    parser.add_argument("--inventario-drive-limit", type=int, default=20, help="Nº de spreadsheets recientes a inventariar")

    parser.add_argument("--sin-filtro-estado", action="store_true", help="Desactiva el filtro por estado")
    parser.add_argument(
        "--estado-permitido",
        action="append",
        default=None,
        help="Estado permitido (repetible). Por defecto: Pedir",
    )

    parser.add_argument(
        "--marcar-pedido",
        action="store_true",
        help="Tras generar los Excel, marca en el origen las líneas incluidas como pedidas",
    )
    parser.add_argument("--estado-nuevo", default="PEDIDO", help="Estado a escribir al marcar (por defecto PEDIDO)")
    parser.add_argument("--fecha-pedido", default="", help="Fecha a escribir al marcar (por defecto hoy, DD/MM/AAAA)")
    parser.add_argument(
        "--confirmar-escritura",
        action="store_true",
        help="Escribe de verdad en el origen. Sin esta opción solo simula los cambios",
    )

    parser.add_argument(
        "--subir-drive",
        action="store_true",
        help="Sube los Excel generados a <carpeta destino>/<fecha>/ en Google Drive",
    )
    parser.add_argument(
        "--drive-carpeta-destino",
        default="1hjATjSexgjFClTyyNgWL4ayvPIY2LReS",
        help="Id o nombre de la carpeta contenedora en Drive (por defecto PEDIDOS ROPA)",
    )
    parser.add_argument(
        "--formato-carpeta-fecha",
        default="%Y%m%d",
        help="Formato strftime de la subcarpeta con la fecha (por defecto YYYYMMDD)",
    )
    parser.add_argument(
        "--prefijo-fecha-archivo",
        action="store_true",
        help="Antepone la fecha al nombre de cada fichero subido (YYYYMMDD nombre.xlsx)",
    )

    return parser.parse_args()


def main() -> None:
    args = parse_args()
    input_local = Path(args.input).resolve()
    output_dir = Path(args.output_dir).resolve()
    config_dir = Path(args.config_dir).resolve()

    estados = args.estado_permitido or ["Pedir"]
    aplicar_filtro_estado = not args.sin_filtro_estado

    input_resuelto, origen_meta, avisos_origen = resolver_origen_entrada(args, config_dir, output_dir, input_local)
    resultado = generar_archivos(
        input_path=input_resuelto,
        output_dir=output_dir,
        config_dir=config_dir,
        aplicar_filtro_estado=aplicar_filtro_estado,
        estados_permitidos=estados,
        origen_meta=origen_meta,
        avisos_origen=avisos_origen,
        club_nombre=args.club,
    )

    avisos = avisos_origen + resultado["avisos"]

    print("Proceso completado.")
    print(f"Origen usado: {origen_meta.get('origen', 'local')}")
    print(f"Entrada: {input_resuelto}")
    print(f"Salida: {output_dir}")
    print(f"Informe: {output_dir / 'informe_procesado.txt'}")
    print(f"Inventario Drive: {output_dir / 'inventario_drive.txt'}")

    if args.marcar_pedido:
        marcado = _ejecutar_marcado(args, resultado, config_dir, origen_meta, input_resuelto)
        if marcado.get("error"):
            print(f"\nNo se ha marcado nada: {marcado['error']}")
        else:
            modo = "SIMULACIÓN (sin escribir)" if marcado.get("simulado") else "ESCRITO"
            print(f"\nMarcado de pedido: {modo}")
            print(f"- Filas marcadas: {marcado.get('filas', 0)}")
            print(f"- Celdas afectadas: {marcado.get('celdas', 0)}")
            if marcado.get("destino"):
                print(f"- Destino: {marcado['destino']}")
            if marcado.get("simulado"):
                print("- Añade --confirmar-escritura para aplicar los cambios de verdad.")

    if args.subir_drive:
        try:
            subida = _subir_a_drive(args, resultado, datetime.now().strftime("%d-%m-%Y"))
            print("\nSubida a Google Drive:")
            print(f"- Carpeta: {subida.get('carpeta', '')}")
            print(f"- Enlace: {subida.get('enlace_carpeta', '')}")
            for f in subida.get("ficheros", []):
                estado = "actualizado" if f["actualizado"] else "nuevo"
                print(f"  · {f['nombre']} ({estado})")
        except DriveAccessError as exc:
            print(f"\nNo se ha podido subir a Drive: {exc}")
        except Exception as exc:
            print(f"\nNo se ha podido subir a Drive: {exc}")

    if avisos:
        print("\nAvisos detectados:")
        for aviso in avisos:
            print(f"- {aviso}")


if __name__ == "__main__":
    main()
