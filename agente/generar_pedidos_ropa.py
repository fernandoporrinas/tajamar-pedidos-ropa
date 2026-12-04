
def generar_pedidos_ropa(archivo_drive="", hoja="", estados_admitidos="", nota="", accion="Generar pedidos (revisión)", fecha_pedido="", columna_fecha="FECHA PEDIDO TIENDA", subir_drive="No", carpeta_destino="1hjATjSexgjFClTyyNgWL4ayvPIY2LReS"):
    import io, json, re, time, unicodedata
    from collections import defaultdict, OrderedDict
    from copy import copy
    from datetime import datetime

    out = {"pedido_john_smith": None, "pedido_joma": None, "origen": "", "lineas_leidas": 0,
           "lineas_procesadas": 0, "descartes_por_estado": "", "unidades_john_smith": 0,
           "unidades_joma": 0, "avisos": [], "error": "", "accion": "", "filas_pedido": [],
           "marcado": "", "filas_no_marcadas": [], "subida": ""}
    try:
        import requests
        from openpyxl import load_workbook
        from openpyxl.styles import Font, PatternFill, Alignment
        from abacusai import ApiClient, Blob
    except Exception as exc:
        out["error"] = f"No se pudieron cargar las librerías necesarias: {exc}"
        return out

    DEF_ID = "1Tij31hikNuOkAhc3nyIOrZFWk5deIntHKbivn7tQ51k"
    DEF_HOJA = "PEDIDOS ROPA"
    DEF_ESTADOS = ["Pedir"]
    TPL_JS_ID = "1EyiAd2wQEkzy2ZDKK-POZkH6kvfpDmrd"
    TPL_JOMA_ID = "1ImaYURnRNtUo6HMincKot4j7jYl_Degv"
    XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    ALIAS = {
        "equipo": ["equipo", "equipo/categoria", "categoria", "equipo categoria"],
        "jugador": ["nombre", "jugador", "nombre jugador"],
        "dorsal": ["numero", "dorsal", "n", "no", "nº"],
        "prenda": ["item", "prenda", "articulo", "producto"],
        "talla": ["talla", "size"],
        "cantidad": ["cantidad", "unidades", "uds", "qty"],
        "estado": ["estado", "estatus", "status"],
        "fecha": ["fecha pedido tienda", "fecha pedido", "fecha"],
    }
    JOMA_BLOQUES = [{'id': 'camiseta_reversible', 'nombre_producto': 'CAMISETA REVERSIBLE', 'palabras_clave': ['reversible', 'camiseta reversible'], 'columna_cantidad': 'B', 'columna_talla': 'C', 'fila_inicial': 6, 'fila_final': 14, 'tallas_orden': ['3XL', '2XL', 'XL', 'L', 'M', 'S', 'XS', '2XS', '3XS'], 'sin_talla': False}, {'id': 'pantalon_coleccion_rojo', 'nombre_producto': 'PANTALÓN COLECCIÓN ROJO', 'palabras_clave': ['pantalon entrenamiento', 'pantalon de entrenamiento', 'pantalon calentamiento', 'pantalon de calentamiento', 'pantalon coleccion rojo', 'pantalon coleccion'], 'columna_cantidad': 'E', 'columna_talla': 'F', 'fila_inicial': 6, 'fila_final': 14, 'tallas_orden': ['3XL', '2XL', 'XL', 'L', 'M', 'S', 'XS', '2XS', '3XS'], 'sin_talla': False}, {'id': 'pantalon_nilo', 'nombre_producto': 'PANTALÓN LARGO', 'palabras_clave': ['pantalon largo', 'pantalon largo'], 'columna_cantidad': 'H', 'columna_talla': 'I', 'fila_inicial': 6, 'fila_final': 12, 'tallas_orden': ['XL', 'L', 'M', 'S', 'XS', '2XS', '3XS'], 'sin_talla': False}, {'id': 'mochila', 'nombre_producto': 'Mochila 400235.600', 'palabras_clave': ['mochila'], 'columna_cantidad': 'K', 'columna_talla': '', 'fila_inicial': 6, 'fila_final': 6, 'tallas_orden': [], 'sin_talla': True}, {'id': 'anorak_trivor', 'nombre_producto': 'ANORAK', 'palabras_clave': ['anorak'], 'columna_cantidad': 'N', 'columna_talla': 'O', 'fila_inicial': 6, 'fila_final': 10, 'tallas_orden': ['2XL', 'XL', 'L', 'M'], 'sin_talla': False}, {'id': 'sudadera_olimpiada', 'nombre_producto': 'SUDADERA', 'palabras_clave': ['sudadera'], 'columna_cantidad': 'K', 'columna_talla': 'L', 'fila_inicial': 18, 'fila_final': 26, 'tallas_orden': ['3XL', '2XL', 'XL', 'L', 'M', 'S', 'XS', '2XS', '3XS'], 'sin_talla': False}]
    TALLAS_ORDEN = ["3XL", "2XL", "XL", "L", "M", "S", "XS", "2XS", "3XS"]
    MAPA_TALLAS = {"XXS": "2XS", "XXXS": "3XS", "XXL": "2XL", "XXXL": "3XL"}
    SERIGRAFIA = ["SUB22ORO", "SUB22PLATA", "LIGAVIPS", "VIPS"]
    # Plantilla John Smith: roja = B/C, blanca = D/E (según dibujos de la plantilla)
    COL = {("roja", "camiseta"): "B", ("roja", "pantalon"): "C", ("blanca", "camiseta"): "D", ("blanca", "pantalon"): "E"}

    def txt(v):
        if v is None:
            return ""
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        return str(v).strip()

    def clave(v):
        s = unicodedata.normalize("NFKD", txt(v).lower())
        s = "".join(c for c in s if not unicodedata.combining(c))
        s = re.sub(r"[/\-_.]", " ", s)
        return " ".join(s.split())

    def compacto(v):
        return re.sub(r"[^A-Z0-9]", "", clave(v).upper())

    def ntalla(v):
        t = txt(v).upper().replace(" ", "")
        return MAPA_TALLAS.get(t, t)

    # ---------- Drive ----------
    try:
        auth = ApiClient().get_user_connector_auth(service="GOOGLEDRIVEUSER").auth
        tok = auth.get("accessToken") or auth.get("access_token") or auth.get("token")
        if not tok:
            raise RuntimeError("sin token")
    except Exception as exc:
        out["error"] = f"Drive no autorizado o caducado: no hay acceso a Google Drive ({exc})."
        return out
    H = {"Authorization": f"Bearer {tok}"}

    def gget(url, params=None):
        r = None
        for i in range(3):
            r = requests.get(url, params=params, headers=H, timeout=90)
            if r.status_code in (429, 500, 502, 503):
                time.sleep(2 * (i + 1))
                continue
            return r
        return r

    def descargar(fid):
        m = gget(f"https://www.googleapis.com/drive/v3/files/{fid}",
                 {"fields": "id,name,mimeType", "supportsAllDrives": "true"})
        if m.status_code == 401:
            raise PermissionError("Drive no autorizado o caducado (HTTP 401).")
        if m.status_code != 200:
            raise FileNotFoundError(f"Archivo no encontrado o sin permisos (HTTP {m.status_code}).")
        meta = m.json()
        if meta["mimeType"] == "application/vnd.google-apps.spreadsheet":
            r = gget(f"https://www.googleapis.com/drive/v3/files/{fid}/export", {"mimeType": XLSX})
        elif meta["mimeType"].startswith("application/vnd.google-apps"):
            raise ValueError(f"«{meta['name']}» no es una hoja de cálculo.")
        else:
            r = gget(f"https://www.googleapis.com/drive/v3/files/{fid}", {"alt": "media", "supportsAllDrives": "true"})
        if r.status_code != 200:
            raise FileNotFoundError(f"No se pudo descargar «{meta['name']}» (HTTP {r.status_code}).")
        return meta, r.content

    ref = txt(archivo_drive)
    try:
        if not ref:
            fid = DEF_ID
        else:
            mm = re.search(r"/d/([A-Za-z0-9_-]+)", ref) or re.search(r"[?&]id=([A-Za-z0-9_-]+)", ref)
            if mm:
                fid = mm.group(1)
            elif re.fullmatch(r"[A-Za-z0-9_-]{25,}", ref):
                fid = ref
            else:
                q = ("name contains '" + ref.replace("'", "\\'") + "' and trashed = false and (mimeType = "
                     "'application/vnd.google-apps.spreadsheet' or mimeType = '" + XLSX + "')")
                s = gget("https://www.googleapis.com/drive/v3/files",
                         {"q": q, "orderBy": "modifiedTime desc", "fields": "files(id,name)", "pageSize": 10,
                          "includeItemsFromAllDrives": "true", "supportsAllDrives": "true"})
                files = [f for f in (s.json().get("files", []) if s.status_code == 200 else [])
                         if f["id"] not in (TPL_JS_ID, TPL_JOMA_ID)]
                if not files:
                    out["error"] = f"Archivo no encontrado: no hay ningún Excel en tu Drive que se llame «{ref}»."
                    return out
                fid = files[0]["id"]
                if len(files) > 1:
                    out["avisos"].append(f"Había {len(files)} archivos con «{ref}»; he usado el más reciente: «{files[0]['name']}».")
        meta, contenido = descargar(fid)
        libro = load_workbook(io.BytesIO(contenido), data_only=True)
    except Exception as exc:
        out["error"] = str(exc) if "Drive" in str(exc) or "Archivo" in str(exc) or "no es" in str(exc) else f"Archivo no encontrado o sin permisos: {exc}"
        return out

    hoja_ped = txt(hoja) or DEF_HOJA
    ws = None
    for n in libro.sheetnames:
        if n.strip().lower() == hoja_ped.strip().lower():
            ws = libro[n]
            hoja_ped = n
    if ws is None:
        out["error"] = f"Hoja inexistente: en «{meta['name']}» no hay ninguna hoja «{hoja_ped}». Hojas disponibles: {', '.join(libro.sheetnames)}."
        return out
    out["origen"] = f"{meta['name']} › {hoja_ped}"

    rows = list(ws.iter_rows(values_only=True))
    hidx = None
    for i, r in enumerate(rows[:30]):
        ks = [clave(c) for c in r]
        if any(k in ALIAS["prenda"] for k in ks) and any(k in ALIAS["talla"] for k in ks):
            hidx = i
            break
    if hidx is None:
        out["error"] = "Columnas no reconocidas: no encuentro una fila de cabecera con ITEM y TALLA."
        return out
    cab = [clave(c) for c in rows[hidx]]
    col = {}
    for campo, al in ALIAS.items():
        for j, k in enumerate(cab):
            if k in al:
                col[campo] = j
                break
    if "estado" not in col:
        out["error"] = "Columnas no reconocidas: la hoja no tiene columna ESTADO, así que no puedo filtrar."
        return out
    for c in ("equipo", "prenda", "talla"):
        if c not in col:
            out["error"] = f"Columnas no reconocidas: falta la columna {c.upper()}."
            return out

    # Columna de fecha del pedido: por nombre exacto y, si no existe, por alias.
    col_fecha = None
    objetivo_fecha = clave(columna_fecha)
    for j, k in enumerate(cab):
        if k == objetivo_fecha:
            col_fecha = j
            break
    if col_fecha is None:
        col_fecha = col.get("fecha")

    estados = [e.strip() for e in txt(estados_admitidos).split(",") if e.strip()] or DEF_ESTADOS
    est_ok = {compacto(e) for e in estados}
    leidas, aceptadas = [], []
    descartes = OrderedDict()
    for n, r in enumerate(rows[hidx + 1:], start=hidx + 2):
        if not any(txt(c) for c in r):
            continue
        g = lambda c: txt(r[col[c]]) if c in col and col[c] < len(r) else ""
        it = {k: g(k) for k in ALIAS}
        it["fila"] = n
        leidas.append(it)
        if compacto(it["estado"]) in est_ok:
            aceptadas.append(it)
        else:
            k = it["estado"].upper() or "vacío"
            descartes[k] = descartes.get(k, 0) + 1
    out["lineas_leidas"] = len(leidas)
    out["lineas_procesadas"] = len(aceptadas)
    tot_desc = sum(descartes.values())
    out["descartes_por_estado"] = f"{tot_desc}" + (" (" + " · ".join(f"{k}: {v}" for k, v in descartes.items()) + ")" if descartes else "")
    if not aceptadas:
        out["error"] = f"Ninguna línea con estado {', '.join(estados)} en {out['origen']} ({len(leidas)} leídas)."
        return out

    avisos = out["avisos"]
    generados = {}
    validas = []
    for it in aceptadas:
        quien = it["jugador"] or "sin nombre"
        if not it["prenda"]:
            avisos.append(f"Fila {it['fila']} ({quien}): línea incompleta, sin ITEM. No se ha pedido.")
            continue
        if not it["talla"] or it["talla"] in ("-",):
            avisos.append(f"Fila {it['fila']} ({quien}, {it['prenda']}): falta la talla. No se ha pedido.")
            continue
        try:
            q = int(float(it["cantidad"].replace(",", "."))) if it["cantidad"] else 1
        except ValueError:
            avisos.append(f"Fila {it['fila']} ({quien}): cantidad no válida «{it['cantidad']}». No se ha pedido.")
            continue
        if q <= 0:
            avisos.append(f"Fila {it['fila']} ({quien}): cantidad 0. No se ha pedido.")
            continue
        it["q"] = q
        it["t"] = ntalla(it["talla"])
        it["pn"] = clave(it["prenda"])
        validas.append(it)

    def es_js(pn):
        return "cubre" in pn or "equipacion" in pn or "camiseta juego" in pn or "pantalon juego" in pn

    js = [i for i in validas if es_js(i["pn"])]
    jm = [i for i in validas if not es_js(i["pn"])]

    def color(pn):
        if re.search(r"\broj[oa]s?\b", pn):
            return ["roja"]
        if re.search(r"\bblanc[oa]s?\b", pn):
            return ["blanca"]
        return None

    def bajar_tpl(fid, nombre):
        r = gget(f"https://www.googleapis.com/drive/v3/files/{fid}", {"alt": "media", "supportsAllDrives": "true"})
        if r is None or r.status_code != 200:
            raise RuntimeError(f"Plantilla no descargable: {nombre} (HTTP {getattr(r, 'status_code', '?')}).")
        return load_workbook(io.BytesIO(r.content))

    def estilo(ws, ref, dest, cols):
        if ref != dest:
            for c in cols:
                ws[f"{c}{dest}"]._style = copy(ws[f"{c}{ref}"]._style)

    fecha = datetime.now().strftime("%d/%m/%Y")
    fecha_archivo = datetime.now().strftime("%d-%m-%Y")

    def fechar(ws):
        ws["A1"] = f"Fecha: {fecha}"
        ws["A1"].font = Font(bold=True, size=10)
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center")

    def totales(wb, prov, items):
        if "Totales" in wb.sheetnames:
            wb.remove(wb["Totales"])
        t = wb.create_sheet("Totales")
        t["A1"] = f"Fecha: {fecha}" + (f" · {txt(nota)}" if txt(nota) else "")
        t["A1"].font = Font(bold=True, size=10)
        t["A2"] = "BALONCESTO TAJAMAR"; t["A2"].font = Font(bold=True, size=14)
        t["A3"] = f"Proveedor: {prov}"
        for c, v in zip("ABCDE", ("Equipo", "Jugador", "Nº", "Prenda", "Talla")):
            t[f"{c}5"] = v; t[f"{c}5"].font = Font(bold=True); t[f"{c}5"].fill = PatternFill("solid", fgColor="D9E1F2")
        t["F5"] = "Cantidad"; t["F5"].font = Font(bold=True); t["F5"].fill = PatternFill("solid", fgColor="D9E1F2")
        r = 6
        for i in sorted(items, key=lambda x: (x["equipo"], x["prenda"], x["jugador"])):
            for c, v in zip("ABCDEF", (i["equipo"], i["jugador"], i["dorsal"], i["prenda"], i["t"], i["q"])):
                t[f"{c}{r}"] = v
            r += 1
        t[f"A{r+1}"] = "Total unidades"; t[f"A{r+1}"].font = Font(bold=True)
        t[f"F{r+1}"] = sum(i["q"] for i in items); t[f"F{r+1}"].font = Font(bold=True)
        for c, w in zip("ABCDEF", (22, 32, 6, 30, 8, 10)):
            t.column_dimensions[c].width = w

    try:
        # ---------- John Smith ----------
        js_ok = []
        if js:
            wb = bajar_tpl(TPL_JS_ID, "plantilla John Smith")
            w = wb["Hoja 1"] if "Hoja 1" in wb.sheetnames else wb.worksheets[0]
            for c in "ABCDEGHJK":
                for r in range(4, 300):
                    w[f"{c}{r}"] = None
            filas_eq = []  # dicts: dorsal, cols{}
            cubres = {"sin": defaultdict(int), "con": defaultdict(int)}
            for i in js:
                pn = i["pn"]
                if "cubre" in pn:
                    k = "con" if any(s in compacto(i["equipo"]) for s in SERIGRAFIA) else "sin"
                    cubres[k][i["t"]] += i["q"]
                    js_ok.append(i)
                    continue
                cols = []
                if "camiseta" in pn or "pantalon" in pn:
                    piezas = [p for p in ("camiseta", "pantalon") if p in pn]
                    cl = color(pn)
                    if cl is None:
                        if re.search(r"\b(camisetas|pantalones)\b", pn):
                            cl = ["roja", "blanca"]
                        else:
                            avisos.append(f"Fila {i['fila']} ({i['jugador']}): «{i['prenda']}» no indica si es roja o blanca. No se ha pedido.")
                            continue
                elif "equipacion" in pn:
                    piezas = ["camiseta", "pantalon"]
                    cl = color(pn) or ["roja", "blanca"]
                else:
                    avisos.append(f"Fila {i['fila']} ({i['jugador']}): prenda no mapeada en John Smith «{i['prenda']}». No se ha pedido.")
                    continue
                for c_ in cl:
                    for p in piezas:
                        cols.append(COL[(c_, p)])
                dorsal = i["dorsal"] if i["dorsal"] not in ("", "-") else ""
                if not dorsal:
                    avisos.append(f"Fila {i['fila']} ({i['jugador']}, {i['prenda']}): sin dorsal; va en una fila sin número.")
                for _ in range(i["q"]):
                    destino = None
                    for f in filas_eq:
                        if f["dorsal"] == dorsal and f["jug"] == i["jugador"] and dorsal and not any(c in f["cols"] for c in cols):
                            destino = f
                            break
                    if destino is None:
                        destino = {"dorsal": dorsal, "jug": i["jugador"], "cols": {}}
                        filas_eq.append(destino)
                    for c in cols:
                        destino["cols"][c] = i["t"]
                js_ok.append(i)

            def kd(f):
                d = f["dorsal"]
                return (0, int(d), "") if d.isdigit() else (1, 0, d) if d else (2, 0, f["jug"])
            r = 4
            for f in sorted(filas_eq, key=kd):
                estilo(w, 4, r, "ABCDE")
                w[f"A{r}"] = int(f["dorsal"]) if f["dorsal"].isdigit() else (f["dorsal"] or None)
                for c, t in f["cols"].items():
                    w[f"{c}{r}"] = t
                for c in "BCDE":
                    if c not in f["cols"]:
                        w[f"{c}{r}"] = "-"
                r += 1
            for k, (ct, cq) in (("sin", ("G", "H")), ("con", ("J", "K"))):
                ks = sorted(cubres[k], key=lambda t: (TALLAS_ORDEN.index(t) if t in TALLAS_ORDEN else 99, t))
                r = 4
                for t in ks:
                    if t not in TALLAS_ORDEN:
                        avisos.append(f"Cubre: talla poco habitual «{t}»; revísala.")
                    estilo(w, 4, r, [ct, cq])
                    w[f"{ct}{r}"] = t
                    w[f"{cq}{r}"] = cubres[k][t]
                    r += 1
            if js_ok:
                fechar(w)
                totales(wb, "John Smith", js_ok)
                wb.active = 0
                b = io.BytesIO(); wb.save(b)
                nombre_js = f"pedido_john_smith_{fecha_archivo}.xlsx"
                generados[nombre_js] = b.getvalue()
                out["pedido_john_smith"] = Blob.from_contents(contents=b.getvalue(), filename=nombre_js, mime_type=XLSX)
        out["unidades_john_smith"] = sum(i["q"] for i in js_ok)

        # ---------- Joma ----------
        jm_ok = []
        if jm:
            wb = bajar_tpl(TPL_JOMA_ID, "plantilla Joma")
            w = wb["Hoja 1"] if "Hoja 1" in wb.sheetnames else wb.worksheets[0]
            for b_ in JOMA_BLOQUES:
                for r in range(b_["fila_inicial"], b_["fila_final"] + 1):
                    w[f"{b_['columna_cantidad']}{r}"] = None
            acc = defaultdict(int)
            for i in jm:
                blo = next((b_ for b_ in JOMA_BLOQUES if any(k in i["pn"] for k in b_["palabras_clave"])), None)
                if blo is None:
                    avisos.append(f"Fila {i['fila']} ({i['jugador']}): prenda no mapeada «{i['prenda']}» (talla {i['talla']}). No se ha pedido.")
                    continue
                if blo.get("sin_talla"):
                    fila = blo["fila_inicial"]
                else:
                    fila = None
                    for r in range(blo["fila_inicial"], blo["fila_final"] + 1):
                        if ntalla(w[f"{blo['columna_talla']}{r}"].value) == i["t"]:
                            fila = r
                            break
                    if fila is None:
                        avisos.append(f"Fila {i['fila']} ({i['jugador']}): la talla «{i['talla']}» no existe en {blo['nombre_producto']} de Joma. No se ha pedido.")
                        continue
                acc[(blo["columna_cantidad"], fila)] += i["q"]
                jm_ok.append(i)
            for (c, r), q in acc.items():
                w[f"{c}{r}"] = q
            if jm_ok:
                fechar(w)
                totales(wb, "Joma", jm_ok)
                wb.active = 0
                b = io.BytesIO(); wb.save(b)
                nombre_jm = f"pedido_joma_{fecha_archivo}.xlsx"
                generados[nombre_jm] = b.getvalue()
                out["pedido_joma"] = Blob.from_contents(contents=b.getvalue(), filename=nombre_jm, mime_type=XLSX)
        out["unidades_joma"] = sum(i["q"] for i in jm_ok)
    except Exception as exc:
        out["error"] = str(exc) if "Plantilla" in str(exc) else f"Fallo al rellenar las plantillas: {exc}"
        return out

    # ---------- Marcado como PEDIDO (solo tras el visto bueno a los Excel) ----------
    filas_pedido = sorted({i["fila"] for i in js_ok} | {i["fila"] for i in jm_ok})
    out["filas_pedido"] = filas_pedido
    incluidas = set(filas_pedido)
    out["filas_no_marcadas"] = [f for f in sorted({i["fila"] for i in aceptadas}) if f not in incluidas]

    es_marcar = compacto(accion).startswith("MARCAR")
    out["accion"] = "Marcar como PEDIDO" if es_marcar else "Generar pedidos (revisión)"

    if es_marcar:
        if not filas_pedido:
            out["marcado"] = "Sin líneas que marcar: no se ha incluido ninguna línea en los pedidos."
        elif col_fecha is None:
            out["marcado"] = "No se ha marcado: la hoja no tiene columna de fecha del pedido."
        else:
            from openpyxl.utils import get_column_letter
            letra_estado = get_column_letter(col["estado"] + 1)
            letra_fecha = get_column_letter(col_fecha + 1)
            fecha_txt = txt(fecha_pedido) or datetime.now().strftime("%d/%m/%Y")
            datos = [{"range": f"'{hoja_ped}'!{letra_estado}{f}", "values": [["PEDIDO"]]} for f in filas_pedido]
            datos += [{"range": f"'{hoja_ped}'!{letra_fecha}{f}", "values": [[fecha_txt]]} for f in filas_pedido]
            r = requests.post(
                f"https://sheets.googleapis.com/v4/spreadsheets/{fid}/values:batchUpdate",
                headers={**H, "Content-Type": "application/json"},
                json={"valueInputOption": "USER_ENTERED", "data": datos},
                timeout=90,
            )
            if r.status_code == 401:
                out["marcado"] = "No se ha marcado: el token de Drive no tiene permiso de escritura (HTTP 401)."
            elif r.status_code >= 400:
                out["marcado"] = f"No se ha marcado: Google Sheets devolvió HTTP {r.status_code} ({r.text[:200]})."
            else:
                celdas = r.json().get("totalUpdatedCells", 0)
                out["marcado"] = (f"Marcadas {len(filas_pedido)} líneas como PEDIDO con fecha {fecha_txt} "
                                  f"({celdas} celdas actualizadas).")

    # ---------- Subida a Drive: <carpeta destino>/<YYYYMMDD>/ ----------
    if compacto(subir_drive) in ("SI", "S", "YES", "TRUE", "1") and generados:
        try:
            def dpost(url, **kw):
                r = requests.post(url, headers={**H, "Content-Type": "application/json"}, timeout=90, **kw)
                if r.status_code >= 400:
                    raise RuntimeError(f"HTTP {r.status_code}: {r.text[:200]}")
                return r.json()

            def dget(url, params=None):
                r = gget(url, params)
                if r.status_code >= 400:
                    raise RuntimeError(f"HTTP {r.status_code}: {r.text[:200]}")
                return r.json()

            nombre_carpeta = datetime.now().strftime("%Y%m%d")
            q = (f"mimeType='application/vnd.google-apps.folder' and trashed=false "
                 f"and name='{nombre_carpeta}' and '{carpeta_destino}' in parents")
            halladas = dget("https://www.googleapis.com/drive/v3/files",
                            {"q": q, "fields": "files(id)", "pageSize": 5}).get("files", [])
            if halladas:
                carpeta_id = halladas[0]["id"]
            else:
                creada = dpost("https://www.googleapis.com/drive/v3/files?fields=id",
                               json={"name": nombre_carpeta,
                                     "mimeType": "application/vnd.google-apps.folder",
                                     "parents": [carpeta_destino]})
                carpeta_id = creada["id"]

            subidos = []
            for nombre, contenido in generados.items():
                frontera = "----tajamar" + str(abs(hash((nombre, len(contenido)))))
                cuerpo = (
                    f"--{frontera}\r\n"
                    f"Content-Type: application/json; charset=UTF-8\r\n\r\n"
                    f"{json.dumps({'name': nombre, 'parents': [carpeta_id]})}\r\n"
                    f"--{frontera}\r\n"
                    f"Content-Type: {XLSX}\r\n\r\n"
                ).encode("utf-8") + contenido + f"\r\n--{frontera}--\r\n".encode("utf-8")
                r = requests.post(
                    "https://www.googleapis.com/upload/drive/v3/files",
                    params={"uploadType": "multipart", "fields": "id,name,webViewLink"},
                    headers={**H, "Content-Type": f"multipart/related; boundary={frontera}"},
                    data=cuerpo, timeout=180,
                )
                if r.status_code >= 400:
                    raise RuntimeError(f"HTTP {r.status_code} al subir {nombre}: {r.text[:200]}")
                subidos.append(r.json().get("name", nombre))
            out["subida"] = (f"Subidos {len(subidos)} ficheros a la carpeta {nombre_carpeta}: "
                             f"{', '.join(subidos)}. "
                             f"https://drive.google.com/drive/folders/{carpeta_id}")
        except Exception as exc:
            out["subida"] = f"No se ha podido subir a Drive: {exc}"
    elif generados:
        out["subida"] = "Subida a Drive desactivada."

    return out
