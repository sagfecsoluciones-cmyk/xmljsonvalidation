
from fastapi import FastAPI, Request, UploadFile, File, Form, HTTPException
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.templating import Jinja2Templates
from pathlib import Path
from datetime import datetime
import json
import re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
REPORTS_DIR = BASE_DIR / "reports"
REPORTS_DIR.mkdir(exist_ok=True)

app = FastAPI(title="YARVIZ XML / JSON ANALYZER PRO")
templates = Jinja2Templates(directory=str(BASE_DIR / "templates"))

# ==========================================================
# WEB
# ==========================================================

@app.get("/", response_class=HTMLResponse)
def home(request: Request):
    return templates.TemplateResponse(request, "index.html")


@app.post("/generar")
async def generar(
    file_type: str = Form(...),
    current_file: UploadFile = File(...),
    previous_file: UploadFile | None = File(None)
):
    tipo = file_type.upper().strip()
    if tipo not in ["XML", "JSON"]:
        raise HTTPException(status_code=400, detail="Tipo de archivo inválido")

    actual_texto = (await current_file.read()).decode("utf-8", errors="replace")
    resultado = analizar_archivo(actual_texto, current_file.filename, tipo)

    nombre_anterior = "Inventario inicial 0"
    inventarios = {}

    if previous_file and previous_file.filename:
        nombre_anterior = previous_file.filename
        anterior_texto = (await previous_file.read()).decode("utf-8", errors="replace")
        # OPTIMIZADO: del archivo anterior solo tomamos ClaveProducto,
        # ClaveSubProducto y VolumenExistenciasMes. No analiza CFDIs,
        # recepciones, entregas, bitacora ni genera estructuras pesadas.
        inventarios = extraer_inventarios_anteriores(anterior_texto, tipo)

    for p in resultado["productos"]:
        p["inventario_inicial"] = inventarios.get(clave_producto(p), 0)
        calcular_producto(p)

    archivo = crear_excel(resultado, current_file.filename, nombre_anterior)

    return FileResponse(
        path=archivo,
        filename=archivo.name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


def analizar_archivo(texto: str, nombre: str, tipo: str):
    if tipo == "XML":
        return analizar_xml(texto, nombre)
    return analizar_json(texto, nombre)


# ==========================================================
# CATALOGOS COMO VBA
# ==========================================================

def unidad_legible(unidad):
    u = str(unidad or "").strip().upper()
    return {
        "UM03": "LITROS",
        "UM01": "BARRILES",
        "UM02": "PIES CUBICOS",
        "UM04": "METROS CUBICOS",
    }.get(u, str(unidad or ""))


def descripcion_producto(cp):
    cp = str(cp or "").strip().upper()
    return {
        "PR03": "Diesel",
        "PR07": "Gasolina",
        "PR08": "Petroleo",
        "PR09": "Gas Natural",
        "PR11": "Turbosina",
        "PR12": "Gas L.P.",
        "PR13": "Combustoleo",
        "PR15": "Bioenergetico",
        "PR16": "Gasoleo",
        "PR17": "Naftas",
        "PR18": "Gasavion",
        "PR19": "Hidratos de metano",
        "PR10": "Condensado",
        "PR14": "Propano",
        "PR20": "Otros",
    }.get(cp, "")


def descripcion_subproducto(cp, sp):
    key = f"{str(cp or '').strip().upper()}-{str(sp or '').strip().upper()}"
    catalogo = {
        "PR03-SP18": "Diesel automotriz",
        "PR03-SP19": "Diesel marino",
        "PR03-SP22": "IFO 380",
        "PR03-SP23": "Diesel industrial",
        "PR03-SP24": "Diesel de Ultra Bajo Azufre (DUBA)",
        "PR03-SP25": "Diesel agricola",
        "PR07-SP16": "Gasolina regular menor a 91 octanos",
        "PR07-SP17": "Gasolina premium mayor o igual a 91 octanos",
        "PR08-SP1": "Super-ligero/Dulce",
        "PR08-SP2": "Super-ligero/Semi-amargo",
        "PR08-SP3": "Super-ligero/Amargo",
        "PR08-SP4": "Ligero/Dulce",
        "PR08-SP5": "Ligero/Semi-amargo",
        "PR08-SP6": "Ligero/Amargo",
        "PR08-SP7": "Mediano/Dulce",
        "PR08-SP8": "Mediano/Semi-amargo",
        "PR08-SP9": "Mediano/Amargo",
        "PR08-SP10": "Pesado/Dulce",
        "PR08-SP11": "Pesado/Semi-amargo",
        "PR08-SP12": "Pesado/Amargo",
        "PR08-SP13": "Extra-pesado/Dulce",
        "PR08-SP14": "Extra-pesado/Semi-amargo",
        "PR08-SP15": "Extra-pesado/Amargo",
        "PR09-SP27": "Gas natural vehicular comprimido",
        "PR09-SP28": "Gas natural comprimido",
        "PR09-SP29": "Gas natural licuado",
        "PR09-SP37": "Liquidos del gas natural",
        "PR09-SP38": "Gas natural sin procesar",
        "PR09-SP41": "Gas natural procesado",
        "PR09-SP42": "Metano",
        "PR09-SP43": "Butano",
        "PR09-SP44": "Etano",
        "PR09-SP47": "Gasolina natural",
        "PR11-SP34": "JET-A",
        "PR11-SP35": "JET-A1",
        "PR12-": "No debe existir",
        "PR13-SP30": "Combustoleo menor o igual a 1% de azufre",
        "PR13-SP31": "Combustoleo mayor a 1% y menor a 3% de azufre",
        "PR13-SP32": "Combustoleo mayor o igual a 3% y menor a 4.4% de azufre",
        "PR13-SP33": "IFO 180",
        "PR13-SP20": "Otros",
        "PR15-SP21": "Biodiesel",
        "PR15-SP36": "Bioturbosina",
        "PR15-SP39": "Etanol anhidro contenido maximo de 10% como oxigenante en gasolinas Regular",
        "PR15-SP40": "Etanol anhidro contenido maximo de 10% como oxigenante en gasolinas Premium",
        "PR16-SP48": "Gasoleo domestico",
        "PR17-SP45": "Naftas pesadas",
        "PR17-SP46": "Naftas ligeras",
        "PR18-SP26": "Gasavion",
        "PR19-SP42": "Metano",
        "PR10-": "No debe existir",
        "PR14-": "No debe existir",
        "PR20-SP20": "Otros",
        "PR20-SP49": "MTBE",
    }
    return catalogo.get(key, "")


def unidad_catalogo(cp, sp):
    cp = str(cp or "").strip().upper()
    sp = str(sp or "").strip().upper()
    if cp in ("PR08", "PR10"):
        return "BARRILES"
    if cp == "PR09":
        return "PIES CUBICOS" if sp == "SP38" else "METROS CUBICOS"
    if cp == "PR19":
        return "PIES CUBICOS"
    return "LITROS"


def nombre_producto_catalogo(cp, sp, marca=""):
    dsp = descripcion_subproducto(cp, sp)
    if dsp:
        return dsp
    return str(marca or f"{cp} {sp}").strip()



# ==========================================================
# INVENTARIO ANTERIOR OPTIMIZADO
# ==========================================================

def extraer_inventarios_anteriores(texto: str, tipo: str):
    """
    Extrae únicamente:
    - ClaveProducto
    - ClaveSubProducto
    - VolumenExistenciasMes / ValorNumerico

    Esto hace que el archivo anterior se procese mucho más rápido.
    No toca el análisis completo del archivo actual.
    """
    tipo = str(tipo or "").upper().strip()
    if tipo == "XML":
        return extraer_inventarios_anteriores_xml(texto)
    if tipo == "JSON":
        return extraer_inventarios_anteriores_json(texto)
    return {}


def extraer_inventarios_anteriores_xml(xml: str):
    inventarios = {}

    for prod_xml in bloques(xml, "PRODUCTO"):
        cp = etiqueta(prod_xml, "ClaveProducto")
        sp = etiqueta(prod_xml, "ClaveSubProducto")
        control = bloque(prod_xml, "CONTROLDEEXISTENCIAS")
        volumen = numero(etiqueta(bloque(control, "VolumenExistenciasMes"), "ValorNumerico"))
        inventarios[f"{cp}|{sp}"] = volumen

    return inventarios


def extraer_inventarios_anteriores_json(texto: str):
    inventarios = {}

    data = json.loads(texto)
    productos_data = data.get("PRODUCTO") or data.get("Producto") or data.get("Productos") or data.get("productos") or []

    if isinstance(productos_data, dict):
        productos_data = [productos_data]

    for prod in productos_data:
        cp = str(prod.get("ClaveProducto", ""))
        sp = str(prod.get("ClaveSubProducto", ""))

        reporte = prod.get("REPORTEDEVOLUMENMENSUAL") or prod.get("ReporteDeVolumenMensual") or {}
        control = reporte.get("CONTROLDEEXISTENCIAS") or reporte.get("ControlDeExistencias") or {}

        volumen = numero(valor_numerico(control.get("VolumenExistenciasMes")))
        inventarios[f"{cp}|{sp}"] = volumen

    return inventarios


# ==========================================================
# XML PARSER RAPIDO
# ==========================================================

def limpiar_xml_valor(valor: str):
    valor = re.sub(r"<[^>]+>", "", valor or "")
    return (
        valor.replace("&amp;", "&")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", '"')
        .replace("&apos;", "'")
        .strip()
    )


def etiqueta(texto: str, nombre: str):
    patron = rf"<(?:\w+:)?{nombre}\b[^>]*>([\s\S]*?)</(?:\w+:)?{nombre}>"
    m = re.search(patron, texto or "", re.IGNORECASE)
    return limpiar_xml_valor(m.group(1)) if m else ""


def bloque(texto: str, nombre: str):
    patron = rf"<(?:\w+:)?{nombre}\b[^>]*>[\s\S]*?</(?:\w+:)?{nombre}>"
    m = re.search(patron, texto or "", re.IGNORECASE)
    return m.group(0) if m else ""


def bloques(texto: str, nombre: str):
    patron = rf"<(?:\w+:)?{nombre}\b[^>]*>[\s\S]*?</(?:\w+:)?{nombre}>"
    return re.findall(patron, texto or "", re.IGNORECASE)


def etiquetas_directas(texto: str):
    # Campos directos sin anidados importantes para Otros Campos.
    out = {}
    for m in re.finditer(r"<(?:\w+:)?([A-Za-z0-9_]+)\b[^>]*>([\s\S]*?)</(?:\w+:)?\1>", texto or "", re.IGNORECASE):
        name = m.group(1)
        value = limpiar_xml_valor(m.group(2))
        if value:
            out[name] = value
    return out


def analizar_xml(xml: str, nombre_archivo: str):
    general = {
        "tipo_archivo": "XML",
        "archivo": nombre_archivo,
        "version": etiqueta(xml, "Version"),
        "rfc_contribuyente": etiqueta(xml, "RfcContribuyente"),
        "rfc_representante_legal": etiqueta(xml, "RfcRepresentanteLegal"),
        "rfc_proveedor": etiqueta(xml, "RfcProveedor"),
        "tipo_caracter": etiqueta(xml, "TipoCaracter"),
        "modalidad_permiso": etiqueta(xml, "ModalidadPermiso"),
        "num_permiso": etiqueta(xml, "NumPermiso"),
        "clave_instalacion": etiqueta(xml, "ClaveInstalacion"),
        "descripcion_instalacion": etiqueta(xml, "DescripcionInstalacion"),
        "numero_tanques": etiqueta(xml, "NumeroTanques"),
        "numero_dispensarios": etiqueta(xml, "NumeroDispensarios"),
        "fecha_reporte": etiqueta(xml, "FechaYHoraReporteMes"),
    }

    productos = []
    cfdis = []
    bitacora = []

    for i, prod_xml in enumerate(bloques(xml, "PRODUCTO"), start=1):
        cp = etiqueta(prod_xml, "ClaveProducto")
        sp = etiqueta(prod_xml, "ClaveSubProducto")
        marca = etiqueta(prod_xml, "MarcaComercial")

        control = bloque(prod_xml, "CONTROLDEEXISTENCIAS")
        recepciones = bloque(prod_xml, "RECEPCIONES")
        entregas = bloque(prod_xml, "ENTREGAS")

        p = {
            "numero_producto": i,
            "nombre_producto": nombre_producto_catalogo(cp, sp, marca),
            "clave_producto": cp,
            "descripcion_producto": descripcion_producto(cp),
            "clave_subproducto": sp,
            "descripcion_subproducto": descripcion_subproducto(cp, sp),
            "marca_comercial": marca,
            "unidad_catalogo": unidad_catalogo(cp, sp),

            "inventario_inicial": 0,
            "volumen_existencias_mes": numero(etiqueta(bloque(control, "VolumenExistenciasMes"), "ValorNumerico")),
            "fecha_medicion_mes": etiqueta(control, "FechaYHoraEstaMedicionMes"),

            "total_recepciones_mes": numero(etiqueta(recepciones, "TotalRecepcionesMes")),
            "suma_volumen_recepcion_mes": numero(etiqueta(bloque(recepciones, "SumaVolumenRecepcionMes"), "ValorNumerico")),
            "um_recepcion": unidad_legible(etiqueta(bloque(recepciones, "SumaVolumenRecepcionMes"), "UM")),
            "total_documentos_recepcion_mes": numero(etiqueta(recepciones, "TotalDocumentosMes")),
            "importe_total_recepciones_mensual": numero(etiqueta(recepciones, "ImporteTotalRecepcionesMensual")),

            "total_entregas_mes": numero(etiqueta(entregas, "TotalEntregasMes")),
            "suma_volumen_entregado_mes": numero(etiqueta(bloque(entregas, "SumaVolumenEntregadoMes"), "ValorNumerico")),
            "um_entrega": unidad_legible(etiqueta(bloque(entregas, "SumaVolumenEntregadoMes"), "UM")),
            "total_documentos_entregas_mes": numero(etiqueta(entregas, "TotalDocumentosMes")),
            "importe_total_entregas_mes": numero(etiqueta(entregas, "ImporteTotalEntregasMes")),

            "suma_cfdi_recepcion_volumen": 0,
            "suma_cfdi_entrega_volumen": 0,
            "suma_cfdi_recepcion_importe": 0,
            "suma_cfdi_entrega_importe": 0,
            "documentos_recepcion_cfdi": 0,
            "documentos_entrega_cfdi": 0,
        }

        extraer_cfdis_xml(recepciones, "RECEPCIONES", "Recepciones", p, cfdis)
        extraer_cfdis_xml(entregas, "ENTREGAS", "Entregas", p, cfdis)
        calcular_producto(p)
        productos.append(p)

    for b in bloques(xml, "BITACORAMENSUAL"):
        bitacora.append({
            "Numero Registro": etiqueta(b, "NumeroRegistro"),
            "Fecha y Hora Evento": etiqueta(b, "FechaYHoraEvento"),
            "Usuario Responsable": etiqueta(b, "UsuarioResponsable"),
            "Tipo Evento": etiqueta(b, "TipoEvento"),
            "Descripcion Evento": etiqueta(b, "DescripcionEvento"),
            "Identificacion Componente Alarma": etiqueta(b, "IdentificacionComponenteAlarma"),
        })

    return {"general": general, "productos": productos, "cfdis": cfdis, "bitacora": bitacora}


def importe_cfdi_xml(cfdi_bloque):
    # Igual que macro: toma el primer importe/precio presente.
    for campo in [
        "PrecioVentaOCompraOContrap", "PrecioCompra", "Contraprestacion",
        "TarifaDeTransporte", "TarifaDeAlmacenamiento", "CargoPorCapacidadAlmac",
        "CargoPorUsoAlmac", "CargoVolumetricoAlmac", "Descuento",
        "PrecioDeVentaAlPublico", "PrecioVenta"
    ]:
        val = etiqueta(cfdi_bloque, campo)
        if str(val).strip() != "":
            return numero(val)
    return 0


def otros_campos_xml(bloque_txt, conocidos):
    campos = etiquetas_directas(bloque_txt)
    partes = []
    for k, v in campos.items():
        if k not in conocidos:
            partes.append(f"{k}={v}")
    return "; ".join(partes)


def extraer_cfdis_xml(bloque_operacion: str, seccion: str, seccion_label: str, producto: dict, cfdis: list):
    for nacional in bloques(bloque_operacion, "NACIONAL"):
        rfc = etiqueta(nacional, "RfcClienteOProveedor")
        nombre = etiqueta(nacional, "NombreClienteOProveedor")
        permiso = etiqueta(nacional, "PermisoClienteOProveedor")

        for c in bloques(nacional, "CFDIs"):
            volumen = numero(etiqueta(bloque(c, "VolumenDocumentado"), "ValorNumerico"))
            importe = importe_cfdi_xml(c)

            if seccion == "RECEPCIONES":
                producto["suma_cfdi_recepcion_volumen"] += volumen
                producto["suma_cfdi_recepcion_importe"] += importe
                producto["documentos_recepcion_cfdi"] += 1
                lineas_rec = 1
                lineas_ent = 0
            else:
                producto["suma_cfdi_entrega_volumen"] += volumen
                producto["suma_cfdi_entrega_importe"] += importe
                producto["documentos_entrega_cfdi"] += 1
                lineas_rec = 0
                lineas_ent = 1

            row = {
                "Clave Producto": producto["clave_producto"],
                "Descripcion Producto": producto["descripcion_producto"],
                "Clave Subproducto": producto["clave_subproducto"],
                "Descripcion Subproducto": producto["descripcion_subproducto"],
                "Marca Comercial": producto["marca_comercial"],
                "Seccion": seccion_label,
                "Tipo Registro": "DETALLE",
                "Tipo Complemento": "Complemento_Expendio",
                "RFC Cliente/Proveedor": rfc,
                "Nombre Cliente/Proveedor": nombre,
                "Permiso Cliente/Proveedor": permiso,
                "CFDI UUID": etiqueta(c, "CFDI"),
                "Tipo CFDI": etiqueta(c, "TipoCFDI"),
                "Fecha y Hora Transaccion": etiqueta(c, "FechaYHoraTransaccion"),
                "Volumen Documentado": volumen,
                "Unidad": unidad_legible(etiqueta(bloque(c, "VolumenDocumentado"), "UM")),
                "Importe": importe,
                "Lineas Documento": 1,
                "Lineas Doc. Recepcion": lineas_rec,
                "Lineas Doc. Entrega": lineas_ent,
                "PrecioVentaOCompraOContrap": etiqueta(c, "PrecioVentaOCompraOContrap"),
                "PrecioCompra": etiqueta(c, "PrecioCompra"),
                "Contraprestacion": etiqueta(c, "Contraprestacion"),
                "TarifaDeTransporte": etiqueta(c, "TarifaDeTransporte"),
                "TarifaDeAlmacenamiento": etiqueta(c, "TarifaDeAlmacenamiento"),
                "CargoPorCapacidadAlmac": etiqueta(c, "CargoPorCapacidadAlmac"),
                "CargoPorUsoAlmac": etiqueta(c, "CargoPorUsoAlmac"),
                "CargoVolumetricoAlmac": etiqueta(c, "CargoVolumetricoAlmac"),
                "Descuento": etiqueta(c, "Descuento"),
                "PrecioDeVentaAlPublico": etiqueta(c, "PrecioDeVentaAlPublico"),
                "PrecioVenta": etiqueta(c, "PrecioVenta"),
                "Otros Campos CFDI": otros_campos_xml(c, {
                    "CFDI","TipoCFDI","FechaYHoraTransaccion","VolumenDocumentado","ValorNumerico","UM",
                    "PrecioVentaOCompraOContrap","PrecioCompra","Contraprestacion","TarifaDeTransporte",
                    "TarifaDeAlmacenamiento","CargoPorCapacidadAlmac","CargoPorUsoAlmac",
                    "CargoVolumetricoAlmac","Descuento","PrecioDeVentaAlPublico","PrecioVenta"
                }),
                "Otros Campos Nacional": otros_campos_xml(nacional, {
                    "RfcClienteOProveedor","NombreClienteOProveedor","PermisoClienteOProveedor","CFDIs"
                }),
            }
            cfdis.append(row)


# ==========================================================
# JSON parser compatible
# ==========================================================

def analizar_json(texto: str, nombre_archivo: str):
    data = json.loads(texto)
    general = {
        "tipo_archivo": "JSON",
        "archivo": nombre_archivo,
        "version": data.get("Version", ""),
        "rfc_contribuyente": str(data.get("RfcContribuyente", "")),
        "rfc_representante_legal": str(data.get("RfcRepresentanteLegal", "")),
        "rfc_proveedor": str(data.get("RfcProveedor", data.get("RfcProveedorCertificado", ""))),
        "tipo_caracter": str(data.get("TipoCaracter", "")),
        "modalidad_permiso": str(data.get("ModalidadPermiso", "")),
        "num_permiso": str(data.get("NumPermiso", "")),
        "clave_instalacion": str(data.get("ClaveInstalacion", "")),
        "descripcion_instalacion": str(data.get("DescripcionInstalacion", "")),
        "numero_tanques": str(data.get("NumeroTanques", "")),
        "numero_dispensarios": str(data.get("NumeroDispensarios", "")),
        "fecha_reporte": str(data.get("FechaYHoraReporteMes", "")),
    }

    productos_data = data.get("PRODUCTO") or data.get("Producto") or data.get("Productos") or data.get("productos") or []
    if isinstance(productos_data, dict):
        productos_data = [productos_data]

    productos = []
    cfdis = []
    for i, prod in enumerate(productos_data, start=1):
        p = extraer_producto_json(prod, i, cfdis)
        calcular_producto(p)
        productos.append(p)

    bit = data.get("BITACORA") or data.get("Bitacora") or []
    bitacora = []
    if isinstance(bit, dict):
        bit = [bit]
    for item in bit:
        b = item.get("BITACORAMENSUAL", item) if isinstance(item, dict) else {}
        bitacora.append({
            "Numero Registro": b.get("NumeroRegistro", ""),
            "Fecha y Hora Evento": b.get("FechaYHoraEvento", ""),
            "Usuario Responsable": b.get("UsuarioResponsable", ""),
            "Tipo Evento": b.get("TipoEvento", ""),
            "Descripcion Evento": b.get("DescripcionEvento", ""),
            "Identificacion Componente Alarma": b.get("IdentificacionComponenteAlarma", ""),
        })

    return {"general": general, "productos": productos, "cfdis": cfdis, "bitacora": bitacora}


def valor_numerico(obj):
    if isinstance(obj, dict):
        return obj.get("ValorNumerico", obj.get("valorNumerico", ""))
    return obj


def extraer_producto_json(prod: dict, indice: int, cfdis: list):
    reporte = prod.get("REPORTEDEVOLUMENMENSUAL") or prod.get("ReporteDeVolumenMensual") or {}
    control = reporte.get("CONTROLDEEXISTENCIAS") or reporte.get("ControlDeExistencias") or {}
    recepciones = reporte.get("RECEPCIONES") or reporte.get("Recepciones") or {}
    entregas = reporte.get("ENTREGAS") or reporte.get("Entregas") or {}

    cp = str(prod.get("ClaveProducto", ""))
    sp = str(prod.get("ClaveSubProducto", ""))
    marca = str(prod.get("MarcaComercial", ""))

    p = {
        "numero_producto": indice,
        "nombre_producto": nombre_producto_catalogo(cp, sp, marca),
        "clave_producto": cp,
        "descripcion_producto": descripcion_producto(cp),
        "clave_subproducto": sp,
        "descripcion_subproducto": descripcion_subproducto(cp, sp),
        "marca_comercial": marca,
        "unidad_catalogo": unidad_catalogo(cp, sp),

        "inventario_inicial": 0,
        "volumen_existencias_mes": numero(valor_numerico(control.get("VolumenExistenciasMes"))),
        "fecha_medicion_mes": str(control.get("FechaYHoraEstaMedicionMes", "")),

        "total_recepciones_mes": numero(recepciones.get("TotalRecepcionesMes")),
        "suma_volumen_recepcion_mes": numero(valor_numerico(recepciones.get("SumaVolumenRecepcionMes"))),
        "um_recepcion": unidad_legible((recepciones.get("SumaVolumenRecepcionMes") or {}).get("UM","")) if isinstance(recepciones.get("SumaVolumenRecepcionMes"), dict) else "",
        "total_documentos_recepcion_mes": numero(recepciones.get("TotalDocumentosMes")),
        "importe_total_recepciones_mensual": numero(recepciones.get("ImporteTotalRecepcionesMensual")),

        "total_entregas_mes": numero(entregas.get("TotalEntregasMes")),
        "suma_volumen_entregado_mes": numero(valor_numerico(entregas.get("SumaVolumenEntregadoMes"))),
        "um_entrega": unidad_legible((entregas.get("SumaVolumenEntregadoMes") or {}).get("UM","")) if isinstance(entregas.get("SumaVolumenEntregadoMes"), dict) else "",
        "total_documentos_entregas_mes": numero(entregas.get("TotalDocumentosMes")),
        "importe_total_entregas_mes": numero(entregas.get("ImporteTotalEntregasMes")),

        "suma_cfdi_recepcion_volumen": 0,
        "suma_cfdi_entrega_volumen": 0,
        "suma_cfdi_recepcion_importe": 0,
        "suma_cfdi_entrega_importe": 0,
        "documentos_recepcion_cfdi": 0,
        "documentos_entrega_cfdi": 0,
    }

    extraer_cfdis_json(recepciones, "RECEPCIONES", "Recepciones", p, cfdis)
    extraer_cfdis_json(entregas, "ENTREGAS", "Entregas", p, cfdis)
    return p


def extraer_cfdis_json(bloque_operacion: dict, seccion: str, seccion_label: str, producto: dict, cfdis: list):
    complemento = bloque_operacion.get("Complemento", {}) if isinstance(bloque_operacion, dict) else {}
    exp = complemento.get("Complemento_Expendio", complemento.get("ComplementoExpendio", {}))
    nacionales = exp.get("NACIONAL") or exp.get("Nacional") or []
    if isinstance(nacionales, dict):
        nacionales = [nacionales]

    optional = [
        "PrecioVentaOCompraOContrap","PrecioCompra","Contraprestacion","TarifaDeTransporte",
        "TarifaDeAlmacenamiento","CargoPorCapacidadAlmac","CargoPorUsoAlmac",
        "CargoVolumetricoAlmac","Descuento","PrecioDeVentaAlPublico","PrecioVenta"
    ]

    for nacional in nacionales:
        lista = nacional.get("CFDIs") or nacional.get("Cfdis") or []
        if isinstance(lista, dict):
            lista = [lista]
        for c in lista:
            volumen = numero(valor_numerico(c.get("VolumenDocumentado")))
            importe = 0
            for campo in optional:
                if str(c.get(campo, "")).strip() != "":
                    importe = numero(c.get(campo))
                    break

            if seccion == "RECEPCIONES":
                producto["suma_cfdi_recepcion_volumen"] += volumen
                producto["suma_cfdi_recepcion_importe"] += importe
                producto["documentos_recepcion_cfdi"] += 1
                lineas_rec, lineas_ent = 1, 0
            else:
                producto["suma_cfdi_entrega_volumen"] += volumen
                producto["suma_cfdi_entrega_importe"] += importe
                producto["documentos_entrega_cfdi"] += 1
                lineas_rec, lineas_ent = 0, 1

            row = {
                "Clave Producto": producto["clave_producto"],
                "Descripcion Producto": producto["descripcion_producto"],
                "Clave Subproducto": producto["clave_subproducto"],
                "Descripcion Subproducto": producto["descripcion_subproducto"],
                "Marca Comercial": producto["marca_comercial"],
                "Seccion": seccion_label,
                "Tipo Registro": "DETALLE",
                "Tipo Complemento": "Complemento_Expendio",
                "RFC Cliente/Proveedor": str(nacional.get("RfcClienteOProveedor","")),
                "Nombre Cliente/Proveedor": str(nacional.get("NombreClienteOProveedor","")),
                "Permiso Cliente/Proveedor": str(nacional.get("PermisoClienteOProveedor","")),
                "CFDI UUID": str(c.get("CFDI","")),
                "Tipo CFDI": str(c.get("TipoCFDI","")),
                "Fecha y Hora Transaccion": str(c.get("FechaYHoraTransaccion","")),
                "Volumen Documentado": volumen,
                "Unidad": unidad_legible((c.get("VolumenDocumentado") or {}).get("UM","")) if isinstance(c.get("VolumenDocumentado"), dict) else "",
                "Importe": importe,
                "Lineas Documento": 1,
                "Lineas Doc. Recepcion": lineas_rec,
                "Lineas Doc. Entrega": lineas_ent,
                "Otros Campos CFDI": "",
                "Otros Campos Nacional": "",
            }
            for campo in optional:
                row[campo] = c.get(campo, "")
            cfdis.append(row)


# ==========================================================
# CALCULOS
# ==========================================================

def clave_producto(p):
    return f"{p.get('clave_producto', '')}|{p.get('clave_subproducto', '')}"


def calcular_producto(p):
    inv = numero(p.get("inventario_inicial"))
    rec = numero(p.get("suma_volumen_recepcion_mes"))
    ent = numero(p.get("suma_volumen_entregado_mes"))
    existencia_reportada = numero(p.get("volumen_existencias_mes"))

    p["existencia_final_calculada"] = inv + rec - ent
    # En VBA la discrepancia principal de tabla detalle es invFinal - (invAnt + Rec - Ent)
    p["discrepancia_medicion"] = existencia_reportada - p["existencia_final_calculada"]

    p["discrepancia_documental_recepcion"] = numero(p.get("suma_volumen_recepcion_mes")) - numero(p.get("suma_cfdi_recepcion_volumen"))
    p["discrepancia_documental_entrega"] = numero(p.get("suma_volumen_entregado_mes")) - numero(p.get("suma_cfdi_entrega_volumen"))

    p["pct_discrepancia_medicion"] = porcentaje(p["discrepancia_medicion"], p["existencia_final_calculada"])
    p["pct_doc_recepcion"] = porcentaje(p["discrepancia_documental_recepcion"], p["suma_volumen_recepcion_mes"])
    p["pct_doc_entrega"] = porcentaje(p["discrepancia_documental_entrega"], p["suma_volumen_entregado_mes"])


def porcentaje(valor, base):
    base = numero(base)
    if base == 0:
        return 0
    return (numero(valor) / base) * 100


# ==========================================================
# EXCEL PRO, MISMA ESTRUCTURA VBA
# ==========================================================

def crear_excel(resultado: dict, nombre_actual: str, nombre_anterior: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "INFORMACION GENERAL"

    hoja_info(ws, resultado, nombre_actual, nombre_anterior)
    hoja_productos(wb, resultado["productos"])
    hoja_cfdis_nacional(wb, resultado["productos"], resultado["cfdis"])
    hoja_bitacora(wb, resultado.get("bitacora", []))
    hoja_graficas(wb, resultado["productos"])

    nombre = f"YARVIZ_REPORTE_{resultado['general']['tipo_archivo']}_{limpiar_nombre(resultado['general'].get('rfc_contribuyente') or 'SIN_RFC')}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    ruta = REPORTS_DIR / nombre
    wb.save(ruta)
    return ruta


def hoja_info(ws, resultado, nombre_actual, nombre_anterior):
    g = resultado["general"]
    datos = [
        ["INFORMACION GENERAL DEL XML/JSON", ""],
        ["Archivo actual", nombre_actual],
        ["Version", g.get("version","")],
        ["RFC Contribuyente", g.get("rfc_contribuyente","")],
        ["RFC Representante Legal", g.get("rfc_representante_legal","")],
        ["RFC Proveedor", g.get("rfc_proveedor","")],
        ["Tipo Caracter", g.get("tipo_caracter","")],
        ["Modalidad Permiso", g.get("modalidad_permiso","")],
        ["Numero Permiso", g.get("num_permiso","")],
        ["Clave Instalacion", g.get("clave_instalacion","")],
        ["Descripcion Instalacion", g.get("descripcion_instalacion","")],
        ["Numero Tanques", g.get("numero_tanques","")],
        ["Numero Dispensarios", g.get("numero_dispensarios","")],
        ["Fecha y Hora Reporte Mes", g.get("fecha_reporte","")],
        ["Archivo anterior / inventario inicial", nombre_anterior],
        ["Fecha generacion", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
    ]
    for row in datos:
        ws.append(row)
    ws.merge_cells("A1:B1")
    title_style(ws["A1"])
    style_header(ws, 2)
    apply_basic_table_style(ws)
    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 65


def hoja_productos(wb, productos):
    ws = wb.create_sheet("Productos")

    ws.merge_cells("A1:W1")
    ws["A1"] = "PRODUCTOS Y DISCREPANCIAS VOLUMETRICAS XML/JSON"
    title_style(ws["A1"])

    group_headers = [
        ("A2:H2", "Datos Generales y Existencias Reportadas en XML/JSON", "D9D9D9"),
        ("I2:N2", "Valores Reportados en Recepciones", "70AD47"),
        ("O2:T2", "Valores Reportados en Entregas", "5B9BD5"),
        ("U2:U2", "Inventario Inicial", "D9D9D9"),
        ("V2:V2", "Discrepancia Medicion", "FFC000"),
        ("W2:W2", "Discrepancia Documental", "FFC000"),
    ]
    for rng, text, color in group_headers:
        ws.merge_cells(rng) if ":" in rng and rng.split(":")[0] != rng.split(":")[1] else None
        c = ws[rng.split(":")[0]]
        c.value = text
        c.font = Font(bold=True, color="FFFFFF" if color in ["70AD47", "5B9BD5"] else "000000")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.fill = PatternFill("solid", fgColor=color)

    headers = [
        "Clave Producto", "Descripcion Producto", "Clave Subproducto", "Descripcion Subproducto", "Marca Comercial", "Unidad Catalogo",
        "Inventario Final Mes", "Fecha Medicion",
        "Total Recepciones Mes", "Volumen Recepcion Medido", "UM Recepcion", "Total Docs Recepcion", "Importe Recepciones", "Volumen Documentado Recepcion",
        "Total Entregas Mes", "Volumen Entregado Medido", "UM Entrega", "Total Docs Entrega", "Importe Entregas", "Volumen Documentado Entrega",
        "Inventario Inicial", "Discrepancia Medicion", "Discrepancia Documental"
    ]
    ws.append(headers)

    for p in productos:
        ws.append([
            p["clave_producto"], p["descripcion_producto"], p["clave_subproducto"], p["descripcion_subproducto"], p["marca_comercial"], p["unidad_catalogo"],
            p["volumen_existencias_mes"], p["fecha_medicion_mes"],
            p["total_recepciones_mes"], p["suma_volumen_recepcion_mes"], p["um_recepcion"], p["total_documentos_recepcion_mes"], p["importe_total_recepciones_mensual"], p["suma_cfdi_recepcion_volumen"],
            p["total_entregas_mes"], p["suma_volumen_entregado_mes"], p["um_entrega"], p["total_documentos_entregas_mes"], p["importe_total_entregas_mes"], p["suma_cfdi_entrega_volumen"],
            p["inventario_inicial"], p["discrepancia_medicion"], p["discrepancia_documental_recepcion"] + p["discrepancia_documental_entrega"]
        ])

    style_header(ws, 3)

    # Datos directos del XML/JSON analizado en gris.
    # El inventario inicial viene del archivo anterior/manual y también se deja gris neutro.
    if ws.max_row >= 4:
        color_range(ws, "A4:U" + str(ws.max_row), "F2F2F2")

        # Solo encabezados de secciones van diferenciados. Los valores se conservan gris.
        color_range(ws, "V4:W" + str(ws.max_row), "FFF2CC")

    format_numbers(ws)

    # Discrepancias por medicion y documental como la macro
    start = ws.max_row + 3
    crear_tabla_discrepancia(ws, productos, start, "DISCREPANCIAS VOLUMETRICAS ESTIMADAS (MEDICION)", usar_documentos=False)
    start2 = ws.max_row + 3
    crear_tabla_discrepancia(ws, productos, start2, "DISCREPANCIAS VOLUMETRICAS ESTIMADAS (DOCUMENTOS)", usar_documentos=True)

    apply_basic_table_style(ws)
    set_widths(ws, 1, 23, 18)
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["D"].width = 36
    ws.freeze_panes = "A4"

def crear_tabla_discrepancia(ws, productos, fila_inicio, titulo, usar_documentos):
    ws.merge_cells(start_row=fila_inicio, start_column=1, end_row=fila_inicio, end_column=11)
    ws.cell(fila_inicio, 1).value = "Las discrepancias solo son un calculo matematico; este dato no va en el reporte tal cual."
    ws.cell(fila_inicio, 1).font = Font(bold=True)

    ws.merge_cells(start_row=fila_inicio+1, start_column=1, end_row=fila_inicio+1, end_column=11)
    ws.cell(fila_inicio+1, 1).value = titulo
    title_style(ws.cell(fila_inicio+1, 1))

    headers = [
        "Clave Producto", "Descripcion Producto", "Clave Subproducto", "Descripcion Subproducto",
        "Volumen Final Mes Anterior Capturado", "Volumen recibido", "Volumen entregado",
        "Existencia final calculada", "Existencia Final Medida XML/JSON", "Discrepancia Calculada", "% Discrepancia"
    ]
    for col, h in enumerate(headers, start=1):
        ws.cell(fila_inicio+2, col).value = h
    yellow_header(ws, fila_inicio+2, 1, 11)

    r = fila_inicio + 3
    for p in productos:
        inv = numero(p.get("inventario_inicial"))
        inv_final = numero(p.get("volumen_existencias_mes"))
        if usar_documentos:
            vol_rec = numero(p.get("suma_cfdi_recepcion_volumen")) or numero(p.get("suma_volumen_recepcion_mes"))
            vol_ent = numero(p.get("suma_cfdi_entrega_volumen")) or numero(p.get("suma_volumen_entregado_mes"))
        else:
            vol_rec = numero(p.get("suma_volumen_recepcion_mes"))
            vol_ent = numero(p.get("suma_volumen_entregado_mes"))

        final_calc = inv + vol_rec - vol_ent
        disc = final_calc - inv_final
        pct_disc = porcentaje(disc, final_calc)

        values = [
            p["clave_producto"], p["descripcion_producto"], p["clave_subproducto"], p["descripcion_subproducto"],
            inv, vol_rec, vol_ent, final_calc, inv_final, disc, pct_disc
        ]
        for col, val in enumerate(values, start=1):
            ws.cell(r, col).value = val
        r += 1

    # Gris para directos y amarillo cálculos
    color_range(ws, f"A{fila_inicio+3}:A{r-1}", "F2F2F2")
    color_range(ws, f"C{fila_inicio+3}:C{r-1}", "F2F2F2")
    color_range(ws, f"F{fila_inicio+3}:G{r-1}", "F2F2F2")
    color_range(ws, f"I{fila_inicio+3}:I{r-1}", "F2F2F2")
    color_range(ws, f"H{fila_inicio+3}:H{r-1}", "FFF2CC")
    color_range(ws, f"J{fila_inicio+3}:K{r-1}", "FFF2CC")

    for rr in range(fila_inicio+3, r):
        cell = ws.cell(rr, 11)
        if abs(numero(cell.value)) > 0.5:
            cell.fill = PatternFill("solid", fgColor="FFC7CE")
            cell.font = Font(color="9C0006", bold=True)
        else:
            cell.fill = PatternFill("solid", fgColor="C6EFCE")
            cell.font = Font(color="006100", bold=True)


def hoja_cfdis_nacional(wb, productos, cfdis):
    ws = wb.create_sheet("CFDIS_Nacional")
    optional = [
        "PrecioVentaOCompraOContrap", "PrecioCompra", "Contraprestacion", "TarifaDeTransporte",
        "TarifaDeAlmacenamiento", "CargoPorCapacidadAlmac", "CargoPorUsoAlmac",
        "CargoVolumetricoAlmac", "Descuento", "PrecioDeVentaAlPublico", "PrecioVenta"
    ]

    # Solo se muestran columnas opcionales cuando existen datos en el XML/JSON.
    present_optional = [c for c in optional if any(str(row.get(c, "")).strip() for row in cfdis)]

    headers = [
        "Clave Producto", "Descripcion Producto", "Clave Subproducto", "Descripcion Subproducto", "Marca Comercial",
        "Seccion", "Tipo Registro", "Tipo Complemento", "RFC Cliente/Proveedor", "Nombre Cliente/Proveedor",
        "Permiso Cliente/Proveedor", "CFDI UUID", "Tipo CFDI", "Fecha y Hora Transaccion",
        "Volumen Documentado", "Unidad", "Importe"
    ] + present_optional

    ws.append(headers)

    # resumen por producto y seccion
    grupos = {}
    for row in cfdis:
        key = (row["Clave Producto"], row["Clave Subproducto"], row["Marca Comercial"], row["Seccion"])
        if key not in grupos:
            grupos[key] = {"vol": 0, "imp": 0, "lineas": 0, "base": row}
        grupos[key]["vol"] += numero(row.get("Volumen Documentado"))
        grupos[key]["imp"] += numero(row.get("Importe"))
        grupos[key]["lineas"] += 1

    for p in productos:
        for sec in ["Recepciones", "Entregas"]:
            key = (p["clave_producto"], p["clave_subproducto"], p["marca_comercial"], sec)
            g = grupos.get(key, {"vol": 0, "imp": 0, "lineas": 0})

            resumen = [
                p["clave_producto"], p["descripcion_producto"], p["clave_subproducto"], p["descripcion_subproducto"], p["marca_comercial"],
                sec, "RESUMEN", "Complemento_Expendio", "", "", "",
                documentos_reportados(g["lineas"]), "", "",
                g["vol"], "", g["imp"]
            ] + ["" for _ in present_optional]

            ws.append(resumen)
            for cell in ws[ws.max_row]:
                cell.font = Font(bold=True)
                cell.fill = PatternFill("solid", fgColor="DDEBF7")

            for row in cfdis:
                if row["Clave Producto"] == p["clave_producto"] and row["Clave Subproducto"] == p["clave_subproducto"] and row["Seccion"] == sec:
                    ws.append([row.get(h, "") for h in headers])

    style_header(ws)

    # Todos los datos tomados del XML/JSON analizado en gris; resúmenes quedan azul.
    if ws.max_row >= 2:
        color_range(ws, "A2:" + ws.cell(row=ws.max_row, column=len(headers)).coordinate, "F2F2F2")
        for r in range(2, ws.max_row + 1):
            if ws.cell(r, 7).value == "RESUMEN":
                for c in range(1, len(headers) + 1):
                    ws.cell(r, c).fill = PatternFill("solid", fgColor="DDEBF7")
                    ws.cell(r, c).font = Font(bold=True)

    apply_basic_table_style(ws)
    format_numbers(ws)
    set_widths(ws, 1, len(headers), 20)
    ws.column_dimensions["D"].width = 36
    ws.column_dimensions["L"].width = 36

def documentos_reportados(cantidad):
    return "1 documento reportado" if cantidad == 1 else f"{cantidad} documentos reportados"


def hoja_bitacora(wb, bitacora):
    ws = wb.create_sheet("Bitacora")
    headers = ["Numero Registro", "Fecha y Hora Evento", "Usuario Responsable", "Tipo Evento", "Descripcion Evento", "Identificacion Componente Alarma"]
    ws.append(headers)
    for b in bitacora:
        ws.append([b.get(h, "") for h in headers])
    style_header(ws)
    apply_basic_table_style(ws)
    set_widths(ws, 1, 6, 24)
    ws.column_dimensions["E"].width = 80


def hoja_graficas(wb, productos):
    data = wb.create_sheet("Datos_Graficas")
    data.sheet_state = "hidden"

    headers = [
        "Producto", "Inventario Final Mes", "Volumen Total Recepciones", "Volumen Total Entregas",
        "Total Recepciones", "Total Entregas", "Total Documentos Recepcion", "Total Documentos Entrega",
        "Volumen Documentado Recepcion", "Volumen Documentado Entrega",
        "Diferencia Recepcion vs Documentado", "Diferencia Entrega vs Documentado"
    ]
    data.append(headers)

    for p in productos:
        producto = p["descripcion_subproducto"] or p["descripcion_producto"] or f"{p['clave_producto']}-{p['clave_subproducto']}"
        data.append([
            producto,
            p["volumen_existencias_mes"],
            p["suma_volumen_recepcion_mes"],
            p["suma_volumen_entregado_mes"],
            p["total_recepciones_mes"],
            p["total_entregas_mes"],
            p["total_documentos_recepcion_mes"],
            p["total_documentos_entregas_mes"],
            p["suma_cfdi_recepcion_volumen"],
            p["suma_cfdi_entrega_volumen"],
            p["suma_volumen_recepcion_mes"] - p["suma_cfdi_recepcion_volumen"],
            p["suma_volumen_entregado_mes"] - p["suma_cfdi_entrega_volumen"],
        ])

    ws = wb.create_sheet("Representacion Grafica")
    ws["A1"] = "REPRESENTACION GRAFICA"
    title_style(ws["A1"])
    ws.merge_cells("A1:R1")

    if not productos:
        ws["A3"] = "No hay productos para graficar."
        return

    max_rows = min(len(productos), 20) + 1

    # Gráficas más grandes, separadas y con etiqueta de combustible por barra.
    crear_bar_chart(ws, data, "Volumen recibido vs volumen entregado por producto", "A3", max_rows, cols=[3,4], colors=["4472C4", "70AD47"])
    crear_bar_chart(ws, data, "Totales y documentos por producto", "A36", max_rows, cols=[5,6,7,8], colors=["4472C4", "70AD47", "A5A5A5", "FFC000"])
    crear_bar_chart(ws, data, "Inventario final del mes por producto", "A69", max_rows, cols=[2], colors=["5B9BD5"])
    crear_bar_chart(ws, data, "Recepciones: volumen total vs volumen documentado por producto", "A102", max_rows, cols=[3,9,11], colors=["4472C4", "70AD47", "FFC000"])
    crear_bar_chart(ws, data, "Entregas: volumen total vs volumen documentado por producto", "A135", max_rows, cols=[4,10,12], colors=["ED7D31", "F4B183", "FFC000"])

    # Espacio visual para que los nombres no se vean amontonados.
    for col in range(1, 19):
        ws.column_dimensions[get_column_letter(col)].width = 13


def crear_bar_chart(ws, data_ws, title, position, max_rows, cols, colors=None):
    chart = BarChart()
    chart.type = "bar"
    chart.style = 10
    chart.title = title
    chart.y_axis.title = "Producto"
    chart.x_axis.title = "Volumen"
    chart.height = 15
    chart.width = 34
    chart.legend.position = "r"

    cats = Reference(data_ws, min_col=1, min_row=2, max_row=max_rows)
    for c in cols:
        chart.add_data(Reference(data_ws, min_col=c, max_col=c, min_row=1, max_row=max_rows), titles_from_data=True)

    chart.set_categories(cats)

    # Mostrar combustible/categoría y valor en cada barra para que no dependan del eje.
    chart.dLbls = DataLabelList()
    chart.dLbls.showVal = True
    chart.dLbls.showCatName = True
    chart.dLbls.showLegendKey = False
    chart.dLbls.showSerName = False

    # Cuadros/series más claros con colores definidos.
    if colors:
        for idx, ser in enumerate(chart.series):
            color = colors[idx % len(colors)]
            ser.graphicalProperties.solidFill = color
            ser.graphicalProperties.line.solidFill = color

    ws.add_chart(chart, position)


# ==========================================================
# ESTILOS / UTILS
# ==========================================================

def numero(valor):
    try:
        if valor is None:
            return 0.0
        return float(str(valor).replace(",", "").strip() or 0)
    except Exception:
        return 0.0


def limpiar_nombre(valor):
    return re.sub(r'[\\/:\*\?"<>\|]+', "-", str(valor or "")).strip()


def title_style(cell):
    cell.font = Font(size=14, bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="1F4E79")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def style_header(ws, fila=1):
    fill = PatternFill("solid", fgColor="2F75B5")
    font = Font(color="FFFFFF", bold=True)
    for cell in ws[fila]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def yellow_header(ws, fila, col_inicio, col_fin):
    fill = PatternFill("solid", fgColor="FFE699")
    for col in range(col_inicio, col_fin + 1):
        cell = ws.cell(fila, col)
        cell.font = Font(bold=True)
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def apply_basic_table_style(ws):
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)


def color_range(ws, range_ref, color):
    fill = PatternFill("solid", fgColor=color)
    for row in ws[range_ref]:
        for cell in row:
            cell.fill = fill


def format_numbers(ws):
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0.00"


def set_widths(ws, start_col, end_col, width=18):
    for col in range(start_col, end_col + 1):
        ws.column_dimensions[get_column_letter(col)].width = width


def ancho(ws, col_inicio, col_fin=None, width=18):
    if col_fin is None:
        col_fin = col_inicio
    set_widths(ws, col_inicio, col_fin, width)
