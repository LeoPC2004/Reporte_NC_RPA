# -*- coding: utf-8 -*-



# RPA REPORTE DE NOTAS DE CREDITO - PASOS 1 A 8 - ROBUSTO V6



# Requiere: pip install pandas openpyxl pyautogui pyperclip pyxlsb requests







import os, re, csv, time, shutil, subprocess, unicodedata

from copy import copy



from pathlib import Path



from datetime import datetime, timedelta



import pandas as pd
import requests



import pyautogui, pyperclip



from openpyxl import load_workbook



from openpyxl.styles import Font, Alignment



from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo







pyautogui.FAILSAFE = True



pyautogui.PAUSE = 0.35







DESCARGAS = Path.home() / "Downloads"



if not DESCARGAS.exists():



    DESCARGAS = Path.home() / "Descargas"
# Carpeta exclusiva de archivos de entrada

CARPETA_ENTRADA = DESCARGAS / "REPORTE_NC"

 
if not CARPETA_ENTRADA.is_dir():

    raise FileNotFoundError(

        f"No existe la carpeta de entrada: {CARPETA_ENTRADA}"

    )


RUN_TIMESTAMP = datetime.now().strftime("%Y%m%d_%H%M%S")

CARPETA = DESCARGAS / f"Reporte de Nota de Credito_{RUN_TIMESTAMP}"

CARPETA.mkdir(parents=True, exist_ok=False)







FECHA_DESDE=""



FECHA_HASTA=""

# [2026-11-30 09:15:38] HERRAMIENTAS = (508, 117)
HERRAMIENTAS = (461, 117)
# [2026-11-30 09:15:45] SIEBEL = (516, 169)
SIEBEL = (523, 209)

# NUEVO ACCESO A SIEBEL SIN INGRESAR CONTRASEÑA 
# Cambiante por maquina
# [2026-11-30 09:15:56] COORDENADA_1 = (1058, 691)
COORDENADA_1 = (1066, 682)
# [2026-11-30 09:16:02] COORDENADA_2 = (1212, 690)
COORDENADA_2 = (1228, 682)

# [2026-11-30 09:16:07] LOGIN = (1367, 686)
LOGIN = (1358, 687)
# [2026-11-30 09:16:50] FLECHA_MODULOS = (1803, 228)
FLECHA_MODULOS = (1806, 242)
# [2026-11-30 09:17:00] MODULO_EJECUCIONES = (1737, 345)
MODULO_EJECUCIONES = (1729, 359)
# [2026-11-30 09:17:20] TODAS_LAS_EJECUCIONES = (173, 288)
# [2026-12-17 09:16:31] TODAS_LAS_EJECUCIONES = (175, 264)
TODAS_LAS_EJECUCIONES = (174, 298)
# [2026-11-30 09:17:30] MIS_EJECUCIONES = (165, 305)
# [2026-12-17 09:16:38] MIS_EJECUCIONES = (136, 288)
MIS_EJECUCIONES = (159, 317)
# [2026-11-30 09:17:43] NUEVO = (337, 288)
# [2026-12-17 09:16:51] NUEVO = (330, 263)
NUEVO = (334, 298)
# [2026-11-30 09:18:06] PROCESO = (485, 344)
# [2026-12-17 09:17:07] PROCESO = (378, 320)
# [2026-12-17 09:17:34] PROCESO = (429, 350)
PROCESO = (379, 349)
# [2026-11-30 09:18:18] PARAMETROS = (86, 637)
# [2026-12-17 09:17:39] PARAMETROS = (71, 611)
# [2026-12-17 09:19:00] PARAMETROS = (83, 638)
# [2026-12-17 09:22:02] PARAMETROS = (91, 633)
# [2026-12-17 17:07:21] PARAMETROS = (96, 646)
PARAMETROS = (97, 641)
# [2026-11-30 09:19:22] CODIGO_DE_CLIENTE = (470, 728)
# [2026-12-17 09:22:07] CODIGO_DE_CLIENTE = (210, 692)
CODIGO_DE_CLIENTE = (187, 726)
# [2026-11-30 09:19:35] FECHA_FACTURA_DESDE = (455, 750)
# [2026-12-17 09:22:14] FECHA_FACTURA_DESDE = (202, 713)
FECHA_FACTURA_DESDE = (180, 745)
# [2026-11-30 09:19:40] FECHA_FACTURA_HASTA = (449, 771)
# [2026-12-17 09:22:19] FECHA_FACTURA_HASTA = (209, 735)
FECHA_FACTURA_HASTA = (179, 763)
# [2026-11-30 09:20:20] ESTADO = (448, 796)
# [2026-12-17 09:22:24] ESTADO = (229, 764)
ESTADO = (185, 790)
# [2026-11-30 09:20:37] LANZAR = (521, 292)
# [2026-12-17 09:22:29] LANZAR = (505, 268)
LANZAR = (506, 300)
ACEPTAR_LANZAR = (1078, 670)
# [2026-11-30 09:21:45] REFRESCAR = (442, 289)
# [2026-12-17 09:22:54] REFRESCAR = (442, 267)
# [2026-12-17 09:22:58] REFRESCAR = (449, 301)
REFRESCAR = (435, 300)
# [2026-11-30 09:22:06] FICHERO_SALIDA = (185, 642)
# [2026-12-17 09:23:06] FICHERO_SALIDA = (195, 611)
FICHERO_SALIDA = (198, 641)
# [2026-11-30 09:22:31] MENU = (69, 673)
# [2026-12-17 09:23:27] MENU = (71, 641)
MENU = (73, 673)
# [2026-11-30 09:22:39] EXPORTAR = (87, 880)
# [2026-12-17 09:23:34] EXPORTAR = (153, 886)
EXPORTAR = (156, 886)
# [2026-11-30 09:22:51] SIGUIENTE = (1702, 831)
# [2026-12-17 09:23:47] SIGUIENTE = (1702, 845)
SIGUIENTE = (1696, 846)
# [2026-11-30 09:23:02] GUARDAR_SIEBEL = (1030, 599)
# [2026-12-17 09:23:58] GUARDAR_SIEBEL = (1044, 603)
GUARDAR_SIEBEL = (1039, 606)
# [2026-11-30 09:26:56] MODULO_FACTURAS = (1753, 225)
# [2026-12-17 09:25:53] MODULO_FACTURAS = (1759, 234)
MODULO_FACTURAS = (1758, 235)
# [2026-11-30 09:27:17] CONSULTA_FACTURAS = (430, 291)
# [2026-12-17 09:26:22] CONSULTA_FACTURAS = (417, 274)
CONSULTA_FACTURAS = (419, 302)
# [2026-11-30 09:31:17] NUMERO_DEFINITIVO_FACTURA = (412, 349)
# [2026-12-17 09:26:31] NUMERO_DEFINITIVO_FACTURA = (182, 325)
NUMERO_DEFINITIVO_FACTURA = (174, 357)
# [2026-11-30 09:31:58] MENU_FACTURAS = (276, 289)
# [2026-12-17 09:27:25] MENU_FACTURAS = (280, 271)
MENU_FACTURAS = (281, 301)
# [2026-11-30 09:32:05] EXPORTAR_FACTURAS = (249, 588)
# [2026-12-17 09:27:32] EXPORTAR_FACTURAS = (360, 592)
EXPORTAR_FACTURAS = (320, 603)
# [2026-11-30 09:33:59] CONSULTA_ACTIVIDADES_ARG = (1747, 426)
# [2026-12-17 09:28:59] CONSULTA_ACTIVIDADES_ARG = (1743, 437)
CONSULTA_ACTIVIDADES_ARG = (1716, 439)
# [2026-11-30 09:34:20] CONSULTA_ACTIVIDADES = (516, 287)
# [2026-12-17 09:29:17] CONSULTA_ACTIVIDADES = (501, 269)
CONSULTA_ACTIVIDADES = (515, 298)
# [2026-11-30 09:34:34] CAMPO_TIPO = (748, 344)
# [2026-12-17 09:29:22] CAMPO_TIPO = (400, 323)
CAMPO_TIPO = (403, 347)
# [2026-11-30 09:34:40] CAMPO_CATEGORIA = (921, 344)
# [2026-12-17 09:29:26] CAMPO_CATEGORIA = (535, 320)
CAMPO_CATEGORIA = (533, 350)
# [2026-11-30 09:35:01] CAMPO_ESTADO = (1041, 344)
# [2026-12-17 09:29:31] CAMPO_ESTADO = (645, 320)
CAMPO_ESTADO = (649, 350)
# [2026-11-30 09:35:20] FLECHA_DESPLAZAMIENTO = (1868, 636)
# [2026-12-17 17:32:38] FLECHA_DESPLAZAMIENTO = (1869, 606)
FLECHA_DESPLAZAMIENTO = (1872, 634)
# [2026-11-30 09:36:10] CAMPO_REGION = (835, 344)
# [2026-12-17 17:33:18] CAMPO_REGION = (810, 324)
# [2026-12-17 17:59:51] CAMPO_REGION = (774, 346)
CAMPO_REGION = (806, 349)
# [2026-11-30 09:37:02] CAMPO_FECHA_CIERRE = (1620, 345)
# [2026-12-17 17:34:10] CAMPO_FECHA_CIERRE = (653, 323)
# [2026-12-17 18:04:35] CAMPO_FECHA_CIERRE = (674, 352)
CAMPO_FECHA_CIERRE = (683, 351)
# [2026-11-30 09:38:09] MENU_ACTIVIDADES = (363, 288)
# [2026-12-17 09:31:09] MENU_ACTIVIDADES = (356, 273)
MENU_ACTIVIDADES = (363, 296)
# [2026-11-30 09:38:17] EXPORTAR_ACTIVIDADES = (326, 613)
# [2026-12-17 09:31:15] EXPORTAR_ACTIVIDADES = (400, 614)
EXPORTAR_ACTIVIDADES = (391, 625)


FECHA_CIERRE_REFACT=""

BCRP_SERIE="PD04640PD"  # TC Sistema bancario SBS (S/ por US$) - Venta
BCRP_API=f"https://estadisticas.bcrp.gob.pe/estadisticas/series/api/{BCRP_SERIE}/json"
BCRP_TIMEOUT=30
BCRP_MAX_DIAS_RETROCESO=10







def log(x): print(f"[{datetime.now():%H:%M:%S}] {x}",flush=True)



def click(p,t=.8):



    pyautogui.moveTo(*p,duration=.35); pyautogui.click(); time.sleep(t + 1.5)



def escribir(p,txt):



    click(p,.3); pyautogui.hotkey("ctrl","a"); pyperclip.copy(str(txt)); pyautogui.hotkey("ctrl","v"); time.sleep(2.3)







def abrir_siebel():

    subprocess.Popen(["cmd", "/c", "start", "", "msedge"])

    time.sleep(6.5)

    click(HERRAMIENTAS, 3)
    click(SIEBEL, 2)

    click(COORDENADA_1, 4.5)
    click(COORDENADA_2, 3)

    click(LOGIN, 15)

    click(FLECHA_MODULOS, 1)
    click(MODULO_EJECUCIONES, 5)


def exportar_siebel():



    destino=CARPETA/f"Output_1_Notas_Credito_{datetime.now():%Y%m%d_%H%M%S}.csv"



    abrir_siebel()



    click(TODAS_LAS_EJECUCIONES,1); click(MIS_EJECUCIONES,2); click(NUEVO,1.5)



    log("Proceso Facturacion - sin Enter"); escribir(PROCESO,"Facturacion")



    click(PARAMETROS,2)



    escribir(CODIGO_DE_CLIENTE,"*")



    escribir(FECHA_FACTURA_DESDE,FECHA_DESDE)



    escribir(FECHA_FACTURA_HASTA,FECHA_HASTA)



    escribir(ESTADO,"*")



    click(LANZAR,2); click(ACEPTAR_LANZAR,2)



    log("Esperando 150 segundos antes de refrescar"); time.sleep(151.5)



    for i in range(5):



        log(f"Refrescar {i+1}/5"); click(REFRESCAR,2)



    log("Presionando Fichero Salida...")

    click(FICHERO_SALIDA,2)

    log("Abriendo Menu...")

    click(MENU,7)

    log("Presionando Exportar...")

    click(EXPORTAR,7)

    log("Presionando Siguiente...")

    click(SIGUIENTE,50)

    log("Presionando Guardar...")

    click(GUARDAR_SIEBEL,9)

    log("Ventana Guardar como abierta...")

    pyautogui.hotkey("alt","n"); time.sleep(3.5)

    pyautogui.hotkey("ctrl","a"); time.sleep(2)

    pyperclip.copy(str(destino)); pyautogui.hotkey("ctrl","v"); time.sleep(4.5)

    log(f"Guardando archivo en: {destino}")

    pyautogui.press("enter"); time.sleep(4.5)

    limite=time.time()+90



    while time.time()<limite:



        if destino.exists() and destino.stat().st_size:



            time.sleep(5.5)

            # Cierra/acepta la ventana adicional que queda luego del guardado.

            pyautogui.press("enter")

            time.sleep(3.5)

            return destino



        time.sleep(2.5)



    nuevos=sorted(DESCARGAS.glob("*.csv"),key=lambda p:p.stat().st_mtime,reverse=True)



    if nuevos and time.time()-nuevos[0].stat().st_mtime<180:



        shutil.move(str(nuevos[0]),str(destino)); return destino



    raise FileNotFoundError("No se encontro el CSV exportado.")







def _nombres_unicos(columnas):
    usados={}
    salida=[]
    for c in columnas:
        nombre=str(c).replace("\ufeff","").strip() or "Columna"
        usados[nombre]=usados.get(nombre,0)+1
        salida.append(
            nombre if usados[nombre]==1
            else f"{nombre}_{usados[nombre]}"
        )
    return salida


def leer_csv(ruta):
    """
    Lector robusto para los 3 exports de Siebel.

    Casos soportados:
    1) Export normal UTF-16 delimitado por TAB:
       Facturas / Actividades Argentina.
    2) Export envuelto en columnas Orden + Texto, donde Texto
       contiene los campos reales separados por punto y coma.
    3) Respaldo por ; , o | si el export cambia.

    SIEMPRE lee inicialmente como texto para conservar ceros.
    """
    ruta=Path(ruta)
    raw=ruta.read_bytes()

    if raw[:2] in (b"\xff\xfe",b"\xfe\xff"):
        enc="utf-16"
    elif raw[:3]==b"\xef\xbb\xbf":
        enc="utf-8-sig"
    else:
        enc="utf-8-sig"

    try:
        texto=raw.decode(enc)
    except UnicodeDecodeError:
        enc="cp1252"
        texto=raw.decode(enc,errors="replace")

    lineas=[x for x in texto.splitlines() if x.strip()]
    if not lineas:
        raise ValueError(f"{ruta.name}: CSV vacío.")

    # --------------------------------------------------------
    # PRIMERO: TABULACIÓN, que es el formato real de los
    # Output 2 (Facturas) y Output 3 (Refacturación).
    # --------------------------------------------------------
    fila0_tab=next(
        csv.reader([lineas[0]],delimiter="\t",quotechar='"')
    )

    if len(fila0_tab)>1:
        cab_tab=[str(x).strip() for x in fila0_tab]
        cab_norm=[
            re.sub(r"[^A-Z0-9]","",unicodedata.normalize(
                "NFKD",str(x)
            ).encode("ascii","ignore").decode().upper())
            for x in cab_tab
        ]

        # Export especial Orden / Texto.
        if "ORDEN" in cab_norm and "TEXTO" in cab_norm:
            idx_texto=cab_norm.index("TEXTO")
            filas_ext=list(
                csv.reader(lineas,delimiter="\t",quotechar='"')
            )

            contenidos=[]
            for f in filas_ext[1:]:
                if idx_texto<len(f) and str(f[idx_texto]).strip():
                    contenidos.append(str(f[idx_texto]))

            if not contenidos:
                raise ValueError(
                    f"{ruta.name}: export Orden/Texto sin contenido."
                )

            # El primer contenido es el encabezado interno.
            internos=[
                next(csv.reader([x],delimiter=";",quotechar='"'))
                for x in contenidos
            ]
            encabezado=[str(x).strip() for x in internos[0]]
            encabezado=_nombres_unicos(encabezado)

            datos=[]
            for f in internos[1:]:
                f=(f+[""]*len(encabezado))[:len(encabezado)]
                datos.append([str(x).strip() for x in f])

            df=pd.DataFrame(
                datos,
                columns=encabezado,
                dtype=str
            ).fillna("")

            log(
                f"Leyendo {ruta.name}: encoding={enc}, "
                f"formato=Orden/Texto -> ';', "
                f"{len(df)} filas x {len(df.columns)} columnas"
            )
            return df

        # Export normal por TAB.
        df=pd.read_csv(
            ruta,
            sep="\t",
            dtype=str,
            encoding=enc,
            keep_default_na=False,
            engine="python",
            quotechar='"'
        )
        df.columns=_nombres_unicos(df.columns)

        log(
            f"Leyendo {ruta.name}: encoding={enc}, "
            f"separador=TAB, "
            f"{len(df)} filas x {len(df.columns)} columnas"
        )
        return df.fillna("")

    # --------------------------------------------------------
    # RESPALDO: elegir separador que produzca más columnas.
    # --------------------------------------------------------
    candidatos=[]
    for sep in [";",",","|"]:
        try:
            filas=list(
                csv.reader(lineas[:50],delimiter=sep,quotechar='"')
            )
            score=max((len(f) for f in filas),default=0)
            candidatos.append((score,sep))
        except Exception:
            pass

    if not candidatos:
        raise ValueError(
            f"{ruta.name}: no se pudo detectar separador."
        )

    _,sep=max(candidatos,key=lambda x:x[0])

    df=pd.read_csv(
        ruta,
        sep=sep,
        dtype=str,
        encoding=enc,
        keep_default_na=False,
        engine="python",
        quotechar='"'
    )
    df.columns=_nombres_unicos(df.columns)

    log(
        f"Leyendo {ruta.name}: encoding={enc}, "
        f"separador={repr(sep)}, "
        f"{len(df)} filas x {len(df.columns)} columnas"
    )
    return df.fillna("")

def txt(v): return "" if pd.isna(v) else str(v).strip()



def num(v):



    s=txt(v).replace(" ","")



    if not s:return None



    if s.startswith(","):s="0"+s



    if s.startswith("-,"):s="-0"+s[1:]



    if "," in s and "." not in s:s=s.replace(",",".")



    elif "," in s and "." in s:



        s=s.replace(".","").replace(",",".") if s.rfind(",")>s.rfind(".") else s.replace(",","")



    try:return float(s)



    except:return None







def buscar(pats,excluir=()):



    arr=[]



    for d in [CARPETA_ENTRADA]:



        if d.exists():



            for pat in pats:



                arr += [p for p in d.glob(pat) if p.is_file() and not any(e.lower() in p.name.lower() for e in excluir)]



    return max(arr,key=lambda p:p.stat().st_mtime) if arr else None







def mapa_formula():



    ruta=buscar(["FORMULA -DANIEL*.xlsx","FORMULA*DANIEL*.xlsx"])



    if not ruta: raise FileNotFoundError("Falta FORMULA -DANIEL.xlsx")



    d=pd.read_excel(ruta,sheet_name="FORMULA",dtype=str).fillna("")



    m={}



    for _,r in d.iterrows():



        td=txt(r.get("Tipo Documento","")); se=txt(r.get("Serie","")); de=txt(r.get("Descripcion",""))



        if td and se:m[(se+td).upper().replace(" ","")]=de



    return m







MONTOS=["Base Imponible","Base Imponible en Soles","Importe Impuesto","Impuesto en Soles","Importe Total","Importe Total en Soles","Importe Recurrente","Importe Recurrente en Soles","Cuota Instalacion","Cuota Instalacion Soles"]







def procesar(df):



    df.columns=[txt(c) for c in df.columns]



    df=df[df["Origen"].astype(str).str.strip().str.upper().eq("ABONOS")].copy()



    df=df[df["Empresa Fiscal"].astype(str).str.strip().str.upper().eq("PROSEGUR ACTIVA PERU S.A.")].copy()



    for c in ["Fecha Factura","Fecha Fac Relacionada"]:



        if c in df:df[c]=pd.to_datetime(df[c],dayfirst=True,errors="coerce")



    df=df.sort_values("Fecha Factura",na_position="last").reset_index(drop=True)



    for c in MONTOS:



        if c in df:df[c]=df[c].map(num)



    for c in ["Nro. Contrato","Nro. Cliente","Nro. Definitivo de factura","Factura Relacionada"]:



        if c in df:df[c]=df[c].map(txt)



    df["Serie"]=df["Nro. Definitivo de factura"].str.extract(r"^([A-Za-z]\d{3})",expand=False).fillna("").str.upper()



    df["Clave Formula"]=(df["Serie"]+df["Tipo Documento"].map(txt)).str.upper().str.replace(" ","",regex=False)



    m=mapa_formula(); df["Descripcion"]=df["Clave Formula"].map(m).fillna("")



    df["Estado Cruce"]="OK"



    df.loc[df["Nro. Definitivo de factura"].eq(""),"Estado Cruce"]="SIN NRO DEFINITIVO"



    df.loc[df["Nro. Definitivo de factura"].ne("") & df["Descripcion"].eq(""),"Estado Cruce"]="REVISAR FORMULA DANIEL"



    df["Factura"]=df["Serie"]



    df["Tipo de servicio calculado"]="ALARMAS"



    if "Paquete Comercial" in df:



        df.loc[df["Paquete Comercial"].astype(str).str.upper().str.contains("LOCALIZ",na=False),"Tipo de servicio calculado"]="GPS"



    def trans(d):



        s=txt(d).upper()



        if "AMPLI" in s:return "Ampliacion"



        if "RECURREN" in s:return "Recurrente"



        if "INST" in s:return "Instalacion"



        if "ABONO" in s:return "Abono"



        return txt(d)



    df["Transaccion calculada"]=df["Descripcion"].map(trans)



    return df







def _guardar_dataframe_como_tabla(
    dataframe,
    ruta,
    hoja,
    nombre_tabla,
    columnas_texto=None
):
    """Guarda un DataFrame como Excel legible y en formato tabla."""
    columnas_texto=columnas_texto or []
    salida=dataframe.copy()

    if ruta.exists():
        ruta.unlink()

    salida.to_excel(
        ruta,
        index=False,
        sheet_name=hoja,
        engine="openpyxl"
    )

    wb=load_workbook(ruta)
    ws=wb[hoja]
    ws.freeze_panes="A2"
    ws.auto_filter.ref=ws.dimensions

    mapa={
        str(ws.cell(1,c).value).strip():c
        for c in range(1,ws.max_column+1)
    }

    for nombre in columnas_texto:
        if nombre not in mapa:
            continue
        c=mapa[nombre]
        for r in range(2,ws.max_row+1):
            cel=ws.cell(r,c)
            cel.number_format="@"
            if cel.value is not None:
                cel.value=str(cel.value)

    if ws.max_row>=2 and ws.max_column>=1:
        ref=f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
        tabla=Table(displayName=nombre_tabla,ref=ref)
        tabla.tableStyleInfo=TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False
        )
        ws.add_table(tabla)

    for c in range(1,ws.max_column+1):
        max_len=0
        for r in range(1,min(ws.max_row,250)+1):
            v=ws.cell(r,c).value
            if v is not None:
                max_len=max(max_len,len(str(v)))
        ws.column_dimensions[get_column_letter(c)].width=min(
            max(max_len+2,10),
            45
        )

    wb.save(ruta)


def guardar_output(df):
    r=CARPETA/f"NOTAS_DE_CREDITOS_{datetime.now():%Y%m%d_%H%M%S}.xlsx"

    # Hoja principal en tabla.
    _guardar_dataframe_como_tabla(
        df,
        r,
        "NOTAS_DE_CREDITOS",
        "TablaNotasCredito",
        columnas_texto=[
            "Nro. Definitivo de factura",
            "Nro. Cliente",
            "Nro. Contrato",
            "Factura Relacionada",
        ]
    )

    # Agregar REVISAR sin alterar la tabla principal.
    wb=load_workbook(r)
    if "REVISAR" in wb.sheetnames:
        del wb["REVISAR"]
    ws_rev=wb.create_sheet("REVISAR")

    revisar_df=(
        df[df["Estado Cruce"]!="OK"].copy()
        if "Estado Cruce" in df.columns
        else pd.DataFrame()
    )

    if not revisar_df.empty:
        ws_rev.append(list(revisar_df.columns))
        for fila in revisar_df.itertuples(index=False,name=None):
            ws_rev.append(list(fila))
    else:
        ws_rev.append(["SIN OBSERVACIONES"])

    wb.save(r)
    return r

def norm(v):
    """
    Normaliza texto para cruces:
    - mayúsculas
    - elimina tildes/diacríticos en mayúsculas o minúsculas
    - conserva espacios internos simples

    Ejemplos:
      "Código Cuenta" -> "CODIGO CUENTA"
      "Analista de Facturación" -> "ANALISTA DE FACTURACION"
      "Clasificación Comercial" -> "CLASIFICACION COMERCIAL"
    """
    s=txt(v)
    s=unicodedata.normalize("NFKD", s)
    s="".join(ch for ch in s if not unicodedata.combining(ch))
    s=s.upper()
    return re.sub(r"\s+"," ",s).strip()





def norm_codif(v):
    """Normaliza textos para cruces de CODIFICACION ignorando espacios, tildes y signos."""
    s=norm(v)
    return re.sub(r"[^A-Z0-9]","",s)


def norm_caso(v):
    """Normaliza NRO CASO / CASO_BASE y usa los últimos 8 caracteres."""
    s=txt(v).strip()
    if re.fullmatch(r"\d+\.0",s):
        s=s[:-2]
    s=re.sub(r"\s+","",s)
    return s[-8:] if s else ""


def norm_doc(v):

    """Normaliza una nota de crédito/factura para cruces exactos."""

    s=txt(v).upper().replace(" ","")

    # En BO Cabecera de Facturas viene, por ejemplo, NB001-00118791.

    # Para cruzarlo con BASE_NC se elimina SOLO la N inicial.

    if re.match(r"^N[A-Z]\d{3}-", s):

        s=s[1:]

    return s





def buscar_encabezado_ws(ws, requeridos, max_filas=30):

    req={norm(x) for x in requeridos}

    for r in range(1,min(ws.max_row,max_filas)+1):

        vals={norm(ws.cell(r,c).value) for c in range(1,ws.max_column+1) if ws.cell(r,c).value not in (None,"")}

        if req.issubset(vals):

            return r

    return None





def buscar_columna(cols, *nombres):

    mapa={norm(c):c for c in cols}

    for n in nombres:

        if norm(n) in mapa:

            return mapa[norm(n)]

    return None





def normalizar_aprobador(v):

    s=norm(v).replace(" ","")

    # Se quitan sufijos/prefijos operativos indicados en el procedimiento.

    s=s.replace("/REFACTURACION","")

    s=s.replace("FACTURACION-N/","")

    reglas={

        "JAVIERRAMIREZ":"JAVIER RAMIREZ",

        "CAROLINACASTRO":"CAROLINA CASTRO",

        "ESTEBANYNFANTE":"ESTEBAN INFANTE",

        "ESTEBANINFANTE":"ESTEBAN INFANTE",

        "DANIELOLARTE":"DANIEL OLARTE",

        "LUISROALCABA":"LUIS ROALCABA",

        "MARIAVARGAS":"MARIA VARGAS",

    }

    return reglas.get(s, txt(v).strip())





def cargar_bo():

    ruta=buscar(["Reporte de Notas de Crédito*.xlsx","Reporte de Notas de Credito*.xlsx"],("BASE_NC","Output_NC"))

    if not ruta:

        log("No se encontró Reporte de Notas de Crédito.xlsx. Paso 5 quedará sin cruce BO.")

        return None,None



    # Detectar encabezado; el archivo recibido lo tiene en fila Excel 4,

    # pero no se asume que todas las versiones sean iguales.

    wb=load_workbook(ruta,read_only=True,data_only=True)

    hoja="BBDD Notas Crédito" if "BBDD Notas Crédito" in wb.sheetnames else wb.sheetnames[0]

    ws=wb[hoja]

    hr=buscar_encabezado_ws(ws,["Estado Fact","Cabecera de Facturas.Numero Factura"],50)

    wb.close()

    if not hr:

        raise ValueError(f"No pude localizar los encabezados del BO en {ruta.name}")



    bo=pd.read_excel(ruta,sheet_name=hoja,header=hr-1,dtype=object).fillna("")

    bo.columns=[txt(c) for c in bo.columns]

    c_estado=buscar_columna(bo.columns,"Estado Fact")

    c_cab=buscar_columna(bo.columns,"Cabecera de Facturas.Numero Factura")

    if not c_estado or not c_cab:

        raise ValueError("El BO no contiene Estado Fact / Cabecera de Facturas.Numero Factura")



    # Paso 5: solo FACTURA ERP.

    bo=bo[bo[c_estado].astype(str).str.upper().str.contains("FACTURA ERP",na=False)].copy()

    bo["__NC_KEY__"]=bo[c_cab].map(norm_doc)

    bo=bo[bo["__NC_KEY__"].ne("")].copy()

    log(f"BO cargado: {ruta.name} | filas FACTURA ERP: {len(bo)}")

    return bo,ruta





def cargar_cartera_opcional():
    """
    Carga DIST. CARTERA y cruza:
      Nro. Cliente (Output) -> Código Cuenta
      Analista de Facturación -> USUARIO DEL SOLICITANTE / ANALISTA EJECUTOR

    Para XLSB se intenta primero la hoja CLIENTES con encabezado en fila 1,
    que es la estructura mostrada en el archivo real. Si no coincide,
    se hace detección de encabezado dentro de las primeras 30 filas.
    """

    ruta = buscar(
        [
            # Se mantienen los patrones originales:
            "DIST. CARTERA*.xlsx",
            "DIST CARTERA*.xlsx",
            "*CARTERA SEPTIEMBRE 2026*.xlsx",

            # Soporte XLSB:
            "DIST. CARTERA*.xlsb",
            "DIST CARTERA*.xlsb",
            "*CARTERA SEPTIEMBRE 2026*.xlsb",
        ]
    )

    if not ruta:
        log(
            "DIST. CARTERA no encontrado. "
            "USUARIO DEL SOLICITANTE y ANALISTA EJECUTOR quedaran vacios."
        )
        return {}, None

    log(f"DIST. CARTERA encontrado: {ruta.name}")

    engine = "pyxlsb" if ruta.suffix.lower() == ".xlsb" else "openpyxl"

    if engine == "pyxlsb":
        try:
            excel = pd.ExcelFile(ruta, engine="pyxlsb")
        except ImportError as exc:
            raise ImportError(
                "Para leer DIST. CARTERA en formato .xlsb instala pyxlsb: "
                "pip install pyxlsb"
            ) from exc
        hojas_disponibles = list(excel.sheet_names)
    else:
        excel = pd.ExcelFile(ruta, engine="openpyxl")
        hojas_disponibles = list(excel.sheet_names)

    # Priorizar CLIENTES aunque tenga espacios o diferencias de mayúsculas.
    hojas = sorted(
        hojas_disponibles,
        key=lambda h: 0 if norm(h) == "CLIENTES" else 1
    )

    datos = None
    nombre_hoja = None
    fila_header = None
    columna_cliente = None
    columna_analista = None

    def detectar_columnas(df):
        cols = [txt(c) for c in df.columns]

        c_cliente = next(
            (c for c in cols if norm(c) == "CODIGO CUENTA"),
            None
        )
        if not c_cliente:
            c_cliente = next(
                (
                    c for c in cols
                    if (
                        ("CODIGO" in norm(c) and "CUENTA" in norm(c))
                        or norm(c) == "CODIGO CLIENTE"
                    )
                ),
                None
            )

        c_analista = next(
            (c for c in cols if norm(c) == "ANALISTA DE FACTURACION"),
            None
        )
        if not c_analista:
            c_analista = next(
                (c for c in cols if "ANALISTA" in norm(c)),
                None
            )

        return c_cliente, c_analista

    for hoja in hojas:
        # Primero: estructura real mostrada, encabezado en fila 1.
        try:
            prueba = pd.read_excel(
                ruta,
                sheet_name=hoja,
                header=0,
                dtype=str,
                engine=engine
            ).fillna("")
            prueba.columns = [txt(c) for c in prueba.columns]
            cc, ca = detectar_columnas(prueba)
            log(
                "Cartera - encabezados normalizados detectados: "
                + " | ".join(f"{c}=>{norm(c)}" for c in prueba.columns[:20])
            )
            if cc and ca:
                datos = prueba
                nombre_hoja = hoja
                fila_header = 1
                columna_cliente = cc
                columna_analista = ca
                break
        except Exception as exc:
            log(f"Cartera - no se pudo leer {hoja} con header fila 1: {exc}")

        # Respaldo: buscar encabezado en primeras 30 filas.
        try:
            muestra = pd.read_excel(
                ruta,
                sheet_name=hoja,
                header=None,
                nrows=30,
                dtype=str,
                engine=engine
            ).fillna("")
        except Exception:
            continue

        for idx in range(len(muestra)):
            encabezados = [txt(v) for v in muestra.iloc[idx].tolist()]
            df_cab = pd.DataFrame(columns=encabezados)
            cc, ca = detectar_columnas(df_cab)
            if cc and ca:
                prueba = pd.read_excel(
                    ruta,
                    sheet_name=hoja,
                    header=idx,
                    dtype=str,
                    engine=engine
                ).fillna("")
                prueba.columns = [txt(c) for c in prueba.columns]
                cc, ca = detectar_columnas(prueba)
                if cc and ca:
                    datos = prueba
                    nombre_hoja = hoja
                    fila_header = idx + 1
                    columna_cliente = cc
                    columna_analista = ca
                    break
        if datos is not None:
            break

    if datos is None:
        # Mostrar cabeceras de CLIENTES para diagnosticar sin ocultar el problema.
        try:
            hoja_diag = next((h for h in hojas if norm(h) == "CLIENTES"), hojas[0])
            diag = pd.read_excel(
                ruta,
                sheet_name=hoja_diag,
                header=0,
                nrows=3,
                dtype=str,
                engine=engine
            )
            log("Columnas vistas en DIST. CARTERA: " + " | ".join(map(str, diag.columns)))
        except Exception:
            pass

        log(
            f"Cartera encontrada ({ruta.name}) pero no se detecto "
            "Codigo Cuenta / Analista de Facturacion; se omite cruce."
        )
        return {}, ruta

    def normalizar_codigo_cliente(v):
        s = txt(v).replace(" ", "")
        if re.fullmatch(r"\d+\.0", s):
            s = s[:-2]
        # Mantener solo el valor del código; 0248043 y 248043 deben cruzar.
        if re.fullmatch(r"\d+", s):
            s = s.lstrip("0") or "0"
        return s

    mapa = {}
    duplicados = set()

    for _, fila in datos.iterrows():
        codigo = normalizar_codigo_cliente(fila.get(columna_cliente, ""))
        analista = txt(fila.get(columna_analista, ""))

        if not codigo or not analista:
            continue

        if codigo in mapa and norm(mapa[codigo]) != norm(analista):
            duplicados.add(codigo)
            continue

        mapa[codigo] = analista

    for codigo in duplicados:
        mapa.pop(codigo, None)

    log(
        f"Cartera cargada: {ruta.name} | "
        f"hoja: {nombre_hoja} | header: {fila_header} | "
        f"cliente: {columna_cliente} | analista: {columna_analista} | "
        f"clientes únicos: {len(mapa)} | ambiguos: {len(duplicados)}"
    )

    return mapa, ruta

def cargar_salesforce_casos():
    """
    PASO 6: carga Casos Cerrados NC.xlsx.

    Cruces:
      1) Número del caso -> Descripción del problema
         Esta es la llave correcta para CODIFICACION / PROBLEMA ORIGINAL.
      2) Núm. Factura -> Número del caso, SOLO cuando la factura
         tiene un único caso asociado.

    Las filas repetidas del mismo caso NO se consideran conflicto
    si "Descripción del problema" es la misma.
    """
    ruta = buscar(["Casos Cerrados NC*.xlsx", "*Casos Cerrados*NC*.xlsx"])

    if not ruta:
        log("No se encontró Casos Cerrados NC.xlsx; Paso 6 Salesforce quedará pendiente.")
        return {}, {}, set(), None

    wb = load_workbook(ruta, read_only=True, data_only=True)
    mejor = None

    for sn in wb.sheetnames:
        wsx = wb[sn]
        hr = buscar_encabezado_ws(
            wsx,
            ["Número del caso", "Descripción del problema"],
            40
        )
        if hr:
            mejor = (sn, hr)
            break

    wb.close()

    if not mejor:
        raise ValueError(
            f"No pude detectar Número del caso / Descripción del problema en {ruta.name}"
        )

    sn, hr = mejor
    d = pd.read_excel(
        ruta,
        sheet_name=sn,
        header=hr-1,
        dtype=object
    ).fillna("")
    d.columns = [txt(c) for c in d.columns]

    ccaso = buscar_columna(
        d.columns,
        "Número del caso",
        "Numero del caso"
    )
    cdescproblema = buscar_columna(
        d.columns,
        "Descripción del problema",
        "Descripcion del problema"
    )
    cfact = buscar_columna(
        d.columns,
        "Núm. Factura",
        "Num. Factura",
        "Num Factura",
        "Nro. Factura"
    )

    if not ccaso or not cdescproblema:
        raise ValueError(
            f"Faltan Número del caso / Descripción del problema en {ruta.name}"
        )

    d = d[d[ccaso].map(txt).ne("")].copy()
    d = d[
        ~d[ccaso].astype(str).str.upper().str.contains("TOTAL", na=False)
    ].copy()

    # Caso -> descripción del problema.
    # Si un mismo caso aparece varias veces por comentarios,
    # se usa el valor si todos los no vacíos coinciden.
    temporal_caso = {}
    for _, r in d.iterrows():
        caso = norm_caso(r[ccaso])
        desc = txt(r[cdescproblema])
        if not caso:
            continue
        if desc:
            temporal_caso.setdefault(caso, []).append(desc)

    mapa_por_caso = {}
    casos_desc_ambiguos = set()

    for caso, valores in temporal_caso.items():
        unicos = list(dict.fromkeys(
            v for v in valores if txt(v)
        ))
        if len(unicos) == 1:
            mapa_por_caso[caso] = unicos[0]
        elif len(unicos) > 1:
            casos_desc_ambiguos.add(caso)

    # Respaldo para NRO CASO:
    # FACTURA RELACIONADA <-> Núm. Factura.
    mapa_caso_por_factura = {}
    facturas_ambiguas = set()

    if cfact:
        temporal = {}

        for _, r in d.iterrows():
            factura = norm_doc(r[cfact])
            caso = norm_caso(r[ccaso])

            if not factura or not caso:
                continue

            temporal.setdefault(factura, set()).add(caso)

        for factura, casos in temporal.items():
            if len(casos) == 1:
                mapa_caso_por_factura[factura] = next(iter(casos))
            else:
                facturas_ambiguas.add(factura)

    log(
        f"Salesforce cargado: {ruta.name} | "
        f"casos con Descripción del problema única: {len(mapa_por_caso)} | "
        f"casos con descripción ambigua: {len(casos_desc_ambiguos)} | "
        f"facturas con caso único: {len(mapa_caso_por_factura)} | "
        f"facturas ambiguas: {len(facturas_ambiguas)}"
    )

    return mapa_por_caso, mapa_caso_por_factura, facturas_ambiguas, ruta

def cargar_codificacion():

    """

    Carga CODIFICACION MOTIVO Y SUBMOTIVOS SUNAT.xlsx usando la estructura real:



    Hoja: PROBLEMA ORIGINAL

    A: Descripción del problema (Campo Salesforce)

    B: Tipo Problema (Siebel)

    C: Descripción Problema (Siebel)



    Llave: la Descripción del problema obtenida desde Salesforce.

    """

    ruta = buscar([

        "CODIFICACION MOTIVO Y SUBMOTIVO SUNAT*.xlsx",

        "CODIFICACION MOTIVO Y SUBMOTIVOS SUNAT*.xlsx",

        "CODIFICACION MOTIVO Y SUBMOTIVOS*.xlsx",

        "*CODIFICACION*MOTIVO*SUBMOTIVO*.xlsx",

    ])



    if not ruta:

        log("No se encontró CODIFICACION MOTIVO Y SUBMOTIVOS SUNAT.xlsx; Problema/Descripción Problema quedarán pendientes.")

        return {}, None



    wb = load_workbook(ruta, read_only=True, data_only=True)



    if "PROBLEMA ORIGINAL" in wb.sheetnames:

        sn = "PROBLEMA ORIGINAL"

    elif "PROBLEMA COPIA" in wb.sheetnames:

        sn = "PROBLEMA COPIA"

    else:

        wb.close()

        raise ValueError(

            f"{ruta.name} no contiene las hojas PROBLEMA ORIGINAL / PROBLEMA COPIA."

        )



    wsx = wb[sn]

    hr = buscar_encabezado_ws(

        wsx,

        [

            "Descripción del problema (Campo Salesforce)",

            "Tipo Problema (Siebel)",

            "Descripción Problema (Siebel)",

        ],

        10

    )

    wb.close()



    if not hr:

        raise ValueError(

            f"No pude identificar los encabezados reales de {sn} en {ruta.name}."

        )



    d = pd.read_excel(ruta, sheet_name=sn, header=hr-1, dtype=object).fillna("")

    d.columns = [txt(c) for c in d.columns]



    ck = buscar_columna(d.columns, "Descripción del problema (Campo Salesforce)")

    cprob = buscar_columna(d.columns, "Tipo Problema (Siebel)")

    cdes = buscar_columna(d.columns, "Descripción Problema (Siebel)")



    if not ck or not cprob or not cdes:

        raise ValueError(

            f"Faltan columnas esperadas en {ruta.name} / {sn}."

        )



    mp = {}

    for _, r in d.iterrows():

        llave = norm_codif(r[ck])

        if not llave:

            continue

        mp[llave] = (txt(r[cprob]), txt(r[cdes]))



    log(

        f"Codificación cargada: {ruta.name} | hoja: {sn} | "

        f"registros: {len(mp)}"

    )



    return mp, ruta





def aplicar_paso6(ws,fh,H,filas_nuevas,bo_grupos,revisar):

    """Completa Paso 6 solo sobre las filas nuevas agregadas en esta ejecución."""

    def col(h): return H.get(norm(h))

    def getv(r,h):

        c=col(h); return ws.cell(r,c).value if c else None

    def setv(r,h,v,rojo=True):

        c=col(h)

        if not c: return

        cel=ws.cell(r,c); cel.value=v

        if rojo:

            f=copy(cel.font)

            cel.font=Font(name=f.name or "Arial",size=f.sz or 8,bold=f.bold,italic=f.italic,color="FF0000")



    casos, casos_por_factura, facturas_ambiguas, sf_ruta = cargar_salesforce_casos()

    codif, cod_ruta = cargar_codificacion()



    # Secuencia ORDEN: continúa desde el máximo histórico existente.

    max_orden=0

    corden=col("ORDEN")

    if corden:

        for r in range(fh+1,filas_nuevas[0] if filas_nuevas else ws.max_row+1):

            try: max_orden=max(max_orden,int(float(str(ws.cell(r,corden).value))))

            except: pass



    # TIEMPO NC: el procedimiento dice "el mismo que el formato".

    # Se conserva exactamente el último valor histórico no vacío, sin inventar una regla.

    tiempo_formato=""

    ctiempo=col("TIEMPO NC")

    if ctiempo:

        for r in range((filas_nuevas[0]-1 if filas_nuevas else ws.max_row),fh,-1):

            v=ws.cell(r,ctiempo).value

            if v not in (None,""):

                tiempo_formato=v; break



    if filas_nuevas:
        log(
            f"PASO 6 - ORDEN histórico máximo detectado: {max_orden}. "
            f"Primera fila nueva recibirá ORDEN {max_orden + 1}."
        )

    # Para Cantidad de Campañas se cuenta CCC1 sobre TODO el histórico + nuevas filas.

    # Primero se preparan los datos del Paso 6 de cada nueva fila.

    for i,r in enumerate(filas_nuevas,1):

        nro_caso = txt(getv(r, "NRO CASO"))



        # El procedimiento original espera NumCaso_VF desde BO.

        # El BO recibido actualmente NO trae esa columna. Como respaldo, si NRO CASO

        # está vacío, se busca una coincidencia ÚNICA entre FACTURA RELACIONADA de

        # BASE_NC y Núm. Factura de Casos Cerrados NC.xlsx. Si hay más de un caso,

        # no se inventa el valor y se envía a REVISAR_RPA.

        if not nro_caso:

            factura_rel = norm_doc(getv(r, "FACTURA RELACIONADA"))

            if factura_rel in facturas_ambiguas:

                revisar.append((

                    txt(getv(r, "NOTA CREDITO")),

                    f"No se pudo completar NRO CASO: la factura relacionada {factura_rel} tiene varios casos en Salesforce."

                ))

            else:

                nro_caso = casos_por_factura.get(factura_rel, "")

                if nro_caso:

                    setv(r, "NRO CASO", nro_caso)



        orden_temporal = casos.get(norm_caso(nro_caso), "")



        if nro_caso and not orden_temporal:

            revisar.append((

                txt(getv(r, "NOTA CREDITO")),

                f"NRO CASO {nro_caso} no encontrado en Casos Cerrados NC.xlsx."

            ))



        if not nro_caso:

            revisar.append((

                txt(getv(r, "NOTA CREDITO")),

                "NRO CASO vacío: BO sin NumCaso_VF y sin cruce único por Factura Relacionada en Salesforce."

            ))



        # Cruce por Descripción del problema de Salesforce -> CODIFICACION.

        if orden_temporal:

            prob,desprob=codif.get(norm_codif(orden_temporal),("",""))

            if prob: setv(r,"Problema",prob)

            if desprob: setv(r,"Descripción Problema",desprob)

            if codif and not (prob or desprob):

                revisar.append((txt(getv(r,"NOTA CREDITO")),f"Descripción del problema '{orden_temporal}' sin cruce en CODIFICACION."))



        # RESPONSABLE por NOTA CREDITO contra BO.

        key=norm_doc(getv(r,"NOTA CREDITO")); g=bo_grupos.get(key)

        if g is not None and len(g)>=1:

            b=g.iloc[0]

            cbo=buscar_columna(g.columns,"Responsable")

            resp=txt(b.get(cbo,"")) if cbo else ""

            if norm(resp)=="POR DEFINIR":
                resp="NEGOCIO"
            if norm(resp)=="CLIENTES":
                resp="CLIENTE"

            if resp:
                setv(r,"RESPONSABLE DE LA NOTA DE CREDITO",resp)
                if norm(resp) == "#VALORMULTIP":
                    revisar.append((
                        txt(getv(r,"NOTA CREDITO")),
                        "BO devuelve #VALORMÚLTIP directamente en Responsable; "
                        "el RPA no lo generó por agrupación."
                    ))



        fecha=getv(r,"FECHA NC")

        if isinstance(fecha,pd.Timestamp): fecha=fecha.to_pydatetime()

        if isinstance(fecha,datetime):

            setv(r,"AÑO",fecha.year)

            setv(r,"MES",["","ENERO","FEBRERO","MARZO","ABRIL","MAYO","JUNIO","JULIO","AGOSTO","SETIEMBRE","OCTUBRE","NOVIEMBRE","DICIEMBRE"][fecha.month])

        else:

            setv(r,"AÑO",datetime.now().year)

            setv(r,"MES",["","ENERO","FEBRERO","MARZO","ABRIL","MAYO","JUNIO","JULIO","AGOSTO","SETIEMBRE","OCTUBRE","NOVIEMBRE","DICIEMBRE"][datetime.now().month])

        setv(r,"TIEMPO NC",tiempo_formato)



        # ORDEN definitivo: NO deja la descripción temporal; continúa la secuencia histórica.

        max_orden+=1

        setv(r,"ORDEN",max_orden)



        motivo=txt(getv(r,"MOTIVO CLIENTE")); area=txt(getv(r,"AREA RESPONSABLE")); anio=txt(getv(r,"AÑO")); mes=txt(getv(r,"MES")); cli=txt(getv(r,"Codigo Cliente"))

        ccc=f"{motivo}{area}{anio}{mes}{cli}"

        ccc1=f"{motivo}{area}{anio}{cli}"

        setv(r,"CCC",ccc)

        setv(r,"CCC1",ccc1)

        setv(r,"Valor Registro",1)



    # Contadores calculados sobre histórico + nuevas filas, equivalentes a las fórmulas indicadas.

    if filas_nuevas:

        inicio=fh+1; fin=ws.max_row

        cccc=col("CCC"); cccc1=col("CCC1"); ccont=col("Contador Único según solicitud mensual")

        ccant=col("Cantidad de Campañas"); cccc2=col("CCC2"); ccont2=col("Contador Único según Cantidad de Campañas")

        # Frecuencia de CCC1 ponderada por Contador Único mensual (AQ), como SUMAR.SI(AR,AR,AQ).

        suma={}

        if cccc1 and ccont:

            for rr in range(inicio,fin+1):

                k=txt(ws.cell(rr,cccc1).value)

                if not k: continue

                try: v=float(ws.cell(rr,ccont).value or 0)

                except: v=0

                suma[k]=suma.get(k,0)+v

        for r in filas_nuevas:

            ccc=txt(getv(r,"CCC"))

            prev=txt(getv(r-1,"CCC")) if r>inicio else ""

            cont=0 if ccc and ccc==prev else 1

            setv(r,"Contador Único según solicitud mensual",cont)

            c1=txt(getv(r,"CCC1"))

            # agrega el contador recién calculado de esta fila a la suma del grupo

            suma[c1]=suma.get(c1,0)+cont



        # Ya con todas las nuevas filas incluidas, coloca Cantidad Campañas / CCC2.

        for r in filas_nuevas:

            c1=txt(getv(r,"CCC1")); cant=suma.get(c1,0)

            if float(cant).is_integer(): cant=int(cant)

            setv(r,"Cantidad de Campañas",cant)

            setv(r,"CCC2",f"{c1}{cant}")



        # Contador único según Cantidad de Campañas: compara CCC2 con fila anterior.

        for r in filas_nuevas:

            c2=txt(getv(r,"CCC2")); prev2=txt(getv(r-1,"CCC2")) if r>inicio else ""

            setv(r,"Contador Único según Cantidad de Campañas",0 if c2 and c2==prev2 else 1)



    log(f"PASO 6 aplicado a {len(filas_nuevas)} filas nuevas. Salesforce: {sf_ruta.name if sf_ruta else 'NO'} | Codificación: {cod_ruta.name if cod_ruta else 'NO'}")

    return sf_ruta,cod_ruta



def copiar_formato_fila(ws, origen, destino):

    for c in range(1,ws.max_column+1):

        a=ws.cell(origen,c); b=ws.cell(destino,c)

        if a.has_style:

            b._style=copy(a._style)

        if a.number_format: b.number_format=a.number_format

        if a.alignment: b.alignment=copy(a.alignment)

        if a.fill: b.fill=copy(a.fill)

        if a.border: b.border=copy(a.border)

        if a.protection: b.protection=copy(a.protection)





def _es_fuente_roja(celda):
    """Detecta el bloque de filas nuevas que el RPA marcó en rojo."""
    try:
        color = celda.font.color
        if color and color.type == "rgb" and color.rgb:
            return str(color.rgb).upper().endswith("FF0000")
    except Exception:
        pass
    return False


def _filas_nuevas_rojas(ws, fila_header, H):
    c_nc = H.get(norm("NOTA CREDITO"))
    if not c_nc:
        return []
    filas = []
    empezo = False
    for r in range(ws.max_row, fila_header, -1):
        cel = ws.cell(r, c_nc)
        if _es_fuente_roja(cel):
            filas.append(r)
            empezo = True
        elif empezo:
            break
    return sorted(filas)

def abrir_siebel_facturas():
    """Abre una sesión nueva de Edge y entra directamente al módulo Facturas."""
    log("PASO 7 - Abriendo Edge nuevo para Facturas...")
    subprocess.Popen(["cmd","/c","start","","msedge"])
    time.sleep(6.5)
    # PASO 7: maximizar la nueva ventana de Edge antes de continuar.
    pyautogui.hotkey("win","up")
    time.sleep(3.5)
    click(HERRAMIENTAS,3)
    click(SIEBEL,2)

    click(COORDENADA_1,4.5)
    click(COORDENADA_2,3)

    click(LOGIN,15)
    # IMPORTANTE: en este flujo NO se presiona FLECHA_MODULOS.
    # Facturas queda accesible directamente después del login.
    click(MODULO_FACTURAS,5)


def exportar_facturas_siebel(facturas):
    """Consulta por FACTURA RELACIONADA y exporta el resultado de Facturas."""
    facturas = [] if facturas is None else [norm_doc(x) for x in facturas if norm_doc(x)]
    facturas = list(dict.fromkeys(facturas))
    if not facturas:
        raise ValueError("PASO 7: no hay FACTURA RELACIONADA para consultar en Siebel.")

    texto_or = " OR ".join(facturas)
    destino = CARPETA / f"Output_2_Facturas_{datetime.now():%Y%m%d_%H%M%S}.csv"

    log(f"PASO 7 - Facturas únicas para consulta: {len(facturas)}")
    log(f"PASO 7 - Longitud del OR: {len(texto_or)} caracteres")


    abrir_siebel_facturas()

    log("PASO 7 - Consulta Facturas...")
    click(CONSULTA_FACTURAS,1.5)

    log("PASO 7 - Pegando OR en Número Definitivo de la factura...")
    click(NUMERO_DEFINITIVO_FACTURA,.4)
    pyautogui.hotkey("ctrl","a")
    pyperclip.copy(texto_or)
    pyautogui.hotkey("ctrl","v")
    time.sleep(2.5)
    pyautogui.press("enter")
    time.sleep(7.5)

    log("PASO 7 - Menú Facturas...")
    click(MENU_FACTURAS,1.5)
    log("PASO 7 - Exportar Facturas...")
    click(EXPORTAR_FACTURAS,7)

    # Son los mismos botones ya validados en los RPAs anteriores.
    log("PASO 7 - Siguiente...")
    click(SIGUIENTE,40)
    log("PASO 7 - Guardar...")
    click(GUARDAR_SIEBEL,9)

    log("PASO 7 - Ventana Guardar como...")
    pyautogui.hotkey("alt","n"); time.sleep(3.5)
    pyautogui.hotkey("ctrl","a"); time.sleep(2)
    pyperclip.copy(str(destino))
    pyautogui.hotkey("ctrl","v"); time.sleep(3.5)
    pyautogui.press("enter"); time.sleep(4.5)

    limite=time.time()+120
    while time.time()<limite:
        if destino.exists() and destino.stat().st_size:
            time.sleep(5.5)
            # Cierra/acepta la ventana adicional posterior al guardado.
            pyautogui.press("enter")
            time.sleep(3.5)
            log(f"PASO 7 - Output Facturas guardado: {destino.name}")
            return destino
        time.sleep(2.5)

    nuevos=sorted(DESCARGAS.glob("*.csv"),key=lambda p:p.stat().st_mtime,reverse=True)
    if nuevos and time.time()-nuevos[0].stat().st_mtime<180:
        shutil.move(str(nuevos[0]),str(destino))
        return destino
    raise FileNotFoundError("PASO 7: no se encontró el CSV exportado de Facturas.")


def _buscar_columna_flexible(columnas, *nombres):
    """Busca primero exacto normalizado y luego por palabras clave."""
    c = buscar_columna(columnas, *nombres)
    if c:
        return c
    normalizadas = {c: norm(c) for c in columnas}
    for nombre in nombres:
        objetivo = norm(nombre)
        palabras = [x for x in objetivo.split() if len(x) > 2]
        for original, ncol in normalizadas.items():
            if palabras and all(p in ncol for p in palabras):
                return original
    return None


def _columna_exacta(columnas,*nombres):
    mapa={norm(c):c for c in columnas}
    for nombre in nombres:
        k=norm(nombre)
        if k in mapa:
            return mapa[k]
    return None


def procesar_output_facturas(ruta_csv):
    """
    OUTPUT 2 - FACTURAS

    La fuente REAL viene en UTF-16 + TAB.
    Cruce:
      BASE_NC.FACTURA RELACIONADA
      <-> Número Definitivo de la Factura

    Para USD:
      Fecha T-1 = Fecha Factura - 1 día
      TC = BCRP PD04640PD (Sistema bancario SBS Venta)
      Si T-1 no tiene dato, usa el último TC anterior disponible
      Base Imponible Soles RPA = Base Imponible USD * TC
    """
    df=leer_csv(ruta_csv)
    df.columns=[txt(c) for c in df.columns]

    c_num_factura=_columna_exacta(
        df.columns,
        "Numero Factura",
        "Número Factura"
    )
    c_def=_columna_exacta(
        df.columns,
        "Número Definitivo de la Factura",
        "Numero Definitivo de la Factura"
    )
    c_contrato=_columna_exacta(
        df.columns,
        "Numero Contrato",
        "Número Contrato"
    )
    c_cliente=_columna_exacta(
        df.columns,
        "Numero Cliente",
        "Número Cliente"
    )
    c_fecha=_columna_exacta(
        df.columns,
        "Fecha Factura"
    )
    c_moneda=_columna_exacta(
        df.columns,
        "Moneda Original"
    )
    c_base=_columna_exacta(
        df.columns,
        "Base Imponible"
    )
    c_imp=_columna_exacta(
        df.columns,
        "Importe Impuesto"
    )
    c_total=_columna_exacta(
        df.columns,
        "Importe Total"
    )

    requeridas={
        "Número Definitivo de la Factura":c_def,
        "Numero Contrato":c_contrato,
        "Fecha Factura":c_fecha,
        "Moneda Original":c_moneda,
        "Base Imponible":c_base,
    }
    faltan=[k for k,v in requeridas.items() if not v]
    if faltan:
        raise KeyError(
            "OUTPUT 2 FACTURAS: faltan columnas: "
            + ", ".join(faltan)
            + f". Detectadas: {list(df.columns)}"
        )

    # Texto desde el origen: así 000094 sigue siendo 000094.
    for c in [c_num_factura,c_def,c_contrato,c_cliente]:
        if c:
            df[c]=df[c].map(txt)

    # Fechas del export tienen formato dd/mm/yyyy.
    df[c_fecha]=pd.to_datetime(
        df[c_fecha],
        format="%d/%m/%Y",
        errors="coerce"
    )

    # Limpieza de coma decimal -> número.
    for c in [c_base,c_imp,c_total]:
        if c:
            df[c]=df[c].map(num)

    df["__FACTURA_KEY__"]=df[c_def].map(norm_doc)

    def alt_key(v):
        s=txt(v).upper().replace(" ","")
        # FF001 -> F001 / BB001 -> B001.
        if re.match(r"^([FB])\1\d{3}-",s):
            s=s[1:]
        return norm_doc(s)

    df["__FACTURA_ALT_KEY__"]=(
        df[c_num_factura].map(alt_key)
        if c_num_factura
        else ""
    )

    df["__MONEDA__"]=df[c_moneda].map(
        lambda x:re.sub(r"\s+","",norm(x))
    )

    # PEN/no-USD: Base Imponible ya está en soles.
    # USD: se deja en blanco hasta obtener TC BCRP/SBS correcto.
    df["__BASE_SOLES__"]=df[c_base]
    df["__FECHA_SBS__"]=pd.NaT          # T-1 solicitado
    df["__FECHA_BCRP_USADA__"]=pd.NaT   # fecha real con cotización
    df["__TC_VENTA_SBS__"]=None

    _mask_usd=df["__MONEDA__"].str.contains("USD",na=False)
    df.loc[_mask_usd,"__BASE_SOLES__"]=None

    monedas=df["__MONEDA__"].value_counts(dropna=False).to_dict()

    log(
        "PASO 7 - OUTPUT 2 correctamente separado. "
        f"Filas={len(df)} | columnas={len(df.columns)-6}"
    )
    log(
        "PASO 7 - Llave: FACTURA RELACIONADA "
        f"<-> {c_def}"
    )
    log(
        f"PASO 7 - Monedas detectadas: {monedas}"
    )
    log(
        f"PASO 7 - USD detectados: "
        f"{int(df['__MONEDA__'].str.contains('USD',na=False).sum())}"
    )

    if len(df)==0:
        raise ValueError("OUTPUT 2 FACTURAS quedó vacío después de leerlo.")

    return df,{
        "numero_factura":c_num_factura,
        "definitivo":c_def,
        "contrato":c_contrato,
        "cliente":c_cliente,
        "fecha":c_fecha,
        "moneda":c_moneda,
        "base":c_base,
        "impuesto":c_imp,
        "total":c_total,
    }

MESES_BCRP = {
    "ENE":1, "FEB":2, "MAR":3, "ABR":4,
    "MAY":5, "JUN":6, "JUL":7, "AGO":8,
    "SET":9, "SEP":9, "OCT":10, "NOV":11, "DIC":12,
}


def _fecha_periodo_bcrp(nombre):
    """Convierte, por ejemplo, 16.Abr.26 -> date(2026,4,16)."""
    s=txt(nombre)
    m=re.fullmatch(
        r"(\d{1,2})\.([A-Za-zÁÉÍÓÚáéíóú]{3})\.(\d{2,4})",
        s
    )
    if not m:
        return None

    dia=int(m.group(1))
    mes_txt=norm(m.group(2))[:3]
    mes=MESES_BCRP.get(mes_txt)
    if not mes:
        return None

    anio=int(m.group(3))
    if anio < 100:
        anio += 2000

    try:
        return datetime(anio,mes,dia).date()
    except ValueError:
        return None


def _obtener_mapa_bcrp(fecha_desde, fecha_hasta):
    """
    Descarga de una sola vez la serie oficial:
      PD04640PD = TC Sistema bancario SBS (S/ por US$) - Venta.
    """
    url=(
        f"{BCRP_API}/"
        f"{fecha_desde:%Y-%m-%d}/"
        f"{fecha_hasta:%Y-%m-%d}"
    )

    log(
        "BCRP - Consultando serie "
        f"{BCRP_SERIE}: {fecha_desde:%d/%m/%Y} "
        f"a {fecha_hasta:%d/%m/%Y}"
    )

    resp=requests.get(
        url,
        timeout=BCRP_TIMEOUT,
        headers={"User-Agent":"Mozilla/5.0"}
    )
    resp.raise_for_status()
    data=resp.json()

    periodos=data.get("periods",[])
    mapa={}

    for periodo in periodos:
        fecha=_fecha_periodo_bcrp(periodo.get("name",""))
        if not fecha:
            continue

        valores=periodo.get("values",[])
        if not valores:
            mapa[fecha]=None
            continue

        valor_txt=txt(valores[0])
        if not valor_txt or norm(valor_txt) in {"N.D.","N.D","ND","S/M"}:
            mapa[fecha]=None
            continue

        mapa[fecha]=num(valor_txt)

    return mapa


def aplicar_tipo_cambio_bcrp(df_facturas, cols, revisar):
    """
    Regla validada con Listprefact:

      Si Moneda Original = USD:
        Fecha T-1 = Fecha Factura - 1 día calendario.

        Si T-1 tiene cotización:
            usar TC Sistema bancario SBS - Venta (BCRP PD04640PD).

        Si T-1 no tiene cotización (sábado, domingo, feriado o n.d.):
            retroceder hasta el último TC publicado anterior.

        Base Imponible Soles =
            Base Imponible USD * TC Venta BCRP/SBS

    La API se consulta UNA sola vez para todo el rango requerido.
    """
    c_fecha=cols["fecha"]
    usd=df_facturas["__MONEDA__"].str.contains("USD",na=False)

    if not usd.any():
        log(
            "PASO 7 - No hay filas USD; "
            f"monedas encontradas: "
            f"{df_facturas['__MONEDA__'].value_counts(dropna=False).to_dict()}"
        )
        return df_facturas

    fechas_t1=[]

    for idx in df_facturas.index[usd]:
        ff=df_facturas.at[idx,c_fecha]

        if pd.isna(ff):
            revisar.append((
                df_facturas.at[idx,"__FACTURA_KEY__"],
                "USD sin Fecha Factura; no se pudo consultar BCRP."
            ))
            continue

        if isinstance(ff,pd.Timestamp):
            ff=ff.to_pydatetime()

        fecha_t1=(ff-timedelta(days=1)).date()
        df_facturas.at[idx,"__FECHA_SBS__"]=pd.Timestamp(fecha_t1)
        fechas_t1.append(fecha_t1)

    if not fechas_t1:
        return df_facturas

    fecha_min=min(fechas_t1)-timedelta(days=BCRP_MAX_DIAS_RETROCESO)
    fecha_max=max(fechas_t1)

    try:
        mapa_tc=_obtener_mapa_bcrp(fecha_min,fecha_max)
    except Exception as exc:
        msg=f"No se pudo consultar API BCRP: {exc}"
        log("BCRP - ERROR: "+str(exc))
        for idx in df_facturas.index[usd]:
            revisar.append((
                df_facturas.at[idx,"__FACTURA_KEY__"],
                msg
            ))
        return df_facturas

    cache={}
    for fecha_t1 in sorted(set(fechas_t1)):
        fecha_usada=fecha_t1
        tc=None
        retroceso=None

        for dias in range(BCRP_MAX_DIAS_RETROCESO+1):
            valor=mapa_tc.get(fecha_usada)
            if valor is not None:
                tc=float(valor)
                retroceso=dias
                break
            fecha_usada-=timedelta(days=1)

        cache[fecha_t1]=(fecha_usada if tc is not None else None,tc,retroceso)

        if tc is not None:
            estado=(
                "T-1 EXACTO"
                if retroceso==0
                else f"ULTIMO TC ANTERIOR ({retroceso} día(s))"
            )
            log(
                f"BCRP - T-1 {fecha_t1:%d/%m/%Y} -> "
                f"{fecha_usada:%d/%m/%Y} | TC Venta={tc} | {estado}"
            )
        else:
            log(
                f"BCRP - SIN TC para T-1 {fecha_t1:%d/%m/%Y} "
                f"ni en {BCRP_MAX_DIAS_RETROCESO} días anteriores."
            )

    for idx in df_facturas.index[usd]:
        fs=df_facturas.at[idx,"__FECHA_SBS__"]
        if pd.isna(fs):
            continue

        fecha_t1=fs.date() if isinstance(fs,pd.Timestamp) else fs
        fecha_usada,tc,retroceso=cache.get(fecha_t1,(None,None,None))

        if tc is None:
            revisar.append((
                df_facturas.at[idx,"__FACTURA_KEY__"],
                f"No se obtuvo TC BCRP/SBS para T-1 {fecha_t1:%d/%m/%Y}; "
                "Base Imponible USD quedó sin convertir."
            ))
            continue

        base=df_facturas.at[idx,cols["base"]]
        if base is None or pd.isna(base):
            revisar.append((
                df_facturas.at[idx,"__FACTURA_KEY__"],
                "USD sin Base Imponible numérica."
            ))
            continue

        df_facturas.at[idx,"__FECHA_BCRP_USADA__"]=pd.Timestamp(fecha_usada)
        df_facturas.at[idx,"__TC_VENTA_SBS__"]=tc
        df_facturas.at[idx,"__BASE_SOLES__"]=round(
            float(base)*float(tc),
            2
        )

    return df_facturas


def guardar_output_facturas_procesado(df_facturas, cols):
    ruta=CARPETA/f"FACTURAS_{datetime.now():%Y%m%d_%H%M%S}.xlsx"

    salida=df_facturas.copy()
    salida["Fecha T-1"]=salida["__FECHA_SBS__"]
    salida["Fecha BCRP usada"]=salida["__FECHA_BCRP_USADA__"]
    salida["TC Venta BCRP SBS"]=salida["__TC_VENTA_SBS__"]
    salida["Base Imponible Soles RPA"]=salida["__BASE_SOLES__"]

    ocultas=[
        "__FACTURA_KEY__",
        "__FACTURA_ALT_KEY__",
        "__MONEDA__",
        "__BASE_SOLES__",
        "__FECHA_SBS__",
        "__FECHA_BCRP_USADA__",
        "__TC_VENTA_SBS__",
    ]
    salida=salida.drop(
        columns=[c for c in ocultas if c in salida.columns]
    )

    _guardar_dataframe_como_tabla(
        salida,
        ruta,
        "FACTURAS",
        "TablaFacturas",
        columnas_texto=[
            x for x in [
                cols.get("numero_factura"),
                cols.get("definitivo"),
                cols.get("contrato"),
                cols.get("cliente"),
            ]
            if x
        ]
    )

    return ruta

def completar_base_paso7(base_ruta, df_facturas, cols, revisar_extra):
    wb=load_workbook(base_ruta)
    if "CONSOLIDADO" not in wb.sheetnames:
        raise ValueError("BASE_NC no tiene hoja CONSOLIDADO.")

    ws=wb["CONSOLIDADO"]
    fh=buscar_encabezado_ws(ws,["NOTA CREDITO","FACTURA RELACIONADA"],30)
    if not fh:
        raise ValueError("PASO 7: no se encontró encabezado de CONSOLIDADO.")

    H={
        norm(ws.cell(fh,c).value):c
        for c in range(1,ws.max_column+1)
        if ws.cell(fh,c).value is not None
    }

    filas=_filas_nuevas_rojas(ws,fh,H)
    if not filas:
        log("PASO 7 - No se detectaron filas nuevas rojas en CONSOLIDADO.")
        return base_ruta

    c_fact_rel=H.get(norm("FACTURA RELACIONADA"))
    c_base_rel=H.get(norm("BASE IMPONIBLE SOLES FACTURA RELACIONADA"))
    c_contrato_rel=H.get(norm("Contrato_Comp_Rel"))
    c_nc=H.get(norm("NOTA CREDITO"))

    if not c_fact_rel:
        raise KeyError("PASO 7: BASE_NC no tiene FACTURA RELACIONADA.")
    if not c_base_rel:
        raise KeyError("PASO 7: BASE_NC no tiene BASE IMPONIBLE SOLES FACTURA RELACIONADA.")
    if not c_contrato_rel:
        raise KeyError("PASO 7: BASE_NC no tiene Contrato_Comp_Rel.")

    # Índice principal por Número Definitivo de la Factura.
    grupos={}
    validos=df_facturas[df_facturas["__FACTURA_KEY__"].ne("")]
    for k,g in validos.groupby("__FACTURA_KEY__",sort=False):
        grupos[k]=g

    # Respaldo solo para diagnosticar casos donde la columna principal
    # no haya quedado bien exportada.
    grupos_alt={}
    if "__FACTURA_ALT_KEY__" in df_facturas.columns:
        alt=df_facturas[df_facturas["__FACTURA_ALT_KEY__"].ne("")]
        for k,g in alt.groupby("__FACTURA_ALT_KEY__",sort=False):
            grupos_alt[k]=g

    observaciones=list(revisar_extra)
    encontrados_principal=0
    encontrados_respaldo=0

    for i,r in enumerate(filas,1):
        factura=norm_doc(ws.cell(r,c_fact_rel).value)
        nota=txt(ws.cell(r,c_nc).value) if c_nc else ""

        if not factura:
            observaciones.append((nota,"PASO 7: FACTURA RELACIONADA vacía."))
            continue

        g=grupos.get(factura)
        origen="PRINCIPAL"

        if g is None or len(g)==0:
            # Respaldo controlado: Numero Factura FF/BB -> F/B
            g=grupos_alt.get(factura)
            origen="RESPALDO"

        if g is None or len(g)==0:
            observaciones.append((
                nota,
                f"PASO 7: {factura} no apareció ni en "
                "Número Definitivo de la Factura ni en el respaldo normalizado de Numero Factura."
            ))
            continue

        if origen=="PRINCIPAL":
            encontrados_principal+=1
        else:
            encontrados_respaldo+=1
            log(
                f"PASO 7 - {factura} encontrado por respaldo de Numero Factura; "
                "revisar export si esto ocurre con frecuencia."
            )

        # Si hay varias filas, completar solo si contrato/base son consistentes.
        contratos={
            txt(v)
            for v in g[cols["contrato"]].tolist()
            if txt(v)
        }
        bases={
            round(float(v),2)
            for v in g["__BASE_SOLES__"].tolist()
            if v is not None and not pd.isna(v)
        }

        if len(contratos)>1 or len(bases)>1:
            observaciones.append((
                nota,
                f"PASO 7: {factura} tiene múltiples valores "
                "de contrato/base en Output Facturas; revisar."
            ))
            continue

        contrato=next(iter(contratos),"")
        base_soles=next(iter(bases),None)

        if base_soles is not None:
            cel=ws.cell(r,c_base_rel)
            cel.value=base_soles
            f=copy(cel.font)
            cel.font=Font(
                name=f.name or "Arial",
                size=f.sz or 8,
                bold=f.bold,
                italic=f.italic,
                color="FF0000"
            )
        else:
            observaciones.append((
                nota,
                f"PASO 7: {factura} sin Base Imponible convertida a soles."
            ))

        if contrato:
            cel=ws.cell(r,c_contrato_rel)
            # Se mantiene EXACTAMENTE como texto; no se convierte a número.
            cel.value=str(contrato)
            cel.number_format="@"
            f=copy(cel.font)
            cel.font=Font(
                name=f.name or "Arial",
                size=f.sz or 8,
                bold=f.bold,
                italic=f.italic,
                color="FF0000"
            )

        if i%100==0 or i==len(filas):
            log(f"PASO 7 - Cruce BASE_NC: {i}/{len(filas)}")

    if "REVISAR_RPA" not in wb.sheetnames:
        wr=wb.create_sheet("REVISAR_RPA")
        wr.append(["NOTA CREDITO","OBSERVACION"])
    else:
        wr=wb["REVISAR_RPA"]

    for a,b in observaciones:
        wr.append([a,b])

    wb.save(base_ruta)

    total_encontrados=encontrados_principal+encontrados_respaldo
    log(
        f"PASO 7 - BASE_NC actualizada. "
        f"Esperadas={len(filas)} | "
        f"Encontradas={total_encontrados} | "
        f"por Número Definitivo={encontrados_principal} | "
        f"por respaldo Numero Factura={encontrados_respaldo}."
    )

    if len(filas)>0 and total_encontrados==0:
        raise ValueError(
            "PASO 7: 0 cruces encontrados. "
            "Se detiene porque el Output 2 fue leído incorrectamente "
            "o la llave no coincide."
        )
    return base_ruta

def ejecutar_paso7(base_ruta):
    """Orquesta el Paso 7 completo."""
    wb=load_workbook(base_ruta,read_only=False,data_only=False)
    ws=wb["CONSOLIDADO"]
    fh=buscar_encabezado_ws(ws,["NOTA CREDITO","FACTURA RELACIONADA"],30)
    H={norm(ws.cell(fh,c).value):c for c in range(1,ws.max_column+1) if ws.cell(fh,c).value is not None}
    filas=_filas_nuevas_rojas(ws,fh,H)
    c_fact=H.get(norm("FACTURA RELACIONADA"))
    facturas=[]
    if c_fact:
        for r in filas:
            v=norm_doc(ws.cell(r,c_fact).value)
            if v: facturas.append(v)
    wb.close()
    facturas=list(dict.fromkeys(facturas))
    if not facturas:
        log("PASO 7 - No hay facturas relacionadas nuevas; se omite.")
        return base_ruta,None,None

    csv_facturas=exportar_facturas_siebel(facturas)
    df_facturas,cols=procesar_output_facturas(csv_facturas)
    revisar=[]
    df_facturas=aplicar_tipo_cambio_bcrp(df_facturas,cols,revisar)
    xlsx_facturas=guardar_output_facturas_procesado(df_facturas,cols)
    completar_base_paso7(base_ruta,df_facturas,cols,revisar)
    return base_ruta,csv_facturas,xlsx_facturas


# ============================================================
# PASO 8 - VALIDACION REFACTURACION EN CONSULTA ACTIVIDADES ARGENTINA
# ============================================================

def abrir_siebel_actividades():
    log("PASO 8 - Abriendo Edge para Consulta Actividades Argentina...")
    subprocess.Popen(["cmd","/c","start","","msedge"])
    time.sleep(6.5)
    pyautogui.hotkey("win","up")
    time.sleep(3.5)

    click(HERRAMIENTAS,3)
    click(SIEBEL,2)

    click(COORDENADA_1,4.5)
    click(COORDENADA_2,3)

    click(LOGIN,15)

    click(FLECHA_MODULOS,1)
    click(CONSULTA_ACTIVIDADES_ARG,8)


def exportar_refacturacion_siebel():
    destino=CARPETA/f"Output_3_Refacturacion_{datetime.now():%Y%m%d_%H%M%S}.csv"

    abrir_siebel_actividades()

    log("PASO 8 - Consulta...")
    click(CONSULTA_ACTIVIDADES,6)

    escribir(CAMPO_TIPO,"NOTA DE CREDITO")
    escribir(CAMPO_CATEGORIA,"FACTURACIÓN")
    escribir(CAMPO_ESTADO,"CERRADA")

    # Igual al RPA validado anteriormente: mover horizontalmente hasta Región.
    for _ in range(8):
        click(FLECHA_DESPLAZAMIENTO,0.10)

    escribir(CAMPO_REGION,"FACTURACION LIMA")

    # Continuar desplazamiento hasta Fecha de cierre.
    for _ in range(20):
        click(FLECHA_DESPLAZAMIENTO,0.10)

    escribir(CAMPO_FECHA_CIERRE,FECHA_CIERRE_REFACT)
    pyautogui.press("enter")

    log("PASO 8 - Esperando 60 segundos por resultados...")
    time.sleep(61.5)

    click(MENU_ACTIVIDADES,7)
    click(EXPORTAR_ACTIVIDADES,7)

    log("PASO 8 - Siguiente... esperando 60 segundos antes de Guardar.")
    click(SIGUIENTE,60)

    log("PASO 8 - Guardar...")
    click(GUARDAR_SIEBEL,9)

    pyautogui.hotkey("alt","n")
    time.sleep(3.5)
    pyautogui.hotkey("ctrl","a")
    time.sleep(2)
    pyperclip.copy(str(destino))
    pyautogui.hotkey("ctrl","v")
    time.sleep(3.5)
    pyautogui.press("enter")
    time.sleep(4.5)

    limite=time.time()+120
    while time.time()<limite:
        if destino.exists() and destino.stat().st_size:
            time.sleep(5.5)
            pyautogui.press("enter")
            time.sleep(3.5)
            log(f"PASO 8 - Output Refacturación guardado: {destino.name}")
            return destino
        time.sleep(2.5)

    nuevos=sorted(
        DESCARGAS.glob("*.csv"),
        key=lambda p:p.stat().st_mtime,
        reverse=True
    )
    if nuevos and time.time()-nuevos[0].stat().st_mtime<180:
        shutil.move(str(nuevos[0]),str(destino))
        return destino

    raise FileNotFoundError(
        "PASO 8: no se encontró el CSV exportado de Consulta Actividades Argentina."
    )


def _leer_csv_refacturacion(ruta_csv):
    """
    OUTPUT 3 - REFACTURACIÓN.

    El archivo real exportado por Siebel viene UTF-16 delimitado
    por TAB. En Excel puede marcarse también Punto y coma, pero
    el delimitador real observado es TAB.

    Se reutiliza el lector robusto para no desplazar Comentarios.
    """
    df=leer_csv(ruta_csv)

    requeridas=[
        "Descripción",
        "Comentarios",
        "Nº Factura",
    ]

    faltan=[
        c for c in requeridas
        if _columna_exacta(df.columns,c) is None
    ]

    if faltan:
        raise KeyError(
            "OUTPUT 3 REFACTURACION: faltan columnas "
            + ", ".join(faltan)
            + f". Detectadas: {list(df.columns)}"
        )

    log(
        f"PASO 8 - OUTPUT 3 correctamente separado: "
        f"{len(df)} filas x {len(df.columns)} columnas."
    )

    return df

def _guardar_refacturacion_tabla(df, ruta):
    """
    Guarda el Output de Refacturación como Excel estructurado:
    una columna por campo, tabla, filtro y columnas de identificadores en texto.
    """
    if ruta.exists():
        ruta.unlink()

    salida = df.copy()

    # Todo lo que sea identificador se conserva como texto.
    for c in salida.columns:
        nc = norm(c)

        es_texto = (
            "ACTIVIDAD" in nc
            or "CLIENTE" in nc
            or "CODIGO POSTAL" in nc
            or "CONTRATO" in nc
            or "CASO" in nc
            or c in ("CODIGO_SUNAT", "CASO_BASE")
        )

        if es_texto:
            salida[c] = salida[c].map(
                lambda v: txt(v)
            )

    salida.to_excel(
        ruta,
        index=False,
        sheet_name="REFACTURACION",
        engine="openpyxl"
    )

    wb = load_workbook(ruta)
    ws = wb["REFACTURACION"]

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    encabezados = {
        txt(ws.cell(1, c).value): c
        for c in range(1, ws.max_column + 1)
    }

    for nombre, c in encabezados.items():
        nn = norm(nombre)

        es_texto = (
            "ACTIVIDAD" in nn
            or "CLIENTE" in nn
            or "CODIGO POSTAL" in nn
            or "CONTRATO" in nn
            or "CASO" in nn
            or nombre in ("CODIGO_SUNAT", "CASO_BASE")
        )

        if es_texto:
            for r in range(2, ws.max_row + 1):
                cel = ws.cell(r, c)
                cel.number_format = "@"

                if cel.value is not None:
                    cel.value = str(cel.value)

    # Convertir rango a tabla.
    if ws.max_row >= 2 and ws.max_column >= 1:
        ref = (
            f"A1:"
            f"{get_column_letter(ws.max_column)}"
            f"{ws.max_row}"
        )

        tabla = Table(
            displayName="TablaRefacturacion",
            ref=ref
        )

        tabla.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False
        )

        ws.add_table(tabla)

    # Anchos legibles.
    for c in range(1, ws.max_column + 1):
        letra = get_column_letter(c)

        ancho = 0
        for r in range(1, min(ws.max_row, 200) + 1):
            valor = ws.cell(r, c).value
            if valor is not None:
                ancho = max(ancho, len(str(valor)))

        ws.column_dimensions[letra].width = min(
            max(ancho + 2, 10),
            45
        )

    wb.save(ruta)


def procesar_output_refacturacion(ruta_csv):
    """
    OUTPUT 3 -> REFACTURACION.xlsx

    CODIGO_SUNAT = EXTRAE(Descripción;1;4)
    CASO_BASE    = últimos 8 dígitos de Comentarios
                   (equivalente práctico a DERECHA(...;8))
    """
    df=_leer_csv_refacturacion(ruta_csv)
    df.columns=[txt(c) for c in df.columns]

    c_desc=_columna_exacta(
        df.columns,
        "Descripción",
        "Descripcion"
    )
    c_com=_columna_exacta(
        df.columns,
        "Comentarios"
    )

    if not c_desc or not c_com:
        raise KeyError(
            "PASO 8: no se encontró Descripción / Comentarios."
        )

    for c in df.columns:
        df[c]=df[c].map(txt)

    df["CODIGO_SUNAT"]=df[c_desc].map(
        lambda v:txt(v)[:4].upper()
    )

    def caso_desde_comentario(v):
        s=txt(v)
        # Prioridad: CASO + número.
        m=re.search(
            r"\bCASO\s*:?\s*(\d{8})\b",
            s,
            flags=re.IGNORECASE
        )
        if m:
            return m.group(1)

        # Respaldo: últimos 8 dígitos del comentario.
        nums=re.findall(r"\d{8}",s)
        return nums[-1] if nums else ""

    df["CASO_BASE"]=df[c_com].map(
        caso_desde_comentario
    )

    no_vacios=int(
        df["CASO_BASE"].astype(str).str.strip().ne("").sum()
    )

    log(
        f"PASO 8 - CODIGO_SUNAT ejemplos: "
        f"{df['CODIGO_SUNAT'].head(5).tolist()}"
    )
    log(
        f"PASO 8 - CASO_BASE encontrados: "
        f"{no_vacios}/{len(df)}"
    )
    log(
        f"PASO 8 - CASO_BASE ejemplos: "
        f"{df['CASO_BASE'].head(5).tolist()}"
    )

    if len(df)>0 and no_vacios==0:
        raise ValueError(
            "PASO 8: Comentarios tiene datos pero CASO_BASE quedó vacío. "
            "Se detiene para no escribir REFACTURACION incorrectamente."
        )

    ruta=CARPETA/f"REFACTURACION_{datetime.now():%Y%m%d_%H%M%S}.xlsx"

    _guardar_refacturacion_tabla(
        df,
        ruta
    )

    return df,ruta

def _asegurar_columna_final(ws,fh,H,nombre):
    c=H.get(norm(nombre))
    if c:
        return c

    c=ws.max_column+1
    ws.cell(fh,c).value=nombre
    H[norm(nombre)]=c

    # Extender tablas existentes para incluir la nueva columna.
    for tabla in ws.tables.values():
        ini,fin=tabla.ref.split(":")
        fila_fin=re.search(r"(\\d+)$",fin)
        fila_fin=int(fila_fin.group(1)) if fila_fin else ws.max_row
        tabla.ref=f"{ini}:{get_column_letter(c)}{fila_fin}"

    return c


def aplicar_refacturacion_base(base_ruta,df_ref):
    wb=load_workbook(base_ruta)
    ws=wb["CONSOLIDADO"]

    fh=buscar_encabezado_ws(
        ws,
        ["NOTA CREDITO","NRO CASO"],
        30
    )
    if not fh:
        raise ValueError("PASO 8: no se encontró encabezado de BASE_NC.")

    H={
        norm(ws.cell(fh,c).value):c
        for c in range(1,ws.max_column+1)
        if ws.cell(fh,c).value is not None
    }

    filas=_filas_nuevas_rojas(ws,fh,H)

    c_nc=H.get(norm("NOTA CREDITO"))
    c_caso=H.get(norm("NRO CASO"))
    if not c_caso:
        raise KeyError("PASO 8: BASE_NC no tiene NRO CASO.")

    c_codigo=_asegurar_columna_final(ws,fh,H,"CODIGO_SUNAT")
    c_refact=_asegurar_columna_final(ws,fh,H,"REFACTURACION")
    c_afecta=_asegurar_columna_final(ws,fh,H,"AFECTA A LA VENTA")

    # Caso -> códigos SUNAT.
    temporal={}
    for _,x in df_ref.iterrows():
        caso=norm_caso(x.get("CASO_BASE",""))
        codigo=txt(x.get("CODIGO_SUNAT","")).upper()
        if not caso or not codigo:
            continue
        temporal.setdefault(caso,set()).add(codigo)

    mapa={}
    ambiguos=set()
    for caso,codigos in temporal.items():
        if len(codigos)==1:
            mapa[caso]=next(iter(codigos))
        else:
            ambiguos.add(caso)

    if "REVISAR_RPA" not in wb.sheetnames:
        wr=wb.create_sheet("REVISAR_RPA")
        wr.append(["NOTA CREDITO","OBSERVACION"])
    else:
        wr=wb["REVISAR_RPA"]

    for i,r in enumerate(filas,1):
        nota=txt(ws.cell(r,c_nc).value) if c_nc else ""
        caso=norm_caso(ws.cell(r,c_caso).value)

        codigo=""
        if caso in ambiguos:
            wr.append([
                nota,
                f"PASO 8: NRO CASO {caso} tiene más de un CODIGO_SUNAT en el Output."
            ])
        elif caso:
            codigo=mapa.get(caso,"")

        # CODIGO_SUNAT solo para filas nuevas.
        cel=ws.cell(r,c_codigo)
        cel.value=codigo
        f=copy(cel.font)
        cel.font=Font(
            name=f.name or "Arial",
            size=f.sz or 8,
            bold=f.bold,
            italic=f.italic,
            color="FF0000"
        )

        es_refact=1 if codigo in {"A1-3","A2-1"} else 0

        cel=ws.cell(r,c_refact)
        cel.value=es_refact
        f=copy(cel.font)
        cel.font=Font(
            name=f.name or "Arial",
            size=f.sz or 8,
            bold=f.bold,
            italic=f.italic,
            color="FF0000"
        )

        # Regla indicada:
        # A1-3 / A2-1 = refacturación -> NO afecta a la venta.
        # Lo demás -> SI afecta a la venta.
        cel=ws.cell(r,c_afecta)
        cel.value="NO" if es_refact else "SI"
        f=copy(cel.font)
        cel.font=Font(
            name=f.name or "Arial",
            size=f.sz or 8,
            bold=f.bold,
            italic=f.italic,
            color="FF0000"
        )

        if caso and not codigo:
            wr.append([
                nota,
                f"PASO 8: NRO CASO {caso} no apareció en CASO_BASE del Output de Actividades."
            ])

        if i%100==0 or i==len(filas):
            log(f"PASO 8 - Cruce refacturación: {i}/{len(filas)}")

    wb.save(base_ruta)

    casos_con_codigo=sum(
        1
        for r in filas
        if txt(ws.cell(r,c_codigo).value)
    )
    refact_1=sum(
        1
        for r in filas
        if ws.cell(r,c_refact).value==1
    )

    log(
        f"PASO 8 - Cruce terminado: "
        f"filas nuevas={len(filas)} | "
        f"CODIGO_SUNAT llenos={casos_con_codigo} | "
        f"REFACTURACION=1: {refact_1}"
    )

    if len(filas)>0 and casos_con_codigo==0:
        raise ValueError(
            "PASO 8: ningún NRO CASO cruzó con CASO_BASE. "
            "Se detiene para evitar una columna REFACTURACION toda en 0."
        )

    return base_ruta


def ejecutar_paso8_refacturacion(base_ruta):
    csv_ref=exportar_refacturacion_siebel()
    df_ref,xlsx_ref=procesar_output_refacturacion(csv_ref)
    aplicar_refacturacion_base(base_ruta,df_ref)
    return base_ruta,csv_ref,xlsx_ref


def crear_control_totales(base_ruta,df_output_nc):
    """
    Control solicitado:
      1) SUMA Output Base Imponible en Soles vs SUMA BASE_NC VALOR VENTA SOLES
         para las notas nuevas de esta ejecución.
      2) SUMA(VALOR VENTA SOLES) - SUMA(VALOR VENTA SOLES2)
         vs SUMA(DIFERENCIA).
    """
    wb=load_workbook(base_ruta)
    ws=wb["CONSOLIDADO"]

    fh=buscar_encabezado_ws(
        ws,
        ["NOTA CREDITO","VALOR VENTA SOLES"],
        30
    )
    H={
        norm(ws.cell(fh,c).value):c
        for c in range(1,ws.max_column+1)
        if ws.cell(fh,c).value is not None
    }

    filas=_filas_nuevas_rojas(ws,fh,H)

    def c(nombre):
        return H.get(norm(nombre))

    c_nc=c("NOTA CREDITO")
    c_v1=c("VALOR VENTA SOLES")
    c_v2=c("VALOR VENTA SOLES2")
    c_dif=c("DIFERENCIA")

    notas_nuevas={
        norm_doc(ws.cell(r,c_nc).value)
        for r in filas
        if c_nc and norm_doc(ws.cell(r,c_nc).value)
    }

    salida=df_output_nc.copy()
    if "Nro. Definitivo de factura" in salida.columns:
        salida=salida[
            salida["Nro. Definitivo de factura"]
            .map(norm_doc)
            .isin(notas_nuevas)
        ].copy()

    suma_output=0.0
    if "Base Imponible en Soles" in salida.columns:
        suma_output=sum(
            v for v in salida["Base Imponible en Soles"].map(num)
            if v is not None
        )

    suma_v1=sum(
        (num(ws.cell(r,c_v1).value) or 0)
        for r in filas
    ) if c_v1 else 0.0

    suma_v2=sum(
        (num(ws.cell(r,c_v2).value) or 0)
        for r in filas
    ) if c_v2 else 0.0

    suma_dif=sum(
        (num(ws.cell(r,c_dif).value) or 0)
        for r in filas
    ) if c_dif else 0.0

    esperado_dif=suma_v1-suma_v2

    if "CONTROL_RPA_FINAL" in wb.sheetnames:
        del wb["CONTROL_RPA_FINAL"]

    wc=wb.create_sheet("CONTROL_RPA_FINAL")
    wc.append(["CONTROL","VALOR","COMPARACION","ESTADO"])

    delta1=round(suma_output-suma_v1,2)
    delta2=round(esperado_dif-suma_dif,2)

    wc.append([
        "SUMA Base Imponible en Soles del Output (notas nuevas)",
        round(suma_output,2),
        round(suma_v1,2),
        "OK" if abs(delta1)<=0.01 else f"REVISAR diferencia {delta1}"
    ])
    wc.append([
        "SUMA VALOR VENTA SOLES BASE_NC",
        round(suma_v1,2),
        round(suma_output,2),
        "OK" if abs(delta1)<=0.01 else f"REVISAR diferencia {-delta1}"
    ])
    wc.append([
        "SUMA VALOR VENTA SOLES - SUMA VALOR VENTA SOLES2",
        round(esperado_dif,2),
        round(suma_dif,2),
        "OK" if abs(delta2)<=0.01 else f"REVISAR diferencia {delta2}"
    ])
    wc.append([
        "SUMA DIFERENCIA",
        round(suma_dif,2),
        round(esperado_dif,2),
        "OK" if abs(delta2)<=0.01 else f"REVISAR diferencia {-delta2}"
    ])

    for col,width in {"A":55,"B":20,"C":20,"D":30}.items():
        wc.column_dimensions[col].width=width

    wb.save(base_ruta)

    log(
        "CONTROL FINAL - "
        f"Output={suma_output:.2f} | Base={suma_v1:.2f} | "
        f"V1-V2={esperado_dif:.2f} | Diferencia={suma_dif:.2f}"
    )

    return base_ruta


def cargar_base(df):

    base=buscar(["BASE_NC*.xlsx","BASE NC*.xlsx"],("PASO3","PASO6","PASO7","resultado","procesado"))

    if not base: raise FileNotFoundError("Falta BASE_NC.xlsx")

    salida=CARPETA/f"BASE_NC_PASO7_{datetime.now():%Y%m%d_%H%M%S}.xlsx"

    shutil.copy2(base,salida)

    wb=load_workbook(salida)

    if "CONSOLIDADO" not in wb.sheetnames: raise ValueError("BASE_NC no tiene hoja CONSOLIDADO")

    ws=wb["CONSOLIDADO"]



    fh=buscar_encabezado_ws(ws,["NOTA CREDITO","FECHA NC","Codigo Cliente"],30)

    if not fh: raise ValueError("No se encontró encabezado de BASE_NC")

    H={norm(ws.cell(fh,c).value):c for c in range(1,ws.max_column+1) if ws.cell(fh,c).value is not None}



    def col(h): return H.get(norm(h))

    def setv(r,h,v):

        c=col(h)

        if c: ws.cell(r,c).value=v

    def getv(r,h):

        c=col(h); return ws.cell(r,c).value if c else None

    def se(serie):

        s=txt(serie).upper()

        return "SERVICIO" if s in {"B001","F001"} else "EQUIPOS" if s in {"B003","F003"} else "NO GIRO" if s in {"B002","F002"} else ""



    existentes=set()

    c_nc=col("NOTA CREDITO")

    if c_nc:

        for r in range(fh+1,ws.max_row+1):

            k=norm_doc(ws.cell(r,c_nc).value)

            if k: existentes.add(k)



    df=df[df["Nro. Definitivo de factura"].map(txt).ne("")].copy()

    df=df[~df["Nro. Definitivo de factura"].map(norm_doc).isin(existentes)].copy()



    # Carga BO y cartera antes de insertar para completar Paso 5 en la misma fila.

    bo,bo_ruta=cargar_bo()

    cartera,cartera_ruta=cargar_cartera_opcional()

    bo_grupos={}

    if bo is not None:

        for k,g in bo.groupby("__NC_KEY__",sort=False): bo_grupos[k]=g



    meses=["","ENERO","FEBRERO","MARZO","ABRIL","MAYO","JUNIO","JULIO","AGOSTO","SETIEMBRE","OCTUBRE","NOVIEMBRE","DICIEMBRE"]

    meses_ref=["","Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Setiembre","Octubre","Noviembre","Diciembre"]

    # PASO 3 según el TXT: Clasificación Comercial y Delegación
    # deben venir del Output por el Nro. Definitivo.
    c_delegacion_out=_buscar_columna_flexible(
        df.columns,
        "Delegación",
        "Delegacion"
    )
    c_clasificacion_out=_buscar_columna_flexible(
        df.columns,
        "Clasificación Comercial",
        "Clasificacion Comercial"
    )

    log(
        "PASO 3 - Columnas Output: "
        f"Delegación='{c_delegacion_out}' | "
        f"Clasificación Comercial='{c_clasificacion_out}'"
    )

    fila=ws.max_row+1

    filas_nuevas=[]

    revisar=[]



    for _,x in df.iterrows():

        copiar_formato_fila(ws,max(fh+1,fila-1),fila)

        # Limpia valores copiados; conserva solo formato.

        for c in range(1,ws.max_column+1): ws.cell(fila,c).value=None



        fn=x.get("Fecha Factura"); fr=x.get("Fecha Fac Relacionada"); serie=txt(x.get("Serie"))

        fn=fn.to_pydatetime() if isinstance(fn,pd.Timestamp) else (fn if isinstance(fn,datetime) else None)

        fr=fr.to_pydatetime() if isinstance(fr,pd.Timestamp) else (fr if isinstance(fr,datetime) else None)

        nota=txt(x.get("Nro. Definitivo de factura")); key=norm_doc(nota)



        # PASO 3: completar hacia abajo en CONSOLIDADO.

        setv(fila,"NOTA CREDITO",nota)

        setv(fila,"FECHA NC",fn)

        setv(fila,"Codigo Cliente",txt(x.get("Nro. Cliente")))

        setv(fila,"CLIENTE",txt(x.get("Cliente")))

        setv(fila,"VALOR VENTA SOLES",x.get("Base Imponible en Soles"))

        setv(fila,"FACTURA RELACIONADA",txt(x.get("Factura Relacionada")))

        setv(fila,"FECHA FACT. RELACIONADA",fr)

        setv(
            fila,
            "DELEGACION",
            txt(x.get(c_delegacion_out, "")) if c_delegacion_out else ""
        )

        setv(
            fila,
            "Clasificacion Comercial",
            txt(x.get(c_clasificacion_out, "")) if c_clasificacion_out else ""
        )

        setv(fila,"Transaccion",txt(x.get("Transaccion calculada")))

        setv(fila,"Tipo de servicio",txt(x.get("Tipo de servicio calculado")))

        setv(fila,"Serie",serie)

        setv(fila,"Servicio/equipo",se(serie))

        if fn:

            setv(fila,"DÍA",fn.day)

            setv(fila,"MES",meses[fn.month])



        # PASO 5: cruce por NOTA CREDITO con BO filtrado a FACTURA ERP.
        # IMPORTANTE:
        # varias filas BO NO significan automáticamente #VALORMÚLTIP.
        # Se usa el valor si todas las coincidencias traen el mismo dato.
        g=bo_grupos.get(key)

        def bo_unico(grupo,*nombres):
            if grupo is None or len(grupo)==0:
                return "",False,[]

            c=buscar_columna(grupo.columns,*nombres)
            if not c:
                return "",False,[]

            vals=[
                txt(v)
                for v in grupo[c].tolist()
                if txt(v)
            ]

            # únicos conservando orden
            unicos=list(dict.fromkeys(vals))

            if len(unicos)==0:
                return "",False,[]
            if len(unicos)==1:
                return unicos[0],False,unicos

            return "",True,unicos

        if g is not None and len(g)>=1:
            cod,amb_cod,val_cod=bo_unico(
                g,
                "Código NC"
            )
            if amb_cod:
                setv(fila,"COD NC","#VALORMÚLTIP")
                revisar.append((
                    nota,
                    f"COD NC con valores múltiples reales en BO: {val_cod}"
                ))
            elif cod:
                setv(fila,"COD NC",cod)

            actividad,amb_act,val_act=bo_unico(
                g,
                "Num_Actividad"
            )
            if amb_act:
                revisar.append((
                    nota,
                    f"ACTIVIDAD con valores múltiples en BO: {val_act}"
                ))
            elif actividad:
                setv(fila,"ACTIVIDAD",actividad)
                if "F001" in actividad.upper():
                    revisar.append((
                        nota,
                        "ACTIVIDAD contiene F001; revisar en Siebel."
                    ))

            motivo_cliente,amb_mot,val_mot=bo_unico(
                g,
                "Motivo Cliente"
            )
            if not amb_mot and motivo_cliente:
                if norm(motivo_cliente)=="DESCUENTO POR ITEM":
                    motivo_cliente="DESCUENTO POR ÍTEM"
                setv(fila,"MOTIVO CLIENTE",motivo_cliente)
            elif amb_mot:
                revisar.append((
                    nota,
                    f"MOTIVO CLIENTE con valores múltiples en BO: {val_mot}"
                ))

            detalle,amb_det,val_det=bo_unico(
                g,
                "Detalle Motivo"
            )
            if not amb_det and detalle:
                setv(fila,"DETALLE MOTIVO",detalle)
                setv(fila,"1DETALLE MOTIVO",detalle)

            area,amb_area,val_area=bo_unico(
                g,
                "Área_Aprueba"
            )
            if not amb_area and area:
                if norm(area)=="POR DEFINIR":
                    area="FACTURACION"
                setv(fila,"AREA RESPONSABLE",area)

            aprobador,amb_ap,val_ap=bo_unico(
                g,
                "Aprobador"
            )
            if not amb_ap and aprobador:
                setv(
                    fila,
                    "APROBADO POR",
                    normalizar_aprobador(aprobador)
                )

            caso,amb_caso,val_caso=bo_unico(
                g,
                "NumCaso_VF",
                "Num Caso",
                "Nro Caso"
            )
            if not amb_caso and caso:
                setv(fila,"NRO CASO",caso)
            elif amb_caso:
                revisar.append((
                    nota,
                    f"NRO CASO con valores múltiples en BO: {val_caso}"
                ))

            # Base Imponible BO: usarla si el valor es único.
            c_bi=buscar_columna(g.columns,"Base Imponible")
            if c_bi:
                valores_bi=[
                    num(v)
                    for v in g[c_bi].tolist()
                    if num(v) is not None
                ]
                unicos_bi=sorted({
                    round(float(v),2)
                    for v in valores_bi
                })

                if len(unicos_bi)==1:
                    v2=abs(unicos_bi[0])
                    setv(fila,"VALOR VENTA SOLES2",v2)
                    v1=num(getv(fila,"VALOR VENTA SOLES"))
                    if v1 is not None:
                        setv(fila,"DIFERENCIA",v1-v2)
                elif len(unicos_bi)>1:
                    revisar.append((
                        nota,
                        f"Base Imponible BO con valores múltiples: {unicos_bi}"
                    ))

        else:
            revisar.append((
                nota,
                "Sin coincidencia en BO FACTURA ERP para el periodo disponible."
            ))

        # DIST. CARTERA: solo si el archivo existe y se pudo detectar de forma segura.

        cli=txt(x.get("Nro. Cliente")).replace(" ","")
        if re.fullmatch(r"\d+\.0",cli):
            cli=cli[:-2]
        if re.fullmatch(r"\d+",cli):
            cli=cli.lstrip("0") or "0"

        analista=cartera.get(cli,"")

        if analista:

            setv(fila,"USUARIO DEL SOLICITANTE",analista)

            setv(fila,"ANALISTA EJECUTOR",analista)



        # REFERENCIA = mes-año de FECHA FACT. RELACIONADA.

        if fr: setv(fila,"REFERENCIA",f"{meses_ref[fr.month]}-{fr.year}")



        # Todo lo agregado en esta ejecución se marca en rojo para identificarlo.

        for c in range(1,ws.max_column+1):

            cel=ws.cell(fila,c)

            cel.font=copy(cel.font)

            cel.font=Font(name=cel.font.name or "Arial",size=cel.font.sz or 8,bold=cel.font.bold,italic=cel.font.italic,color="FF0000")



        filas_nuevas.append(fila)

        fila+=1



    # PASO 6: Salesforce + codificación + responsable + campos de control.

    aplicar_paso6(ws,fh,H,filas_nuevas,bo_grupos,revisar)



    # Hoja de control para lo que NO debe completarse automáticamente.

    if "REVISAR_RPA" in wb.sheetnames: del wb["REVISAR_RPA"]

    wr=wb.create_sheet("REVISAR_RPA")

    wr.append(["NOTA CREDITO","OBSERVACION"])

    for a,b in revisar: wr.append([a,b])

    wr.column_dimensions["A"].width=22; wr.column_dimensions["B"].width=85



    wb.save(salida)

    log(f"BASE_NC completada hacia abajo: {len(filas_nuevas)} filas nuevas (rojo).")

    if bo_ruta: log(f"Cruce BO usado: {bo_ruta.name}")

    if cartera_ruta: log(f"Cruce cartera usado: {cartera_ruta.name}")

    return salida





def validar_archivos_previos():

    """Valida los archivos auxiliares antes de abrir Siebel para no perder tiempo."""

    requisitos = [

        ("FORMULA -DANIEL", ["FORMULA -DANIEL*.xlsx", "FORMULA*DANIEL*.xlsx"]),

        ("BASE_NC", ["BASE_NC*.xlsx", "BASE NC*.xlsx"]),

        ("Reporte de Notas de Crédito (BO)", ["Reporte de Notas de Crédito*.xlsx", "Reporte de Notas de Credito*.xlsx"]),

        ("Casos Cerrados NC (Salesforce)", ["Casos Cerrados NC*.xlsx", "*Casos Cerrados*NC*.xlsx"]),

        ("DIST. CARTERA SEPTIEMBRE 2026", ["DIST. CARTERA*.xlsx", "DIST CARTERA*.xlsx", "*CARTERA SEPTIEMBRE 2026*.xlsx", "DIST. CARTERA*.xlsb", "DIST CARTERA*.xlsb", "*CARTERA SEPTIEMBRE 2026*.xlsb"]),

        ("CODIFICACION MOTIVO Y SUBMOTIVOS SUNAT", ["CODIFICACION MOTIVO Y SUBMOTIVO SUNAT*.xlsx", "CODIFICACION MOTIVO Y SUBMOTIVOS SUNAT*.xlsx", "CODIFICACION MOTIVO Y SUBMOTIVOS*.xlsx", "*CODIFICACION*MOTIVO*SUBMOTIVO*.xlsx"]),

    ]



    faltantes = []

    encontrados = []



    for nombre, patrones in requisitos:

        ruta = buscar(patrones)

        if ruta:

            encontrados.append((nombre, ruta.name))

        else:

            faltantes.append(nombre)



    print("\nARCHIVOS AUXILIARES:")

    for nombre, archivo in encontrados:

        print(f"  OK  {nombre}: {archivo}")



    if faltantes:

        print("\nFALTAN ARCHIVOS:")

        for nombre in faltantes:

            print(f"  - {nombre}")

        raise FileNotFoundError(

            "Faltan archivos auxiliares. Colócalos en Descargas/REPORTE_NC antes de ejecutar el RPA."

        )



    print("\nTodos los archivos auxiliares requeridos están disponibles.\n")





def main():
    validar_archivos_previos()

    print("RPA REPORTE NOTAS DE CREDITO - PASOS 1 A 8")
    print("Resolucion:",pyautogui.size())
    print("Salida:",CARPETA)
    # Se solicita la contraseña al ejecutar; no se guarda dentro del archivo.
    global FECHA_DESDE, FECHA_HASTA, FECHA_CIERRE_REFACT

    
    FECHA_DESDE = input(
        "Ingrese Fecha Factura Desde (DD/MM/AAAA): "
    ).strip()

    FECHA_HASTA = input(
        "Ingrese Fecha Factura Hasta (DD/MM/AAAA): "
    ).strip()

    fecha_cierre = input(
        "Ingrese Fecha de cierre para refacturación (DD/MM/AAAA): "
    ).strip()


    if not FECHA_DESDE:
        raise ValueError("No se ingreso Fecha Factura Desde.")

    if not FECHA_HASTA:
        raise ValueError("No se ingreso Fecha Factura Hasta.")

    if not fecha_cierre:
        raise ValueError("No se ingreso Fecha de cierre.")

    FECHA_CIERRE_REFACT = f">={fecha_cierre}"


    # PASOS 1 A 6
    csv_r=exportar_siebel()


    # PRIMER SIEBEL:
    # solo procesa las notas de crédito y arma BASE_NC.
    # NO se consulta SBS aquí.
    df=procesar(leer_csv(csv_r))
    out=guardar_output(df)
    base=cargar_base(df)

    # PASO 7 - Facturas relacionadas + TC BCRP/SBS Venta
    base,csv_facturas,xlsx_facturas=ejecutar_paso7(base)

    # PASO 8 - Consulta Actividades Argentina para refacturación
    base,csv_refact,xlsx_refact=ejecutar_paso8_refacturacion(base)

    # CONTROL FINAL DE TOTALES
    crear_control_totales(base,df)

    print("\nTERMINADO")
    print("CSV NC:",csv_r)
    print("OUTPUT NC:",out)
    if csv_facturas:
        print("CSV FACTURAS:",csv_facturas)
    if xlsx_facturas:
        print("OUTPUT FACTURAS PROCESADO:",xlsx_facturas)
    if csv_refact:
        print("CSV REFACTURACION:",csv_refact)
    if xlsx_refact:
        print("OUTPUT REFACTURACION PROCESADO:",xlsx_refact)
    print("BASE_NC FINAL:",base)
    print("Las filas y celdas agregadas por el RPA quedan en rojo.")
    print("Revisar REVISAR_RPA y CONTROL_RPA_FINAL para inconsistencias.")


if __name__=="__main__":

    try: main()

    except pyautogui.FailSafeException: print("RPA detenido por Fail-Safe: mouse en una esquina.")