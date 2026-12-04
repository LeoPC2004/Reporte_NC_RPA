# -*- coding: utf-8 -*-
"""
Proceso 9 - Corrección final de BASE_NC.
Selecciona BASE_NC y Reporte de Notas de Crédito desde ventanas.
No sobrescribe el BASE_NC original; crea *_CORREGIDO_PASO9.xlsx.
Incluye indicadores de etapa, hora de inicio/fin y duración total.
Las columnas AQ, AS y AU se calculan en Python y se guardan como valores definitivos.
Dependencia: pip install openpyxl
"""
import os, re, time
from array import array
from datetime import datetime
from collections import defaultdict
from copy import copy
from numbers import Number
from decimal import Decimal, InvalidOperation
import unicodedata
from tkinter import Tk, filedialog, messagebox, simpledialog
from openpyxl import load_workbook

BASE_HINT = 2
SOURCE_HINT = 1
RED_MIN_CELLS = 3
RED_RGB = {"FFFF0000", "00FF0000", "FF0000", "FFC00000", "FFFF3333"}

BASE_FIELDS = {
 "NRO CASO":["NRO CASO","NRO. CASO","NUM CASO","NUMERO CASO"],
 "DIFERENCIA":["DIFERENCIA"],
 "VALOR VENTA SOLES":["VALOR VENTA SOLES"],
 "VALOR VENTA SOLES2":["VALOR VENTA SOLES2","VALOR VENTA SOLES 2"],
 "CCC":["CCC"],
 "AQ":["CONTADOR UNICO SEGUN SOLICITUD MENSUAL","CONTADOR ÚNICO SEGÚN SOLICITUD MENSUAL"],
 "CCC1":["CCC1"],
 "AS":["CANTIDAD DE CAMPAÑAS"],
 "CCC2":["CCC2"],
 "AU":["CONTADOR UNICO SEGUN CANTIDAD DE CAMPAÑAS","CONTADOR ÚNICO SEGÚN CANTIDAD DE CAMPAÑAS"],
 "ORDEN":["ORDEN"],
 "CODIGO_SUNAT":["CODIGO_SUNAT","CODIGO SUNAT"],
 "REFACTURACION":["REFACTURACION","REFACTURACIÓN"],
 "APROBADO POR":["APROBADO POR"],
}
SRC_FIELDS = {"NUMCASO_VF":["NumCaso_VF"], "DESCRIPCION_ACT":["Descripcion_Act"]}

START_TIME = None
START_MONO = None

def status(message):
    """Imprime estado con reloj y tiempo transcurrido; flush para verlo inmediatamente."""
    elapsed = time.monotonic() - START_MONO if START_MONO is not None else 0
    print(f"[{datetime.now():%H:%M:%S}] [+{elapsed:,.1f}s] {message}", flush=True)

def norm(v):
    s = "" if v is None else str(v).strip().upper()
    for a,b in (("Á","A"),("É","E"),("Í","I"),("Ó","O"),("Ú","U")): s=s.replace(a,b)
    return re.sub(r"\s+"," ",s)

def key(v):
    s="" if v is None else str(v).strip()
    if s.endswith(".0"): s=s[:-2]
    return re.sub(r"\s+","",s).upper()

def parse_source_description(description):
    """Devuelve CODIGO_SUNAT antes del primer / y REFACTURACION si aparece como palabra."""
    if description is None: return "", None
    text=str(description).strip()
    code=text.split("/",1)[0].strip()
    folded="".join(ch for ch in unicodedata.normalize("NFKD",text).upper() if not unicodedata.combining(ch))
    refact="REFACTURACION" if re.search(r"\bREFACTURACION\b",folded) else None
    return code,refact

def map_source_case(case, source_map):
    if not case or case not in source_map: return "NO ENCONTRO RELACION",None,False
    code,refact=parse_source_description(source_map[case])
    return code,refact,True

def find_header(ws, fields, hint):
    aliases={norm(a) for values in fields.values() for a in values}
    best,score=None,-1
    for r in range(1,min(ws.max_row,20)+1):
        present={norm(ws.cell(r,c).value) for c in range(1,ws.max_column+1)}
        n=len(present & aliases)
        if n>score or (r==hint and n>=score): best,score=r,n
    if best is None or score<2: raise ValueError(f"No pude ubicar encabezados en hoja {ws.title}.")
    return best

def columns(ws, header, fields):
    found={norm(ws.cell(header,c).value):c for c in range(1,ws.max_column+1)}
    out={}
    for name, aliases in fields.items():
        for a in aliases:
            if norm(a) in found: out[name]=found[norm(a)]; break
    missing=[n for n in fields if n not in out]
    if missing: raise ValueError(f"Faltan columnas en '{ws.title}': {', '.join(missing)}")
    return out

def red(cell):
    color=cell.font.color
    return bool(color and color.type=="rgb" and str(color.rgb).upper() in RED_RGB)

def select_new_rows(ws, header, last, first_new, last_new):
    """Usa el rango indicado por el usuario en vez de detectar filas por color."""
    if first_new <= header:
        raise ValueError(f"La fila inicial ({first_new}) debe estar debajo del encabezado (fila {header}).")
    if last_new < first_new:
        raise ValueError("La fila final no puede ser menor que la fila inicial.")
    if last_new > last:
        raise ValueError(f"La fila final ({last_new}) excede la última fila con datos detectada ({last}).")
    total = last_new - first_new + 1
    status(f"Rango nuevo definido manualmente: filas {first_new:,} a {last_new:,} ({total:,} filas).")
    return list(range(first_new, last_new + 1))

def numeric(v):
    if v in (None,""): return 0.0
    if isinstance(v,(int,float)): return float(v)
    s=str(v).strip().replace(" ","")
    if "," in s and "." in s:
        s=s.replace(".","").replace(",",".") if s.rfind(",")>s.rfind(".") else s.replace(",","")
    elif "," in s: s=s.replace(",",".")
    try: return float(s)
    except ValueError: return 0.0

def approver_key(v):
    return re.sub(r"[^A-Z]","",norm(v))

def slash_candidate(v):
    if v is None: return ""
    s=str(v).strip()
    p=s.split("/")
    return p[1].strip() if len(p)>=3 else s

def build_refs(ws, header, col, newrows):
    refs=defaultdict(list); newset=set(newrows)
    total=ws.max_row-header
    for idx,r in enumerate(range(header+1,ws.max_row+1),1):
        if r not in newset:
            v=ws.cell(r,col).value
            if v not in (None,"") and approver_key(v): refs[approver_key(v)].append(str(v).strip())
        if idx % 2000 == 0 or idx == total:
            status(f"Construyendo referencias históricas APROBADO POR: {idx:,}/{total:,}.")
    return refs

def fix_approver(v, refs):
    candidate=slash_candidate(v)
    k=approver_key(candidate)
    if k and refs.get(k): return refs[k][0]
    return v

def _blank(v):
    return v is None or v == ""

def _sort_key(v):
    """Ordena vacíos, números numéricamente, texto A-Z y luego otros tipos."""
    if _blank(v): return (0,0)
    if isinstance(v,Number) and not isinstance(v,bool): return (1,v)
    if isinstance(v,str): return (2,unicodedata.normalize("NFKC",v).casefold())
    return (3,norm(v).casefold())

def _order_sort_key(v):
    """Ordena AO numéricamente incluso si el número está guardado como texto; no cambia su valor."""
    if _blank(v): return (2,Decimal(0))
    if isinstance(v,Number) and not isinstance(v,bool):
        try: return (0,Decimal(str(v)))
        except InvalidOperation: pass
    if isinstance(v,str):
        try: return (0,Decimal(v.strip()))
        except InvalidOperation: return (1,v.casefold())
    return (1,norm(v).casefold())

def _sumif_key(v):
    if _blank(v): return ("blank",)
    if isinstance(v,Number) and not isinstance(v,bool): return ("number",float(v))
    if isinstance(v,str): return ("text",v.casefold())
    return ("other",type(v).__name__,str(v))

def _excel_equal(a, b):
    """Compara valores de CCC como la condición = de Excel para casos habituales."""
    if _blank(a) or _blank(b): return _blank(a) and _blank(b)
    if isinstance(a, Number) and not isinstance(a, bool) and isinstance(b, Number) and not isinstance(b, bool):
        return a == b
    if isinstance(a, str) and isinstance(b, str): return a.casefold() == b.casefold()
    return a == b

def _sumif_matches(value, criterion):
    """Implementa las coincidencias SUMIF requeridas por la fórmula de AS."""
    if _blank(criterion):
        # Al ser una referencia a CCC1, una celda vacía se evalúa como criterio 0.
        return _blank(value) or (isinstance(value,Number) and not isinstance(value,bool) and value==0)
    if isinstance(criterion,Number) and not isinstance(criterion,bool):
        if isinstance(value,Number) and not isinstance(value,bool): return float(value)==float(criterion)
        return _blank(value) and criterion==0
    if not isinstance(criterion,str): return value==criterion
    opmatch=re.match(r"^(<=|>=|<>|=|<|>)(.*)$",criterion)
    if opmatch:
        op,raw=opmatch.groups()
        if op in ("=","<>") and raw=="":
            equal=_blank(value)
            return equal if op=="=" else not equal
        if op in ("=","<>") and any(ch in raw for ch in "*?"):
            matched=isinstance(value,str) and _wildcard_match(value,raw)
            return matched if op=="=" else (not _blank(value) and not matched)
        if op=="<>" and _blank(value): return False
        try: right=float(raw)
        except (TypeError,ValueError): right=None
        if right is not None:
            if isinstance(value,Number) and not isinstance(value,bool): left=float(value)
            elif _blank(value): left=0.0
            else: return False
        else:
            if op=="<>" and not isinstance(value,str): return not _blank(value)
            if not isinstance(value,str): return False
            left=value.casefold(); right=raw.casefold()
        return {"=":lambda:left==right,"<>":lambda:left!=right,"<":lambda:left<right,
                ">":lambda:left>right,"<=":lambda:left<=right,">=":lambda:left>=right}[op]()
    if _is_numeric_text(criterion):
        try:
            if isinstance(value,Number) and not isinstance(value,bool): return float(value)==float(criterion)
            if isinstance(value,str) and _is_numeric_text(value): return float(value)==float(criterion)
        except (TypeError,ValueError): pass
        return False
    if not isinstance(value,str): return False
    return _wildcard_match(value,criterion)

def _is_numeric_text(value):
    if not isinstance(value,str) or not value.strip(): return False
    try: float(value.strip()); return True
    except ValueError: return False

def _wildcard_match(value, criterion):
    pattern=[]; i=0
    while i < len(criterion):
        ch=criterion[i]
        if ch == "~" and i+1 < len(criterion) and criterion[i+1] in "*?~":
            i+=1; pattern.append(re.escape(criterion[i]))
        elif ch == "~": pattern.append(re.escape(ch))
        elif ch == "*": pattern.append(".*")
        elif ch == "?": pattern.append(".")
        else: pattern.append(re.escape(ch))
        i+=1
    return re.fullmatch("".join(pattern), value, flags=re.IGNORECASE | re.DOTALL) is not None

def _sumif_requires_scan(criterion):
    if _blank(criterion): return True
    if isinstance(criterion,Number) and not isinstance(criterion,bool): return criterion==0
    if isinstance(criterion,str):
        return _is_numeric_text(criterion) or re.match(r"^(<=|>=|<>|=|<|>)",criterion) is not None or any(x in criterion for x in "*?~")
    return False

def _sumif_total(group_sums, group_values, criterion, cache):
    cache_key=_sumif_key(criterion)
    if cache_key in cache: return cache[cache_key]
    if _sumif_requires_scan(criterion):
        result=sum(total for k,v in group_values.items() if _sumif_matches(v,criterion) for total in (group_sums[k],))
    else:
        result=group_sums.get(cache_key,0)
    cache[cache_key]=result
    return result

def _warn(message):
    status(f"ADVERTENCIA DE INTEGRIDAD: {message}")

def sort_rows(ws, header, lastrow, lastcol, sortcol, label, key_fn=None):
    start=header+1
    count=lastrow-header
    status(f"{label}: preparando {count:,} filas para ordenar por columna {sortcol}...")
    # Instantáneas independientes: no conservar referencias a celdas que se sobrescribirán.
    records=[]
    for r in range(start,lastrow+1):
        values=[]; style_ids=array("I"); hyperlinks={}; comments={}
        for c in range(1,lastcol+1):
            cell=ws.cell(r,c)
            values.append(cell.value); style_ids.append(cell.style_id)
            if cell.hyperlink: hyperlinks[c]=copy(cell.hyperlink)
            if cell.comment: comments[c]=copy(cell.comment)
        records.append((values,style_ids,hyperlinks,comments,copy(ws.row_dimensions[r])))
    status(f"{label}: ordenando registros en memoria (puede tardar; el proceso sigue activo)...")
    key_fn=key_fn or _sort_key
    records.sort(key=lambda item:key_fn(item[0][sortcol-1]))
    status(f"{label}: ordenamiento terminado; escribiendo filas y formatos...")
    if len(records) != count:
        _warn(f"{label}: cambió la cantidad de registros antes de escribir.")
        raise RuntimeError(f"{label}: cantidad de registros inconsistente.")
    for idx,(r,item) in enumerate(zip(range(start,lastrow+1),records),1):
        values,style_ids,hyperlinks,comments,rowdim=item
        for c,value in enumerate(values,start=1):
            dst=ws.cell(r,c); dst.value=value
            dst._style=copy(ws.parent._cell_styles[style_ids[c-1]])
            dst._hyperlink=copy(hyperlinks[c]) if c in hyperlinks else None
            dst.comment=copy(comments[c]) if c in comments else None
        rowdim=copy(rowdim); rowdim.index=r; ws.row_dimensions[r]=rowdim
        if idx % 1000 == 0 or idx == count:
            status(f"{label}: {idx:,}/{count:,} filas escritas.")
    if lastrow-header != count:
        _warn(f"{label}: cambió la cantidad de filas.")
        raise RuntimeError(f"{label}: se detectó pérdida o creación de registros.")
    for offset,item in enumerate(records):
        values=item[0]
        for c,value in enumerate(values,start=1):
            if ws.cell(start+offset,c).value != value:
                _warn(f"{label}: discrepancia en fila {start+offset}, columna {c}.")
                raise RuntimeError(f"{label}: fila escrita distinta de su instantánea.")
    status(f"{label}: etapa completada.")

def fill_formula_column(ws, col, header, lastrow, formula_builder, label):
    """Escribe fórmula por fila con referencias relativas/absolutas; Excel la recalcula al abrir."""
    count=lastrow-header
    status(f"{label}: rellenando fórmula en {count:,} filas...")
    for idx,r in enumerate(range(header+1,lastrow+1),1):
        ws.cell(r,col).value=formula_builder(r)
        if idx % 2000 == 0 or idx == count:
            status(f"{label}: fórmula aplicada {idx:,}/{count:,} filas.")
    status(f"{label}: fórmulas aplicadas.")

def fill_values(ws, col, header, lastrow, value_builder, label):
    count=lastrow-header
    status(f"{label}: calculando {count:,} valores en Python...")
    for idx,r in enumerate(range(header+1,lastrow+1),1):
        ws.cell(r,col).value=value_builder(r)
        if idx % 2000 == 0 or idx == count:
            status(f"{label}: valor calculado {idx:,}/{count:,} filas.")
    if any(isinstance(ws.cell(r,col).value,str) and ws.cell(r,col).value.startswith("=") for r in range(header+1,lastrow+1)):
        _warn(f"{label}: quedaron fórmulas activas.")
        raise RuntimeError(f"{label}: se esperaban valores definitivos.")
    status(f"{label}: valores definitivos aplicados.")

def process(basefile, sourcefile, first_new, last_new):
    global START_TIME, START_MONO
    START_TIME = datetime.now()
    START_MONO = time.monotonic()
    status(f"INICIO DEL PROCESO 9 — {START_TIME:%Y-%m-%d %H:%M:%S}")
    if os.path.abspath(basefile)==os.path.abspath(sourcefile): raise ValueError("Seleccionaste el mismo archivo dos veces.")

    status("ETAPA 1/9: cargando BASE_NC en memoria...")
    wb=load_workbook(basefile)
    ws=wb.active
    h=find_header(ws,BASE_FIELDS,BASE_HINT); col=columns(ws,h,BASE_FIELDS)
    if col["NRO CASO"] != 40 or col["ORDEN"] != 41:
        raise ValueError("BASE_NC debe tener NRO CASO en AN y ORDEN en AO; no se modificó el archivo.")
    lastrow,lastcol=ws.max_row,ws.max_column
    status(f"BASE_NC cargada. Encabezado fila {h}; filas de datos {lastrow-h:,}; columnas {lastcol}.")
    status("ETAPA 2/9: tomando el rango de filas nuevas indicado por el usuario...")
    newrows=select_new_rows(ws,h,lastrow,first_new,last_new)
    status(f"Rango aceptado: {len(newrows):,} filas nuevas.")
    newset=set(newrows)
    protected_cols=[col[n] for n in ("CODIGO_SUNAT","REFACTURACION","DIFERENCIA","VALOR VENTA SOLES2","APROBADO POR")]
    historical_rows=[r for r in range(h+1,lastrow+1) if r not in newset]
    historical_before=[(r,tuple(ws.cell(r,c).value for c in protected_cols)) for r in historical_rows]
    nro_orden_before=[(ws.cell(r,col["NRO CASO"]).value,ws.cell(r,col["ORDEN"]).value) for r in range(h+1,lastrow+1)]

    status("ETAPA 3/9: abriendo reporte fuente y creando índice de casos...")
    srcwb=load_workbook(sourcefile,data_only=True,read_only=True); src=srcwb.active
    sh=find_header(src,SRC_FIELDS,SOURCE_HINT); sc=columns(src,sh,SRC_FIELDS)
    if sc["NUMCASO_VF"] != 38 or sc["DESCRIPCION_ACT"] != 25:
        srcwb.close()
        raise ValueError("El reporte debe tener NumCaso_VF en AL y Descripcion_Act en Y.")
    source_map={}
    total_src=src.max_row-sh
    for idx,r in enumerate(range(sh+1,src.max_row+1),1):
        case=key(src.cell(r,sc["NUMCASO_VF"]).value)
        desc=src.cell(r,sc["DESCRIPCION_ACT"]).value
        if case:
            description="" if desc is None else str(desc).strip()
            if description or case not in source_map: source_map[case]=description
        if idx % 2000 == 0 or idx == total_src:
            status(f"Indexando reporte fuente: {idx:,}/{total_src:,} filas.")
    srcwb.close()
    status(f"Índice fuente listo: {len(source_map):,} casos.")

    notfound=[]
    status("ETAPA 4/9: aplicando CODIGO_SUNAT y REFACTURACION a nuevas filas...")
    for idx,r in enumerate(newrows,1):
        case=key(ws.cell(r,col["NRO CASO"]).value)
        codigo,refact,found=map_source_case(case,source_map)
        if not found: notfound.append((r,case))
        ws.cell(r,col["CODIGO_SUNAT"]).value=codigo
        ws.cell(r,col["REFACTURACION"]).value=refact
        if idx % 500 == 0 or idx == len(newrows):
            status(f"Mapeo SUNAT/REFACTURACION: {idx:,}/{len(newrows):,} nuevas filas.")

    status("ETAPA 5/9: construyendo referencias de APROBADO POR...")
    refs=build_refs(ws,h,col["APROBADO POR"],newrows)
    status("ETAPA 5/9: limpiando VALOR VENTA SOLES2, calculando DIFERENCIA y normalizando APROBADO POR...")
    for idx,r in enumerate(newrows,1):
        ws.cell(r,col["VALOR VENTA SOLES2"]).value=None
        ws.cell(r,col["DIFERENCIA"]).value=numeric(ws.cell(r,col["VALOR VENTA SOLES"]).value)+numeric(ws.cell(r,col["VALOR VENTA SOLES2"]).value)
        ac=ws.cell(r,col["APROBADO POR"])
        ac.value=fix_approver(ac.value,refs)
        if idx % 500 == 0 or idx == len(newrows):
            status(f"Corrección de nuevas filas: {idx:,}/{len(newrows):,}.")

    status("ETAPA 6/9: ordenando por CCC y preparando fórmula AQ...")
    changed_history=[]
    for r,values in historical_before:
        for c,old_value in zip(protected_cols,values):
            if ws.cell(r,c).value != old_value: changed_history.append((r,c))
    if changed_history:
        _warn(f"se modificaron {len(changed_history):,} celdas históricas antes de ordenar; ejemplo {changed_history[:5]}.")
        raise RuntimeError("El rellenado alteró celdas históricas fuera del rango manual.")
    changed_keys=[r for r,old in enumerate(nro_orden_before,start=h+1)
                  if (ws.cell(r,col["NRO CASO"]).value,ws.cell(r,col["ORDEN"]).value) != old]
    if changed_keys:
        _warn(f"NRO CASO u ORDEN fueron modificados antes de ordenar; filas {changed_keys[:10]}.")
        raise RuntimeError("El rellenado alteró NRO CASO u ORDEN.")
    sort_rows(ws,h,lastrow,lastcol,col["CCC"],"Orden CCC")
    aq,ap=col["AQ"],col["CCC"]
    fill_values(ws,aq,h,lastrow,
        lambda r: int(not _excel_equal(ws.cell(r,ap).value,ws.cell(r+1,ap).value)) if r<lastrow else int(not _blank(ws.cell(r,ap).value)),
        "AQ — Contador único según solicitud mensual")

    status("ETAPA 7/9: ordenando por CCC1 y preparando fórmula AS...")
    sort_rows(ws,h,lastrow,lastcol,col["CCC1"],"Orden CCC1")
    ar,ass=col["CCC1"],col["AS"]
    aq_letter=ws.cell(1,col["AQ"]).column_letter
    ar_letter=ws.cell(1,ar).column_letter
    aq_letter=ws.cell(1,aq).column_letter
    first_data,last_data=h+1,lastrow
    group_sums=defaultdict(float)
    group_values={}
    for r in range(h+1,lastrow+1):
        criterion=ws.cell(r,ar).value
        k=_sumif_key(criterion)
        group_sums[k]+=numeric(ws.cell(r,aq).value)
        group_values.setdefault(k,criterion)
    sum_cache={}
    def sum_as(r):
        criterion=ws.cell(r,ar).value
        return _sumif_total(group_sums,group_values,criterion,sum_cache)
    fill_values(ws,ass,h,lastrow,
        sum_as,
        "AS — Cantidad de campañas")

    status("ETAPA 8/9: ordenando por CCC2 y preparando fórmula AU...")
    sort_rows(ws,h,lastrow,lastcol,col["CCC2"],"Orden CCC2")
    at,au=col["CCC2"],col["AU"]
    fill_values(ws,au,h,lastrow,
        lambda r: int(not _excel_equal(ws.cell(r,at).value,ws.cell(r+1,at).value)) if r<lastrow else int(not _blank(ws.cell(r,at).value)),
        "AU — Contador único según cantidad de campañas")

    orden_col=col["ORDEN"]
    if orden_col != 41:
        _warn(f"El encabezado ORDEN se encontró en columna {orden_col}, no en AO (41).")
        raise ValueError("El encabezado ORDEN debe estar en AO; no se modificó otra columna.")
    for name in ("AQ","AS","AU"):
        c=col[name]
        if any(isinstance(ws.cell(r,c).value,str) and ws.cell(r,c).value.startswith("=") for r in range(h+1,lastrow+1)):
            _warn(f"Quedaron fórmulas activas en {name}.")
            raise RuntimeError(f"La columna {name} debe quedar con valores.")

    # Última etapa de datos: solo cambia la posición de las filas por el ORDEN existente.
    sort_rows(ws,h,lastrow,lastcol,orden_col,"Orden final AO",key_fn=_order_sort_key)
    order_keys=[_order_sort_key(ws.cell(r,orden_col).value) for r in range(h+1,lastrow+1)]
    if any(order_keys[i] > order_keys[i+1] for i in range(len(order_keys)-1)):
        _warn("AO no quedó en orden ascendente.")
        raise RuntimeError("Falló la validación del orden final de AO.")
    output=os.path.join(os.path.dirname(basefile),os.path.splitext(os.path.basename(basefile))[0]+"_CORREGIDO_PASO9.xlsx")
    status("ETAPA 9/9: guardando archivo Excel corregido. Esta fase puede tardar...")
    # Solicita a Excel recalcular fórmulas al abrir el libro.
    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
        wb.calculation.calcMode = "auto"
    except Exception:
        pass
    if os.path.abspath(output)==os.path.abspath(basefile) or os.path.exists(output):
        wb.close()
        raise FileExistsError(f"La salida ya existe; no se sobrescribirá: {output}")
    wb.save(output); wb.close()
    status("Validando que el archivo guardado pueda abrirse...")
    checkwb=load_workbook(output,read_only=True,data_only=False)
    checkws=checkwb.active
    if checkws.max_row != lastrow or checkws.max_column < lastcol:
        checkwb.close()
        _warn("Las dimensiones del archivo guardado no coinciden con las esperadas.")
        raise RuntimeError("Falló la validación estructural del archivo de salida.")
    formula_cols={col[name]-1:name for name in ("AQ","AS","AU")}
    formula_found=None
    previous_order=None
    for row in checkws.iter_rows(min_row=h+1,max_row=lastrow,min_col=1,max_col=lastcol,values_only=True):
        current_order=_order_sort_key(row[orden_col-1])
        if previous_order is not None and previous_order > current_order:
            checkwb.close()
            _warn("AO no quedó en orden ascendente en el archivo guardado.")
            raise RuntimeError("La validación del archivo encontró AO desordenada.")
        previous_order=current_order
        for c,name in formula_cols.items():
            if isinstance(row[c],str) and row[c].startswith("="):
                formula_found=name; break
        if formula_found: break
    if formula_found:
        checkwb.close()
        _warn(f"El archivo guardado contiene fórmulas en {formula_found}.")
        raise RuntimeError(f"La validación del archivo encontró fórmulas en {formula_found}.")
    checkwb.close()
    end_time=datetime.now()
    duration=time.monotonic()-START_MONO
    status(f"FIN DEL PROCESO 9 — {end_time:%Y-%m-%d %H:%M:%S}")
    status(f"DURACIÓN TOTAL: {duration:,.1f} segundos ({duration/60:,.2f} minutos).")
    status(f"ARCHIVO CREADO: {output}")
    return output,len(newrows),notfound,START_TIME,end_time,duration

def main():
    root=Tk(); root.withdraw(); root.attributes("-topmost",True)
    messagebox.showinfo("Proceso 9","Selecciona el BASE_NC generado por tu RPA.")
    base=filedialog.askopenfilename(title="Selecciona BASE_NC",filetypes=[("Excel","*.xlsx *.xlsm")])
    if not base: root.destroy(); return
    source=filedialog.askopenfilename(title="Selecciona Reporte de Notas de Crédito",filetypes=[("Excel","*.xlsx *.xlsm")])
    if not source: root.destroy(); return

    first_new=simpledialog.askinteger(
        "Fila inicial de registros nuevos",
        "¿En qué fila comienza la información nueva?\n(Indica el número de fila de Excel, no el número de registro)",
        parent=root, minvalue=1)
    if first_new is None: root.destroy(); return
    last_new=simpledialog.askinteger(
        "Fila final de registros nuevos",
        "¿En qué fila termina la información nueva?\n(Incluye esta fila en el rango)",
        parent=root, minvalue=first_new)
    if last_new is None: root.destroy(); return
    try:
        output,count,missing,start,end,duration=process(base,source,first_new,last_new)
        msg=(f"Proceso 9 finalizado.\\nFilas nuevas detectadas: {count}\\n"
             f"Inicio: {start:%Y-%m-%d %H:%M:%S}\\nFin: {end:%Y-%m-%d %H:%M:%S}\\n"
             f"Duración: {duration:,.1f} segundos ({duration/60:,.2f} minutos)\\n\\n"
             f"Archivo creado:\\n{output}\\n\\nEl original no fue modificado.")
        if missing:
            msg+=f"\\n\\nNo hubo coincidencia NumCaso_VF para {len(missing)} filas. CODIGO_SUNAT contiene NO ENCONTRO RELACION y REFACTURACION quedó vacío.\\nEjemplos: {missing[:12]}"
        messagebox.showinfo("Terminado",msg)
    except Exception as e:
        status(f"ERROR: {e}")
        messagebox.showerror("Error",str(e))
    finally: root.destroy()

if __name__=="__main__": main()
