#!/usr/bin/env python3
"""
DASHBOARD DE CONTRATOS
======================
Lee todas las pestanas del Excel de contratos y genera un
dashboard HTML interactivo con filtros y exportacion a CSV.

Uso: ejecutar con doble clic en GENERAR_DASHBOARD.bat
     (el Excel y este script deben estar en la misma carpeta)
"""
import os, sys, json, webbrowser, hashlib
from datetime import datetime
import openpyxl
from openpyxl.utils.datetime import from_excel

# -- Configuracion -------------------------------------------------------------
EXCEL        = "CONTRATOS - COMPRAS.xlsx"
CACHE        = ".cache_dashboard.json"
CACHE_VERSION = 3
HTML_OUT     = "DASHBOARD_CONTRATOS.html"
UMBRAL       = 0.5        # Tm: por debajo = COMPLETO
FECHA_MINIMA = datetime(2026, 1, 1)
PESTANA_AGRI = "AGRICULTORES"
IGNORAR      = {"COMPRAS", "Hoja1"}
TEXTOS_TOTAL  = ["TOTAL RETIRADO", "TOTAL CARGADO",
                 "MERCANCIA RETIRADA", "MERCADERIA RETIRADA"]
TEXTOS_CANCEL = ["CANCELAD", "ANULAD", "OPERACION CANCEL"]

# -- Helpers -------------------------------------------------------------------
def num(row, i):
    try:
        v = row[i]
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return float(v)
    except:
        pass
    return None

def num_texto(row, i):
    n = num(row, i)
    if n is not None:
        return n
    try:
        v = row[i]
        if isinstance(v, str):
            partes = []
            for parte in v.replace(',', '.').split('+'):
                parte = parte.strip()
                try:
                    partes.append(float(parte))
                except:
                    pass
            if partes:
                return sum(partes)
    except:
        pass
    return None

def txt(row, i):
    try:
        v = row[i]
        if v is not None and not isinstance(v, datetime):
            s = str(v).strip()
            if s and s.lower() != 'none':
                return s
    except:
        pass
    return None

def as_datetime(v):
    if isinstance(v, datetime):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        try:
            return from_excel(v)
        except:
            return None
    if isinstance(v, str):
        s = v.strip()
        for fmt in ("%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d"):
            try:
                return datetime.strptime(s, fmt)
            except:
                pass
    return None

def cell_rgb(cell):
    try:
        if cell.fill.fill_type != 'solid':
            return None
        color = cell.fill.fgColor
        if color.type != 'rgb' or not isinstance(color.rgb, str):
            return None
        rgb = color.rgb.upper()
        return rgb[-6:] if len(rgb) >= 6 else None
    except:
        return None

def es_celda_verde(cell):
    rgb = cell_rgb(cell)
    if not rgb:
        return False
    try:
        r = int(rgb[0:2], 16)
        g = int(rgb[2:4], 16)
        b = int(rgb[4:6], 16)
    except:
        return False
    return g >= 140 and g > r * 1.25 and g > b * 1.25

def estado_por_color(header_cells):
    if not header_cells:
        return None
    # En el Excel, las cabeceras verdes son contratos activos; el resto quedan cerrados.
    return 'ACTIVO' if any(es_celda_verde(c) for c in header_cells[:9]) else 'COMPLETO'

def is_anchor(row):
    for c in row:
        if c and isinstance(c, str):
            cu = c.upper().replace('\xcd', 'I').replace('\xc1', 'A')
            for t in TEXTOS_TOTAL:
                if t in cu:
                    return True
    return False

def is_delivery(row):
    try:
        return isinstance(row[0], datetime)
    except:
        return False

def is_product_row(row):
    if is_delivery(row):
        return False
    if row[0] is not None:
        return False
    tm = num(row, 3)
    pr = num_texto(row, 4)
    return (tm is not None and 5 <= tm <= 50000 and
            pr is not None and 50 <= pr <= 15000)

def is_cancelled_block(rows, s_start, anch):
    for ri in range(s_start, anch + 1):
        for cell in rows[ri]:
            if cell and isinstance(cell, str):
                cu = cell.upper()
                if any(t in cu for t in TEXTOS_CANCEL):
                    return True
    return False

# -- Parser --------------------------------------------------------------------
def extract(rows, cell_rows, anch, s_start, sheet_name, is_agri):
    if is_cancelled_block(rows, s_start, anch):
        return None

    total_cargado = num(rows[anch], 3)

    # Buscar fila VENDEDOR hacia atras
    vendor_idx = None
    for bi in range(anch - 1, s_start - 1, -1):
        cell0 = rows[bi][0]
        if cell0 and isinstance(cell0, str) and 'VENDEDOR' in str(cell0).upper():
            vendor_idx = bi
            break

    # Buscar fila de producto hacia adelante desde VENDEDOR
    prod_name  = sheet_name
    prod_tm    = None
    prod_price = None
    if vendor_idx is not None:
        for fi in range(vendor_idx + 1, anch):
            row = rows[fi]
            if is_product_row(row):
                prod_tm    = num(row, 3)
                prod_price = num_texto(row, 4)
                name = txt(row, 1) or txt(row, 2)
                if name:
                    prod_name = name.strip()
                break

    # Nombre y posicion del vendedor
    vendor_name = None
    position    = None
    if vendor_idx is not None:
        vrow = rows[vendor_idx]
        vendor_name = txt(vrow, 1)
        position    = txt(vrow, 7)
        if not position:
            for pi, cell in enumerate(vrow):
                if cell and isinstance(cell, str) and \
                   any(k in str(cell).upper() for k in ['POSICI', 'CARGA:']):
                    for pj in range(pi + 1, min(pi + 4, len(vrow))):
                        v = txt(vrow, pj)
                        if v and len(v) > 3:
                            position = v
                            break
                    break

    # Fila de cabecera: agente, fecha, contrato
    agente   = None
    contrato = None
    fecha    = None
    fecha_dt = None
    estado_color = None
    if vendor_idx is not None:
        for hi in range(vendor_idx - 1, max(vendor_idx - 6, s_start - 1), -1):
            hrow = rows[hi]
            name = txt(hrow, 0)
            if name and len(name) > 2 and 'VENDEDOR' not in name.upper():
                agente = name
                d = hrow[8] if len(hrow) > 8 else None
                fecha_dt = as_datetime(d)
                if fecha_dt:
                    fecha = fecha_dt.strftime('%d/%m/%Y')
                estado_color = estado_por_color(cell_rows[hi] if hi < len(cell_rows) else None)
                for ci in [5, 4, 3, 1]:
                    v = hrow[ci] if ci < len(hrow) else None
                    if v is not None and not isinstance(v, datetime):
                        s = str(v).strip()
                        if s and s.lower() != 'none' and len(s) >= 3:
                            contrato = s
                            break
                break

    if fecha_dt is None or fecha_dt < FECHA_MINIMA:
        return None

    # Pendiente calculado: cantidad - cargado
    if prod_tm is None:
        estado    = 'SIN DATOS'
        pendiente = 0.0
    else:
        cargado_val = total_cargado if total_cargado is not None else 0.0
        pendiente   = prod_tm - cargado_val
        estado      = estado_color or ('COMPLETO' if pendiente <= UMBRAL else 'ACTIVO')

    return {
        'hoja':       sheet_name,
        'agricultor': is_agri,
        'agente':     agente      or '',
        'contrato':   contrato    or '',
        'fecha':      fecha       or '',
        'vendedor':   vendor_name or '',
        'posicion':   position    or '',
        'producto':   prod_name.strip(),
        'cantidad':   round(prod_tm,       2) if prod_tm       is not None else 0,
        'precio':     round(prod_price,    2) if prod_price    is not None else 0,
        'cargado':    round(total_cargado, 2) if total_cargado is not None else 0,
        'pendiente':  round(pendiente,     2),
        'estado':     estado,
    }

def parse_sheet(rows, cell_rows, sheet_name, is_agri):
    anchors = [i for i, row in enumerate(rows)
               if any(v for v in row) and is_anchor(row)]
    contracts = []
    for k, anch in enumerate(anchors):
        s_start = anchors[k - 1] + 2 if k > 0 else 0
        try:
            c = extract(rows, cell_rows, anch, s_start, sheet_name, is_agri)
            if c:
                contracts.append(c)
        except:
            pass
    return contracts

# -- Cache ---------------------------------------------------------------------
def excel_hash(ruta):
    h = hashlib.md5()
    with open(ruta, 'rb') as f:
        for chunk in iter(lambda: f.read(65536), b''):
            h.update(chunk)
    return h.hexdigest()

def load_cache(ruta_cache, current_hash):
    try:
        with open(ruta_cache, 'r', encoding='utf-8') as f:
            data = json.load(f)
        if data.get('hash') == current_hash and data.get('version') == CACHE_VERSION:
            print("  Usando cache (el Excel no ha cambiado)")
            return data['contracts']
    except:
        pass
    return None

def save_cache(ruta_cache, current_hash, contracts):
    try:
        with open(ruta_cache, 'w', encoding='utf-8') as f:
            json.dump({'hash': current_hash, 'version': CACHE_VERSION, 'contracts': contracts},
                      f, ensure_ascii=False)
    except:
        pass

# -- Leer Excel ----------------------------------------------------------------
def leer_excel(ruta):
    print("  Leyendo Excel (puede tardar ~15 segundos)...")
    wb = openpyxl.load_workbook(ruta, data_only=True)
    all_contracts = []
    sheets = [s for s in wb.sheetnames if s not in IGNORAR]
    for sheet_name in sheets:
        is_agri = (sheet_name == PESTANA_AGRI)
        ws   = wb[sheet_name]
        cell_rows = list(ws.iter_rows())
        rows = [[cell.value for cell in row] for row in cell_rows]
        cs   = parse_sheet(rows, cell_rows, sheet_name, is_agri)
        print(f"    {sheet_name:<22}: {len(cs)} contratos")
        all_contracts.extend(cs)
    wb.close()
    return all_contracts

# -- HTML ----------------------------------------------------------------------
def generar_html(contracts, ruta_html, excel_nombre):
    ahora    = datetime.now().strftime('%d/%m/%Y %H:%M')
    data_json = json.dumps(contracts, ensure_ascii=False)

    html = '''<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Dashboard Contratos</title>
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:'Segoe UI',Arial,sans-serif;background:#f0f4f8;color:#1a202c;font-size:13px}
.header{background:linear-gradient(135deg,#1e3a5f,#2d6a9f);color:#fff;padding:18px 24px}
.header h1{font-size:20px;font-weight:700}
.header .meta{font-size:11px;opacity:.8;margin-top:4px}
.cards-section{padding:16px 20px 0}
.cards-title{font-size:11px;font-weight:700;text-transform:uppercase;color:#718096;letter-spacing:1px;margin-bottom:10px}
.cards{display:flex;flex-wrap:wrap;gap:10px;margin-bottom:6px}
.card{background:#fff;border-radius:8px;padding:12px 16px;min-width:145px;flex:1;box-shadow:0 1px 4px rgba(0,0,0,.08);border-left:4px solid #2d6a9f;cursor:pointer;transition:box-shadow .15s}
.card:hover{box-shadow:0 3px 10px rgba(0,0,0,.15)}
.card.alert{border-left-color:#e53e3e}
.card.selected{box-shadow:0 0 0 3px #2d6a9f}
.card .prod{font-size:11px;font-weight:600;color:#4a5568;text-transform:uppercase;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.card .pdte{font-size:21px;font-weight:800;color:#1e3a5f;line-height:1.1;margin:4px 0 2px}
.card .sub{font-size:10px;color:#a0aec0}
.total-card{background:#1e3a5f;color:#fff;border-left:4px solid #63b3ed;cursor:default}
.total-card:hover{box-shadow:0 1px 4px rgba(0,0,0,.08)}
.total-card .prod{color:#bee3f8}
.total-card .pdte{color:#fff;font-size:24px}
.total-card .sub{color:#90cdf4}
.filters{background:#fff;margin:16px 20px 0;border-radius:8px;padding:14px 16px;box-shadow:0 1px 4px rgba(0,0,0,.08);display:flex;flex-wrap:wrap;gap:10px;align-items:flex-end}
.filter-group{display:flex;flex-direction:column;gap:4px;min-width:140px;flex:1}
.filter-group label{font-size:10px;font-weight:700;text-transform:uppercase;color:#718096;letter-spacing:.5px}
.filter-group select,.filter-group input{border:1px solid #e2e8f0;border-radius:5px;padding:6px 10px;font-size:12px;color:#2d3748;background:#fff;outline:none}
.filter-group select:focus,.filter-group input:focus{border-color:#2d6a9f;box-shadow:0 0 0 2px rgba(45,106,159,.15)}
.btn{padding:7px 16px;border-radius:5px;border:none;cursor:pointer;font-size:12px;font-weight:600;transition:all .15s}
.btn-reset{background:#edf2f7;color:#4a5568}.btn-reset:hover{background:#e2e8f0}
.btn-export{background:#276749;color:#fff}.btn-export:hover{background:#1c4532}
.btn-group{display:flex;gap:8px;align-items:flex-end}
.table-header{display:flex;align-items:center;justify-content:space-between;padding:12px 20px 6px}
.counter{font-size:12px;color:#718096}.counter strong{color:#1e3a5f}
.pdte-summary{font-size:12px;color:#c53030;font-weight:700}
.table-wrap{margin:0 20px 24px;overflow-x:auto;border-radius:8px;box-shadow:0 1px 4px rgba(0,0,0,.08)}
table{width:100%;border-collapse:collapse;background:#fff}
thead{background:#1e3a5f;color:#fff;position:sticky;top:0;z-index:10}
th{padding:10px 12px;text-align:left;font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;white-space:nowrap;cursor:pointer;user-select:none}
th:hover{background:#2d5480}
th.sorted-asc::after{content:" ▲"}
th.sorted-desc::after{content:" ▼"}
tbody tr{border-bottom:1px solid #edf2f7;transition:background .1s}
tbody tr:hover{background:#ebf4ff}
tbody tr.completo{opacity:.5}
td{padding:8px 12px;white-space:nowrap}
td.num{text-align:right;font-variant-numeric:tabular-nums}
td.producto{font-weight:600;color:#1e3a5f;max-width:200px;overflow:hidden;text-overflow:ellipsis}
td.pendiente-val{font-weight:700;color:#c53030}
.badge{display:inline-block;padding:2px 8px;border-radius:99px;font-size:10px;font-weight:700}
.badge-activo{background:#fed7d7;color:#c53030}
.badge-completo{background:#c6f6d5;color:#276749}
.badge-sd{background:#fefcbf;color:#744210}
.badge-agri{background:#e9d8fd;color:#553c9a}
.no-data{text-align:center;padding:40px;color:#a0aec0;font-size:14px}
</style>
</head>
<body>
<div class="header">
  <h1>&#128230; Dashboard de Contratos &mdash; Mercancia Pendiente 2026</h1>
  <div class="meta">Generado: ''' + ahora + ''' &nbsp;|&nbsp; ''' + excel_nombre + ''' &nbsp;|&nbsp; Desde ''' + FECHA_MINIMA.strftime('%d/%m/%Y') + ''' &nbsp;|&nbsp; Activo = cabecera verde</div>
</div>
<div class="cards-section">
  <div class="cards-title">Tm pendientes por producto (contratos ACTIVOS)</div>
  <div class="cards" id="cards"></div>
</div>
<div class="filters">
  <div class="filter-group">
    <label>Buscar</label>
    <input type="text" id="f-buscar" placeholder="Producto, vendedor, agente...">
  </div>
  <div class="filter-group">
    <label>Producto</label>
    <select id="f-producto"><option value="">Todos</option></select>
  </div>
  <div class="filter-group">
    <label>Agente / Vendedor</label>
    <select id="f-agente"><option value="">Todos</option></select>
  </div>
  <div class="filter-group">
    <label>Hoja</label>
    <select id="f-hoja"><option value="">Todas</option></select>
  </div>
  <div class="filter-group">
    <label>Estado</label>
    <select id="f-estado">
      <option value="">Todos</option>
      <option value="ACTIVO" selected>Activo</option>
      <option value="COMPLETO">Completo</option>
      <option value="SIN DATOS">Sin datos</option>
    </select>
  </div>
  <div class="filter-group">
    <label>Agricultor</label>
    <select id="f-agri">
      <option value="">Todos</option>
      <option value="si">Si</option>
      <option value="no">No</option>
    </select>
  </div>
  <div class="btn-group">
    <button class="btn btn-reset" onclick="resetFiltros()">Limpiar filtros</button>
    <button class="btn btn-export" onclick="exportarCSV()">&#11015; Exportar CSV</button>
  </div>
</div>
<div class="table-header">
  <div class="counter">Mostrando <strong id="cnt-visible">0</strong> de <strong id="cnt-total">0</strong> contratos</div>
  <div class="pdte-summary">Tm pendientes en vista: <span id="pdte-total">0</span></div>
</div>
<div class="table-wrap">
<table>
  <thead><tr>
    <th onclick="sortBy('producto')" data-col="producto">Producto</th>
    <th onclick="sortBy('vendedor')" data-col="vendedor">Vendedor</th>
    <th onclick="sortBy('agente')" data-col="agente">Agente</th>
    <th onclick="sortBy('posicion')" data-col="posicion">Posicion</th>
    <th onclick="sortBy('fecha')" data-col="fecha">Fecha</th>
    <th onclick="sortBy('contrato')" data-col="contrato">Contrato</th>
    <th onclick="sortBy('cantidad')" data-col="cantidad" style="text-align:right">Contratado Tm</th>
    <th onclick="sortBy('cargado')" data-col="cargado" style="text-align:right">Retirado Tm</th>
    <th onclick="sortBy('pendiente')" data-col="pendiente" style="text-align:right">Pendiente Tm</th>
    <th onclick="sortBy('estado')" data-col="estado">Estado</th>
    <th onclick="sortBy('hoja')" data-col="hoja">Hoja</th>
    <th data-col="agricultor">Agric.</th>
  </tr></thead>
  <tbody id="tbody"></tbody>
</table>
</div>
<script>
const DATA=''' + data_json + ''';
let filtered=[...DATA],sortCol='pendiente',sortAsc=false,cardFilter='';
function initSelects(){
  const sp=document.getElementById('f-producto');
  const sa=document.getElementById('f-agente');
  const sh=document.getElementById('f-hoja');
  [...new Set(DATA.map(d=>d.producto))].sort().forEach(p=>{let o=new Option(p,p);sp.add(o);});
  [...new Set(DATA.map(d=>d.agente||d.vendedor).filter(Boolean))].sort().forEach(a=>{let o=new Option(a,a);sa.add(o);});
  [...new Set(DATA.map(d=>d.hoja))].sort().forEach(h=>{let o=new Option(h,h);sh.add(o);});
}
function filtrar(){
  const buscar=document.getElementById('f-buscar').value.toLowerCase();
  const prod=document.getElementById('f-producto').value;
  const agente=document.getElementById('f-agente').value;
  const hoja=document.getElementById('f-hoja').value;
  const estado=document.getElementById('f-estado').value;
  const agri=document.getElementById('f-agri').value;
  filtered=DATA.filter(d=>{
    if(cardFilter&&d.producto!==cardFilter)return false;
    if(prod&&d.producto!==prod)return false;
    if(agente&&d.agente!==agente&&d.vendedor!==agente)return false;
    if(hoja&&d.hoja!==hoja)return false;
    if(estado&&d.estado!==estado)return false;
    if(agri==='si'&&!d.agricultor)return false;
    if(agri==='no'&&d.agricultor)return false;
    if(buscar){const h=[d.producto,d.agente,d.vendedor,d.posicion,d.contrato,d.hoja].join(' ').toLowerCase();if(!h.includes(buscar))return false;}
    return true;
  });
  renderTabla();renderCards();
}
function resetFiltros(){
  ['f-buscar','f-producto','f-agente','f-hoja','f-agri'].forEach(id=>{
    const el=document.getElementById(id);
    if(el.tagName==='SELECT')el.selectedIndex=0;else el.value='';
  });
  document.getElementById('f-estado').value='ACTIVO';
  cardFilter='';
  document.querySelectorAll('.card.selected').forEach(c=>c.classList.remove('selected'));
  filtrar();
}
function sortBy(col){
  if(sortCol===col)sortAsc=!sortAsc;else{sortCol=col;sortAsc=col!=='pendiente';}
  document.querySelectorAll('th').forEach(th=>{th.classList.remove('sorted-asc','sorted-desc');});
  const th=document.querySelector('th[data-col="'+col+'"]');
  if(th)th.classList.add(sortAsc?'sorted-asc':'sorted-desc');
  renderTabla();
}
function srt(arr){return[...arr].sort((a,b)=>{let va=a[sortCol],vb=b[sortCol];if(typeof va==='number')return sortAsc?va-vb:vb-va;return sortAsc?String(va).localeCompare(String(vb),'es'):String(vb).localeCompare(String(va),'es');});}
function fmt(n){if(!n)return'0';return Number(n).toLocaleString('es-ES',{minimumFractionDigits:2,maximumFractionDigits:2});}
function renderTabla(){
  const tbody=document.getElementById('tbody');
  const data=srt(filtered);
  document.getElementById('cnt-visible').textContent=data.length;
  document.getElementById('cnt-total').textContent=DATA.length;
  const tp=filtered.reduce((s,d)=>s+(d.estado==='ACTIVO'?d.pendiente:0),0);
  document.getElementById('pdte-total').textContent=fmt(tp)+' Tm';
  if(!data.length){tbody.innerHTML='<tr><td colspan="12" class="no-data">No hay contratos con los filtros aplicados</td></tr>';return;}
  tbody.innerHTML=data.map(d=>{
    const cls=d.estado==='COMPLETO'?'completo':'';
    const badge=d.estado==='ACTIVO'?'<span class="badge badge-activo">ACTIVO</span>':d.estado==='COMPLETO'?'<span class="badge badge-completo">COMPLETO</span>':'<span class="badge badge-sd">SIN DATOS</span>';
    const agriIcon=d.agricultor?'<span class="badge badge-agri">AGR</span>':'';
    const pc=d.estado==='ACTIVO'?'num pendiente-val':'num';
    return '<tr class="'+cls+'"><td class="producto" title="'+d.producto+'">'+d.producto+'</td><td>'+d.vendedor+'</td><td>'+d.agente+'</td><td style="max-width:160px;overflow:hidden;text-overflow:ellipsis" title="'+d.posicion+'">'+d.posicion+'</td><td>'+d.fecha+'</td><td>'+d.contrato+'</td><td class="num">'+fmt(d.cantidad)+'</td><td class="num">'+fmt(d.cargado)+'</td><td class="'+pc+'">'+fmt(d.pendiente)+'</td><td>'+badge+'</td><td style="font-size:11px;color:#718096">'+d.hoja+'</td><td>'+agriIcon+'</td></tr>';
  }).join('');
}
function renderCards(){
  const act=filtered.filter(d=>d.estado==='ACTIVO');
  const byP={};
  act.forEach(d=>{if(!byP[d.producto])byP[d.producto]={pdte:0,cant:0,n:0};byP[d.producto].pdte+=d.pendiente;byP[d.producto].cant+=d.cantidad;byP[d.producto].n++;});
  const top=Object.entries(byP).filter(([,v])=>v.pdte>0.5).sort(([,a],[,b])=>b.pdte-a.pdte).slice(0,14);
  const tp=act.reduce((s,d)=>s+d.pendiente,0);
  const div=document.getElementById('cards');
  div.innerHTML='<div class="card total-card"><div class="prod">TOTAL PENDIENTE</div><div class="pdte">'+fmt(tp)+' Tm</div><div class="sub">'+act.length+' contratos activos en vista</div></div>'+
  top.map(([prod,v])=>{
    const pct=v.cant>0?Math.round((1-(v.pdte/v.cant))*100):0;
    const alert=v.pdte>300?'alert':'';
    const sel=cardFilter===prod?'selected':'';
    return '<div class="card '+alert+' '+sel+'" onclick="filterByCard(\''+prod.replace(/\\/g,'\\\\').replace(/\'/g,"\\'")+'\')" title="Clic para filtrar"><div class="prod">'+prod+'</div><div class="pdte">'+fmt(v.pdte)+' Tm</div><div class="sub">'+v.n+' contratos &middot; '+pct+'% retirado</div></div>';
  }).join('');
}
function filterByCard(prod){
  if(cardFilter===prod){cardFilter='';document.getElementById('f-producto').value='';}
  else{cardFilter=prod;document.getElementById('f-producto').value=prod;}
  filtrar();
}
function exportarCSV(){
  const cols=['producto','agente','vendedor','posicion','fecha','contrato','cantidad','cargado','pendiente','estado','agricultor','hoja'];
  const hdr=['Producto','Agente','Vendedor','Posicion','Fecha','Contrato','Contratado Tm','Cargado Tm','Pendiente Tm','Estado','Agricultor','Hoja'];
  const rows=[hdr,...srt(filtered).map(d=>cols.map(c=>{let v=d[c];if(typeof v==='boolean')v=v?'Si':'No';if(typeof v==='number')v=String(v).replace('.',',');v=String(v??'');return v.includes(';')||v.includes('"')?'"'+v.replace(/"/g,'""')+'"':v;}))];
  const csv=rows.map(r=>r.join(';')).join('\\n');
  const blob=new Blob(['\\uFEFF'+csv],{type:'text/csv;charset=utf-8'});
  const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download='pendientes_contratos.csv';a.click();
  setTimeout(()=>URL.revokeObjectURL(url),1000);
}
['f-buscar','f-producto','f-agente','f-hoja','f-estado','f-agri'].forEach(id=>{
  const el=document.getElementById(id);
  el.addEventListener(el.tagName==='SELECT'?'change':'input',filtrar);
});
initSelects();filtrar();
document.querySelector('th[data-col="pendiente"]').classList.add('sorted-desc');
</script>
</body>
</html>'''

    with open(ruta_html, 'w', encoding='utf-8') as f:
        f.write(html)

# -- Main ----------------------------------------------------------------------
def main():
    print()
    print("=" * 55)
    print("  GENERADOR DE DASHBOARD DE CONTRATOS")
    print("=" * 55)

    carpeta    = os.path.dirname(os.path.abspath(__file__))
    ruta_excel = os.path.join(carpeta, EXCEL)
    ruta_cache = os.path.join(carpeta, CACHE)
    ruta_html  = os.path.join(carpeta, HTML_OUT)

    if not os.path.exists(ruta_excel):
        print(f"\n  ERROR: No se encontro '{EXCEL}'")
        print(f"  Debe estar en la misma carpeta que este script:")
        print(f"  {carpeta}")
        input("\n  Pulsa ENTER para cerrar...")
        sys.exit(1)

    print(f"\n  Excel: {EXCEL}")
    print()

    h         = excel_hash(ruta_excel)
    contracts = load_cache(ruta_cache, h)
    if contracts is None:
        contracts = leer_excel(ruta_excel)
        save_cache(ruta_cache, h, contracts)
        activos = sum(1 for c in contracts if c['estado'] == 'ACTIVO')
        pdte    = sum(c['pendiente'] for c in contracts if c['estado'] == 'ACTIVO')
        print(f"\n  Total contratos leidos: {len(contracts)}")
        print(f"  Contratos activos:      {activos}")
        print(f"  Tm pendientes:          {pdte:.2f}")

    print("\n  Generando dashboard...")
    generar_html(contracts, ruta_html, EXCEL)
    print(f"  Dashboard generado: {HTML_OUT}")
    print("  Abriendo en el navegador...")
    webbrowser.open(f'file:///{ruta_html.replace(os.sep, "/")}')

    print()
    print("=" * 55)
    input("  Pulsa ENTER para cerrar...")

if __name__ == '__main__':
    main()
