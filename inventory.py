# Del Río VBA Sync 0.5 · OpenAI · 2026-12-12
import re,json,hashlib,html
from pathlib import Path
from audit import analyze

TYPES={-4169:'Dispersión XY',74:'XY suave',75:'XY suave sin marcadores',76:'XY con líneas',77:'XY líneas sin marcadores',51:'Columnas agrupadas',52:'Columnas apiladas',57:'Barras agrupadas',4:'Líneas',65:'Líneas con marcadores',5:'Circular',1:'Área',15:'Burbujas',-4151:'Radar',-4120:'Anillos'}
def get(f,default=None):
    try:
        return f()
    except Exception:
        return default

def props(obj,keys):
    return {k:v for k in keys.split() if isinstance(v:=get(lambda:getattr(obj,k)),(str,int,float,bool))}

def items(f,warnings,label):
    try:
        return list(f())
    except Exception as e:
        warnings.append(label+' · '+str(e))
        return []

def locate(o):
    return props(o,'Left Top Width Height Visible')|{'celda':get(lambda:o.TopLeftCell.Address)}

def controlTree(owner,parent,warnings,depth=0):
    if depth>15:
        return
    for c in items(lambda:owner.Controls,warnings,parent):
        name=str(get(lambda:c.Name,'?'))
        info=props(c,'Name Caption Left Top Height Width TabIndex Visible Enabled BackColor ForeColor ControlSource RowSource')
        info.update(tipo=get(lambda:c._oleobj_.GetTypeInfo().GetDocumentation(-1)[0],type(c).__name__),contenedor=parent,fuente=props(get(lambda:c.Font),'Name Size Bold Italic'))
        yield info
        pages=get(lambda:c.Pages)
        if pages is not None:
            for page in items(lambda:pages,warnings,parent):
                yield from controlTree(page,parent+'/'+name+'/'+page.Name,warnings,depth+1)
        elif get(lambda:c.Controls) is not None:
            yield from controlTree(c,parent+'/'+name,warnings,depth+1)

def chartInfo(chart,holder,sheet,name,out,warnings):
    t=get(lambda:chart.ChartType)
    label=sheet+' / '+name
    key='Grafico-'+hashlib.sha256(label.encode()).hexdigest()[:16]
    result=dict(nombre=name,hoja=sheet,tipo=TYPES.get(t,'Excel '+str(t)),codigo=t,titulo=get(lambda:chart.ChartTitle.Text),ubicacion=locate(holder),series=[],ejes=[])
    for s in items(lambda:chart.SeriesCollection(),warnings,label):
        result['series'].append(props(s,'Name Formula ChartType AxisGroup MarkerStyle MarkerSize')|{'color':get(lambda:s.Format.Line.ForeColor.RGB),'grosor':get(lambda:s.Format.Line.Weight)})
    for axis in (1,2,3):
        for group in (1,2):
            a=get(lambda:chart.Axes(axis,group))
            if a is not None:
                result['ejes'].append(props(a,'Type AxisGroup MinimumScale MaximumScale MajorUnit MinorUnit ScaleType ReversePlotOrder')|{'titulo':get(lambda:a.AxisTitle.Text)})
    path=out/(key+'.png')
    try:
        if not chart.Export(str(path),'PNG') or not path.read_bytes().startswith(b'\x89PNG\r\n\x1a\n'):
            raise ValueError('PNG no válido')
        result['imagen']=path.name
    except Exception as e:
        warnings.append(label+' · PNG no disponible: '+str(e))
    return result

def capture(book,data,out,progress=None):
    progress = progress or (lambda message: None)
    progress('Inventariando formularios VBA…')
    out.mkdir()
    info={k:{} for k in ['formulas','controles','graficos','formularios','validaciones','hojas']}
    warnings=info['avisos']=[]
    for comp in book.VBProject.VBComponents:
        if comp.Type==3:
            info['formularios'][comp.Name]=list(controlTree(get(lambda:comp.Designer),comp.Name,warnings))
    for ws in book.Worksheets:
        sheet=ws.Name
        progress(f'Inventariando fórmulas y controles de {sheet}…')
        info['hojas'][sheet]=ws.CodeName
        # SpecialCells lanza una excepción también cuando no hay coincidencias.
        for kind in (-4123,-4174):
            cells=get(lambda:ws.Cells.SpecialCells(kind))
            if cells is None:
                continue
            for area in items(lambda:cells.Areas,warnings,sheet):
                if kind==-4174:
                    info['validaciones'][sheet+'!'+area.Address]=props(area.Validation,'Type Formula1 Formula2 InCellDropdown')
                    continue
                for position, cell in enumerate(area.Cells, 1):
                    if position % 250 == 0:
                        progress(f'Leyendo fórmulas de {sheet} · {len(info["formulas"])} registradas')
                    address=sheet+'!'+cell.Address.replace('$','')
                    info['formulas'][address]=str(get(lambda:cell.Formula2,cell.Formula))
        for obj in items(lambda:ws.ChartObjects(),warnings,sheet):
            progress(f'Exportando gráfico · {sheet} / {obj.Name}')
            info['graficos'][sheet+' / '+obj.Name]=chartInfo(obj.Chart,obj,sheet,obj.Name,out,warnings)
        for sh in items(lambda:ws.Shapes,warnings,sheet):
            action=get(lambda:sh.OnAction,'')
            if sh.Type==3 or (sh.Type not in (8,12) and not action):
                continue
            ctl=locate(sh)|dict(nombre=sh.Name,hoja=sheet,macro=action,tipo=sh.Type)
            if sh.Type==12:
                ole=get(lambda:ws.OLEObjects(sh.Name))
                ctl.update(props(ole,'ProgID LinkedCell ListFillRange'))
            elif sh.Type==8:
                ctl.update(props(sh,'FormControlType'))
                ctl.update(props(get(lambda:sh.ControlFormat),'LinkedCell ListFillRange'))
            info['controles'][sheet+' / '+sh.Name]=ctl
    for chart in book.Charts:
        info['graficos'][chart.Name]=chartInfo(chart,chart,chart.Name,chart.Name,out,warnings)
    progress('Escribiendo informe de inventario…')
    render(info,data,out)
    return info

def render(info,data,out):
    nodes=analyze(data)
    lines=['# Inventario Excel','', 'Las referencias VBA son candidatas por nombre. Las series incluyen su fórmula de origen.']
    def refs(name,mod=''):
        return [k for k,n in nodes.items() if name and (name.lower() in n['code'].lower() or (n['mod']==mod and n['name'].lower().startswith(name.lower()+'_')))]
    for title,row in info['graficos'].items():
        row['rutinas']=refs(row['nombre'])
        lines+=['','## '+title+' · '+row['tipo'],'']
        if row.get('imagen'):
            lines+=['![]('+row['imagen']+')','']
        lines+=['```json',json.dumps(row,ensure_ascii=False,indent=2),'```']
    for title,row in info['controles'].items():
        row['rutinas']=refs(row['nombre'],info['hojas'][row['hoja']])
    for form,controls in info['formularios'].items():
        lines+=['','## '+form,'']
        svg=[]
        offsets={form:(0,0)}
        width,height=200,100
        for c in controls:
            name=c.get('Name','?')
            c['rutinas']=refs(name,form)
            x,y=offsets.get(c['contenedor'],(0,0))
            x+=c.get('Left',0)
            y+=c.get('Top',0)
            offsets[c['contenedor']+'/'+name]=(x,y)
            w,h=c.get('Width',70),c.get('Height',18)
            width,height=max(width,x+w+8),max(height,y+h+8)
            svg.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" fill="#e8f5fa" stroke="#186375"/><text x="{x+2}" y="{y+10}" font-size="9">{html.escape(name)}</text>')
        filename='Plano-'+form+'.svg'
        (out/filename).write_text(f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width} {height}">'+''.join(svg)+'</svg>',encoding='utf8')
        lines+=['![]('+filename+')','']
    for section in ('formularios','controles','validaciones','formulas','avisos'):
        lines+=['','## '+section.title(),'','```json',json.dumps(info[section],ensure_ascii=False,indent=2),'```']
    (out/'Inventario.md').write_text('\n'.join(lines),encoding='utf8')
    (out/'Inventario.json').write_text(json.dumps(info,sort_keys=True,indent=2,ensure_ascii=False),encoding='utf8')

def flow(data,info,out,trace=()):
    nodes=analyze(data)
    graph={}
    edges=set()
    def add(k,kind,detail=''):
        graph.setdefault(k,dict(kind=kind,detail=detail))
    def edge(a,b):
        if a in graph and b in graph:
            edges.add((a,b))
    for k,n in nodes.items():
        add(k,'VBA',n['code'])
    for k,n in nodes.items():
        for dest in n['calls']:
            edge(k,dest)
    formulas=info['formulas']
    for k,f in formulas.items():
        add(k,'Fórmula',f)
    for k,f in formulas.items():
        sheet=k.rsplit('!',1)[0]
        for m in re.finditer(r"(?<![\w.])(?:(?:'([^']+)'|(\w+))!)?\$?([A-Za-z]{1,3})\$?(\d+)(?![\w(])",re.sub(r'"[^"]*"','',f)):
            a=(m[1] or m[2] or sheet)+'!'+m[3].upper()+m[4]
            add(a,'Celda')
            edge(a,k)
    controls=dict(info['controles'])
    for form,rows in info['formularios'].items():
        for row in rows:
            controls[form+' / '+row.get('Name','?')]=row|dict(nombre=row.get('Name','?'),form=form)
    for title,c in controls.items():
        add(title,'Control',json.dumps(c,ensure_ascii=False))
        for k,n in nodes.items():
            if n['name'].lower()==str(c.get('macro') or '').split('!')[-1].split('.')[-1].lower() or (n['mod']==c.get('form',info['hojas'].get(c.get('hoja'))) and n['name'].lower().startswith(c['nombre'].lower()+'_')):
                edge(title,k)
    for k,n in nodes.items():
        for line in n['cells']:
            match=re.search(r'(?i)Range\("([$A-Z]+\$?\d+)"\)|Cells\((\d+),\s*(\d+)\)',line)
            if not match:
                continue
            if match[1]:
                addr=match[1].upper().replace('$','')
            else:
                col=int(match[3])
                letters=''
                while col:
                    col,r=divmod(col-1,26)
                    letters=chr(65+r)+letters
                addr=letters+match[2]
            explicit=re.search(r'(?i)Sheets\("([^"]+)"\)',line)
            sheet=explicit[1] if explicit else next((s for s,m in info['hojas'].items() if m==n['mod']),'?')
            a=sheet+'!'+addr
            add(a,'Celda')
            if 'Escritura' in line:
                edge(k,a)
                for x,item in nodes.items():
                    if item['mod']==info['hojas'].get(sheet) and item['name'].lower()=='worksheet_change':
                        edge(a,x)
            else:
                edge(a,k)
    for title,c in info['graficos'].items():
        add(title,'Gráfico',json.dumps(c,ensure_ascii=False))
        for k in c.get('rutinas',[]):
            edge(k,title)
    obj=dict(nodes=graph,edges=sorted(edges),trace=list(trace))
    doc=Path(__file__).with_name('flujo.html').read_text(encoding='utf8')
    (out/'Flujo.html').write_text(doc.replace('/*DATA*/',json.dumps(obj).replace('<','\\u003c')),encoding='utf8')
    ids={k:'n'+str(i) for i,k in enumerate(graph)}
    lines=['# Flujo potencial','Las referencias dinámicas y rangos pueden quedar incompletos. ? indica hoja sin resolver.']
    for i,(a,b) in enumerate(sorted(edges)):
        if i%16==0:
            if i: lines.append('```')
            lines+=['','```mermaid','flowchart TD']
        def fmt(x):
            return ids[x]+'["'+html.escape(x)+'"]'
        lines.append(fmt(a)+' --> '+fmt(b))
    if edges: lines.append('```')
    (out/'Flujo.md').write_text('\n'.join(lines),encoding='utf8')
