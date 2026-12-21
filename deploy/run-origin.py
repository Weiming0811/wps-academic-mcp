"""OriginPro 0.1.0 adapter for Windows. Never attach to the user's GUI session."""
import json
import math
import os
from pathlib import Path
import re
import site
import tempfile

site.addsitedir(str(Path(__file__).resolve().parent / "site"))
import win32com.client
import pythoncom
from origin_pro_mcp import origin_connection as connection
from origin_pro_mcp.app import mcp

_app = None

def origin():
    global _app
    if _app is None:
        pythoncom.CoInitialize()
        _app = win32com.client.DispatchEx('Origin.Application')
    try:
        _app.LTVar('@V')
    except pythoncom.com_error as exc:
        _app = None
        raise RuntimeError("Origin session disconnected. Reopen a saved project before retrying.") from exc
    return _app


def execute(script):
    # Origin 2024 expects a numeric font ID. Use the localized SimSun name.
    if '.font$' in script:
        def font(match):
            name = match[1]
            if not re.fullmatch(r'[\w .-]+', name):
                raise ValueError("Invalid font family")
            return '.font=font('+('宋体' if name.casefold()=='simsun' else name)+')'
        script = re.sub(r'\.font\$\s*=\s*"([^"]+)"', font, script)
    if not origin().Execute(script):
        raise RuntimeError("Origin rejected the LabTalk command")
    return True


connection.get_origin = origin
connection.execute_labtalk = execute
from origin_pro_mcp import server  # register pinned upstream tools after binding the private instance


def replace(fn):
    mcp.remove_tool(fn.__name__)
    mcp.add_tool(fn)
    return fn


def pages(collection):
    return [collection(i) for i in range(collection.Count)]


def named(collection, name):
    for page in pages(collection):
        if page.Name.casefold() == name.casefold():
            return page
    raise ValueError("Missing Origin page or worksheet: "+name)


def sheet(book, name):
    return named(named(origin().WorksheetPages, book).Layers, name)


@replace
def list_worksheets() -> str:
    """List actual books, sheet names and graphs from the private Origin instance."""
    app = origin()
    books = [dict(book=p.Name, type='workbook', sheets=[s.Name for s in pages(p.Layers)])
             for p in pages(app.WorksheetPages)]
    return json.dumps(books+[dict(book=p.Name, type='graph') for p in pages(app.GraphPages)],ensure_ascii=False)


@replace
def create_worksheet(book_name: str, sheet_name: str = "Sheet1") -> str:
    """Create a workbook and return its actual name and sheet name."""
    app = origin()
    name = app.CreatePage(2, book_name, 'origin')
    if not name:
        raise RuntimeError("Origin failed to create a workbook")
    ws = named(app.WorksheetPages,name).Layers(0)
    ws.Name = sheet_name
    return f"Created workbook: [{name}]{ws.Name}"


@replace
def set_worksheet_data(book_name: str, sheet_name: str, columns: str, column_names: str = "") -> str:
    """Replace numeric columns using a JSON array of equal-length columns, then read back."""
    cols = json.loads(columns)
    if not isinstance(cols,list) or not cols or not all(isinstance(c,list) and c for c in cols):
        raise ValueError("Expected non-empty columns")
    if len(set(map(len,cols))) != 1:
        raise ValueError("Column lengths differ")
    cols = [[float(v) for v in c] for c in cols]
    if not all(math.isfinite(v) for c in cols for v in c):
        raise ValueError("Expected finite numeric data")
    labels = [s.strip() for s in column_names.split(',')] if column_names else []
    if labels and len(labels)!=len(cols):
        raise ValueError("Column name count differs")
    ws = sheet(book_name,sheet_name)
    if ws.Columns.Count < len(cols):
        ws.Cols = len(cols)
    for i, values in enumerate(cols):
        column = ws.Columns(i)
        if not column.SetData(values):
            raise RuntimeError(f"Column {i+1} write failed")
        if labels:
            column.LongName = labels[i]
        if [v[0] for v in column.GetData(0,0,-1)] != values:
            raise RuntimeError(f"Column {i+1} readback mismatch")
    return f"Set {len(cols)} columns x {len(cols[0])} rows in [{book_name}]{sheet_name}"


@replace
def save_project(file_path: str = "") -> str:
    """Save a private Origin session. Supply a full OPJU path on first save."""
    app = origin()
    if file_path and not Path(file_path).is_absolute():
        raise ValueError("Expected absolute project path")
    if not file_path and not app.LTStr('%X'):
        raise ValueError("Supply an explicit output path")
    if not app.Save(file_path) or (file_path and not Path(file_path).is_file()):
        raise OSError('Origin did not save the project')
    return 'Project saved: '+file_path


@replace
def load_project(file_path: str) -> str:
    """Open an existing local project in this MCP session."""
    if not Path(file_path).is_file() or not origin().Load(file_path):
        raise OSError("Origin could not open project")
    return 'Loaded project: '+file_path



def clean_labels(svg):
    """Origin 2024 can emit a spurious overbar immediately after a CJK text run."""
    import xml.etree.ElementTree as ET
    if '<!--Generated by Origin-->' not in svg or '<!ENTITY' in svg:
        return svg, 0
    ns = '{http://www.w3.org/2000/svg}'
    root = ET.fromstring(svg)
    removed = 0
    for parent in root.iter():
        children = list(parent)
        for j in range(1,len(children)):
            label, stroke = children[j-1:j+1]
            if label.tag != ns+'text' or stroke.tag != ns+'path':
                continue
            text = ''.join(t.text or '' for t in label.iter(ns+'tspan'))
            if not text.strip() and j+1<len(children) and children[j+1].tag==ns+'text':
                # Padding segment before a legend label.
                adjacent = children[j+1]
                if adjacent.get('y')!=label.get('y'):continue
                content = ''.join(adjacent.itertext())
            else:
                content = text
            if not re.search(r'[\u3400-\u9fff]',content) or re.search(r'[\u0305\u203e\u00af]',content):
                continue
            style = stroke.get('style','')
            width = re.search(r'stroke-width:\s*([\d.]+)',style)
            segment = re.fullmatch(r'M (-?[\d.]+),(-?[\d.]+) L (-?[\d.]+),(-?[\d.]+)',stroke.get('d',''))
            if not segment or not width or 'stroke-linecap:butt' not in style or stroke.get('fill')!='none':
                continue
            try:
                size = float(label.get('font-size',''))
                if not .055*size <= float(width[1]) <= .105*size:continue
                x,y,end_x,end_y = map(float,segment.groups())
                tf = label.get('transform','')
                if not tf:
                    start, gap, length = x-float(label.get('x')), float(label.get('y'))-y, end_x-x
                    if abs(end_y-y)>1: continue
                elif tf.startswith('matrix('):
                    a,b,c,d,tx,ty=map(float,tf[7:-1].split())
                    if abs(a)+abs(b+1)+abs(c-1)+abs(d)>.005 or abs(end_x-x)>1:continue
                    start,gap,length=ty-y,tx-x,y-end_y
                else:continue
            except (ValueError,TypeError):
                continue
            if abs(start)<=2 and .72*size<=gap<=.96*size and .12*size<=length<=1.2*size*len(text):
                parent.remove(stroke)
                removed += 1
    if not removed:
        return svg, 0
    ET.register_namespace('',ns[1:-1])
    ET.register_namespace('xlink','http://www.w3.org/1999/xlink')
    return ET.tostring(root,encoding='unicode'), removed

@replace
def export_graph(graph_name: str, file_path: str, format: str = 'png',
                 width: int = 600, height: int = 400, dpi: int = 300, clean_cjk: bool = True) -> str:
    """Export via Origin expGraph. Fit raster content proportionally on a white canvas. Disable clean_cjk to preserve intentional bars in Chinese labels."""
    from PIL import Image, ImageOps
    fmt = format.lower()
    out = Path(file_path)
    aliases = {'jpeg':'jpg','tiff':'tif'}
    fmt = aliases.get(fmt,fmt)
    ext = out.suffix.lower().lstrip('.')
    if fmt != aliases.get(ext,ext) or fmt not in ('png','jpg','bmp','tif','pdf','svg','eps','emf'):
        raise ValueError('Unsupported or mismatched format and extension')
    if not out.is_absolute() or not out.parent.is_dir() or not 0<width<=20000 or not 0<height<=20000 or width*height>80000000 or not 0<dpi<=2400:
        raise ValueError('Check absolute path, existing parent, image size and DPI')
    page = named(origin().GraphPages,graph_name)
    if not re.fullmatch(r'[A-Za-z][A-Za-z0-9_]*',page.Name):
        raise ValueError('Use graph short name')
    execute(f'win -a {page.Name};')
    with tempfile.TemporaryDirectory(dir=out.parent,prefix='origin-') as tmp:
        if any(c in tmp for c in '"%\r\n'):
            raise ValueError('Unsupported export directory')
        raster = fmt in ('png','jpg','bmp','tif')
        source = 'png' if raster else fmt
        options = f' tr1.Unit:=2 tr1.Width:={width}' if raster else ''
        execute(f'expGraph type:={source} path:="{tmp}" filename:="chart" overwrite:=replace{options};')
        path = Path(tmp)/('chart.'+source)
        if not path.is_file() or not path.stat().st_size:
            raise OSError('No export file produced by Origin')
        cleaned = 0
        if clean_cjk and (raster or fmt=='svg'):
            if raster:
                execute(f'expGraph type:=svg path:="{tmp}" filename:="labels" overwrite:=replace;')
            vector = Path(tmp)/'labels.svg' if raster else path
            svg, cleaned = clean_labels(vector.read_text(encoding='utf-8-sig'))
            if cleaned and raster:
                import resvg_py
                # Origin uses inch units on the root. Give the rasterizer the
                # native viewBox units, retaining the graph's aspect ratio.
                from xml.etree import ElementTree as ET
                root = ET.fromstring(svg)
                dims = root.attrib['viewBox'].replace(',', ' ').split()
                root.set('viewBox',' '.join(dims))
                root.set('width',dims[2])
                root.set('height',dims[3])
                svg = ET.tostring(root,encoding='unicode')
                pixels = resvg_py.svg_to_bytes(svg_string=svg, width=width, background='#ffffff')
                path.write_bytes(pixels)
            elif cleaned:
                vector.write_text(svg,encoding='utf8')
        if raster:
            target = Path(tmp)/('result.'+fmt)
            with Image.open(path) as image:
                canvas = ImageOps.pad(image.convert('RGB'),(width,height),color='white')
                canvas.save(target,dpi=(dpi,dpi))
            with Image.open(target) as result:
                result.verify()
            path = target
        os.replace(path,out)
    return f'Exported to: {out} (CJK label artifacts removed: {cleaned})'


@replace
def export_all_graphs(output_dir: str, format: str = 'png', dpi: int = 300,
                      width: int = 800, height: int = 600, clean_cjk: bool = True) -> str:
    """Export each existing graph with a checked output path."""
    names = [g.Name for g in pages(origin().GraphPages)]
    if not names:
        raise ValueError('No graphs in the current project')
    return '\n'.join(export_graph(g,str(Path(output_dir)/(g+'.'+format)),format,width,height,dpi,clean_cjk) for g in names)


if __name__ == '__main__':
    try:
        mcp.run(transport='stdio')
    finally:
        if _app is not None:
            try:
                _app.Exit()
            except pythoncom.com_error:
                pass
