"""Dependency-free Office Open XML workbook writer (inline strings, no formulas)."""
from pathlib import Path
import zipfile, tempfile, os, re
from xml.sax.saxutils import escape,quoteattr
from decimal import Decimal
from collections import defaultdict
from bom_core import HEADERS,DETAIL_HEADERS,TREE_HEADERS,visible_headers
from palette import normalize,color_key

N="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P="http://schemas.openxmlformats.org/package/2006/relationships"
C="http://schemas.openxmlformats.org/package/2006/content-types"
XML='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
def safe(v):
    return escape(re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]','',str(v))[:32767])
def col(n):
    s=""
    while n:n,r=divmod(n-1,26);s=chr(65+r)+s
    return s
STYLE=XML+f'<styleSheet xmlns="{N}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0C223B"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
# Common row palette in both exports; outline uses indent in the numeric level cell.
def style_xml(palette):
    colors=list(dict.fromkeys(c for c in palette.values() if c is not None))
    fill_ids={c:3+i for i,c in enumerate(colors)}
    fills=''.join(f'<fill><patternFill patternType="solid"><fgColor rgb="FF{c[1:]}"/><bgColor indexed="64"/></patternFill></fill>' for c in colors)
    xfs=[]
    for color in palette.values():
        fill_id=fill_ids.get(color,0)
        for bold in (False,True):
            for depth in range(16):
                xfs.append(f'<xf numFmtId="0" fontId="{2 if bold else 0}" fillId="{fill_id}" borderId="0" xfId="0" applyAlignment="1" applyFont="1" applyFill="1"><alignment indent="{depth}" horizontal="left"/></xf>')
    return STYLE.replace('<fonts count="2">','<fonts count="3">').replace('</fonts>','<font><b/><color rgb="FF173451"/><sz val="11"/><name val="Calibri"/></font></fonts>').replace('<fills count="3">',f'<fills count="{3+len(colors)}">').replace('</fills>',fills+'</fills>').replace('<cellXfs count="2">',f'<cellXfs count="{2+len(xfs)}">').replace('</cellXfs>',''.join(xfs)+'</cellXfs>')

WIDTHS=[28,26,55,24,12,12,35]
def widths_with_service(widths,show_control,show_kind):
    return list(widths)+([58] if show_control else [])+([35] if show_kind else [])

def sheet(z,i,headers,rows,widths,outline=None,palette=None):
    palette=normalize(palette);color_indices={name:i for i,name in enumerate(palette)}
    section_column=headers.index('Раздел спецификации')
    last_col=col(len(headers));last_row=len(rows)+1
    if last_row>1048576:raise ValueError("Превышен лимит строк Excel")
    with z.open(f"xl/worksheets/sheet{i}.xml","w") as out:
        def write(s):out.write(s.encode("utf-8"))
        properties='<sheetPr><outlinePr summaryBelow="0" showOutlineSymbols="1"/></sheetPr>' if outline is not None else ''
        max_level=max((min(7,depth) for depth,branch in outline),default=0) if outline is not None else 0
        write(XML+f'<worksheet xmlns="{N}">{properties}<dimension ref="A1:{last_col}{last_row}"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15" outlineLevelRow="{max_level}"/><cols>'+''.join(f'<col min="{j}" max="{j}" width="{w}" customWidth="1"/>' for j,w in enumerate(widths,1))+'</cols><sheetData>')
        for r,row in enumerate([headers]+rows,1):
            depth,branch=outline[r-2] if outline is not None and r>1 else (0,False)
            attr=f' outlineLevel="{min(7,depth)}"' if outline is not None and r>1 and depth else ''
            data=[f'<row r="{r}"{attr}>']
            color_index=color_indices[color_key(row[section_column])] if r>1 else 0
            for j,v in enumerate(row,1):
                ref=f'{col(j)}{r}';style=' s="1"' if r==1 else ''
                if r>1:
                    style=f' s="{2+32*color_index+(16 if branch else 0)+(min(depth,15) if j==1 and outline is not None else 0)}"'
                if isinstance(v,(int,float,Decimal)) and not isinstance(v,bool):
                    data.append(f'<c r="{ref}"{style}><v>{v}</v></c>')
                else:
                    data.append(f'<c r="{ref}"{style} t="inlineStr"><is><t xml:space="preserve">{safe(v)}</t></is></c>')
            write(''.join(data)+'</row>')
        write(f'</sheetData><autoFilter ref="A1:{last_col}{last_row}"/></worksheet>')

def export(path,rows,issues,summary,palette=None,show_control=False,show_kind=False):
    target=Path(path)
    sections=defaultdict(list)
    headers=visible_headers(HEADERS,show_control,show_kind)
    widths=widths_with_service(WIDTHS,show_control,show_kind)
    values=[r.values(show_control,show_kind) for r in rows]
    for v in values:sections[v[0]].append(v)
    tabs=[("BOM",headers,values,widths)]
    reserved={"BOM","Контроль"}
    for name,rs in sections.items():
        base=re.sub(r'[:\\/\?\*\[\]]','_',name)[:31] or "Раздел"
        n=base;i=1
        while n.casefold() in {x.casefold() for x in reserved}:i+=1;n=base[:27]+f"_{i}"
        reserved.add(n);tabs.append((n,headers,rs,widths))
    return write_tabs(target,tabs,issues,summary,palette)

def export_details(path,details,issues,summary,palette=None,show_control=False,show_kind=False):
    values=[r.values(show_control,show_kind) for r in details]
    tabs=[("Состав по сборкам",visible_headers(DETAIL_HEADERS,show_control,show_kind),values,widths_with_service([10,65]+WIDTHS,show_control,show_kind))]
    return write_tabs(Path(path),tabs,issues,summary,palette)

def export_tree(path,rows,issues,summary,palette=None,show_control=False,show_kind=False):
    values=[r.values(show_control,show_kind) for r in rows]
    outline=[(r.level,r.has_children) for r in rows]
    tabs=[("Дерево состава",visible_headers(TREE_HEADERS,show_control,show_kind),values,widths_with_service([16,32,48,28,24,12,10,36],show_control,show_kind),outline)]
    return write_tabs(Path(path),tabs,issues,summary,palette)

def write_tabs(target,tabs,issues,summary,palette=None):
    palette=normalize(palette)
    # Service diagnostics remain in the program's journal, not in the exported BOM.
    target.parent.mkdir(parents=True,exist_ok=True)
    fd,tmp=tempfile.mkstemp(prefix=target.stem+"_",suffix=".xlsx",dir=target.parent);os.close(fd)
    try:
        with zipfile.ZipFile(tmp,"w",zipfile.ZIP_DEFLATED,compresslevel=3) as z:
            z.writestr("[Content_Types].xml",XML+f'<Types xmlns="{C}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'+''.join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(1,len(tabs)+1))+'</Types>')
            z.writestr("_rels/.rels",XML+f'<Relationships xmlns="{P}"><Relationship Id="rId1" Type="{R}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
            z.writestr("xl/workbook.xml",XML+f'<workbook xmlns="{N}" xmlns:r="{R}"><bookViews><workbookView activeTab="0"/></bookViews><sheets>'+''.join(f'<sheet name={quoteattr(n)} sheetId="{i}" r:id="rId{i}"/>' for i,(n,*_) in enumerate(tabs,1))+'</sheets></workbook>')
            z.writestr("xl/_rels/workbook.xml.rels",XML+f'<Relationships xmlns="{P}">'+''.join(f'<Relationship Id="rId{i}" Type="{R}/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1,len(tabs)+1))+f'<Relationship Id="rId{len(tabs)+1}" Type="{R}/styles" Target="styles.xml"/></Relationships>')
            z.writestr("xl/styles.xml",style_xml(palette))
            for i,(_,headers,rs,widths,*opts) in enumerate(tabs,1):sheet(z,i,headers,rs,widths,*(opts or [None]),palette=palette)
        with zipfile.ZipFile(tmp) as z:
            if z.testzip() is not None:raise RuntimeError("Повреждение ZIP Excel")
        os.replace(tmp,target)
    finally:
        if os.path.exists(tmp):os.unlink(tmp)
    return target
