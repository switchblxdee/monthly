"""Measure horizontal DrawingML text using supplied static font advances.

Checks are conservative estimates, not an emulation of Windows text rendering.
The audit and Windows COM verifier keep those two validation stages separate.
"""
import math
import re
import xml.etree.ElementTree as ET
from .compatibility import A,P,N,slide_parts
from .text_styles import SlideStyles

EMU_PT=12700


def _spacing(paragraph,name,reference,default=0):
    value=paragraph.find('a:pPr/a:'+name,N)
    if value is None:return default
    pts=value.find('a:spcPts',N)
    if pts is not None:return int(pts.get('val','0'))/100
    pct=value.find('a:spcPct',N)
    return int(pct.get('val','0'))/100000*reference if pct is not None else default


def measure_body(body,width,styles,catalog, *, wrap=True):
    height=0;widest=0;missing=set()
    paragraphs=body.findall('a:p',N)
    bp=body.find('a:bodyPr',N)
    edge_spacing=bp is not None and bp.get('spcFirstLastPara','0') in ('1','true')
    for pi,paragraph in enumerate(paragraphs):
        runs=[]
        for node in paragraph:
            if node.tag==f'{{{A}}}br':runs.append(('\n',None));continue
            if node.tag not in (f'{{{A}}}r',f'{{{A}}}fld'):continue
            text=node.find('a:t',N)
            if text is not None and text.text:runs.append((text.text,styles.run(node,paragraph)))
        if not runs:continue
        points=max((style['size'] for _,style in runs if style),default=10)
        ink=max((catalog.ink_height(text,style['size'],style['family'],style['bold'],style['italic']) for text,style in runs if style),default=points)
        props=paragraph.find('a:pPr',N)
        indent=(int(props.get('marL','0'))+max(0,int(props.get('indent','0'))))/EMU_PT if props is not None else 0
        available=max(1,width-indent)
        lines=1;line=0
        # Keep a word together even when bold/color formatting splits it into runs.
        tokens=[]
        for text,style in runs:
            for token in re.findall(r'\n|[^\S\n]+|[^\s]+',text):
                if token!='\n' and not token.isspace() and tokens and not tokens[-1][0].isspace():
                    tokens[-1][1].append((token,style));tokens[-1]=(tokens[-1][0]+token,tokens[-1][1])
                else:tokens.append((token,[(token,style)]))
        for token,pieces in tokens:
            if token=='\n':widest=max(widest,line);lines+=1;line=0;continue
            measured=0;advances=[]
            for value,style in pieces:
                if style is None:continue
                advance=catalog.width(value,style['size'],style['family'],style['bold'],style['italic'],int(style['attrs'].get('spc','0')))
                if advance is None:
                    missing.add(style['family']);advance=len(value)*style['size']*.68
                measured+=advance
                if wrap:
                    advances.extend(catalog.width(c,style['size'],style['family'],style['bold'],style['italic']) or style['size'] for c in value)
            if token.isspace():
                if line:line+=measured
                continue
            if wrap and line and line+measured>available:
                widest=max(widest,min(line,available));lines+=1;line=0
            if wrap and measured>available:
                for advance in advances:
                    if line and line+advance>available:widest=max(widest,line);lines+=1;line=0
                    line+=advance
            else:line+=measured
            widest=max(widest,line)
        leading=_spacing(paragraph,'lnSpc',points,points*1.20)
        # Fixed leading describes baseline distances. The last line still needs
        # its own ink box, even when the template uses 90% line spacing.
        height += ink+(lines-1)*leading
        if edge_spacing or pi>0:height+=_spacing(paragraph,'spcBef',points)
        if edge_spacing or pi<len(paragraphs)-1:height+=_spacing(paragraph,'spcAft',points)
    return height,widest,sorted(missing)


def text_blocks(root):
    for shape in root.findall('.//p:sp',N):
        body=shape.find('p:txBody',N);transform=shape.find('p:spPr/a:xfrm',N)
        if body is None or transform is None:continue
        extent=transform.find('a:ext',N)
        if extent is None:continue
        props=body.find('a:bodyPr',N)
        if props is None:continue
        ident=shape.find('p:nvSpPr/p:cNvPr',N)
        yield body,props,int(extent.get('cx','0')),int(extent.get('cy','0')),('shape',ident.get('id') if ident is not None else '?'),False
    for frame in root.findall('.//p:graphicFrame',N):
        table=frame.find('.//a:tbl',N)
        if table is None:continue
        widths=[int(c.get('w','0')) for c in table.findall('a:tblGrid/a:gridCol',N)]
        rows=table.findall('a:tr',N)
        ident=frame.find('p:nvGraphicFramePr/p:cNvPr',N)
        for ri,row in enumerate(rows):
            for ci,cell in enumerate(row.findall('a:tc',N)):
                if cell.get('hMerge') in ('1','true') or cell.get('vMerge') in ('1','true'):continue
                body=cell.find('a:txBody',N);props=cell.find('a:tcPr',N)
                if body is None or props is None:continue
                cols=int(cell.get('gridSpan','1'));span=int(cell.get('rowSpan','1'))
                width=sum(widths[ci:ci+cols]);height=sum(int(r.get('h','0')) for r in rows[ri:ri+span])
                yield body,props,width,height,('cell',ident.get('id') if ident is not None else '?',ri+1,ci+1),True


def freeze_and_check(parts,catalog):
    from .template_render import serial
    checked=0;adjustments=[];overflows=[];unsupported=[]
    for number,part in enumerate(slide_parts(parts),1):
        styles=SlideStyles(parts,part);root=styles.root
        for body,props,cx,cy,identifier,cell in text_blocks(root):
            if not any((t.text or '').strip() for t in body.findall('.//a:t',N)):continue
            bp=body.find('a:bodyPr',N)
            if bp is None:continue
            if bp.get('vert','horz')!='horz' or int(bp.get('numCol','1'))!=1:
                unsupported.append({'slide':number,'block':identifier,'reason':'vertical_or_multicolumn_text'});continue
            keys=('marL','marR','marT','marB') if cell else ('lIns','rIns','tIns','bIns')
            defaults=(91440,91440,45720,45720)
            left,right,top,bottom=[int(props.get(k,str(d))) for k,d in zip(keys,defaults)]
            width=(cx-left-right)/EMU_PT;height=(cy-top-bottom)/EMU_PT
            if width<=0 or height<=0:
                overflows.append({'slide':number,'block':identifier,'reason':'nonpositive_text_area'});continue
            mode=next((c.tag.rsplit('}',1)[-1] for c in bp if c.tag.rsplit('}',1)[-1] in ('spAutoFit','normAutofit','noAutofit')),'noAutofit')
            measure=lambda:measure_body(body,width,styles,catalog,wrap=bp.get('wrap','square')!='none')
            used,max_width,missing=measure();checked+=1
            if missing:unsupported.append({'slide':number,'block':identifier,'reason':'font_metrics_unavailable','fonts':missing})
            original=[(prop,int(prop.get('sz','1000'))) for prop in body.findall('.//a:rPr',N)]
            # Only replace an existing auto-fit request, bounded by 20%. Topic
            # tables already use fixed 10 pt / 12 pt leading and are never shrunk.
            ratio=1.0
            if mode in ('spAutoFit','normAutofit') and (used>height or max_width>width):
                floor=max(.80, min(1.0,8.0/min((size/100 for _,size in original),default=10)))
                for step in range(1,21):
                    next_ratio=1-step*.01
                    if next_ratio<floor-1e-8:break
                    ratio=next_ratio
                    for prop,size in original:prop.set('sz',str(round(size*ratio)))
                    used,max_width,missing=measure()
                    if used<=height-.25 and max_width<=width:break
                adjustments.append({'slide':number,'block':identifier,'font_scale':round(ratio,2),'previous_auto_fit':mode})
            if used>height+.5 or max_width>width+.5:
                overflows.append({'slide':number,'block':identifier,'needed_height_pt':round(used,2),'available_height_pt':round(height,2),
                                  'needed_width_pt':round(max_width,2),'available_width_pt':round(width,2)})
            for node in list(bp):
                if node.tag.rsplit('}',1)[-1] in ('spAutoFit','normAutofit','noAutofit'):bp.remove(node)
            nofit=ET.Element(f'{{{A}}}noAutofit')
            pos=next((i for i,n in enumerate(bp) if n.tag.rsplit('}',1)[-1] in ('scene3d','sp3d','flatTx','extLst')),len(bp))
            bp.insert(pos,nofit)
        # Empty template placeholders have no text to measure, but must not
        # retain a request to change geometry after opening in another app.
        for bp in root.findall('.//a:bodyPr',N):
            for node in list(bp):
                if node.tag.rsplit('}',1)[-1] in ('spAutoFit','normAutofit'):bp.remove(node)
            if bp.find('a:noAutofit',N) is None:
                index=next((i for i,n in enumerate(bp) if n.tag.rsplit('}',1)[-1] in ('scene3d','sp3d','flatTx','extLst')),len(bp))
                bp.insert(index,ET.Element(f'{{{A}}}noAutofit'))
        parts[part]=serial(root)
    return {'method':'un-kerned font advances with 2.5% width reserve; not a native PowerPoint test',
            'checked_blocks':checked,'adjustments':adjustments,'overflows':overflows,'unsupported_blocks':unsupported}
