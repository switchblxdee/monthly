"""Resolve slide text inheritance before measuring or embedding its fonts.

This covers DrawingML run, paragraph/list, placeholder, master and presentation
defaults. Theme references are resolved to concrete Latin faces. It deliberately
does not pretend to implement PowerPoint's text shaping engine.
"""
import copy
import xml.etree.ElementTree as ET

P='http://schemas.openxmlformats.org/presentationml/2006/main'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
N={'p':P,'a':A}


def _level(style, level):
    if style is None:return []
    return [p for p in (style.find(f'a:lvl{level+1}pPr',N),style.find('a:defPPr',N)) if p is not None]


def _placeholder(shape):
    return shape.find('p:nvSpPr/p:nvPr/p:ph',N) if shape is not None else None


def _matching_placeholder(root, placeholder, *, master=False):
    if root is None or placeholder is None:return None
    kind=placeholder.get('type','obj');index=placeholder.get('idx','0')
    candidates=[]
    for shape in root.findall('.//p:sp',N):
        candidate=_placeholder(shape)
        if candidate is None:continue
        ck=candidate.get('type','obj')
        if not master and candidate.get('idx','0')==index:return shape
        if ck==kind or {ck,kind}<={'title','ctrTitle'}:candidates.append(shape)
    return candidates[0] if candidates else None


class SlideStyles:
    def __init__(self, parts, part, root=None):
        from .compatibility import _relationships,_target,_theme_fonts
        self.root=root if root is not None else ET.fromstring(parts[part])
        self.parents={child:parent for parent in self.root.iter() for child in parent}
        self.theme=_theme_fonts(parts,part)
        self.layout=self.master=None
        owner=part
        for kind in ('slideLayout','slideMaster'):
            rel=next((r for r in _relationships(parts,owner).values() if r.get('Type','').endswith('/'+kind)),None)
            if rel is None:break
            owner=_target(owner,rel.get('Target',''))
            if owner not in parts:break
            setattr(self,'layout' if kind=='slideLayout' else 'master',ET.fromstring(parts[owner]))
        self.default=ET.fromstring(parts['ppt/presentation.xml']).find('p:defaultTextStyle',N)

    def shape_for(self, element):
        while element is not None:
            if element.tag in (f'{{{P}}}sp',f'{{{A}}}tc'):return element
            element=self.parents.get(element)
        return None

    def ancestors(self, shape):
        ph=_placeholder(shape)
        layout=_matching_placeholder(self.layout,ph)
        master=_matching_placeholder(self.master,_placeholder(layout) if layout is not None else ph,master=True)
        return [s for s in (shape,layout,master) if s is not None]

    def paragraphs(self, paragraph):
        direct=paragraph.find('a:pPr',N)
        level=int(direct.get('lvl','0')) if direct is not None else 0
        shape=self.shape_for(paragraph)
        choices=[direct] if direct is not None else []
        for source in self.ancestors(shape):
            body=source.find('p:txBody',N) if source.tag==f'{{{P}}}sp' else source.find('a:txBody',N)
            choices.extend(_level(body.find('a:lstStyle',N) if body is not None else None,level))
        ph=_placeholder(shape);kind=ph.get('type','obj') if ph is not None else None
        category='titleStyle' if kind in ('title','ctrTitle') else 'bodyStyle' if kind=='body' else 'otherStyle'
        choices.extend(_level(self.master.find('p:txStyles/p:'+category,N) if self.master is not None else None,level))
        choices.extend(_level(self.default,level))
        return choices

    def run(self, run, paragraph):
        props=run.find('a:rPr',N)
        choices=([props] if props is not None else [])+[p.find('a:defRPr',N) for p in self.paragraphs(paragraph) if p.find('a:defRPr',N) is not None]
        attrs={}
        for source in reversed(choices):attrs.update(source.attrib)
        family=next((f.get('typeface') for source in choices if (f:=source.find('a:latin',N)) is not None and f.get('typeface')),None)
        if family is None:
            shape=self.shape_for(paragraph)
            ref=shape.find('p:style/a:fontRef',N) if shape is not None else None
            family=self.theme[0 if ref is not None and ref.get('idx')=='major' else 1]
        if family.startswith('+mj-'):family=self.theme[0]
        elif family.startswith('+mn-'):family=self.theme[1]
        return {'family':family,'bold':attrs.get('b') in ('1','true'),'italic':attrs.get('i') in ('1','true'),
                'size':int(attrs.get('sz','1800'))/100,'attrs':attrs,'inherited':props is None or props.find('a:latin',N) is None}

    def body_properties(self, shape):
        result={};children=[]
        for source in reversed(self.ancestors(shape)):
            body=source.find('p:txBody/a:bodyPr',N) if source.tag==f'{{{P}}}sp' else source.find('a:txBody/a:bodyPr',N)
            if body is not None:
                result.update(body.attrib)
                if len(body):children=list(body)
        return result,children

    def transform(self, shape):
        for source in self.ancestors(shape):
            value=source.find('p:spPr/a:xfrm',N)
            if value is not None:return value
        return None


def explicit_text_styles(parts):
    """Freeze inherited font/paragraph/body properties without changing text."""
    from .compatibility import slide_parts
    from .template_render import serial
    count=0
    for part in slide_parts(parts):
        styles=SlideStyles(parts,part);root=styles.root
        for paragraph in root.iter(f'{{{A}}}p'):
            choices=styles.paragraphs(paragraph)
            for run in list(paragraph):
                if run.tag not in (f'{{{A}}}r',f'{{{A}}}fld'):continue
                style=styles.run(run,paragraph);props=run.find('a:rPr',N)
                if props is None:props=ET.Element(f'{{{A}}}rPr');run.insert(0,props)
                for key in ('sz','b','i','kern','spc','lang'):
                    if key in style['attrs'] and key not in props.attrib:props.set(key,style['attrs'][key])
                props.set('sz',str(round(style['size']*100)))
                for script in ('latin','cs'):
                    font=props.find('a:'+script,N)
                    if font is None:
                        font=ET.Element(f'{{{A}}}{script}')
                        after={'latin':{'ea','cs','sym','hlinkClick','hlinkMouseOver','rtl','extLst'},'cs':{'sym','hlinkClick','hlinkMouseOver','rtl','extLst'}}[script]
                        i=next((i for i,n in enumerate(props) if n.tag.rsplit('}',1)[-1] in after),len(props))
                        props.insert(i,font)
                    font.attrib.clear();font.set('typeface',style['family'])
                count+=1
            own=paragraph.find('a:pPr',N)
            if own is None:own=ET.Element(f'{{{A}}}pPr');paragraph.insert(0,own)
            inherited={}
            for source in reversed(choices):inherited.update(source.attrib)
            for key,value in inherited.items():
                if key not in own.attrib:own.set(key,value)
            # Retain exact paragraph spacing from the nearest applicable style.
            for key,order in (('lnSpc',0),('spcBef',1),('spcAft',2)):
                if own.find('a:'+key,N) is None:
                    child=next((p.find('a:'+key,N) for p in choices if p.find('a:'+key,N) is not None),None)
                    if child is not None:
                        index=next((i for i,n in enumerate(own) if {'lnSpc':0,'spcBef':1,'spcAft':2}.get(n.tag.rsplit('}',1)[-1],3)>order),len(own))
                        own.insert(index,copy.deepcopy(child))
        for shape in root.findall('.//p:sp',N):
            body=shape.find('p:txBody/a:bodyPr',N)
            if body is not None:
                attrs,children=styles.body_properties(shape)
                body.attrib.update(attrs)
                if not any(n.tag.rsplit('}',1)[-1] in ('noAutofit','normAutofit','spAutoFit') for n in body):
                    for child in children:
                        if child.tag.rsplit('}',1)[-1] in ('noAutofit','normAutofit','spAutoFit'):body.append(copy.deepcopy(child))
            props=shape.find('p:spPr',N)
            if props is not None and props.find('a:xfrm',N) is None:
                transform=styles.transform(shape)
                if transform is not None:props.insert(0,copy.deepcopy(transform))
        parts[part]=serial(root)
    return {'explicit_run_styles':count}
