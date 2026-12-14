"""Generate editable PPTX slides by adapting supplied PPTX template objects."""
from __future__ import annotations
import copy, math, posixpath, re, textwrap
from collections import defaultdict, deque
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import xml.etree.ElementTree as ET
from .agents import valid_signal, display_signal_count
from .ooxml import set_solid_fill

P='http://schemas.openxmlformats.org/presentationml/2006/main'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PR='http://schemas.openxmlformats.org/package/2006/relationships'
CT='http://schemas.openxmlformats.org/package/2006/content-types'
MC='http://schemas.openxmlformats.org/markup-compatibility/2006'
P14='http://schemas.microsoft.com/office/powerpoint/2010/main'
N={'p':P,'a':A,'r':R,'pr':PR}
PROMISES_SECTION=object()
OVERVIEW_BODY_HEIGHT = 4_059_000
ATTENTION_ROW_HEIGHT = 396_000
ATTENTION_THREE_LINE_HEIGHT = 504_000
ATTENTION_CELL_MARGIN = 18_000
ATTENTION_MAX_ROWS = 10
for k,v in [('p',P),('a',A),('r',R),('p14',P14)]: ET.register_namespace(k,v)

def xml(data): return ET.fromstring(data)
def source_count_label(count):
    last_two=count%100
    word='источников' if 11<=last_two<=14 else {1:'источник',2:'источника',3:'источника',4:'источника'}.get(count%10,'источников')
    return f"{count:,} {word}".replace(',', ' ')

def product_title(shape, value):
    text=str(value);replace_text(shape,text)
    if len(text)>35:
        size=max(1400,min(2800,round(2800*45/len(text))))
        for props in shape.findall('.//a:rPr',N): props.set('sz',str(size))


def owner_badge(shape,value):
    """Keep the right edge fixed and give the owner label its own width."""
    from .typography import measured_width
    from .detail_widgets import badge_text_width
    value=' '.join(str(value).split());replace_text(shape,value)
    size=8
    measured=measured_width(value,size,'SB Sans Display Semibold',True)
    width=(measured*12700 if measured is not None else badge_text_width(value,size)*914400)+144000
    transform=shape.find('p:spPr/a:xfrm',N)
    if transform is not None:
        off=transform.find('a:off',N);extent=transform.find('a:ext',N)
        if off is not None and extent is not None:
            right=int(off.get('x'))+int(extent.get('cx'))
            width=round(min(3*914400,max(int(extent.get('cx')),width)))
            off.set('x',str(right-width));extent.set('cx',str(width))
    for prop in shape.findall('.//a:rPr',N):prop.set('sz',str(size*100))
    for paragraph in shape.findall('p:txBody/a:p',N):
        props=paragraph.find('a:pPr',N)
        if props is None:props=ET.Element(f'{{{A}}}pPr');paragraph.insert(0,props)
        for node in list(props):
            if node.tag.rsplit('}',1)[-1] in ('spcBef','spcAft'):props.remove(node)
        for key in ('spcBef','spcAft'):
            node=ET.Element(f'{{{A}}}{key}');ET.SubElement(node,f'{{{A}}}spcPts',{'val':'0'})
            order={'lnSpc':0,'spcBef':1,'spcAft':2}
            index=next((i for i,n in enumerate(props) if order.get(n.tag.rsplit('}',1)[-1],3)>order[key]),len(props))
            props.insert(index,node)
    body=shape.find('p:txBody/a:bodyPr',N)
    if body is not None:
        body.attrib.update(wrap='none',lIns='72000',rIns='72000',tIns='36000',bIns='36000')
        for node in list(body):
            if node.tag.rsplit('}',1)[-1] in ('spAutoFit','normAutofit','noAutofit'):body.remove(node)
        ET.SubElement(body,f'{{{A}}}noAutofit')

def serial(root):
    data=ET.tostring(root,encoding='utf-8',xml_declaration=True)
    # LibreOffice writes Requires="p14" on AlternateContent. ElementTree drops
    # declarations referenced only in attribute values; PowerPoint still needs
    # this binding even when there are no p14 elements in that branch.
    needs_p14=any('p14' in node.get(key,'').split() for node in root.iter()
                  for key in ('Requires',f'{{{MC}}}Ignorable',f'{{{MC}}}MustUnderstand'))
    if needs_p14 and b'xmlns:p14=' not in data:
        root=copy.copy(root);root.attrib=dict(root.attrib)
        root.set('xmlns:p14',P14)
        data=ET.tostring(root,encoding='utf-8',xml_declaration=True)
    if root.tag in (f'{{{PR}}}Relationships', f'{{{CT}}}Types'):
        data=data.replace(b'xmlns:ns0=',b'xmlns=').replace(b'ns0:',b'')
    return data
def content(element): return ''.join(t.text or '' for t in element.findall('.//a:t',N))
def replace_text(element,value):
    body=element.find('p:txBody',N) if element.tag==f'{{{P}}}sp' else element.find('a:txBody',N)
    if body is None: return
    paras=body.findall('a:p',N)
    if not paras: return
    for p in paras[1:]: body.remove(p)
    p=paras[0]; runs=p.findall('a:r',N)
    if runs:
        for child in list(p):
            if child.tag in (f'{{{A}}}r',f'{{{A}}}br',f'{{{A}}}fld') and child is not runs[0]: p.remove(child)
        t=runs[0].find('a:t',N)
        if t is None: t=ET.SubElement(runs[0],f'{{{A}}}t')
        t.text=str(value)
    else:
        for child in list(p):
            if child.tag in (f'{{{A}}}br',f'{{{A}}}fld'): p.remove(child)
        run=ET.Element(f'{{{A}}}r'); rp=ET.SubElement(run,f'{{{A}}}rPr',{'lang':'ru-RU','sz':'1000'}); ET.SubElement(run,f'{{{A}}}t').text=str(value)
        end=p.find('a:endParaRPr',N)
        if end is not None: p.insert(list(p).index(end),run)
        else: p.append(run)

def position(el):
    off=el.find('.//a:xfrm/a:off',N)
    return (int(off.get('x')),int(off.get('y'))) if off is not None else (None,None)

def shapes(root): return root.find('.//p:spTree',N)

SUMMARY_CONTINUATION = (350000, 876000, 11400000, 5550000)
SUMMARY_MIN_FONT = 1100


def summary_overview(root):
    overview = next((sp for sp in root.findall('.//p:sp', N)
                     if 'sberf1 проанализировал' in ' '.join(content(sp).casefold().split())), None)
    if overview is None:
        raise ValueError('В шаблоне не найден верхний текстовый блок Summary')
    return overview


def summary_pages(root, paragraphs):
    if not paragraphs:
        return [[]]
    ext = summary_overview(root).find('p:spPr/a:xfrm/a:ext', N)

    def dimensions(cx, cy):
        # Reserve vertical space for the paragraph spacing and font substitution.
        chars = max(1, int((cx / 12700 - 20) / (11 * .59)))
        lines = max(2, (cy / 12700 - 12) / (11 * 1.27))
        return chars, lines

    width, capacity = dimensions(int(ext.get('cx')), int(ext.get('cy')))
    pages = [[]]
    used = 0
    for paragraph in paragraphs:
        rest = paragraph
        while rest:
            lines = textwrap.wrap(rest, width=width, break_on_hyphens=False)
            cost = len(lines) + .3
            if cost <= capacity - used:
                pages[-1].append(rest)
                used += cost
                break
            if not pages[-1]:
                cut = len(' '.join(lines[:int(capacity - .3)]))
                # Keep the exact text, splitting long tokens only when a page cannot fit them.
                boundary = rest.rfind(' ', 0, cut + 1)
                cut = boundary if boundary > cut // 2 else cut
                pages[-1].append(rest[:cut].rstrip())
                rest = rest[cut:].lstrip()
            pages.append([])
            width, capacity = dimensions(*SUMMARY_CONTINUATION[2:])
            used = 0
    return [page for page in pages if page]


def replace_summary_paragraphs(shape, paragraphs, font_size=None):
    body = shape.find('p:txBody', N)
    prototype = body.find('a:p', N)
    for paragraph in body.findall('a:p', N):
        body.remove(paragraph)
    for value in paragraphs:
        holder = ET.Element(f'{{{P}}}sp')
        temporary = ET.SubElement(holder, f'{{{P}}}txBody')
        paragraph = copy.deepcopy(prototype)
        temporary.append(paragraph)
        replace_text(holder, value)
        if font_size is not None:
            for prop in paragraph.findall('.//a:rPr', N):
                prop.set('sz', str(font_size))
        body.append(paragraph)
    properties = body.find('a:bodyPr', N)
    for child in list(properties):
        if child.tag.rsplit('}', 1)[-1] in ('spAutoFit', 'noAutofit', 'normAutofit'):
            properties.remove(child)
    ET.SubElement(properties, f'{{{A}}}normAutofit')


def summary_continuation(root, paragraphs):
    tree = shapes(root)
    overview = copy.deepcopy(summary_overview(root))
    title = next(sp for sp in tree.findall('p:sp', N) if content(sp).strip() == 'Summary')
    for child in list(tree):
        if child is not title and child.tag.rsplit('}', 1)[-1] not in ('nvGrpSpPr', 'grpSpPr', 'extLst'):
            tree.remove(child)
    replace_text(title, 'Summary · продолжение')
    transform = overview.find('p:spPr/a:xfrm', N)
    x, y, cx, cy = SUMMARY_CONTINUATION
    transform.find('a:off', N).attrib.update(x=str(x), y=str(y))
    transform.find('a:ext', N).attrib.update(cx=str(cx), cy=str(cy))
    replace_summary_paragraphs(overview, paragraphs, SUMMARY_MIN_FONT)
    tree.insert(list(tree).index(title) + 1, overview)
    return root

def cover(root,period,include_promises=False):
    for sp in root.findall('.//p:sp',N):
        if 'октябрь 2026' in content(sp).lower(): replace_text(sp,period)
        elif 'мониторинг обещаний' in content(sp).lower(): replace_text(sp,'+ мониторинг обещаний' if include_promises else 'Мониторинг обратной связи')
    return root

def summary(root, state, paragraphs=None, overflow=False):
    from .summary_layout import apply as apply_two_panel_summary

    facts = state['monthly_summary']
    high = [t for t in state['topics'] if t['zone'] == 'высокое внимание']
    high.sort(key=lambda t: (-int(t['count']) if valid_signal(t.get('count')) else 1, -t['score']))
    overview = summary_overview(root)
    replace_summary_paragraphs(overview, paragraphs or facts['paragraphs'], SUMMARY_MIN_FONT if overflow else None)
    return apply_two_panel_summary(root, overview, facts, high)

ZONE_COLORS={'высокое внимание':'F44552','потенциальный риск':'F5A800','наблюдение':'AAB6C8'}
ICON_DESCRIPTIONS={'new':'Новая тема','two':'Повторяется 2 месяца','long':'Повторяется 3 месяца или более','resumed':'Возобновилось обсуждение','aibolit':'АйболИТ+','backlog':'Бэклог команды','pain_candidate':'Кандидат на боль','promise_monitor':'Мониторинг обещаний','after_close':'Повтор после закрытия','done':'Выполнено','analysis':'На анализе','release':'Релиз','limitations':'Текущие ограничения','promnenie':'Упоминание в ПроМнении'}

def replace_lines(element,header,products,swatches=None):
    from .contents_layout import FONT_POINTS,display_name
    replace_text(element,header)
    body=element.find('p:txBody',N)
    if body is None: return
    bodypr=body.find('a:bodyPr',N)
    if bodypr is not None:
        for fit in list(bodypr):
            if fit.tag in (f'{{{A}}}spAutoFit',f'{{{A}}}noAutofit',f'{{{A}}}normAutofit'): bodypr.remove(fit)
        ET.SubElement(bodypr,f'{{{A}}}noAutofit')
    p=body.find('a:p',N);first=p.find('a:r',N)
    for paragraph in body.findall('.//a:pPr', N):
        paragraph.attrib.update(marL='0', indent='0')
    font_size=str(FONT_POINTS*100)
    for rp in body.findall('.//a:rPr',N): rp.set('sz',font_size)
    properties=p.find('a:pPr',N)
    if properties is None:
        properties=ET.Element(f'{{{A}}}pPr');p.insert(0,properties)
    for node in list(properties):
        if node.tag.endswith(('}lnSpc','}spcBef','}spcAft')): properties.remove(node)
    spacing=ET.Element(f'{{{A}}}lnSpc');ET.SubElement(spacing,f'{{{A}}}spcPts',{'val':str(FONT_POINTS*120)})
    properties.insert(0,spacing)
    end=p.find('a:endParaRPr',N)
    def add_child(element):
        if end is None: p.append(element)
        else: p.insert(list(p).index(end),element)
    for index,(product,zone) in enumerate(products):
        add_child(ET.Element(f'{{{A}}}br'))
        if index==0: add_child(ET.Element(f'{{{A}}}br'))
        marker=copy.deepcopy(first); marker.find('a:t',N).text='● '
        rp=marker.find('a:rPr',N)
        if rp is not None:
            for fill in rp.findall('a:solidFill',N): rp.remove(fill)
            zone = zone or 'наблюдение'
            if swatches and zone in swatches:
                fill = copy.deepcopy(swatches[zone])
            else:
                fill = ET.Element(f'{{{A}}}solidFill')
                ET.SubElement(fill, f'{{{A}}}srgbClr', {'val': ZONE_COLORS[zone]})
            order = 1 if len(rp) and rp[0].tag == f'{{{A}}}ln' else 0
            rp.insert(order, fill)
        add_child(marker)
        run=copy.deepcopy(first);run.find('a:t',N).text=display_name(product);add_child(run)

def contents_slide(root,cards,spans,page,total,high_count):
    from .contents_layout import place_cards,CARD_WIDTH
    tree=shapes(root)
    card_template=None;range_template=None
    swatches = {}
    for child in tree.findall('p:grpSp', N):
        x, y = position(child)
        if x is None or not 7.0 < y/914400 < 7.2:
            continue
        color = child.find('.//a:solidFill', N)
        if color is None:
            continue
        for pos, zone in zip((.448, 3.246, 6.220), ZONE_COLORS):
            if abs(x/914400 - pos) < .03:
                swatches[zone] = color
    for child in list(tree):
        if child.tag!=f'{{{P}}}sp': continue
        text=content(child); x,y=position(child)
        if text.startswith('По 14-ти'):
            replace_text(child, f'Продуктов с темами высокого внимания: {high_count}' + (f' ({page}/{total})' if total>1 else ''))
        elif text.startswith('темы в зоне'):
            pass
        elif text.startswith('07 Мониторинг') or re.match(r'^0[1-6] ',text):
            if card_template is None: card_template=copy.deepcopy(child)
            tree.remove(child)
        elif text.startswith('Слайды'):
            if range_template is None: range_template=copy.deepcopy(child)
            tree.remove(child)
    if card_template is None or range_template is None: raise ValueError('В шаблоне не найдены плашки оглавления')
    placements=place_cards(cards)
    if len(placements)!=len(cards): raise ValueError('Плашки оглавления не помещаются на слайде')
    numbers={owner:i+1 for i,owner in enumerate(spans)}
    for i,x,y,h in placements:
        owner,products=cards[i];w=CARD_WIDTH
        card=copy.deepcopy(card_template);label=copy.deepcopy(range_template)
        next_id=1+max((int(e.get('id','0')) for e in root.findall('.//p:cNvPr',N)),default=0)
        for offset,element in enumerate((card,label)):
            cnv=element.find('.//p:cNvPr',N)
            if cnv is not None: cnv.set('id',str(next_id+offset))
            tr=element.find('p:spPr/a:xfrm',N);off=tr.find('a:off',N);ext=tr.find('a:ext',N)
            off.set('x',str(round(x*914400)));off.set('y',str(round(y*914400)))
            if element is card: ext.set('cx',str(round(w*914400)));ext.set('cy',str(round(h*914400)))
        number=numbers.get(owner,len(numbers)+1); name='Мониторинг обещаний' if owner is PROMISES_SECTION else owner
        replace_lines(card,f'{number:02} {name}',products,swatches);tree.append(card)
        tr=label.find('p:spPr/a:xfrm',N);tr.find('a:off',N).set('x',str(round((x+w-1.25)*914400)))
        tr.find('a:off',N).set('y',str(round((y+h-.39)*914400)));tr.find('a:ext',N).set('cx',str(round(1.15*914400)))
        body = card.find('p:txBody/a:bodyPr', N)
        body.attrib.update(lIns='90000',rIns='90000',tIns='91440',bIns=str(round(.48*914400)),wrap='square')
        span = spans.get(owner)
        replace_text(label, f'Слайды {span[0]}–{span[1]}' if span else 'Нет данных')
        for rp in label.findall('.//a:rPr',N): rp.set('sz','800')
        tree.append(label)
    return root

def split_text(value,limit):
    """Split at word boundaries, allowing a long token to be split when required."""
    remaining=str(value or '').strip(); pieces=[]
    while remaining:
        cut=min(limit,len(remaining))
        if cut<len(remaining):
            boundary=remaining.rfind(' ',0,cut)
            if boundary>limit//2: cut=boundary
        pieces.append(remaining[:cut].strip())
        remaining=remaining[cut:].strip()
    return pieces or ['']

def product_key(value):
    return re.sub(r'\s+',' ',str(value or '').strip().casefold().replace('ё','е'))


def order_topics_by_product(items):
    """Rank products by summed signal counts, then number of high-attention topics."""
    groups={};rank={'высокое внимание':0,'потенциальный риск':1,'наблюдение':2,'не определена':3,'UX':4}
    for topic in items: groups.setdefault(product_key(topic['product']),[]).append(topic)
    ordered=sorted(groups.values(),key=lambda product:(-sum(int(t['count']) for t in product if valid_signal(t.get('count'))),-sum(t.get('zone')=='высокое внимание' for t in product)))
    return [topic for product in ordered for topic in sorted(product,key=lambda t:rank.get(t.get('zone'),3))]

def overview_rows(items):
    rows=[]
    for item in items:
        pieces=split_text(item['topic'],300)
        for index,part in enumerate(pieces):
            row=dict(item,topic=('… ' if index else '')+part+(' …' if index<len(pieces)-1 else ''))
            row['_product_key']=product_key(item['product'])
            if index:
                row['product']=str(row['product'])+' (прод.)'
                row['duration']=None
                row['extra']={}
                row.pop('status_record',None)
            rows.append(row)
    return rows

def overview_column_widths(table, ux):
    widths = [int(col.get('w')) for col in table.findall('a:tblGrid/a:gridCol', N)]
    if ux:
        widths[1] += widths.pop(2)
    else:
        # Leave room for «потенциальный» in 10 pt Arial with the width reserve.
        widths[1]-=72000; widths[2]+=72000
    return widths


OPINION_GUTTER = 260000


def overview_row_layout(item, widths, show_product, ux):
    from .detail_widgets import paragraph_lines
    product = ' '.join(str(item['product']).split())
    if len(product) > 125:
        product = textwrap.shorten(product, width=125, placeholder='…')
    product_size = 8 if len(product)>45 else max(8, min(12, round(650 / max(1, len(product)))))
    status = item.get('status_record', {})
    timing = ' '.join(status.get(key, '') for key in ('version', 'deadline')).strip()
    if ux:
        timing = textwrap.shorten(timing, width=110, placeholder='…')
    values = [(product if show_product else '', product_size), (str(item['topic']), 10)]
    if not ux:
        values.append((item['zone'], 10))
    values.extend([('', 10), ('', 10), (timing, 8)])

    layout = []
    height = ATTENTION_ROW_HEIGHT
    for column, ((value, points), width) in enumerate(zip(values, widths)):
        text = ' '.join(value.split())
        left=63500;right=63500
        if column == 1 and status.get('promnenie'):
            left = OPINION_GUTTER
        if column==len(values)-1 and timing_icons(status) and text:
            left=63500+240000*len(timing_icons(status))
        line_height = round(points * 1.20 * 12700)
        if not ux and column==2:
            lines=text.split();count=len(lines)
        else:
            lines=[text] if text else []
            count=paragraph_lines(text,points,max(.2,(width-left-right)/914400),bold=column==0) if text else 0
        if column==1 and count>=3:
            height=max(height,ATTENTION_THREE_LINE_HEIGHT)
        required=2*ATTENTION_CELL_MARGIN+count*line_height
        if required>height:
            height=max(ATTENTION_THREE_LINE_HEIGHT,required)
        layout.append((lines, points, line_height))
    return layout, height


def overview_pages(rows, table, ux):
    widths = overview_column_widths(table, ux)
    pages = []
    current = []
    used = 0
    for row in rows:
        show_product = not current or row['_product_key'] != current[-1]['_product_key']
        _, height = overview_row_layout(row, widths, show_product, ux)
        if current and (used + height > OVERVIEW_BODY_HEIGHT or len(current)>=ATTENTION_MAX_ROWS):
            pages.append(current)
            current = []
            used = 0
            _, height = overview_row_layout(row, widths, True, ux)
        current.append(row)
        used += height
    if current:
        pages.append(current)
    return pages


def set_overview_cell(cell, lines, points, line_height):
    replace_text(cell, lines[0] if lines else '')
    paragraph = cell.find('a:txBody/a:p', N)
    props = paragraph.find('a:pPr', N)
    if props is None:
        props = ET.Element(f'{{{A}}}pPr')
        paragraph.insert(0, props)
    for child in list(props):
        if child.tag.endswith(('}lnSpc', '}spcBef', '}spcAft')):
            props.remove(child)
    spacing = ET.Element(f'{{{A}}}lnSpc')
    ET.SubElement(spacing, f'{{{A}}}spcPts', {'val': str(round(line_height / 127))})
    props.insert(0, spacing)
    run = paragraph.find('a:r', N)
    run.find('a:rPr', N).set('sz', str(points * 100))
    insert_at = list(paragraph).index(run) + 1
    for value in lines[1:]:
        paragraph.insert(insert_at, ET.Element(f'{{{A}}}br'))
        extra = copy.deepcopy(run)
        extra.find('a:t', N).text = value
        paragraph.insert(insert_at + 1, extra)
        insert_at += 2
    cell.find('a:tcPr', N).attrib.update(marL='63500',marR='63500',marT='18000',marB='18000',anchor='ctr')
    body=cell.find('a:txBody/a:bodyPr',N)
    if body is not None:
        body.set('wrap','square')
        for fit in list(body):
            if fit.tag.rsplit('}',1)[-1] in ('normAutofit','spAutoFit','noAutofit'): body.remove(fit)
        ET.SubElement(body,f'{{{A}}}noAutofit')


def timing_icons(status):
    return ([status['mitigation']] if status.get('mitigation') else []) + (['after_close'] if status.get('after_close') else [])

def contents_cards(groups):
    from .contents_layout import paginate_cards
    # Available space varies between blocks in the supplied table of contents.
    capacities=(6,6,4,2,2,6)
    queue=[]
    rank={'высокое внимание':3,'потенциальный риск':2,'наблюдение':1}
    for owner,items in groups.items():
        byproduct={}
        for t in items:
            name=str(t['product']).strip(); key=product_key(name)
            zone=t.get('zone');zone=zone if zone in rank else None
            if key not in byproduct: byproduct[key]=(name,zone)
            elif rank.get(zone,0)>rank.get(byproduct[key][1],0): byproduct[key]=(byproduct[key][0],zone)
        products=list(byproduct.values())
        products.sort(key=lambda item:-rank.get(item[1],0))
        queue.append([owner,products])
    return paginate_cards(queue)

def set_two_paragraphs(shape,label,value):
    body=shape.find('p:txBody',N);paras=body.findall('a:p',N)
    first=copy.deepcopy(paras[0]);last=copy.deepcopy(paras[-1])
    for run in list(last.findall('a:r',N)):
        if not ''.join(t.text or '' for t in run.findall('a:t',N)).strip(): last.remove(run)
    for para,text in ((first,label),(last,str(value))):
        holder=ET.Element(f'{{{P}}}sp');tmp=ET.SubElement(holder,f'{{{P}}}txBody');tmp.append(para);replace_text(holder,text)
    for para in paras: body.remove(para)
    body.append(first);body.append(last)

def percent(n,d): return '—' if not d else f'{(200*n+d)//(2*d)}%'

def promises_summary(root,report,period):
    tree=shapes(root);counts=report['counts'];due=report['due_count']
    for item in list(tree):
        if item.tag==f'{{{P}}}graphicFrame': tree.remove(item);continue
        if item.tag!=f'{{{P}}}sp': continue
        text=re.sub(r'\s+',' ',content(item)).strip()
        if text.startswith('В октябре были выполнены'): replace_text(item,f"Выполнено {percent(report['completed_count'],due)} обещаний со сроком в месяце" if due else f'{period}: обещаний со сроком в месяце нет')
        elif text=='Октябрь': replace_text(item,period)
        elif text.startswith('Статус не предоставлен'): set_two_paragraphs(item,'Статус не предоставлен',counts['status_missing'])
        elif text.startswith('Перенесено'): set_two_paragraphs(item,'Перенесено',counts['postponed'])
        elif text.startswith('Выполнено досрочно'): set_two_paragraphs(item,'Выполнено досрочно',counts['completed_early'])
        elif text.startswith('Выполнено в срок'): set_two_paragraphs(item,'Выполнено в срок',counts['completed_on_time'])
        elif text.startswith('Должно быть выполнено'): set_two_paragraphs(item,'Должно быть выполнено',due)
        elif text.startswith('Всего обещаний в работе'): set_two_paragraphs(item,'Всего обещаний в работе',report['current_total'])
        elif text.startswith('Всего в октябре перенесли'): replace_text(item,f"Перенесено: {counts['postponed']} из {due}. В работе на конец периода: {report['due_in_work']} из обещаний со сроком в месяце.")
        elif text.startswith('Краткий вывод октября'): replace_text(item,'Краткий вывод')
    # Reuse the original editable heading and body styles for the left panel.
    candidates=[x for x in tree.findall('p:sp',N) if content(x) in ('Краткий вывод',) or content(x).startswith('Перенесено:')]
    for source in candidates:
        clone=copy.deepcopy(source);cnv=clone.find('.//p:cNvPr',N)
        if cnv is not None: cnv.set('id',str(1+max((int(e.get('id','0')) for e in root.findall('.//p:cNvPr',N)),default=0)))
        off=clone.find('.//a:xfrm/a:off',N)
        if off is not None: off.set('x',str(round(.8*914400)))
        replace_text(clone,'Причины переноса' if content(source)=='Краткий вывод' else ('См. комментарии в детализации.' if counts['postponed'] else 'Переносов нет.'))
        tree.append(clone)
    return root

PROMISE_DETAIL_WIDTHS = (1200000, 3200000, 1200000, 2000000, 3462255)


def promise_table_dimensions(root, details):
    frame = next(f for f in root.findall('.//p:graphicFrame', N) if f.find('.//a:tbl', N) is not None)
    table = frame.find('.//a:tbl', N)
    widths = PROMISE_DETAIL_WIDTHS if details else tuple(int(col.get('w')) for col in table.findall('a:tblGrid/a:gridCol', N))
    header = table.find('a:tr', N)
    top = int(frame.find('p:xfrm/a:off', N).get('y'))
    panel = next(sp for sp in shapes(root).findall('p:sp', N)
                 if not content(sp) and (extent := sp.find('p:spPr/a:xfrm/a:ext', N)) is not None
                 and int(extent.get('cy')) > 4_000_000)
    _, panel_y = position(panel)
    panel_height = int(panel.find('p:spPr/a:xfrm/a:ext', N).get('cy'))
    return widths, panel_y + panel_height - top - int(header.get('h')) - 200000


def promise_row_height(values, widths, details):
    from .detail_widgets import paragraph_lines

    points = 9 if details else 10
    lines = max(paragraph_lines(value, points, (width - 275000) / 914400)
                for value, width in zip(values, widths))
    minimum = 1050000 if details else 350000
    return max(minimum, 175000 + lines * round(points * 1.38 * 12700))


def promise_pages(root, rows, details=False):
    widths, capacity = promise_table_dimensions(root, details)
    max_rows = 4 if details else 12
    pages = [[]]
    used = 0
    for values in rows:
        pending = [[' '.join(value.split()) for value in values]]
        while pending:
            row = pending.pop()
            height = promise_row_height(row, widths, details)
            if height > capacity:
                # Split exceptionally long cells across rows without dropping any words.
                chunks = [split_text(value, max(1, (len(value) + 1) // 2)) for value in row]
                from itertools import zip_longest
                pending.extend(reversed(list(zip_longest(*chunks, fillvalue=''))))
                continue
            if pages[-1] and (len(pages[-1]) >= max_rows or used + height > capacity):
                pages.append([])
                used = 0
            pages[-1].append((row, height))
            used += height
    return pages


def promise_table(root,rows,index,total,details=False):
    tree=shapes(root)
    for sp in tree.findall('p:sp',N):
        text=content(sp)
        if text=='Выполнение обещаний по ответственным':
            title='Перенесённые обещания' if details else 'Выполнение обещаний по ответственным'
            replace_text(sp,title+(f' ({index}/{total})' if total>1 else ''))
    frame=root.find('.//p:graphicFrame',N);table=frame.find('.//a:tbl',N)
    old=table.findall('a:tr',N);header=old[0];prototype=old[1]
    for r in old[1:]: table.remove(r)
    header_values=['Ответственный','Обещание / источник','Статус','Сроки','Комментарий'] if details else ['Ответственный','В работе на начало','Со сроком в месяце','Выполнено','Перенос срока']
    for c,v in zip(header.findall('a:tc',N),header_values): replace_text(c,v)
    if details:
        for col,width in zip(table.findall('a:tblGrid/a:gridCol',N),PROMISE_DETAIL_WIDTHS):col.set('w',str(width))
    for values, row_height in rows:
        row=copy.deepcopy(prototype);row.set('h',str(row_height))
        for c,v in zip(row.findall('a:tc',N),values):
            replace_text(c,v);pr=c.find('a:tcPr',N)
            set_solid_fill(pr,'FFFFFF')
            for rp in c.findall('.//a:rPr',N):rp.set('sz','900' if details else '1000')
        table.append(row)
    frame.find('p:xfrm/a:ext',N).set('cy',str(int(header.get('h'))+sum(height for _, height in rows)))
    return root

def promise_detail_rows(report):
    from itertools import zip_longest
    result=[]
    for item in report['postponed']:
        descriptions=split_text(item['id']+' · '+item['description']+' | '+item['source'],180)
        comments=split_text(item.get('comment',''),200)
        for d,c in zip_longest(descriptions,comments,fillvalue=''):
            result.append([item['owner'],d,'Перенос',item['initial_due']+' → '+item['current_due'],c])
    return result

def separator(root,owner,index):
    allsh=root.findall('.//p:sp',N)
    replace_text(allsh[0],f'Продукты и сервисы {owner}')
    replace_text(allsh[1],f'{index:02}')
    return root


def methodology_layout(root):
    for cell in root.findall('.//a:tc',N):
        props=cell.find('a:tcPr',N)
        if props is not None:props.attrib.update(marT='10000',marB='10000')
    for frame in root.findall('.//p:graphicFrame',N):
        rows=frame.findall('.//a:tbl/a:tr',N)
        for row in rows:
            if content(row).startswith('Фокус внимания'):row.set('h',str(max(480000,int(row.get('h')))))
        if rows:
            extent=frame.find('p:xfrm/a:ext',N)
            if extent is not None:extent.set('cy',str(sum(int(row.get('h')) for row in rows)))
    for shape in root.findall('.//p:sp',N):
        if not content(shape).startswith('Методика определения приоритезации'):continue
        props=shape.find('p:spPr',N)
        transform=props.find('a:xfrm',N)
        if transform is None:
            transform=ET.Element(f'{{{A}}}xfrm');props.insert(0,transform)
            ET.SubElement(transform,f'{{{A}}}off',{'x':'334963','y':'225425'})
            ET.SubElement(transform,f'{{{A}}}ext',{'cx':'11522075','cy':'850000'})
        else:transform.find('a:ext',N).set('cy','850000')
        for prop in shape.findall('.//a:rPr',N):prop.set('sz','2800')
    return root

def recurrence_code(topic):
    duration=topic.get('duration')
    if isinstance(duration,str) and re.fullmatch(r'\d+',duration.strip()): duration=int(duration.strip())
    if not valid_signal(duration) or duration < 1: return None
    comment=topic.get('comment')
    if comment is None:
        comment=next((v for k,v in topic.get('extra',{}).items() if str(k).strip().casefold() in ('комментарий','комментарии')),None)
    text=re.sub(r'\s+',' ',str('' if comment is None else comment).strip().casefold())
    if duration==1:
        if 'comment' in topic.get('uncached_formulas', []): return None
        if not text: return 'new'
        if text in {'возобновилось','возобновилась','возобновлено','возобновилось обсуждение темы'}: return 'resumed'
        return None
    if duration==2: return 'two'
    return 'long'

def promises_separator(root,index):
    for shape in root.findall('.//p:sp',N):
        if content(shape).strip()=='07': replace_text(shape,f'{index:02}')
    return root

def collect_legend(root):
    legend={}
    for pic in root.findall('.//p:pic',N):
        x,y=position(pic)
        if x is None: continue
        x,y=x/914400,y/914400
        if .5<x<.9 and 6.4<y<6.7: legend['long']=pic
        if .5<x<.9 and 6.8<y<7.1: legend['two']=pic
        if 2.3<x<2.8 and 6.8<y<7.1: legend['resumed']=pic
        if 2.3<x<2.8 and 6.4<y<6.7: legend['new']=pic
        for name,cx,cy in [('aibolit',4.6,6.5),('promise_monitor',4.6,6.9),('pain_candidate',6.0,6.5),('backlog',6.0,6.9),('done',8.1,6.5),('analysis',8.1,6.9),('release',9.4,6.5),('limitations',9.4,6.9),('promnenie',11.1,6.5),('after_close',11.1,6.9)]:
            if abs(x-cx)<.22 and abs(y-cy)<.18: legend[name]=pic
    return legend

def table_slide(root,owner,items,page_no,page_total,ux=False):
    tree=shapes(root)
    for child in list(tree):
        # Icon overlays on source rows refer to the old dataset; retain the legend only.
        if child.tag==f'{{{P}}}pic':
            x,y=position(child)
            if y is not None and y<round(6.0*914400): tree.remove(child)
        if child.tag==f'{{{P}}}sp':
            text=content(child)
            if 'Темы, требующие внимания' in text: replace_text(child,f"{'UX-проблемы' if ux else 'Темы, требующие внимания'} ({page_no}/{page_total})")
            elif re.fullmatch(r'Повторяется\s*>\s*3\s*мес\.?',text.strip(),flags=re.IGNORECASE):
                replace_text(child,'Повторяется 3+ мес.')
            elif text.strip()=='SberUser':
                owner_badge(child,owner)
    frame=root.find('.//p:graphicFrame',N);table=frame.find('.//a:tbl',N)
    widths = overview_column_widths(table, ux)
    legend=collect_legend(root)
    rows=table.findall('a:tr',N); prototype=rows[1]
    if ux:
        grid=table.find('a:tblGrid',N);cols=grid.findall('a:gridCol',N)
        cols[1].set('w',str(int(cols[1].get('w'))+int(cols[2].get('w'))));grid.remove(cols[2])
        header_cells=rows[0].findall('a:tc',N);rows[0].remove(header_cells[2])
    for column,width in zip(table.findall('a:tblGrid/a:gridCol',N),widths):column.set('w',str(width))
    # Match the detail header and keep «Повторяемость» on one line in Arial.
    for cell,lines in zip(rows[0].findall('a:tc',N)[-3:],(['Повторяемость'],['Контроль'],['Срок','митигации'])):
        set_overview_cell(cell,lines,10,152400)
        for props in cell.findall('.//a:rPr',N):props.set('b','1')
    for row in rows[1:]: table.remove(row)
    spans={};start=0
    while start<len(items):
        end=start+1;key=items[start].get('_product_key',product_key(items[start]['product']))
        while end<len(items) and items[end].get('_product_key',product_key(items[end]['product']))==key: end+=1
        spans[start]=end-start
        start=end
    layouts = [overview_row_layout(item, widths, index in spans, ux) for index, item in enumerate(items)]
    heights = [height for _, height in layouts]
    frame_transform=frame.find('p:xfrm',N)
    frame.find('p:xfrm/a:ext',N).set('cy',str(int(rows[0].get('h'))+sum(heights)))
    for background in tree.findall('p:sp',N):
        x,y=position(background)
        trans=background.find('p:spPr/a:xfrm',N)
        ext=trans.find('a:ext',N) if trans is not None else None
        if not content(background) and x is not None and abs(x-round(.37*914400))<100000 and abs(y-round(.89*914400))<100000 and ext is not None and int(ext.get('cy'))>3*914400:
            off=trans.find('a:off',N);foff=frame_transform.find('a:off',N);fext=frame_transform.find('a:ext',N)
            off.set('x',foff.get('x'));off.set('y',foff.get('y'));ext.set('cx',fext.get('cx'));ext.set('cy',fext.get('cy'))
        elif not content(background) and x is not None and abs(x-round(.37*914400))<100000 and abs(y-round(.89*914400))<100000 and ext is not None and int(ext.get('cy'))<914400:
            off=trans.find('a:off',N);foff=frame_transform.find('a:off',N);fext=frame_transform.find('a:ext',N)
            off.set('x',foff.get('x'));ext.set('cx',fext.get('cx'))
    for row_number,t in enumerate(items):
        height=heights[row_number]
        row=copy.deepcopy(prototype);row.set('h',str(height));cells=row.findall('a:tc',N)
        for c in cells: c.attrib.pop('rowSpan',None);c.attrib.pop('vMerge',None)
        status=t.get('status_record',{})
        if ux:
            row.remove(cells[2]);cells=row.findall('a:tc',N)
        for cell, (lines, points, line_height) in zip(cells, layouts[row_number][0]):
            set_overview_cell(cell, lines, points, line_height)
            if not ux:
                margin = str(ATTENTION_CELL_MARGIN)
                cell.find('a:tcPr', N).attrib.update(marT=margin, marB=margin)
        for props in cells[1].findall('.//a:rPr',N):
            props.attrib.update(sz='1000',b='0')
            for tag in ('latin','ea','cs'):
                font=props.find(f'a:{tag}',N)
                if font is None: font=ET.SubElement(props,f'{{{A}}}{tag}')
                font.set('typeface','SB Sans Display Light')
        if timing_icons(status) and content(cells[-1]).strip():
            cells[-1].find('a:tcPr',N).set('marL',str(63500+240000*len(timing_icons(status))))
        if status.get('promnenie'):
            cells[1].find('a:tcPr', N).set('marL', str(OPINION_GUTTER))
        if row_number in spans and spans[row_number]>1: cells[0].set('rowSpan',str(spans[row_number]))
        elif row_number not in spans: cells[0].set('vMerge','1')
        if not ux:
            zone=cells[2].find('a:tcPr',N)
            set_solid_fill(zone,{'высокое внимание':'FFD9DD','потенциальный риск':'FFE9BF','наблюдение':'DBECFF'}.get(t['zone'],'EEEEEE'))
        if row_number==len(items)-1:
            for cell in cells: remove_bottom_border(cell)
        table.append(row)
        icon=recurrence_code(t)
        def put_icon(name,x_center,scale=1):
            if name is None: return
            if name not in legend: raise ValueError('В шаблоне не найден необходимый значок: '+name)
            pic=copy.deepcopy(legend[name])
            cnv=pic.find('.//p:cNvPr',N)
            cnv.set('id',str(1+max((int(e.get('id','0')) for e in root.findall('.//p:cNvPr',N)),default=0)))
            cnv.set('descr',ICON_DESCRIPTIONS[name])
            xfrm=pic.find('.//a:xfrm',N);off=xfrm.find('a:off',N);ext=xfrm.find('a:ext',N)
            if scale!=1:
                ext.set('cx',str(int(int(ext.get('cx'))*scale)));ext.set('cy',str(int(int(ext.get('cy'))*scale)))
            off.set('x',str(int(x_center-int(ext.get('cx'))/2)))
            off.set('y',str(int(frame_transform.find('a:off',N).get('y'))+int(rows[0].get('h'))+sum(heights[:row_number])+(height-int(ext.get('cy')))//2))
            tree.append(pic)
        repeat_index=2 if ux else 3
        repeat_start=int(frame_transform.find('a:off',N).get('x'))+sum(widths[:repeat_index])
        put_icon(icon,repeat_start+widths[repeat_index]/2)
        control_start=repeat_start+widths[repeat_index]
        controls=list(status.get('controls',[]))
        for i,name in enumerate(controls):
            put_icon(name,control_start+widths[repeat_index+1]*(i+1)/(len(controls)+1), .65 if len(controls)>3 else 1)
        timing_start=control_start+widths[repeat_index+1]
        icons=timing_icons(status);has_text=bool(content(cells[-1]).strip())
        for i,name in enumerate(icons):
            center=timing_start+63500+120000+240000*i if has_text else timing_start+widths[-1]*(i+1)/(len(icons)+1)
            put_icon(name,center)
        if status.get('promnenie'):
            topic_start = int(frame_transform.find('a:off', N).get('x')) + widths[0]
            put_icon('promnenie', topic_start + OPINION_GUTTER // 2)
    apply_product_borders(table, spans)
    return root

def apply_product_borders(table, spans):
    rows = table.findall('a:tr', N)[1:]
    line_order = ('lnL', 'lnR', 'lnT', 'lnB')
    for start, length in spans.items():
        end = start + length - 1
        if end + 1 >= len(rows):
            continue
        cells = rows[end].findall('a:tc', N)
        separator = cells[1].find('a:tcPr/a:lnB', N)
        if separator is None or separator.find('a:solidFill', N) is None:
            continue
        edges = {(start, 'lnB'), (end, 'lnB'), (end + 1, 'lnT')}
        for index, tag in edges:
            props = rows[index].find('a:tc/a:tcPr', N)
            if props is None:
                continue
            line = props.find('a:' + tag, N)
            if line is not None:
                props.remove(line)
            new_line = copy.deepcopy(separator)
            new_line.tag = f'{{{A}}}{tag}'
            before = next((i for i, child in enumerate(props)
                           if child.tag.rsplit('}', 1)[-1] not in line_order[:line_order.index(tag)]), len(props))
            props.insert(before, new_line)


def remove_bottom_border(cell):
    props=cell.find('a:tcPr',N)
    if props is None: props=ET.SubElement(cell,f'{{{A}}}tcPr')
    for line in props.findall('a:lnB',N): props.remove(line)
    line=ET.Element(f'{{{A}}}lnB');ET.SubElement(line,f'{{{A}}}noFill')
    before=next((i for i,child in enumerate(props) if child.tag not in (f'{{{A}}}lnL',f'{{{A}}}lnR',f'{{{A}}}lnT')),len(props))
    props.insert(before,line)

def detail_slide(root,t,quote,number):
    tree=shapes(root)
    for s in list(tree):
        if s.tag!=f'{{{P}}}sp': continue
        txt=content(s); x,y=position(s)
        if txt=='SberESM': product_title(s,t['product'])
        elif txt=='47': replace_text(s,str(number))
        elif txt.startswith('«Хотелось бы'): replace_text(s,quote['text'])
        elif txt.startswith('Неудобный конструктор'): replace_text(s,t['topic'])
        elif txt.startswith('Platform'): replace_text(s,str(quote.get('source') or 'Источник не указан'))
        elif txt.startswith('чат «Новая'): replace_text(s,f"{quote['sheet']}!{quote['row']}")
        elif txt.replace(' ','')=='SberНадежность': replace_text(s,str(t.get('owner') or ''))
        elif txt=='UX' and t['zone']!='UX': replace_text(s,'ТОП')
    return root

def remove_embedded_objects(root):
    """Drop source-template OLE frames; generated slides use native text/tables/images."""
    for parent in list(root.iter()):
        for child in list(parent):
            if child.tag==f'{{{P}}}graphicFrame' and child.find(f'.//{{{P}}}oleObj') is not None:
                parent.remove(child)
    if root.find(f'.//{{{P}}}oleObj') is not None:
        raise ValueError('Не удалось удалить встроенный OLE-объект из шаблона')
    ids={node.get('id') for node in root.findall('.//p:cNvPr',N)}
    for timing in root.findall('p:timing',N):
        if any(node.get('spid') not in ids for node in timing.findall('.//p:spTgt',N)):root.remove(timing)
    return root


def forbidden_embedded_parts(names):
    prefixes=('ppt/embeddings/','ppt/activex/','ppt/notesslides/','ppt/comments/','customxml/')
    return [name for name in names if name.casefold().startswith(prefixes) or name.casefold()=='ppt/vbaproject.bin']

def rel_path(part):
    parent,name=posixpath.split(part)
    return posixpath.join(parent,'_rels',name+'.rels')

def part_from_target(part,target): return posixpath.normpath(posixpath.join(posixpath.dirname(part),target.lstrip('/'))) if not target.startswith('/') else target.lstrip('/')

def filtered_rels(data, slide=False):
    r=xml(data)
    for e in list(r):
        if e.get('TargetMode')=='External' or (slide and e.get('Type','').endswith(('/notesSlide','/comments','/tags'))): r.remove(e)
    return r

def make_deck(template, output, state, *, rendered_quotes=None):
    from .detail_widgets import detail_quote_excerpts, detail_source_pages, render_detail
    from .source_inventory import product_source_rows, unique_sources
    from .product_metrics import report_product_signals
    with ZipFile(template) as source:
        src={i.filename:source.read(i.filename) for i in source.infolist() if not i.is_dir()}
    for needed in ('ppt/slides/slide1.xml','ppt/slides/slide2.xml','ppt/slides/slide3.xml','ppt/slides/slide4.xml','ppt/slides/slide5.xml','ppt/slides/slide6.xml','ppt/slides/slide12.xml','ppt/slides/slide47.xml'):
        if needed not in src: raise ValueError('Шаблон не содержит ожидаемых слайдов образца: '+needed)
    landmarks={1:'Голос IT',2:'Summary',4:'Методика определения приоритезации',6:'Темы, требующие внимания',12:'Темы с высоким приоритетом',47:'UX'}
    for number,label in landmarks.items():
        slide=xml(src[f'ppt/slides/slide{number}.xml'])
        visible=''.join((x.text or '') for x in slide.findall('.//a:t',N))
        if re.sub(r'\s+','',label).casefold() not in re.sub(r'\s+','',visible).casefold():
            raise ValueError(f'Шаблон не соответствует образцу: слайд {number} не содержит {label!r}')
    from .summary_layout import install_summary_layout
    install_summary_layout(src)
    legend=collect_legend(xml(src['ppt/slides/slide6.xml']))
    legend_rels=xml(src['ppt/slides/_rels/slide6.xml.rels'])
    legend_targets={r.get('Id'):r.get('Target') for r in legend_rels if r.get('Type','').endswith('/image')}
    groups=defaultdict(list)
    owner_labels = {}
    for topic in state['topics']:
        owner = str(topic.get('owner') or '').strip() or 'Владелец не указан'
        label = owner_labels.setdefault(product_key(owner), owner)
        groups[label].append(topic)
    product_owners=defaultdict(set)
    for t in state['topics']: product_owners[product_key(t['product'])].add(product_key(t.get('owner')))
    report=state.get('promise_report')
    toc_groups=dict(groups)
    toc_groups[PROMISES_SECTION]=[{'product':'Статистика и переносы'}] if report else []
    toc_pages=contents_cards(toc_groups);spans={}
    high_count=len({product_key(t['product']) for t in state['topics'] if t['zone']=='высокое внимание'})
    paragraphs = state.get('monthly_summary', {}).get('paragraphs', [])
    text_pages = summary_pages(xml(src['ppt/slides/slide2.xml']), paragraphs)
    plans=[(1,lambda r:cover(r,state['period'],bool(report))),
           (2,lambda r:summary(r,state,text_pages[0],len(text_pages)>1))]
    for part in text_pages[1:]:
        plans.append((2,lambda r, part=part:summary_continuation(r, part)))
    for i,cards in enumerate(toc_pages,1):
        plans.append((3,lambda r,cards=cards,i=i:contents_slide(r,cards,spans,i,len(toc_pages),high_count)))
    plans.append((4,methodology_layout))
    overview_table = xml(src['ppt/slides/slide6.xml']).find('.//a:tbl', N)
    for group_index,(owner,items) in enumerate(groups.items(),1):
        group_start=len(plans)+1
        plans.append((5,lambda r,owner=owner,group_index=group_index:separator(r,owner,group_index)))
        for is_ux in (False, True):
            selected=order_topics_by_product([t for t in items if (t['zone']=='UX')==is_ux])
            if not selected: continue
            rows=overview_rows(selected)
            pages=overview_pages(rows, overview_table, is_ux)
            for idx,part in enumerate(pages,1):
                plans.append((6,lambda r,owner=owner,part=part,idx=idx,total=len(pages),is_ux=is_ux:table_slide(r,owner,part,idx,total,is_ux)))
        products={}
        for t in order_topics_by_product(items): products.setdefault(product_key(t['product']),[]).append(t)
        for product_topics in products.values():
            high=[t for t in product_topics if t.get('zone')=='высокое внимание']
            if not high: continue
            refs=product_source_rows(product_topics,state.get('signals',[]),len(product_owners[product_key(product_topics[0]['product'])])==1)
            signal_summary=report_product_signals(state,product_topics,len(product_owners[product_key(product_topics[0]['product'])])==1)
            product_sources = unique_sources(refs)
            high_sources = unique_sources(product_source_rows(high, []))
            product_pages = detail_source_pages(high, high_sources)
            offset = 0
            for i, (part, layout) in enumerate(product_pages):
                if rendered_quotes is not None:
                    for topic in part:
                        for quote in detail_quote_excerpts(topic):
                            rendered_quotes.append({
                                'slide': len(plans) + 1,
                                'topic_reference': {'sheet': topic['sheet'], 'row': topic['row']},
                                'source_reference': {field: quote.get(field) for field in ('sheet', 'row', 'source')},
                                'text': quote['text'],
                                **{key:quote[key] for key in ('source_message_index','source_participant','source_message_text','source_phrase_span','phrase_kind') if key in quote},
                            })
                plans.append((12, lambda r, part=part, sources=product_sources, last=(i==len(product_pages)-1),
                              product_topics=product_topics, offset=offset, layout=layout,signal_summary=signal_summary:
                              render_detail(r, part, legend, sources, last, product_topics, offset, layout,signal_summary)))
                offset += len(part)
        spans[owner]=(group_start,len(plans))
    if report:
        for number in (54,55,56):
            if f'ppt/slides/slide{number}.xml' not in src: raise ValueError('Шаблон не содержит слайды мониторинга обещаний')
        group_start=len(plans)+1
        plans.append((54,lambda r:promises_separator(r,len(groups)+1)))
        plans.append((55,lambda r:promises_summary(r,report,state['period'])))
        group_rows=[[g['owner'],str(g['start']),str(g['due']),f"{percent(g['completed'],g['due'])} ({g['completed']})",f"{percent(g['postponed'],g['due'])} ({g['postponed']})"] for g in report['groups']]
        promise_layout = xml(src['ppt/slides/slide56.xml'])
        pages=promise_pages(promise_layout, group_rows)
        for i,rows in enumerate(pages,1):plans.append((56,lambda r,rows=rows,i=i,n=len(pages):promise_table(r,rows,i,n)))
        detail_rows=promise_detail_rows(report)
        detail_pages=promise_pages(promise_layout, detail_rows, details=True) if detail_rows else []
        for i,rows in enumerate(detail_pages,1):plans.append((56,lambda r,rows=rows,i=i,n=len(detail_pages):promise_table(r,rows,i,n,True)))
        spans[PROMISES_SECTION]=(group_start,len(plans))
    # Recreate presentation slide manifest and each slide part, retaining only necessary relationships.
    out={}; pres=xml(src['ppt/presentation.xml']); slideids=pres.find('p:sldIdLst',N);slideids.clear()
    for ex in pres.findall('p:extLst',N): pres.remove(ex)
    prels=xml(src['ppt/_rels/presentation.xml.rels'])
    for e in list(prels):
        if e.get('Type','').endswith('/slide') or e.get('TargetMode')=='External': prels.remove(e)
    used_ids={e.get('Id') for e in prels}
    for i,(template_no,transform) in enumerate(plans,1):
        rid=f'rIdGenerated{i}'
        assert rid not in used_ids
        ET.SubElement(prels,f'{{{PR}}}Relationship',{'Id':rid,'Type':R+'/slide','Target':f'slides/slide{i}.xml'})
        ET.SubElement(slideids,f'{{{P}}}sldId',{'id':str(255+i),f'{{{R}}}id':rid})
        slide=remove_embedded_objects(transform(xml(src[f'ppt/slides/slide{template_no}.xml'])))
        if template_no in (47,54):
            for s in slide.findall('.//p:sp',N):
                if content(s)==('0' if template_no==47 else '54'): replace_text(s,str(i))
        target=f'ppt/slides/slide{i}.xml'; out[target]=serial(slide)
        relsource=f'ppt/slides/_rels/slide{template_no}.xml.rels'
        if relsource in src:
            rels=filtered_rels(src[relsource],True)
            if template_no in (2, 12):
                # Keep the M-App link when the generated slide retains its widget.
                for relation in xml(src[relsource]):
                    if (relation.get('Type','').endswith('/hyperlink') and relation.get('TargetMode')=='External'
                        and relation.get('Target','').startswith('https://mapp.sberbank.ru/')):
                        rels.append(copy.deepcopy(relation))
            # Transfer references for icons copied from the source legend.
            used={v for el in slide.iter() for k,v in el.attrib.items() if k.startswith('{'+R+'}')}
            for rid in sorted(used):
                if rid.startswith('rIdDetailIcon'):
                    original=rid.removeprefix('rIdDetailIcon')
                    if original not in legend_targets: raise ValueError('Не найдена ссылка на значок в шаблоне')
                    ET.SubElement(rels,f'{{{PR}}}Relationship',{'Id':rid,'Type':R+'/image','Target':legend_targets[original]})
            for e in list(rels):
                if not e.get('Type','').endswith('/slideLayout') and e.get('Id') not in used: rels.remove(e)
            valid={e.get('Id') for e in rels}
            # Discard tags and hyperlinks whose external or source-only relationships were removed.
            for parent in slide.iter():
                for child in list(parent):
                    rid=child.get(f'{{{R}}}id')
                    if rid is not None and rid not in valid and child.tag.split('}')[-1] in ('tags','hlinkClick','hlinkHover'):
                        parent.remove(child)
            out[target]=serial(slide)
            out[rel_path(target)]=serial(rels)
    out['ppt/presentation.xml']=serial(pres);out['ppt/_rels/presentation.xml.rels']=serial(prels)
    # Traverse relationships from presentation only. Old slides and old notes are never copied.
    q=deque(['ppt/presentation.xml']);seen=set()
    while q:
        part=q.popleft()
        if part in seen: continue
        seen.add(part)
        if part not in out:
            if part not in src: raise ValueError(f'В шаблоне отсутствует {part}')
            out[part]=src[part]
        rp=rel_path(part)
        if rp not in out and rp in src:
            rels=filtered_rels(src[rp]);
            # Masters may link to every old slide layout, which is fine; remove any slide or notes reference.
            for e in list(rels):
                if e.get('Type','').endswith(('/slide','/notesSlide','/comments','/tags')): rels.remove(e)
            out[rp]=serial(rels)
        if rp in out:
            for rel in xml(out[rp]):
                if rel.get('TargetMode')!='External': q.append(part_from_target(part,rel.get('Target','')))
    forbidden=forbidden_embedded_parts(out)
    if forbidden: raise ValueError('В шаблоне обнаружены неподдерживаемые встроенные части; сборка остановлена')
    # Minimal package-level relationship; no document properties or thumbnails from source.
    rel=ET.Element(f'{{{PR}}}Relationships');ET.SubElement(rel,f'{{{PR}}}Relationship',{'Id':'rId1','Type':R+'/officeDocument','Target':'ppt/presentation.xml'});out['_rels/.rels']=serial(rel)
    types=xml(src['[Content_Types].xml'])
    for e in list(types):
        pn=e.get('PartName','').lstrip('/')
        if pn and pn not in out: types.remove(e)
    existing={e.get('PartName') for e in types}
    for i in range(1,len(plans)+1):
        name=f'/ppt/slides/slide{i}.xml'
        if name not in existing: ET.SubElement(types,f'{{{CT}}}Override',{'PartName':name,'ContentType':'application/vnd.openxmlformats-officedocument.presentationml.slide+xml'})
    out['[Content_Types].xml']=serial(types)
    with ZipFile(output,'w',ZIP_DEFLATED) as dest:
        for name,data in out.items(): dest.writestr(name,data)
    return len(plans)

class TemplatePresentationAgent:
    def __call__(self,state):
        output=Path(state['output']).resolve();output.parent.mkdir(parents=True,exist_ok=True)
        rendered_quotes = []
        count=make_deck(state['template'],output,state,rendered_quotes=rendered_quotes)
        return {'output':str(output),'slide_count':count,'rendered_quotes':rendered_quotes}
