"""Product detail pages: multiple topics, source widgets and template metrics."""
import copy
import math
import textwrap
import xml.etree.ElementTree as ET
from .excerpts import DEFAULT_EXCERPT_LENGTH, EXCERPT_LENGTHS, presentation_phrase, display_phrase, phrase_key
from .ooxml import set_solid_fill


def topic_title(topic):
    title = ' '.join(str(topic['topic']).split())
    if len(title) <= 250:
        return title
    segment = title[:249]
    return (segment.rpartition(' ')[0] or segment) + '…'


def detail_quote_excerpts(topic, max_chars=None, excluded=()):
    quotes = topic.get('presentation_quotes', topic.get('quotes', [])[:2])
    result=[];seen=set();budget=DEFAULT_EXCERPT_LENGTH if max_chars is None else max_chars
    for quote in quotes:
        if not str(quote.get('text') or '').strip(): continue
        ready='source_phrase_span' in quote
        if ready and (quote.get('selection_locked') or max_chars is None or len(quote['text'])<=budget):
            value=dict(quote)
        else:
            unavailable=seen|(set(excluded)-{phrase_key(quote['text'])})
            phrase=presentation_phrase(quote.get('source_message_text',quote['text']),topic['topic'],budget,unavailable)
            if phrase is None and not ready:
                phrase=display_phrase(quote['text'],topic['topic'],unavailable)
            if phrase:
                value={**quote,**phrase}
                if ready:
                    for field in ('source_message_index','source_participant'):
                        value[field]=quote.get(field)
            elif ready:
                value=dict(quote)  # Keep a complete selected phrase rather than clipping it.
            else:
                continue
        key=phrase_key(value['text'])
        if key in seen: continue
        seen.add(key);result.append(value)
        if len(result)==2: break
    return result


def topic_quotes(topic):
    return [f'«{quote["text"]}»' for quote in detail_quote_excerpts(topic)] or ['Комментарий клиента не найден']


def paragraph_lines(text, points, width, family='SB Sans Display Light', bold=False):
    from .typography import measured_lines
    measured=measured_lines(text,points,width,family,bold)
    if measured is not None:return measured
    lines = 1
    current = 0.0
    space = .35 * points / 72
    for word in text.split():
        word_width = sum(.95 if c in 'МШЩЖЮФЫмшщжюфыMWmw@' else
                         .72 if c.isupper() else .54 for c in word) * points / 72
        if current and current + space + word_width > width:
            lines += 1
            current = 0.0
        if current:
            current += space
        current += word_width
        # Long tokens can wrap even without spaces.
        while current > width:
            lines += 1
            current -= width
    return lines


def detail_status_lines(topic):
    status = topic.get('status_record', {})
    text = ' '.join(' '.join(status.get(key, '') for key in ('version', 'deadline')).split())
    lines = textwrap.wrap(text, width=14, break_on_hyphens=False)
    if len(lines) > 5:
        lines = lines[:5]
        lines[-1] = lines[-1][:13].rstrip() + '…'
    return lines


def topic_height(topic):
    width = 7.55  # 7.83 inches in the template, with margins and room for font substitution.
    if topic.get('status_record', {}).get('promnenie'):
        width = 7.44
    title_lines = paragraph_lines(topic_title(topic), 12, width,'SB Sans Display Semibold',True)
    quote_lines = sum(paragraph_lines(text, 11, width) for text in topic_quotes(topic))
    status_height = 180_000 + len(detail_status_lines(topic)) * 150_000
    return max(status_height, 180_000 + title_lines * 200_000 + quote_lines * 185_000)


def detail_pages(topics, capacity=3_100_000, final_capacity=None, *, measure=topic_height):
    """Use the fewest pages and fill earlier tables first on ties."""
    if not topics:
        return []
    final_capacity = capacity if final_capacity is None else final_capacity
    heights = list(map(measure, topics))
    size = len(topics)
    plans = {size: (0, size)}
    for start in range(size - 1, -1, -1):
        height = 0
        for end in range(start + 1, size + 1):
            height += heights[end - 1]
            if height > capacity:
                break
            budget = final_capacity if end == size else capacity
            if height > budget or end not in plans:
                continue
            page_count = plans[end][0] + 1
            # Later candidates include more rows on this page.
            if start not in plans or page_count <= plans[start][0]:
                plans[start] = (page_count, end)
    pages = []
    start = 0
    while start < size:
        end = plans[start][1]
        pages.append(topics[start:end])
        start = end
    return pages


SOURCE_HEIGHT = 252000
SOURCE_PADDING = 115000
EMU_PER_INCH = 914400
DETAIL_TABLE_FIXED_HEIGHT = 1100369 + 523748
DETAIL_TABLE_BOTTOM = 7.35
SOURCE_MIN_TOP = 3.30
SOURCE_BOTTOM = 7.42
SOURCE_TABLE_GAP = 1.23
COMPACT_SOURCE_TABLE_GAP = .46
SOURCE_ROW_STEP = SOURCE_HEIGHT / EMU_PER_INCH + .045
THREE_SOURCE_WIDTH = 2.64
NOTICE_BELOW_HEADING = 1.10


def source_top(topics, table_gap=SOURCE_TABLE_GAP):
    table_bottom = (DETAIL_TABLE_FIXED_HEIGHT + sum(map(topic_height, topics))) / EMU_PER_INCH
    return max(SOURCE_MIN_TOP, table_bottom + table_gap)


def badge_text_width(text, size):
    wide = 'МШЩЖЮФЫмшщжюфыMWmw@'
    glyphs = sum(1.0 if c in wide else .74 if c.isupper() else .59 for c in text)
    return glyphs * size/72


def source_badge_text(name, width):
    available = width - 2 * SOURCE_PADDING / EMU_PER_INCH
    if badge_text_width(name, 8) <= available:
        return name
    remaining = available - badge_text_width('…', 8)
    for i, char in enumerate(name):
        remaining -= badge_text_width(char, 8)
        if remaining < 0:
            return name[:i].rstrip() + '…'
    return name


def source_widget_layout(sources, top, max_width=8.11, bottom=SOURCE_BOTTOM):
    """Pack single-line, seven-millimetre badges in the left footer."""
    x = .76
    y = top
    height = SOURCE_HEIGHT / EMU_PER_INCH
    row_step = height + .02 if max_width == THREE_SOURCE_WIDTH else SOURCE_ROW_STEP
    layout = []
    for source in sources:
        name = ' '.join(source.split())
        width = min(max_width, max(.85, .46 + badge_text_width(name, 11)))
        if x + width > 8.87 + 1e-6:
            x = .76
            y += row_step
        if y + height > bottom + 1e-8:
            break
        layout.append((name, x, y, width))
        x += width + .09
    return layout, len(sources) - len(layout)


def detail_footer_options(names, table_capacity):
    for width in (8.11, 4.01, THREE_SOURCE_WIDTH):
        layout, remaining = source_widget_layout(names, SOURCE_MIN_TOP, width)
        if remaining:
            continue
        source_height = layout[-1][2] - SOURCE_MIN_TOP + SOURCE_HEIGHT / EMU_PER_INCH
        # With the notice below the metrics, both footer columns can start
        # directly below the table. Reserve the entire right column's height.
        for gap, right_height in ((SOURCE_TABLE_GAP, .78), (COMPACT_SOURCE_TABLE_GAP, 1.47)):
            footer_height = max(source_height, right_height)
            available = math.floor((SOURCE_BOTTOM - footer_height - gap) * EMU_PER_INCH)
            yield min(table_capacity, available - DETAIL_TABLE_FIXED_HEIGHT), width, gap


def detail_source_pages(topics, sources):
    if not topics:
        return []
    names = list(sources) or ['Источник не указан']
    table_capacity = round(DETAIL_TABLE_BOTTOM * EMU_PER_INCH) - DETAIL_TABLE_FIXED_HEIGHT
    # Keep the complete list whenever the footer leaves room for a quote row.
    minimum_final = topic_height({**topics[-1], 'presentation_quotes': []})
    options = [(budget, width, gap) for budget, width, gap in detail_footer_options(names, table_capacity)
               if budget >= minimum_final]
    plans = []
    reserved={phrase_key(q['text']) for topic in topics for q in detail_quote_excerpts(topic)}
    for candidate_options, overflow in ((options, False), ([(3_300_000, 4.01, SOURCE_TABLE_GAP)], True)):
        for limit in EXCERPT_LENGTHS:
            planned_topics = [];used=set()
            for topic in topics:
                quotes = detail_quote_excerpts(topic)
                compact = detail_quote_excerpts({**topic,'presentation_quotes':quotes},limit,reserved|used)
                used.update(phrase_key(q['text']) for q in compact)
                original=topic.get('presentation_quotes',topic.get('quotes',[])[:2])
                planned_topics.append({**topic, 'presentation_quotes': compact} if compact != original else topic)
            for budget, width, gap in candidate_options:
                if topic_height(planned_topics[-1]) <= budget:
                    pages = detail_pages(planned_topics, capacity=table_capacity, final_capacity=budget)
                    # Keep a pair of rows with the footer when one can be moved
                    # without leaving a singleton, shortening text or adding pages.
                    if (len(pages) >= 2 and len(pages[-1]) == 1 and len(pages[-2]) >= 3
                            and topic_height(pages[-2][-1]) + topic_height(pages[-1][0]) <= budget):
                        pages[-1].insert(0, pages[-2].pop())
                    plans.append((pages, width, gap))
        if plans:
            break
    # Use the fewest slides first, then prefer multiple rows on the footer
    # page. The stable tie break keeps longer excerpts and wider source labels.
    pages, width, gap = min(plans, key=lambda plan: (len(plan[0]), len(plan[0][-1]) == 1))

    top = source_top(pages[-1], gap)
    bottom = SOURCE_BOTTOM - SOURCE_ROW_STEP if overflow else SOURCE_BOTTOM
    layout, remaining = source_widget_layout(names, top, width, bottom)
    if remaining:
        note_y = layout[-1][2] + SOURCE_ROW_STEP if layout else top
        layout.append((f'Ещё {remaining} — в аудите', .76, note_y, width))
    return [(page, []) for page in pages[:-1]] + [(pages[-1], layout)]


def render_detail(root, topics, legend, sources, last, product_topics, number_offset=0, source_layout=(), signal_summary=None):
    from .template_render import A, P, R, N, shapes, position, content, replace_text, product_title, source_count_label, recurrence_code, ICON_DESCRIPTIONS, remove_bottom_border, set_overview_cell, timing_icons
    from .agents import valid_signal
    from .product_metrics import product_metrics, format_metric, parse_metric, product_signal_summary

    tree=shapes(root); first=product_topics[0]
    show_sources = bool(source_layout)
    standard_footer_top = source_top(topics)
    footer_top = source_layout[0][2] if show_sources else standard_footer_top
    heading_y = round((footer_top - .31) * EMU_PER_INCH)
    metrics_heading_y = None
    notice_offset = None
    markers = []
    header_flag = None
    frame=root.find('.//p:graphicFrame',N);table=frame.find('.//a:tbl',N)
    old=table.findall('a:tr',N); header=old[0]; prototype=old[1]
    for cell,lines in zip(header.findall('a:tc',N)[2:],(['Повторяемость'],['Контроль'],['Срок','митигации'])):
        set_overview_cell(cell,lines,10,152400)
        for props in cell.findall('.//a:rPr',N):props.set('b','1')
    for row in old[1:]: table.remove(row)
    heights=[topic_height(t) for t in topics]
    if not last and heights:
        # Only distribute slack after pagination. The footer page is fixed.
        spare = round(DETAIL_TABLE_BOTTOM * EMU_PER_INCH) - DETAIL_TABLE_FIXED_HEIGHT - sum(heights)
        padding = max(0, min(360000, spare // len(heights)))
        heights = [height + padding for height in heights]
    table_height=int(header.get('h'))+sum(heights)
    frame.find('p:xfrm/a:ext',N).set('cy',str(table_height))
    if not topics: tree.remove(frame)
    source_template=None;number_template=None
    values=[t.get('mau') for t in product_topics if valid_signal(t.get('mau'))]
    mau=values[0] if values and len(values)==len(product_topics) and len(set(values))==1 else None
    metrics=product_metrics(product_topics)
    visible_metrics = {name for name in ('opinion_score', 'csat') if metrics[name]['observed_values']}
    csat_shift = round(.303 * EMU_PER_INCH) if visible_metrics == {'csat'} else 0
    signal_summary=signal_summary or product_signal_summary(product_topics)
    signal_total=signal_summary['value']
    for child in list(tree):
        x,y=position(child); tag=child.tag
        if tag==f'{{{P}}}pic' and x is not None and x < 914400 and 1.25*914400 < y < 1.65*914400 and topics:
            header_flag = child
            continue
        if tag==f'{{{P}}}pic' and x is not None and (y<6*914400 or (not show_sources and x<914400)):
            tree.remove(child);continue
        if tag==f'{{{P}}}pic' and show_sources and x is not None and x<914400 and y>6*914400:
            off=child.find('.//a:xfrm/a:off',N)
            if off is not None: off.set('y',str(round((footer_top-.29)*914400)))
        if tag==f'{{{P}}}grpSp':
            if content(child).strip()!='+' or not last or not visible_metrics: tree.remove(child)
            continue
        if tag==f'{{{P}}}cxnSp':
            if not show_sources and x is not None and x<914400 and y>6*914400: tree.remove(child)
            elif show_sources and x is not None and x<914400 and y>6*914400:
                off=child.find('.//a:xfrm/a:off',N)
                if off is not None: off.set('y',str(round((footer_top-.06)*914400)))
            elif x is not None and x>8*914400 and y>3*914400: tree.remove(child)
            continue
        if tag!=f'{{{P}}}sp': continue
        txt=content(child).strip()
        # The score and delta boxes occupy fixed positions in slide 12.
        # The contents of those boxes in the template can change each month.
        geometry = child.find('p:spPr/a:prstGeom', N)
        is_triangle = geometry is not None and geometry.get('prst') == 'triangle'
        if not is_triangle and child.find('p:txBody', N) is not None and x is not None and 6.55 < y/914400 < 7.13 and 11.45 < x/914400 < 13:
            opinion = y/914400 < 6.80
            if last and ('opinion_score' if opinion else 'csat') in visible_metrics:
                signed = x/914400 >= 12.30
                field = ('opinion_delta' if signed else 'opinion_score') if opinion else ('csat_delta' if signed else 'csat')
                value = format_metric(metrics[field], signed=signed)
                replace_text(child, value)
                tr = child.find('.//a:xfrm', N)
                tr.find('a:off', N).set('x', str(round((12.31 if signed else 11.24)*914400)))
                if not opinion:
                    tr.find('a:off', N).set('y', str(y - csat_shift))
                tr.find('a:ext', N).set('cx', str(round((.62 if signed else .83)*914400)))
                if signed:
                    values = [parse_metric(n) for n in metrics[field]['observed_values']]
                    if values and (all(n > 0 for n in values) or all(n < 0 for n in values)):
                        markers.append((y if opinion else y - csat_shift, values[0] > 0))
                body = child.find('p:txBody/a:bodyPr', N)
                if body is not None:
                    body.set('wrap', 'none')
                for props in child.findall('.//a:rPr', N):
                    props.set('sz', str(max(650, min(1250 if not signed else 1050, 9200//max(1,len(value))))))
            else:
                tree.remove(child)
            continue
        if not txt:
            if x is not None and abs(x-.4*914400)<100000 and abs(y-1.2*914400)<100000:
                if not topics:
                    tree.remove(child)
                    continue
                transform=child.find('.//a:xfrm',N)
                ext=transform.find('a:ext',N) if transform is not None else None
                if ext is not None and int(ext.get('cy'))>914400:
                    off=transform.find('a:off',N); frame_transform=frame.find('p:xfrm',N)
                    frame_off=frame_transform.find('a:off',N);frame_ext=frame_transform.find('a:ext',N)
                    off.set('x',frame_off.get('x'));off.set('y',frame_off.get('y'))
                    ext.set('cx',frame_ext.get('cx'));ext.set('cy',str(table_height))
            elif x is not None and x>8*914400 and y>3*914400:
                if last and visible_metrics and abs(x-10.65*914400)<50000 and abs(y-4.92*914400)<50000:
                    if len(visible_metrics) == 1:
                        tr = child.find('p:spPr/a:xfrm', N)
                        ext = tr.find('a:ext', N)
                        shrink = round(.303 * EMU_PER_INCH)
                        ext.set('cx', str(int(ext.get('cx')) - shrink))
                        tr.find('a:off', N).attrib.update(x=str(x + shrink // 2), y=str(y - shrink // 2))
                else:
                    tree.remove(child)
        elif txt=='Рабочее место SberOS':
            title = textwrap.shorten(str(first['product']), width=145, placeholder='…')
            product_title(child, title)
            props = child.find('p:spPr', N)
            transform = props.find('a:xfrm', N)
            if transform is None:
                transform = ET.Element(f'{{{A}}}xfrm')
                props.insert(0, transform)
            transform.clear()
            ET.SubElement(transform, f'{{{A}}}off', {'x':'348231', 'y':'120000'})
            ET.SubElement(transform, f'{{{A}}}ext', {'cx':'10440000', 'cy':'450000'})
            body = child.find('p:txBody/a:bodyPr', N)
            body.attrib.update(wrap='square', horzOverflow='clip', vertOverflow='clip',
                               lIns='0', rIns='0', tIns='0', bIns='0')
            for fit in list(body):
                if fit.tag.endswith(('}spAutoFit', '}noAutofit', '}normAutofit')):
                    body.remove(fit)
            ET.SubElement(body, f'{{{A}}}normAutofit')
        elif 'источников' in txt.casefold():
            replace_text(child, source_count_label(len(sources)))
        elif 'MAU' in txt: replace_text(child, f'{int(mau):,} MAU'.replace(',', ' ') if mau is not None else 'MAU: —')
        elif 'сигнал' in txt.casefold():
            total_text = f'{int(signal_total):,}'.replace(',', ' ') if signal_total is not None else '—'
            replace_text(child, f'{total_text} сигналов')
            metadata=child.find('p:nvSpPr/p:cNvPr',N)
            if metadata is not None:
                metadata.set('descr','Сигналы по строкам детализации выбранного периода' if signal_summary['basis']=='detail_rows' else 'Сигналы из колонки «Количество сигналов по продукту»' if signal_summary['basis']=='priority_column' else 'Нет достоверного итога сигналов. Смотрите product_sources.signal_count в аудите.')

        elif txt=='SberUser':
            owner = str(first.get('owner') or '')
            from .template_render import owner_badge
            owner_badge(child,owner)
        elif txt=='1': number_template=copy.deepcopy(child);tree.remove(child)
        elif txt.startswith('Карточка ОС') or txt.startswith('чат «Почта для SberOS') or txt.startswith('чат «SberOS') or txt.startswith('Открытый диалог'):
            if source_template is None: source_template=copy.deepcopy(child)
            tree.remove(child)
        elif txt=='Источники:':
            if not show_sources: tree.remove(child)
            else:
                off=child.find('.//a:xfrm/a:off',N)
                if off is not None: off.set('y', str(heading_y))
        elif 'приложении к дайджесту' in txt:
            if not last: tree.remove(child);continue
            # Change only the static notice marker, before inserting any source
            # badges. A later font pass must never rewrite user-supplied values.
            for text in child.findall('.//a:t',N):
                if (text.text or '').startswith('✱ Детализацию'):text.text='*'+text.text[1:]
            notice_offset = child.find('p:spPr/a:xfrm/a:off', N)
            for props in child.findall('.//a:rPr',N):
                fills=props.findall('a:solidFill',N)
                index=list(props).index(fills[0]) if fills else 0
                for old_fill in fills: props.remove(old_fill)
                fill=ET.Element(f'{{{A}}}solidFill');ET.SubElement(fill,f'{{{A}}}srgbClr',{'val':'334A68'})
                props.insert(index,fill)
        elif txt in ('Дополнительно:', 'ПроМнение', 'CSAT'):
            if txt == 'Дополнительно:':
                if last and visible_metrics:
                    metrics_heading_y = y
                else:
                    tree.remove(child)
            elif not last or ('opinion_score' if txt == 'ПроМнение' else 'csat') not in visible_metrics:
                tree.remove(child)
            elif txt == 'CSAT' and csat_shift:
                child.find('p:spPr/a:xfrm/a:off', N).set('y', str(y - csat_shift))
        else: tree.remove(child)

    # Move the metric card, labels and values by the same amount.
    footer_shift = metrics_heading_y - heading_y if metrics_heading_y is not None else 0
    if footer_shift:
        for shape in tree:
            x, y = position(shape)
            if x is None or x < 8.90*914400 or y < 4.70*914400:
                continue
            transform = shape.find('p:spPr/a:xfrm/a:off', N)
            if transform is None:
                transform = shape.find('p:grpSpPr/a:xfrm/a:off', N)
            if transform is not None:
                transform.set('y', str(int(transform.get('y')) - footer_shift))
    if notice_offset is not None:
        notice_gap = NOTICE_BELOW_HEADING if footer_top < standard_footer_top else -.80
        notice_offset.set('y', str(heading_y + round(notice_gap * EMU_PER_INCH)))
    def fit_badge(shape, points, padding):
        body = shape.find('p:txBody/a:bodyPr', N)
        extent = shape.find('p:spPr/a:xfrm/a:ext', N)
        if body is None or extent is None:
            return
        body.attrib.update(wrap='none', horzOverflow='clip', vertOverflow='clip',
                           anchor='ctr', lIns=str(padding), rIns=str(padding),
                           tIns='0', bIns='0')
        for node in list(body):
            if node.tag.rsplit('}', 1)[-1] in ('spAutoFit', 'normAutofit', 'noAutofit'):
                body.remove(node)
        ET.SubElement(body, f'{{{A}}}normAutofit')
        width = max(1, int(extent.get('cx')) - 2*padding) / 914400
        estimate = badge_text_width(content(shape), points)
        size = int(100 * points * min(1.0, width / estimate)) if estimate else points * 100
        for props in shape.findall('.//a:rPr', N):
            props.set('sz', str(size))
        for paragraph in shape.findall('.//a:pPr', N):
            paragraph.set('algn', 'ctr')
            paragraph.set('fontAlgn','ctr')
            paragraph.set('marL', '0')
            paragraph.set('marR', '0')
            paragraph.set('indent', '0')
            for node in list(paragraph):
                if node.tag.endswith(('}lnSpc', '}spcBef', '}spcAft')):
                    paragraph.remove(node)
            for index,(key,value) in enumerate((('lnSpc','100000'),('spcBef','0'),('spcAft','0'))):
                node=ET.Element(f'{{{A}}}{key}')
                ET.SubElement(node,f'{{{A}}}{"spcPct" if key=="lnSpc" else "spcPts"}',{'val':value})
                paragraph.insert(index,node)

    for badge in tree.findall('p:sp', N):
        x, y = position(badge)
        if x is None or not (8*914400 < x and .60*914400 < y < 914400):
            continue
        fit_badge(badge, 12, 36000)
        props = badge.find('p:spPr', N)
        line = props.find('a:ln', N)
        if line is None:
            line = ET.Element(f'{{{A}}}ln')
            after_fill = next((i for i, node in enumerate(props)
                               if node.tag.endswith(('}effectLst', '}effectDag', '}scene3d', '}sp3d', '}extLst'))), len(props))
            props.insert(after_fill, line)
        for dash in list(line):
            if dash.tag.endswith(('}prstDash', '}custDash')):
                line.remove(dash)
        # An explicit solid pattern overrides the outline inherited from the template.
        before_joint = next((i for i, node in enumerate(line)
                             if node.tag.endswith(('}round', '}bevel', '}miter', '}headEnd', '}tailEnd', '}extLst'))), len(line))
        line.insert(before_joint, ET.Element(f'{{{A}}}prstDash', {'val': 'solid'}))
    if header_flag is not None:
        # Leave the flag above the table so Office does not cover it with the header fill.
        tree.remove(header_flag)
        tree.append(header_flag)

    def unique_id(element):
        cnv=element.find('.//p:cNvPr',N)
        if cnv is not None: cnv.set('id',str(1+max((int(e.get('id','0')) for e in root.findall('.//p:cNvPr',N)),default=0)))
    for y, positive in markers:
        marker = ET.Element(f'{{{P}}}sp')
        nonvisual = ET.SubElement(marker, f'{{{P}}}nvSpPr')
        ET.SubElement(nonvisual, f'{{{P}}}cNvPr', {'name': 'Рост' if positive else 'Снижение'})
        ET.SubElement(nonvisual, f'{{{P}}}cNvSpPr')
        ET.SubElement(nonvisual, f'{{{P}}}nvPr')
        props = ET.SubElement(marker, f'{{{P}}}spPr')
        transform = ET.SubElement(props, f'{{{A}}}xfrm', {'rot': '0' if positive else '10800000'})
        ET.SubElement(transform, f'{{{A}}}off', {'x': str(round(12.13*914400)), 'y': str(y+41000-footer_shift)})
        ET.SubElement(transform, f'{{{A}}}ext', {'cx': '108000', 'cy': '108000'})
        geom = ET.SubElement(props, f'{{{A}}}prstGeom', {'prst': 'triangle'})
        ET.SubElement(geom, f'{{{A}}}avLst')
        fill = ET.SubElement(props, f'{{{A}}}solidFill')
        ET.SubElement(fill, f'{{{A}}}srgbClr', {'val': '28A745' if positive else 'E74755'})
        line = ET.SubElement(props, f'{{{A}}}ln')
        ET.SubElement(line, f'{{{A}}}noFill')
        unique_id(marker)
        tree.append(marker)

    if show_sources and source_template is not None:
        for name, x, y, width in source_layout:
            shape=copy.deepcopy(source_template);unique_id(shape)
            replace_text(shape, source_badge_text(name, width))
            shape.find('.//p:cNvPr', N).set('descr', name)
            tr=shape.find('.//a:xfrm',N);off=tr.find('a:off',N);ext=tr.find('a:ext',N)
            off.set('x',str(round(x*914400)));off.set('y',str(round(y*914400)))
            ext.set('cx',str(round(width*914400)));ext.set('cy',str(SOURCE_HEIGHT))
            fit_badge(shape, 11, SOURCE_PADDING)
            for rp in shape.findall('.//a:rPr',N):
                rp.set('b','0')
                latin=rp.find('a:latin',N)
                if latin is None: latin=ET.SubElement(rp,f'{{{A}}}latin')
                latin.set('typeface','SB Sans Display Light')
            tree.append(shape)

    def icon(name,x,y,scale=1):
        if not name: return
        if name not in legend: raise ValueError('В шаблоне не найден значок: '+name)
        pic=copy.deepcopy(legend[name]);unique_id(pic)
        pic.find('.//p:cNvPr',N).set('descr',ICON_DESCRIPTIONS[name])
        blip=pic.find('.//a:blip',N);blip.set(f'{{{R}}}embed','rIdDetailIcon'+blip.get(f'{{{R}}}embed'))
        xfrm=pic.find('.//a:xfrm',N);off=xfrm.find('a:off',N);ext=xfrm.find('a:ext',N)
        if scale!=1: ext.set('cx',str(int(int(ext.get('cx'))*scale)));ext.set('cy',str(int(int(ext.get('cy'))*scale)))
        off.set('x',str(int(x-int(ext.get('cx'))/2)));off.set('y',str(int(y-int(ext.get('cy'))/2)));tree.append(pic)

    for index,(topic,height) in enumerate(zip(topics,heights)):
        row=copy.deepcopy(prototype);row.set('h',str(height));cells=row.findall('a:tc',N)
        for cell in cells:
            replace_text(cell,'')
            props=cell.find('a:tcPr',N)
            if props is None: props=ET.SubElement(cell,f'{{{A}}}tcPr')
            set_solid_fill(props,'FFFFFF')
            if index==len(topics)-1: remove_bottom_border(cell)
        replace_text(cells[1],topic_title(topic))
        title_properties=cells[1].findall('.//a:rPr',N)
        for rp in title_properties:
            rp.set('sz','1200');rp.set('b','1')
            latin=rp.find('a:latin',N)
            if latin is None: latin=ET.SubElement(rp,f'{{{A}}}latin')
            latin.set('typeface','SB Sans Display Semibold')
        status=topic.get('status_record',{})
        if status.get('promnenie'):
            cells[1].find('a:tcPr', N).set('marL', '220000')
        set_overview_cell(cells[4], detail_status_lines(topic), 8, 150000)
        inset=63500+240000*len(timing_icons(status)) if detail_status_lines(topic) else 63500
        cells[4].find('a:tcPr', N).attrib.update(marL=str(inset), marR='63500')
        body=cells[1].find('a:txBody',N)
        for text in topic_quotes(topic):
            para=copy.deepcopy(body.find('a:p',N));holder=ET.Element(f'{{{A}}}tc');tmp=ET.SubElement(holder,f'{{{A}}}txBody');tmp.append(para)
            replace_text(holder,text)
            for rp in para.findall('.//a:rPr',N):
                rp.set('b','0');rp.set('sz','1100')
                latin=rp.find('a:latin',N)
                if latin is None: latin=ET.SubElement(rp,f'{{{A}}}latin')
                latin.set('typeface','SB Sans Display Light')
            body.append(para)
        table.append(row)
        row_y=1100369+int(header.get('h'))+sum(heights[:index])+height/2
        if number_template is not None:
            number=copy.deepcopy(number_template);unique_id(number);replace_text(number,str(topic.get('_detail_number', number_offset+index+1)))
            xfrm=number.find('.//a:xfrm',N);off=xfrm.find('a:off',N);ext=xfrm.find('a:ext',N)
            off.set('y',str(int(row_y-int(ext.get('cy'))/2)));tree.append(number)
        base=348231+569958+7160404;col=1259368
        icon(recurrence_code(topic),base+col/2,row_y)
        controls=list(status.get('controls',[]))
        for i,name in enumerate(controls): icon(name,base+col+col*(i+1)/(len(controls)+1),row_y,.65 if len(controls)>3 else 1)
        indicators=timing_icons(status)
        for i,name in enumerate(indicators):
            center=base+2*col+63500+120000+240000*i if detail_status_lines(topic) else base+2*col+col*(i+1)/(len(indicators)+1)
            icon(name,center,row_y)
        if status.get('promnenie'): icon('promnenie',348231+569958+100000,row_y,.72)
    return root
