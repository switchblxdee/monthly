"""Bind the editable, two-panel Summary introduced in the 4445 template."""
import copy
from importlib.resources import files
import re
import textwrap
import xml.etree.ElementTree as ET

from .agents import valid_signal
from .detail_widgets import paragraph_lines
from .template_render import A, CT, N, PR, R, content, replace_summary_paragraphs, replace_text, serial, shapes, xml


def install_summary_layout(parts):
    slide_part = 'ppt/slides/slide2.xml'
    if has_trends_panel(xml(parts[slide_part])):
        return

    assets = files('golos_mas').joinpath('assets')
    parts[slide_part] = assets.joinpath('summary-slide.xml').read_bytes()
    arrow = 'ppt/media/golos-summary-arrow.svg'
    parts[arrow] = assets.joinpath('summary-arrow.svg').read_bytes()
    raster = 'ppt/media/golos-summary-arrow.png'
    parts[raster] = assets.joinpath('summary-arrow.png').read_bytes()
    root=xml(parts[slide_part])
    for blip in root.findall('.//a:blip',N):
        if blip.get(f'{{{R}}}embed')=='rIdSummaryArrow':blip.set(f'{{{R}}}embed','rIdSummaryArrowRaster')
    parts[slide_part]=serial(root)

    rels_part = 'ppt/slides/_rels/slide2.xml.rels'
    rels = xml(parts[rels_part])
    for relation in list(rels):
        if not relation.get('Type', '').endswith('/slideLayout'):
            rels.remove(relation)
    ET.SubElement(rels, f'{{{PR}}}Relationship', {'Id': 'rIdSummaryArrow', 'Type': R + '/image',
                  'Target': '../media/golos-summary-arrow.svg'})
    ET.SubElement(rels, f'{{{PR}}}Relationship', {'Id': 'rIdSummaryArrowRaster', 'Type': R + '/image',
                  'Target': '../media/golos-summary-arrow.png'})
    ET.SubElement(rels, f'{{{PR}}}Relationship', {'Id': 'rIdSummaryMApp', 'Type': R + '/hyperlink',
                  'Target': 'https://mapp.sberbank.ru/sberf1/page/40327', 'TargetMode': 'External'})
    parts[rels_part] = serial(rels)

    types = xml(parts['[Content_Types].xml'])
    ET.SubElement(types, f'{{{CT}}}Override', {'PartName': '/' + arrow, 'ContentType': 'image/svg+xml'})
    ET.SubElement(types, f'{{{CT}}}Override', {'PartName': '/' + raster, 'ContentType': 'image/png'})
    parts['[Content_Types].xml'] = serial(types)


def has_trends_panel(root):
    return any(content(shape).strip() == 'Тренды:' for shape in shapes(root).findall('p:sp', N))


def format_overview(shape):
    paragraphs = shape.findall('p:txBody/a:p', N)
    for index, paragraph in enumerate(paragraphs):
        run = paragraph.find('a:r', N)
        value = content(paragraph)
        bold = []
        accent = []
        line_break = None
        if index == 0 and 'SberF1 проанализировал' in value:
            accents = r'(?<!\d)\d+(?: \d{3})*(?= (?:источник(?:а|ов)?|продуктам|сигнал(?:а|ов)?)\b)'
            accent = [m.span() for m in re.finditer(accents, value)]
            bold.append((0, len(value)))
            sentence = re.search(r' (?:Зафиксировано |По учтённым строкам |Число сигналов )', value)
            line_break = sentence.start() if sentence else None
        elif value.startswith('Драйверы '):
            split = value.find(' — ')
            if split >= 0:
                bold.append((0, split))
            bold.extend(m.span() for m in re.finditer(r'[+−]\d+%', value))

        cuts = {0, len(value)}
        if line_break is not None:
            cuts.add(line_break)
        for start, end in bold + accent:
            cuts.update((start, end))
        points = sorted(cuts)
        index_in_paragraph = list(paragraph).index(run)
        paragraph.remove(run)
        for start, end in zip(points, points[1:]):
            piece = copy.deepcopy(run)
            text = value[start:end]
            if start == line_break:
                paragraph.insert(index_in_paragraph, ET.Element(f'{{{A}}}br'))
                index_in_paragraph += 1
                text = text.lstrip()
            piece.find('a:t', N).text = text
            props = piece.find('a:rPr', N)
            props.set('b', '1' if any(left <= start < right for left, right in bold) else '0')
            if any(left <= start < right for left, right in accent):
                for fill in props.findall('a:solidFill', N):
                    props.remove(fill)
                fill = ET.Element(f'{{{A}}}solidFill')
                ET.SubElement(fill, f'{{{A}}}srgbClr', {'val': '825CFF'})
                props.insert(int(len(props) > 0 and props[0].tag == f'{{{A}}}ln'), fill)
            paragraph.insert(index_in_paragraph, piece)
            index_in_paragraph += 1


def short_text(value, width):
    return textwrap.shorten(str(value), width=width, placeholder='…')


def fit_cell_text(value, width, height):
    available_inches = max(.4, width / 914400 - .25)
    max_lines = max(1, int((height / 12700 - 14) / (11 * 1.35)))
    text = value.rstrip('…')
    fitted = value
    while text and paragraph_lines(fitted, 11, available_inches) > max_lines:
        word_boundary = text.rfind(' ')
        text = text[:word_boundary] if word_boundary > 0 else text[:-1]
        fitted = text.rstrip() + '…'
    return fitted


def topic_cell(cell, topic, width, height):
    product = short_text(topic['product'], 88)
    issue = short_text(topic['topic'], min(170, 205 - len(product)))
    prefix = product + ': '
    fitted = fit_cell_text(prefix + issue, width, height)
    replace_text(cell, fitted[:len(prefix)])
    paragraph = cell.find('a:txBody/a:p', N)
    first = paragraph.find('a:r', N)
    first.find('a:rPr', N).set('b', '1')
    if fitted[len(prefix):]:
        issue_run = copy.deepcopy(first)
        issue_run.find('a:t', N).text = fitted[len(prefix):]
        issue_run.find('a:rPr', N).set('b', '0')
        paragraph.insert(list(paragraph).index(first) + 1, issue_run)


def status_text(topic):
    record = topic.get('status_record', {})
    for explicit in (record.get('summary_text'), topic.get('summary_status')):
        if isinstance(explicit, str) and explicit.strip():
            return short_text(explicit, 90)
    labels = {'done': 'Выполнено', 'analysis': 'На анализе',
              'release': 'Релиз', 'limitations': 'Текущие ограничения'}
    parts = (labels.get(record.get('mitigation')), record.get('version'), record.get('deadline'))
    return short_text(' '.join(p for p in parts if p), 90) or 'нет данных'


def score_text(topic):
    score = int(topic['score'])
    value = topic.get('count')
    if not valid_signal(value):
        return f'(балл {score}/12,', 'сигналов: нет данных)'
    value = int(value)
    ending = value % 10 if not 11 <= value % 100 <= 14 else 0
    word = {1: 'сигнал', 2: 'сигнала', 3: 'сигнала', 4: 'сигнала'}.get(ending, 'сигналов')
    amount = f'{value:,}'.replace(',', ' ')
    return f'(балл {score}/12,', f'{amount} {word})'


def table_with_zone_badges(root, topics):
    tree = shapes(root)
    frame = next(shape for shape in tree.findall('p:graphicFrame', N)
                 if shape.find('.//a:tbl', N) is not None)
    rows = frame.findall('.//a:tbl/a:tr', N)
    column_widths = [int(col.get('w')) for col in frame.findall('.//a:tblGrid/a:gridCol', N)]
    badges = sorted((sp for sp in tree.findall('p:sp', N) if content(sp).strip() == 'высокое внимание'),
                    key=lambda sp: int(sp.find('p:spPr/a:xfrm/a:off', N).get('y')))
    offset = frame.find('p:xfrm/a:off', N)
    extent = frame.find('p:xfrm/a:ext', N)
    y = int(offset.get('y')) + int(rows[0].get('h'))
    height = (int(extent.get('cy')) - int(rows[0].get('h'))) // (len(rows) - 1)
    for i, row in enumerate(rows[1:]):
        row.set('h', str(height))
        name, zone, status = row.findall('a:tc', N)
        if i >= len(topics):
            for cell in (name, zone, status):
                replace_text(cell, '')
            if i < len(badges):
                tree.remove(badges[i])
            y += height
            continue
        topic = topics[i]
        topic_cell(name, topic, column_widths[0], height)
        zone_body = zone.find('a:txBody', N)
        paragraphs = zone_body.findall('a:p', N)
        first_styled = next((i for i, p in enumerate(paragraphs) if p.find('a:r', N) is not None), 0)
        for unstyled in paragraphs[:first_styled]:
            zone_body.remove(unstyled)
        score_line, signals_line = score_text(topic)
        replace_text(zone, score_line)
        # An explicit DrawingML line break keeps the number and its unit together.
        paragraph = zone_body.find('a:p', N)
        score_run = paragraph.find('a:r', N)
        count_run = copy.deepcopy(score_run)
        count_run.find('a:t', N).text = signals_line
        pos = list(paragraph).index(score_run) + 1
        paragraph.insert(pos, ET.Element(f'{{{A}}}br'))
        paragraph.insert(pos + 1, count_run)
        zone.find('a:tcPr', N).set('marT', '300000')
        replace_text(status, fit_cell_text(status_text(topic), column_widths[2], height))
        for cell in (name, zone, status):
            for prop in cell.findall('.//a:rPr', N):
                prop.set('sz', '1100')
        if i < len(badges):
            badge_offset = badges[i].find('p:spPr/a:xfrm/a:off', N)
            badge_offset.set('y', str(y + 130000))
        y += height


def apply(root, overview, facts, topics):
    format_overview(overview)
    trends = [item['text'] for item in facts.get('trends', [])]
    body = next(sp for sp in shapes(root).findall('p:sp', N)
                if content(sp).casefold().startswith(('текст трендов', 'зависимость от импортозамещения')))
    replace_summary_paragraphs(body, trends or ['Недостаточно данных для оценки трендов.'], 1100)
    table_with_zone_badges(root, topics[:3])
    return root
