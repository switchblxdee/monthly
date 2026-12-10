import os
from zipfile import ZipFile
from xml.etree import ElementTree as ET

import pytest
from openpyxl import Workbook

from golos_mas.agents import ExcelAgent, customer_quote
from golos_mas.graph import create_graph
from golos_mas.product_metrics import product_metrics, format_metric
from golos_mas.template_render import recurrence_code, order_topics_by_product
from golos_mas.source_inventory import product_source_rows


@pytest.mark.parametrize('duration,comment,expected',[
    (1,None,'new'),(1,'возобновилось','resumed'),(1,'возобновилась','resumed'),
    (1,'другая заметка',None),(2,'возобновилась','two'),(3,None,'long'),
    (4,None,'long'),(5,None,'long'),(None,'возобновилось',None),(0,None,None)])
def test_excel_duration_controls_icon(duration,comment,expected):
    assert recurrence_code({'duration':duration,'comment':comment,'status_record':{'recurrence':'new'}})==expected


def test_metrics_repeated_values_signed_delta_and_conflict():
    topics=[{'sheet':'P','row':2,'csat':4.46,'csat_delta':-0.03,'opinion_score':'4,3','opinion_delta':1},
            {'sheet':'P','row':3,'csat':'4,46','csat_delta':-0.03,'opinion_score':4.3,'opinion_delta':1}]
    values=product_metrics(topics)
    assert format_metric(values['csat'])=='4,46'
    assert format_metric(values['csat_delta'],True)=='-0,03'
    assert format_metric(values['opinion_delta'],True)=='+1'
    assert len(values['csat']['references'])==2
    topics[1]['csat']=3.5
    assert product_metrics(topics)['csat']['conflict'] and format_metric(product_metrics(topics)['csat'])=='3,5…4,46'


def test_month_inferred_from_priority_tabs_and_detail_dates(tmp_path):
    w=Workbook();current=w.active;current.title='приоритет ноябрь';current.append(['продукт','тема']);current.append(['P','T'])
    old=w.create_sheet('приоритет октябрь');old.append(['продукт','тема']);old.append(['P','T'])
    d=w.create_sheet('SW');d.append(['дата','источник','продукт','тема']);d.append(['01.11.2026','Чат','P','T']);d.append(['01.10.2026','Чат','P','T'])
    path=tmp_path/'book.xlsx';w.save(path)
    result=ExcelAgent()({'workbook':str(path)})
    assert result['current_sheet']=='приоритет ноябрь' and result['previous_sheet']=='приоритет октябрь'
    assert result['report_month']=='2026-11' and result['period']=='ноябрь 2026'
    assert len(result['signals'])==1 and result['date_filter']['other_month_rows']==1
    result = ExcelAgent()({'workbook': str(path), 'current_sheet': 'приоритет ноябрь',
                           'period': 'Мой заголовок', 'infer_period': True})
    assert result['period'] == 'Мой заголовок' and result['report_month'] == '2026-11'
    assert result['date_filter']['other_month_rows'] == 1
    with pytest.raises(ValueError, match='не соответствует --report-month'):
        ExcelAgent()({'workbook': str(path), 'current_sheet': 'приоритет ноябрь',
                      'report_month': '2026-10', 'auto_previous': False})


def test_without_dates_or_year_month_is_not_guessed(tmp_path):
    w=Workbook();w.active.title='приоритет ноябрь';w.active.append(['продукт','тема']);w.active.append(['P','T'])
    path=tmp_path/'book.xlsx';w.save(path)
    with pytest.raises(ValueError,match='укажите --report-month'):
        ExcelAgent()({'workbook':str(path)})


@pytest.mark.parametrize('old_sheet,new_sheet,old_date,new_date,new_month', [
    ('приоритет октябрь', 'приоритет ноябрь', '31.10.2026', '01.11.2026', '2026-11'),
    ('приоритет декабрь', 'приоритет январь', '31.12.2026', '01.01.2027', '2027-01'),
])
def test_missing_new_month_detail_does_not_select_previous_month(
    tmp_path, old_sheet, new_sheet, old_date, new_date, new_month,
):
    book = Workbook()
    book.active.title = new_sheet
    book.create_sheet(old_sheet)
    for sheet in book:
        sheet.append(['продукт', 'тема'])
        sheet.append(['Продукт', 'Тема'])
    detail = book.create_sheet('SW')
    detail.append(['дата', 'продукт', 'тема'])
    detail.append([old_date, 'Продукт', 'Тема'])
    detail.append([new_date, None, 'Неполная строка'])
    path = tmp_path / 'book.xlsx'
    book.save(path)

    with pytest.raises(ValueError, match='за следующий месяц без года'):
        ExcelAgent()({'workbook': str(path)})

    explicit = ExcelAgent()({'workbook': str(path), 'report_month': new_month})
    assert explicit['current_sheet'] == new_sheet
    assert explicit['date_filter']['kept_rows'] == 0
    detail.append([new_date, 'Продукт', 'Тема'])
    book.save(path)
    inferred = ExcelAgent()({'workbook': str(path)})
    assert inferred['report_month'] == new_month
    assert inferred['date_filter']['kept_rows'] == 1


def test_customer_words_are_not_rewritten_and_image_metadata_is_removed():
    assert customer_quote('185 - 14:00:07 - 151245702 - 151245702: Пользователь 1 Коллеги, не работает!')=='Коллеги, не работает!'
    assert customer_quote('510 - 11:06:45 - 708139329 - [АНАЛИЗ ИЗОБРАЖЕНИЯ: image.png] - ОС: Windows')==''


def test_product_order_uses_signal_sum_then_high_count():
    rows=[{'product':'B','count':5,'zone':'потенциальный риск'}, {'product':'A','count':5,'zone':'высокое внимание'},
          {'product':'C','count':6,'zone':'потенциальный риск'}]
    assert [x['product'] for x in order_topics_by_product(rows)]==['C','A','B']


def test_product_sources_include_other_topics_without_assigning_their_quotes():
    topics=[{'product':'P','matches':[{'sheet':'SW','row':2,'source':'Чат A'}]}]
    signals=[{'sheet':'SW','row':2,'product':'P','source':'Чат A'},
             {'sheet':'SW','row':3,'product':' P ','source':'Чат B'},
             {'sheet':'SW','row':4,'product':'Другое','source':'Чат C'}]
    refs=product_source_rows(topics,signals)
    assert [(x['source'],x['basis']) for x in refs]==[('Чат A','topic_match'),('Чат B','product')]
    assert len(product_source_rows(topics,signals,False))==1


@pytest.mark.skipif(not os.environ.get('GOLOS_TEST_TEMPLATE'),reason='Set GOLOS_TEST_TEMPLATE')
def test_new_columns_and_recurrence_are_shown_in_generated_deck(tmp_path):
    w=Workbook();p=w.active;p.title='приоритет ноябрь'
    p.append(['владелец','продукт','тема','кол-во сигналов','общий балл','длительность','Комментарий','CSAT','дельта CSAT','ПроМнение','дельта ПроМнения'])
    p.append(['Команда','P','Ошибка A',12,9,1,'возобновилось','4,46','−0,03','4,3','+1'])
    p.append(['Команда','P','Ошибка B',10,10,3,None,'=4.46',None,'—',None])
    d=w.create_sheet('SW');d.append(['дата','источник','продукт','тема','Маскированный текст из источника','лайки','сигнал'])
    d.append(['01.11.2026','Чат A','P','Ошибка A','185 - 14:00:07 - 151245702 - Пользователь 1 Клиент не может войти',0,1])
    d.append(['02.11.2026','Чат B','P','Ошибка B','Вторая ошибка',0,1])
    book=tmp_path/'book.xlsx';w.save(book);out=tmp_path/'out.pptx'
    result=create_graph().invoke({'workbook':str(book),'template':os.environ['GOLOS_TEST_TEMPLATE'],'output':str(out)})
    assert result['report_month']=='2026-11'
    assert [recurrence_code(t) for t in result['topics']]==['resumed','long']
    from golos_mas.cli import audit_payload
    audit = audit_payload(result, None)
    assert audit['topics'][0]['recurrence_icon'] == {
        'code': 'resumed', 'input_cells': {'duration': 'F2', 'comment': 'G2'}}
    metrics = audit['product_metrics'][0]['metrics']
    assert metrics['csat']['references'] == [{'sheet': p.title, 'row': 2, 'cell': 'H2'}]
    assert metrics['csat']['invalid_references'] == [{'sheet': p.title, 'row': 3, 'cell': 'H3'}]
    assert [metrics[field]['references'][0]['cell']
            for field in ('csat_delta', 'opinion_score', 'opinion_delta')] == ['I2', 'J2', 'K2']
    with ZipFile(out) as deck:
        data=' '.join(deck.read(n).decode() for n in deck.namelist() if n.startswith('ppt/slides/slide') and n.endswith('.xml'))
        detail = next(ET.fromstring(deck.read(n)) for n in deck.namelist()
                      if n.startswith('ppt/slides/slide') and n.endswith('.xml')
                      and 'Клиент не может войти'.encode() in deck.read(n))
        exact_text = [(node.text or '').strip() for node in detail.iter() if node.tag.endswith('}t')]
        assert all(x in exact_text for x in ('CSAT', 'ПроМнение', '4,46', '-0,03', '4,3', '+1'))
        assert exact_text.count('+1') == exact_text.count('-0,03') == 1
        ns = {'a':'http://schemas.openxmlformats.org/drawingml/2006/main',
              'p':'http://schemas.openxmlformats.org/presentationml/2006/main'}
        labels = {}
        for shape in detail.findall('.//p:spTree/p:sp', ns):
            geom = shape.find('p:spPr/a:prstGeom', ns)
            transform = shape.find('p:spPr/a:xfrm', ns)
            if geom is not None and geom.get('prst') == 'triangle':
                dims = transform.find('a:ext', ns)
                assert dims.attrib == {'cx': '108000', 'cy': '108000'}
                color = shape.find('p:spPr/a:solidFill/a:srgbClr', ns)
                labels[transform.get('rot')] = color.get('val')
        assert labels == {'0': '28A745', '10800000': 'E74755'}
        header_flags = [pic for pic in detail.findall('.//p:spTree/p:pic', ns)
                        if (off := pic.find('p:spPr/a:xfrm/a:off', ns)) is not None
                        and int(off.get('x')) < 914400 and 1143000 < int(off.get('y')) < 1508760]
        assert len(header_flags) == 1
        assert '151245702' not in data and '14:00:07' not in data
        assert 'Возобновилось обсуждение' in data and 'Повторяется 3 месяца или более' in data

def test_historical_duplicate_does_not_block_latest_month_and_ambiguous_year_does(tmp_path):
    w = Workbook()
    w.active.title = 'Приоритет ноября'
    for name in ('Приоритет сентября', 'Приоритет сентябрь', 'Приоритет октября'):
        w.create_sheet(name)
    for sheet in w:
        sheet.append(['продукт', 'тема'])
        sheet.append(['P', 'T'])
    detail = w.create_sheet('SW')
    detail.append(['дата', 'продукт', 'тема'])
    for value in ('01.09.2026', '01.11.2026'):
        detail.append([value, 'P', 'T'])
    path = tmp_path / 'book.xlsx'
    w.save(path)
    assert ExcelAgent()({'workbook': str(path)})['report_month'] == '2026-11'
    detail.append(['01.11.2025', 'P', 'T'])
    w.save(path)
    with pytest.raises(ValueError, match='за несколько лет'):
        ExcelAgent()({'workbook': str(path)})


def test_uncomputed_comment_is_not_assumed_empty():
    assert recurrence_code({'duration': 1, 'comment': None, 'uncached_formulas': ['comment']}) is None


def test_quote_keeps_times_and_reference_numbers_inside_customer_words():
    assert customer_quote('185 - 14:00:07 - 151245702: Пользователь 1 С 10:30 ошибка, обращение 123456789.') == 'С 10:30 ошибка, обращение 123456789.'


def test_detail_pages_fill_earlier_table_when_page_count_is_equal():
    from golos_mas.detail_widgets import detail_pages

    title = 'Длинная тема с подробным описанием работы и симптомов ' * 2
    quote = {'text': 'Цитата с описанием ситуации ' * 4}
    topics = [{'topic': f'{i}. {title}', 'presentation_quotes': [quote, quote]} for i in range(4)]
    assert detail_pages(topics, capacity=5_000_000, final_capacity=3_300_000) == [topics[:3], topics[3:]]


def test_long_source_list_stays_with_last_topic_table():
    from golos_mas.detail_widgets import detail_source_pages, SOURCE_HEIGHT, EMU_PER_INCH

    sources = [f'Источник {i} с длинным названием для проверки вёрстки' for i in range(14)]
    topics = [{'topic': f'Проблема {i}'} for i in range(7)]
    pages = detail_source_pages(topics, sources)
    assert len(pages) > 1
    assert all(page for page, _ in pages)
    assert [topic for page, _ in pages for topic in page] == topics
    assert not any(widgets for _, widgets in pages[:-1])
    assert [name for name, *_ in pages[-1][1]] == sources
    for _, x, y, width in pages[-1][1]:
        assert x + width <= 8.87 + 1e-6
        assert y + SOURCE_HEIGHT / EMU_PER_INCH <= 7.42


def test_five_topics_and_fourteen_sources_use_two_detail_slides():
    from golos_mas.detail_widgets import detail_source_pages, SOURCE_HEIGHT, EMU_PER_INCH

    title = 'Длинная тема с подробным описанием работы и симптомов ' * 2
    quote = {'text': ('После обновления пользователи заметили ошибки и повторили проверку. ' * 3)[:180]}
    other={'text':'Не удаётся запустить приложение после обновления. '*3}
    topics = [{'topic': f'Тема {i+1}. {title}', 'presentation_quotes': [quote, other]} for i in range(5)]
    sources = [f'Канал {i+1} поддержки команды разработчиков продукта' for i in range(14)]

    first, last = detail_source_pages(topics, sources)
    assert [row['topic'] for row in first[0]+last[0]] == [row['topic'] for row in topics]
    assert first[1]==[] and len(first[0])>=2
    assert [name for name, *_ in last[1]] == sources
    assert last[1][-1][2] + SOURCE_HEIGHT / EMU_PER_INCH <= 7.42


def test_source_list_beyond_slide_capacity_links_to_audit_without_extra_page():
    from golos_mas.detail_widgets import detail_source_pages

    sources = [f'Источник {i} с длинным названием для проверки вёрстки' for i in range(100)]
    topics = [{'topic': 'Проблема'}]
    pages = detail_source_pages(topics, sources)
    assert len(pages) == 1 and pages[0][0] == topics
    labels = [name for name, *_ in pages[0][1]]
    assert labels[:-1] == sources[:len(labels)-1]
    assert labels[-1] == f'Ещё {len(sources) - len(labels) + 1} — в аудите'


def test_long_excerpts_fit_together_and_keep_original_sources():
    from golos_mas.detail_widgets import detail_source_pages, detail_quote_excerpts

    title = 'Длинная тема с подробным описанием работы и симптомов'
    text = 'Приложение не отвечает при запуске. После обновления не удаётся подключиться к серверу. '+ ' '.join(f'фрагмент{i}' for i in range(500))
    topics = [{'topic': f'{title} {i}', 'presentation_quotes': [
        {'text': text, 'sheet': 'SW', 'row': 2*i+2},
        {'text': text+' другой контекст', 'sheet': 'SW', 'row': 2*i+3},
    ]} for i in range(3)]
    [(rows, footer)] = detail_source_pages(topics, ['Канал команды'])
    assert len(rows) == 3 and footer[0][0] == 'Канал команды'
    for row in rows:
        excerpts = detail_quote_excerpts(row)
        assert len(excerpts) == 2
        assert all(len(q['text']) <= 180 and q['text'] in text for q in excerpts)
        assert len({q['text'] for q in excerpts})==2
    assert [q['row'] for row in rows for q in detail_quote_excerpts(row)] == list(range(2, 8))
    assert all(q['text'].startswith(text) for topic in topics for q in topic['presentation_quotes'])


@pytest.mark.skipif(not os.environ.get('GOLOS_TEST_TEMPLATE'), reason='Set GOLOS_TEST_TEMPLATE')
def test_updated_excel_columns_and_detail_design(tmp_path):
    from golos_mas.cli import audit_payload
    from golos_mas.template_render import N, content

    book = Workbook()
    priority = book.active
    priority.title = 'приоритет ноябрь 2026'
    priority.append(['владелец', 'продукт', 'тема', 'MAU', 'общий балл', 'длительность',
                     'Количество сигналов по продукту', 'Уровень критичности темы',
                     'Наличие темы в ПроМнении', 'Контроль', 'Срок митигации', 'CSAT', 'Дельта CSAT'])
    priority.append(['Команда', 'Продукт А', 'Проблема на входе', 8300, 10, 3, 2662,
                     'Высокий', 1, 'АйболИТ+ и Мониторинг обещаний', 'Релиз 3.7.0', 2.8, .9999999999999998])
    priority.append(['Команда', 'Продукт А', 'Медленный запуск', 8300, 9, 2, 2662,
                     'Высокий', 0, 'Бэклог команды', '1Q 2027', None, None])
    priority.append(['Команда', 'Продукт А', 'Низкий риск', 8300, 5, 1, 2662,
                     'Средний', None, None, 'Текущие ограничения', None, None])
    details = book.create_sheet('SW')
    details.append(['дата', 'источник', 'продукт', 'тема', 'маскированный текст из источника', 'сигнал'])
    quote = 'После обновления не могу войти в приложение. '+' '.join(f'фрагмент{i}' for i in range(500))
    for theme, source, text in [('Проблема на входе', 'Чат важной темы', quote),
                                ('Медленный запуск', 'Чат важной темы', 'Долго загружается приложение'),
                                ('Низкий риск', 'Чат риска', 'Короткое обращение'),
                                ('Вне дайджеста', 'Чат вне дайджеста', 'Дополнительная запись')]:
        details.append(['01.11.2026', source, 'Продукт А', theme, text, 1])
    workbook = tmp_path / 'input.xls'
    book.save(workbook)  # R7 may use an .xls suffix for XLSX content.
    deck = tmp_path / 'report.pptx'
    state = create_graph().invoke({'workbook': str(workbook), 'template': os.environ['GOLOS_TEST_TEMPLATE'],
                                   'output': str(deck)})
    audit = audit_payload(state, None)
    assert audit['topics'][0]['criticality'] == 'Высокий'
    displayed, = [q['text'] for q in audit['rendered_quotes'] if q['source_reference']['row'] == 2]
    assert displayed=='После обновления не могу войти в приложение.'
    assert audit['topics'][0]['quotes'][0]['text'] == quote
    assert set(audit['product_sources'][0]['product_signal_values']) == {2662}
    assert {ref['source'] for ref in audit['product_sources'][0]['high_attention_references']} == {'Чат важной темы'}
    with ZipFile(deck) as pptx:
        pages = [ET.fromstring(pptx.read(f'ppt/slides/slide{i}.xml')) for i in range(1, state['slide_count'] + 1)]
    overview = next(page for page in pages if 'Темы, требующие внимания (' in content(page))
    legend_icons = {pic.find('p:nvPicPr/p:cNvPr', N).get('descr') for pic in overview.findall('.//p:pic', N)}
    assert {'АйболИТ+', 'Мониторинг обещаний', 'Бэклог команды', 'Релиз',
            'Текущие ограничения', 'Упоминание в ПроМнении'} <= legend_icons
    text = content(overview)
    assert '3.7.0' in text and '1Q 2027' in text
    detail_pages = [page for page in pages if 'Темы с высоким приоритетом' in content(page)]
    assert all({'8 300 MAU', '3 источника', '2 662 сигналов'} <= {t.text for t in page.findall('.//a:t', N)}
               for page in detail_pages)
    footer = content(detail_pages[-1])
    assert all(label in footer for label in ('Чат важной темы', 'CSAT', '2,8', '+1'))
    assert all(label not in footer for label in ('Чат риска', 'Чат вне дайджеста', 'ПроМнение'))
