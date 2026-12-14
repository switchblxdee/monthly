"""Cross-check source counts, periods and the geometry of generated slides."""
import os
from zipfile import ZipFile

import pytest
from openpyxl import Workbook

from golos_mas.agents import EvidenceAgent, ExcelAgent, QuoteSelectionAgent
from golos_mas.source_inventory import SourceInventory, unique_sources
from golos_mas.statuses import excel_status
from golos_mas.template_render import N, overview_rows, recurrence_code, table_slide, xml


@pytest.mark.parametrize('current,previous,target,ok', [
    ('приоритет ноябрь', 'приоритет сентябрь', '2026-11', False),
    ('приоритет ноябрь', 'приоритет сентябрь', None, False),
    ('приоритет ноябрь', 'приоритет октября', '2026-11', True),
    ('приоритет январь 2027', 'приоритет декабрь 2026', None, True),
    ('приоритет январь', 'приоритет декабрь 2027', '2027-01', False),
    ('приоритет январь', 'архив', '2027-01', True),
])
def test_explicit_previous_tab(tmp_path, current, previous, target, ok):
    path = tmp_path / 'monthly.xlsx'
    book = Workbook()
    book.active.title = current
    book.create_sheet(previous)
    for sheet in book:
        sheet.append(['продукт', 'тема'])
        sheet.append(['Продукт', 'Тема'])
    book.save(path)
    state = dict(workbook=str(path), report_month=target, current_sheet=current, previous_sheet=previous)
    if ok:
        assert ExcelAgent()(state)['previous_sheet'] == previous
    else:
        with pytest.raises(ValueError, match='предыдущему месяцу'):
            ExcelAgent()(state)


def test_same_sources_stay_traceable_and_only_high_priority_uses_model():
    rows = [dict(sheet='SW', row=index, source=source, text='Не работает поиск.')
            for index, source in enumerate([' Чат   поддержки', 'чат поддержки ', 'Канал Б', ''], 2)]
    inventory = SourceInventory()({'signals': rows})['source_inventory']['detail_sheets'][0]
    assert inventory['sources'] == {'Чат поддержки': 2, 'Канал Б': 1}
    assert inventory['missing_source_rows'] == 1
    assert inventory['source_count'] == 2 and inventory['rows_in_period'] == 4
    topics = [dict(zone=zone, topic='Ошибка поиска', matches=rows)
              for zone in ('UX', 'наблюдение', 'потенциальный риск', 'высокое внимание')]
    result = EvidenceAgent()({'topics': topics})['topics']
    assert [t['quote_model_max_calls_unlimited'] for t in result] == [0, 0, 0, 1]
    assert all(t['sources'] == unique_sources(rows) == ['Чат поддержки', 'Канал Б'] for t in result)
    assert rows[0]['source'] == ' Чат   поддержки'
    calls = []

    class Model:
        def invoke(self, messages):
            calls.append(messages)
            raise AssertionError('Для сводных таблиц цитаты модели не нужны')

    QuoteSelectionAgent(Model(), True)({'topics': result[:-1]})
    assert not calls


def test_controls_and_nonblank_comment():
    row = dict(sheet='P', row=2, control='АйболИТ+ И Мониторинг обещаний', duration=1, comment=0)
    warnings = []
    assert excel_status(row, {}, warnings)['controls'] == ['aibolit', 'promise_monitor']
    assert not warnings
    assert recurrence_code(row) is None


@pytest.mark.skipif(not os.environ.get('GOLOS_TEST_TEMPLATE'), reason='Set GOLOS_TEST_TEMPLATE')
@pytest.mark.parametrize('ux', [False, True])
def test_opinion_icon_fits_before_topic_even_with_shifted_frame(ux):
    with ZipFile(os.environ['GOLOS_TEST_TEMPLATE']) as template:
        root = xml(template.read('ppt/slides/slide6.xml'))
    frame = root.find('.//p:graphicFrame', N)
    offset = frame.find('p:xfrm/a:off', N)
    offset.set('x', str(int(offset.get('x')) + 170000))
    rows = overview_rows([dict(product='Сервис', topic='Поиск работает медленно',
                               zone='UX' if ux else 'высокое внимание',
                               status_record={'promnenie': True})])
    page = table_slide(root, 'Владелец', rows, 1, 1, ux)
    cell = page.findall('.//a:tbl/a:tr', N)[1].findall('a:tc', N)[1]
    left = int(offset.get('x')) + int(frame.find('.//a:tblGrid/a:gridCol', N).get('w'))
    text_start = left + int(cell.find('a:tcPr', N).get('marL'))
    icon, = [pic for pic in page.findall('.//p:pic', N)
             if pic.find('p:nvPicPr/p:cNvPr', N).get('descr') == 'Упоминание в ПроМнении']
    x = int(icon.find('.//a:xfrm/a:off', N).get('x'))
    width = int(icon.find('.//a:xfrm/a:ext', N).get('cx'))
    assert left < x < x + width < text_start


def scenario(path):
    """Fictitious data only. Reproduce the two pagination cases and the new Excel columns."""
    book = Workbook()
    current = book.active
    current.title = 'приоритет ноябрь'
    sheet = book.create_sheet('SW')
    previous = book.create_sheet('приоритет октябрь')
    current.append(['владелец', 'продукт', 'тема', 'MAU', 'кол-во сигналов', 'сигналы',
                    'длительность', 'влияние', 'общий балл', 'Комментарий', 'CSAT', 'дельта CSAT',
                    'ПроМнение', 'дельта ПроМнения', 'Количество сигналов по продукту',
                    'Наличие темы в ПроМнение', 'Контроль', 'Срок митигации'])
    sheet.append(['дата', 'источник', 'продукт', 'тема', 'Маскированный текст из источника', 'лайки', 'сигнал'])
    previous.append(['владелец', 'продукт', 'тема', 'кол-во сигналов'])
    sources = ['Чат поддержки', 'Открытый диалог разработчиков', 'Клуб автоматизации',
               'Обсуждение новых версий', 'Поддержка плагинов для среды разработки',
               'Первая линия', 'Сообщество Python', 'Вопросы по установке', 'Техническая поддержка',
               'Предложения по улучшению', 'Обратная связь от команд', 'Чат наставников',
               'Встреча пользователей', 'Сообщество разработчиков и тестировщиков']
    topics = [
        ('Модель отвечает медленно в часы пик', 'В середине дня ответ приходится ждать несколько минут.',
         'После обеда генерация кода прерывается по таймауту.'),
        ('Ошибка запуска консольного клиента после обновления', 'После обновления команда запуска не найдена.',
         'При старте из терминала открывается графический клиент.'),
        ('Не удаётся установить новую версию клиента через каталог приложений',
         'Каталог устанавливает старую версию клиента.', 'После установки в каталоге не появился исполняемый файл.'),
        ('Настройки разрешений сбрасываются после перезапуска клиента',
         'При каждом запуске снова появляется запрос разрешения.', 'Клиент игнорирует сохранённые настройки.'),
        ('Запрос на доступ к инструментам разработки остаётся без ответа',
         'Заявка на доступ остаётся в очереди вторую неделю.', 'После согласования запроса приложение всё ещё недоступно.'),
        ('Неудобно переключать проекты в меню', 'Не могу найти проект в новом меню.', 'Поиск в меню не работает.'),
        ('Сервер недоступен при первом подключении', 'При подключении появляется ошибка сети.',
         'После запуска сервер не отвечает до перезагрузки.'),
        ('Интеграция с трекером задач не подключается после смены настроек окружения',
         'Трекер не видит сохранённые настройки подключения.', 'После настройки окружения соединение обрывается.'),
    ]
    for i, (topic, phrase, second) in enumerate(topics):
        product = 'GigaCode' if i < 6 else 'MCP для GigaCode'
        count = [400, 350, 300, 240, 200, 22, 152, 105][i]
        duration = [4, 3, 2, 1, 1, 2, 2, 3][i]
        current.append(['SberWorks', product, topic, 30000 if i < 6 else 1000, count, 1 if i == 5 else 4,
                        duration, 4, 'UX' if i == 5 else 8 + duration, 'возобновилось' if i == 4 else None,
                        *([4.46, -0.03, 4.3, 1, 1512] if i < 6 else [None, None, None, None, 257]),
                        int(i in (0, 5)), 'АйболИТ+ И Мониторинг обещаний' if i == 0 else 'Бэклог команды',
                        ['Релиз 3.7.0', '1Q 2027', 'На анализе', 'Текущие ограничения',
                         'Повтор после закрытия', 'Выполнено', 'На анализе', '1Q 2027'][i]])
        previous.append(['SberWorks', product, topic, [380, 330, 286, 204, 180, 20, 150, 103][i]])
        names = sources[i*3:i*3+3] if i < 5 else (['чат   ПОДДЕРЖКИ'] if i == 5 else sources[(i-6)*4:(i-5)*4])
        for j, name in enumerate(names):
            n = count // len(names) + int(j < count % len(names))
            message = 'Пользователь 1: Добрый день! image.png ' + (phrase if j == 0 else second)
            message += ' Пользователь 2: Спасибо за информацию!'
            sheet.append(['12.11.2026', name, product, topic, message, n-1, n])
    sheet.append(['31.10.2026', 'Старый источник', 'GigaCode', topics[0][0], 'В прошлом месяце.', 5000, 5001])
    book.save(path)


@pytest.mark.skipif(not os.environ.get('GOLOS_TEST_TEMPLATE'), reason='Set GOLOS_TEST_TEMPLATE')
def test_single_detail_tab_source_badges_and_summary(tmp_path):
    from golos_mas.cli import audit_payload
    from golos_mas.graph import create_graph
    from golos_mas.template_render import content

    path = tmp_path / 'monthly.xlsx'
    output = tmp_path / 'example.pptx'
    scenario(path)
    state = create_graph().invoke(dict(workbook=str(path), template=os.environ['GOLOS_TEST_TEMPLATE'],
                                       output=str(output), infer_period=True))
    audit = audit_payload(state, None)
    assert state['report_month'] == '2026-11' and state['previous_sheet'] == 'приоритет октябрь'
    assert state['detail_sheets'] == ['SW']
    summary = audit['monthly_summary']
    assert (summary['current_total'], summary['previous_total']) == (1769, 1653)
    assert len(audit['rendered_quotes']) == 14
    assert len({q['text'] for q in audit['rendered_quotes']}) == 14
    for q in audit['rendered_quotes']:
        assert 'Пользователь' not in q['text'] and 'image.png' not in q['text']
        assert q['text'] in q['source_message_text'] and q['text'].endswith('.')
    with ZipFile(output) as package:
        slides = [xml(package.read(f'ppt/slides/slide{i}.xml')) for i in range(1, state['slide_count']+1)]
    assert '+7%' in content(slides[1])
    for product, count, total, expected_pages in [('GigaCode', 14, '1 512', 2), ('MCP для GigaCode', 8, '257', 1)]:
        entry, = [e for e in audit['product_sources'] if e['product'] == product]
        assert entry['source_count'] == len(entry['high_attention_sources']) == count
        pages = [s for s in slides if product in [t.text for t in s.findall('.//a:t', N)]
                 and 'Темы с высоким приоритетом' in content(s)]
        assert len(pages) == expected_pages
        assert sum('Источники' in content(s) for s in pages) == 1
        assert 'Источники' in content(pages[-1])
        for page in pages:
            assert f'{count} источников' in content(page) and total + ' сигналов' in content(page)
            assert 'Старый источник' not in content(page)
        if product == 'GigaCode':
            assert [sum(t.text == 'Повторяемость' for t in s.findall('.//a:t', N)) for s in pages] == [1, 1]
            assert [sum(q['slide'] == i for q in audit['rendered_quotes']) for i in [slides.index(p)+1 for p in pages]] == [6, 4]
            assert all(v in content(pages[-1]) for v in ['4,46', '-0,03', '4,3', '+1'])
        else:
            assert 'Дополнительно' not in content(pages[-1])


def test_unresolved_rows_cannot_turn_into_a_partial_product_total(tmp_path):
    from golos_mas.product_metrics import report_product_signals

    path = tmp_path / 'monthly.xlsx'
    book = Workbook()
    book.active.title = 'приоритет ноябрь'
    book.active.append(['продукт', 'тема'])
    sheet = book.create_sheet('SW')
    sheet.append(['дата', 'источник', 'продукт', 'тема', 'сигнал'])
    for product in ('A', 'B', 'C'):
        book.active.append([product, 'Поиск'])
        sheet.append(['05.11.2026', 'Канал', product, 'Поиск', 10])
    sheet.append(['05.11.2026', 'Канал', 'A', None, 4])
    sheet.append([None, 'Канал', 'B', 'Поиск', 6])
    sheet.append(['05.10.2026', 'Канал', 'C', None, 3])
    book.save(path)
    state = ExcelAgent()({'workbook':str(path), 'report_month':'2026-11'})
    a, b, c = [report_product_signals(state, [t], True) for t in state['topics']]
    assert a['value'] is None and a['invalid_references'][0]['row'] == 5
    assert b['value'] is None and b['invalid_references'][0]['row'] == 6
    assert c['value'] == 10
    explicit = {**state['topics'][0], 'product_signal_count': 14}
    assert report_product_signals(state, [explicit], True)['value'] == 14


def test_partial_scope_warns_about_previous_owners(tmp_path):
    from golos_mas.monthly_summary import MonthlySummaryAgent

    path = tmp_path / 'monthly.xlsx'
    scenario(path)
    state = ExcelAgent()({'workbook': str(path)})
    state['previous_topics'].append(dict(owner='SberUser', product='Браузер', topic='Поиск',
                                         count=30, sheet='приоритет октябрь', row=10))
    result = MonthlySummaryAgent()(state)
    facts = result['monthly_summary']
    assert facts['previous_total'] == 1683
    assert facts['previous_owners_outside_current_detail'] == ['sberuser']
    assert any('Проверьте сопоставимость' in warning for warning in result['warnings'])


@pytest.mark.parametrize('host,requested,expected', [
    ('win32', None, 'windows'), ('linux', None, 'linux'), ('darwin', 'native', 'macos'),
    ('linux', 'windows', 'windows'), ('win32', 'macos', 'macos'),
])
def test_graph_and_cli_resolve_target_os_the_same_way(host, requested, expected, monkeypatch):
    import sys
    from golos_mas.portable import WindowsFontPreflight, resolve_target_platform

    monkeypatch.setattr(sys, 'platform', host)
    assert resolve_target_platform(requested) == expected
    profile = WindowsFontPreflight()({'target_platform': requested, 'font_catalog': object()})
    assert profile == {'target_platform': expected, 'windows_ready': expected == 'windows'}
