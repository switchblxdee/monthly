import copy
import os
from zipfile import ZipFile

import pytest
from openpyxl import Workbook

from golos_mas.agents import QuoteLimitAgent
from golos_mas.excerpts import customer_messages, presentation_phrase
from golos_mas.product_metrics import product_signal_summary
from golos_mas.statuses import excel_status


def test_phrase_is_whole_from_one_user_and_does_not_prefer_resolved_incident():
    text=('185 - 14:00:07 - 151245702: Пользователь 1: Коллеги, привет! '
          'image.png Сервис не запускается: ошибка RESOURCE_STATUS_ERROR. '
          '757749737: Работы завершены, сервис успешно работает. '
          'Пользователь 3: Спасибо за информацию!')
    phrase=presentation_phrase(text,'Не запускается сервис RESOURCE_STATUS_ERROR')
    assert phrase['text']=='Сервис не запускается: ошибка RESOURCE_STATUS_ERROR.'
    assert phrase['source_participant']=='Пользователь 1'
    left,right=phrase['source_phrase_span']
    assert phrase['source_message_text'][left:right]==phrase['text']
    assert 'image.png' not in phrase['source_message_text']
    assert len(customer_messages(text))==3


def test_duplicate_phrases_use_another_source_and_keep_original_threads():
    first={'sheet':'SW','row':2,'source':'Чат А','text':'Пользователь 1: Не работает вход в сервис.'}
    duplicate={**first,'row':3,'source':'Чат Б'}
    other={**first,'row':4,'text':'Пользователь 2: Сервис выдаёт ошибку авторизации.'}
    topic={'sheet':'P','row':2,'topic':'Сбой входа','zone':'высокое внимание',
           'quotes':[first,duplicate,other],'quote_candidates':[first,duplicate,other]}
    original=copy.deepcopy(topic)
    selected=QuoteLimitAgent()({'topics':[topic]})['topics'][0]
    assert [q['row'] for q in selected['presentation_quotes']]==[2,4]
    assert len({q['text'] for q in selected['presentation_quotes']})==2
    assert selected['presentation_quote_rejections'][0]['reason']=='duplicate_message'
    assert selected['presentation_quote_originals']==[first,other]
    assert topic==original


def test_complete_medium_length_phrase_is_kept_without_cutting():
    phrase='Сервис не открывается '+('после обновления '*11).strip()+'.'
    assert 180<len(phrase)<=240
    quote={'sheet':'SW','row':2,'source':'Чат','text':phrase}
    topic={'sheet':'P','row':2,'topic':'Сервис не открывается','zone':'высокое внимание','quotes':[quote]}
    selected=QuoteLimitAgent()({'topics':[topic]})['topics'][0]
    assert selected['presentation_quotes'][0]['text']==phrase


def test_identical_comments_do_not_repeat_across_topics_of_the_same_product():
    first={'sheet':'SW','row':2,'source':'Чат','text':'Сервис не открывается после обновления.'}
    other={'sheet':'SW','row':4,'source':'Чат','text':'Сервер не отвечает при запуске.'}
    common={'product':'P','owner':'O','sheet':'P','zone':'высокое внимание'}
    topics=[dict(common,row=2,topic='Ошибка запуска',quotes=[first]),
            dict(common,row=3,topic='Сбой приложения',quotes=[{**first,'row':3},other])]
    result=QuoteLimitAgent()({'topics':topics})['topics']
    assert [q['row'] for topic in result for q in topic['presentation_quotes']]==[2,4]
    assert result[1]['presentation_omitted_quote_references']==[{'sheet':'SW','row':3}]


def test_after_close_value_becomes_an_icon_instead_of_deadline_text():
    warnings=[]
    status=excel_status({'sheet':'P','row':2,'mitigation_term':'Повтор после закрытия'},{},warnings)
    assert status=={'after_close':True} and warnings==[]


def signal_topics():
    shared={'sheet':'SW','row':2,'product':'P','signal':3,'source':'Чат А'}
    topics=[{'sheet':'приоритет ноябрь','row':2,'product':'P','owner':'O','matches':[shared]},
            {'sheet':'приоритет ноябрь','row':3,'product':'P','owner':'O','matches':[shared]}]
    return topics,[shared,{'sheet':'SW','row':3,'product':'P','signal':7,'source':'Чат Б'}]


def test_product_total_uses_all_unique_detail_rows_when_explicit_total_is_missing():
    topics,signals=signal_topics()
    total=product_signal_summary(topics,signals)
    assert total['value']==10 and total['basis']=='detail_rows'
    assert [(r['sheet'],r['row'],r['value']) for r in total['references']]==[('SW',2,3),('SW',3,7)]
    topics[0]['product_signal_count']=1234
    assert product_signal_summary(topics,signals)['value']==1234
    topics[1]['product_signal_count']=4321
    assert product_signal_summary(topics,signals)['value'] is None
    assert product_signal_summary(topics,signals)['basis']=='conflict'


def test_incomplete_or_ambiguous_details_are_not_presented_as_a_product_total():
    topics,signals=signal_topics();signals[1]['signal']=None
    total=product_signal_summary(topics,signals)
    assert total['value'] is None and total['basis']=='incomplete_detail_rows'
    assert total['invalid_references'][0]['row']==3
    signals[1]['signal']=7
    assert product_signal_summary(topics,signals,False)['basis']=='ambiguous_owner'


@pytest.mark.skipif(not os.environ.get('GOLOS_TEST_TEMPLATE'),reason='Set GOLOS_TEST_TEMPLATE')
@pytest.mark.parametrize('ux',[False,True])
def test_overviews_keep_ten_point_font_native_wrap_and_grow_three_line_rows(ux):
    from golos_mas.template_render import N,overview_rows,table_slide,xml,overview_row_layout,overview_column_widths
    with ZipFile(os.environ['GOLOS_TEST_TEMPLATE']) as template:
        source=template.read('ppt/slides/slide6.xml')
    root=xml(source);widths=overview_column_widths(root.find('.//a:tbl',N),ux)
    long='Не удаётся открыть приложение после обновления и выполнить запрос к серверу. '
    # Choose exactly three lines at the available column width, retaining one native paragraph.
    candidates=[long*i for i in range(1,8)]
    value=next(text for text in candidates if overview_row_layout({'product':'P','topic':text,'zone':'UX' if ux else 'высокое внимание'},widths,True,ux)[1]==504000)
    rows=overview_rows([{'product':'P','topic':'Ошибка входа','zone':'UX' if ux else 'высокое внимание'},
                        {'product':'P','topic':value,'zone':'UX' if ux else 'высокое внимание'}])
    page=table_slide(root,'O',rows,1,1,ux)
    body=page.findall('.//a:tbl/a:tr',N)[1:]
    assert [int(row.get('h')) for row in body]==[396000,504000]
    for row in body:
        cell=row.findall('a:tc',N)[1]
        assert cell.findall('.//a:br',N)==[]
        assert {rp.get('sz') for rp in cell.findall('.//a:rPr',N)}=={'1000'}
        assert {font.get('typeface') for font in cell.findall('.//a:rPr/a:latin',N)}=={'SB Sans Display Light'}
        assert cell.find('.//a:lnSpc/a:spcPts',N).get('val')=='1200'


@pytest.mark.skipif(not os.environ.get('GOLOS_TEST_TEMPLATE'),reason='Set GOLOS_TEST_TEMPLATE')
def test_icon_only_mitigation_is_centered_in_its_own_column():
    from golos_mas.template_render import N,overview_rows,table_slide,xml
    with ZipFile(os.environ['GOLOS_TEST_TEMPLATE']) as template:
        root=xml(template.read('ppt/slides/slide6.xml'))
    rows=overview_rows([{'product':'P','topic':'Ошибка входа','zone':'высокое внимание',
                         'status_record':{'after_close':True}}])
    page=table_slide(root,'O',rows,1,1)
    frame=page.find('.//p:graphicFrame',N);widths=[int(x.get('w')) for x in frame.findall('.//a:gridCol',N)]
    expected=int(frame.find('p:xfrm/a:off',N).get('x'))+sum(widths[:-1])+widths[-1]/2
    icon=next(pic for pic in page.findall('.//p:pic',N) if pic.find('p:nvPicPr/p:cNvPr',N).get('descr')=='Повтор после закрытия')
    tr=icon.find('p:spPr/a:xfrm',N)
    actual=int(tr.find('a:off',N).get('x'))+int(tr.find('a:ext',N).get('cx'))/2
    assert abs(actual-expected)<=1


def test_contents_use_uniform_font_and_fit_unequal_card_sizes():
    from golos_mas.contents_layout import paginate_cards,place_cards,CARD_WIDTH
    cards=[(f'Группа {i}',[(f'Продукт {j} с длинным названием системы',None) for j in range(count)])
           for i,count in enumerate((10,9,3,7,1,1,11,0))]
    pages=paginate_cards(cards)
    assert sum(len(products) for page in pages for _,products in page)==42
    for page in pages:
        places=place_cards(page)
        assert len(places)==len(page)
        assert next(i for i,x,y,_ in places if x==.35 and y==.98)==0
        for _,x,y,h in places:
            assert x+CARD_WIDTH<=13.32 and y+h<=6.48+1e-8
        for i,(_,x,y,h) in enumerate(places):
            for _,other_x,other_y,other_h in places[i+1:]:
                assert x+CARD_WIDTH<=other_x or other_x+CARD_WIDTH<=x or y+h<=other_y or other_y+other_h<=y
