import copy
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest

from golos_mas.detail_widgets import detail_quote_excerpts, detail_source_pages
from golos_mas.product_metrics import product_metrics
from golos_mas.quality import QualityAgent
from golos_mas.render import NS, build_pages, detail_text_pages
from golos_mas.template_render import A, P
from golos_mas.excerpts import MAX_PHRASE_LENGTH


def quote_topics(text, title='Проблема запуска'):
    return [dict(owner='Команда', product='Продукт', topic=f'{title} {i}',
                 zone='высокое внимание', recurrence='новая', count=2,
                 quotes=[dict(text=text, sheet='SW', row=2*i+2),
                         dict(text=text, sheet='SW', row=2*i+3)]) for i in range(3)]


def test_plain_layout_does_not_make_continuation_slides_from_original_comments():
    topics=quote_topics('Подробное обращение без конца. '*500)
    original=copy.deepcopy(topics)
    pages=build_pages({'period':'Ноябрь', 'topics':topics})
    roots=[ET.fromstring(f'<root {NS}>{page}</root>') for page in pages]
    details=[root for root in roots if next(root.itertext())=='Продукт']
    assert len(details)==1
    lines=list(details[0].itertext())
    assert sum(line.startswith('Тема:') for line in lines)==3
    excerpts=[line for line in lines if line.startswith('«')]
    assert len(excerpts)==3 and all(len(line)<=182 for line in excerpts)
    assert topics==original


def test_plain_layout_keeps_quotes_with_their_topics_and_footer_with_last_topic():
    topics=quote_topics('Сервис не открывается после обновления. '+'Дополнительная информация. '*500, 'Очень длинная тема '*14)
    for topic in topics:
        topic['quotes'][1]['text']='Не могу подключиться к серверу. '+'Другой контекст. '*500
    sources=[f'Канал {i} с длинным названием для проверки' for i in range(100)]
    pages=detail_text_pages(topics, sources, product_metrics(topics))
    assert sum(line.startswith('Тема:') for page in pages for line in page)==3
    assert sum(line.startswith('«') for page in pages for line in page)==6
    for page in pages:
        assert len(page)<=20 and page[0].startswith('Тема:')
        assert any(line.startswith('«') for line in page)
        for i,line in enumerate(page):
            if line.startswith('Тема:'):
                next_topic=next((j for j in range(i+1,len(page)) if page[j].startswith('Тема:')),len(page))
                assert sum(line.startswith('«') for line in page[i:next_topic])==2
    assert 'Полный список источников — в аудите.' in pages[-1]


def test_long_error_logs_are_not_cut_or_continued_on_an_extra_detail_slide():
    topics=quote_topics('GigaCode '+'ошибка_конфигурации_длинный_идентификатор_'*500)
    topics[0]['status_record']={'promnenie':True}
    [(rows,footer)]=detail_source_pages(topics,[f'Канал {i}' for i in range(6)])
    assert len(rows)==3 and footer
    excerpts=[quote for topic in rows for quote in detail_quote_excerpts(topic)]
    assert excerpts==[]
    assert all(len(topic['quotes'][0]['text'])>1000 for topic in topics)


@pytest.mark.parametrize('text',[
    'Подробный комментарий с несколькими предложениями. '*500,
    ' '.join(f'фрагмент{i}' for i in range(1000)),
    'https://example.invalid/'+'long-path-'*2000,
    'Щ'*15000,
],ids=['sentences','unpunctuated','url','wide-token'])
@pytest.mark.parametrize('source_count',[1,14,40,100])
def test_template_never_repeats_a_topic_to_continue_a_long_quote(text,source_count):
    topics=quote_topics(text)
    original=copy.deepcopy(topics)
    pages=detail_source_pages(topics,[f'Канал поддержки номер {i}' for i in range(source_count)])
    rows=[row for page,_ in pages for row in page]
    assert [row['topic'] for row in rows]==[topic['topic'] for topic in topics]
    excerpts=[quote for row in rows for quote in detail_quote_excerpts(row)]
    assert [quote['row'] for quote in excerpts]==([2,4,6] if text.startswith('Подробный') else [])
    assert all(len(quote['text'])<=180 for quote in excerpts)
    assert all(page for page,_ in pages)
    assert len(pages)<=2
    assert topics==original


@pytest.mark.parametrize('failure',['length','split','mismatch'])
def test_quality_rejects_long_split_or_mismatched_quotes(tmp_path,failure):
    text='Сбой запуска'
    recorded=text+' другой текст' if failure=='mismatch' else 'Щ'*(MAX_PHRASE_LENGTH+1) if failure=='length' else text
    quote=dict(text=recorded, slide=1, topic_reference=dict(sheet='P',row=2))
    quotes=[quote]
    if failure=='split':
        quotes.append({**quote,'slide':2})
    path=tmp_path/'bad.pptx'
    with ZipFile(path,'w') as archive:
        archive.writestr('ppt/presentation.xml',f'<p:presentation xmlns:p="{P}"><p:sldIdLst><p:sldId id="1"/><p:sldId id="2"/></p:sldIdLst></p:presentation>')
        for slide in (1,2):
            archive.writestr(f'ppt/slides/slide{slide}.xml',f'<p:sld xmlns:p="{P}" xmlns:a="{A}"><a:p><a:r><a:t>«{text}»</a:t></a:r></a:p></p:sld>')
    expected={'length':'слишком длинная цитата','split':'разделены между слайдами','mismatch':'не совпадает'}
    with pytest.raises(ValueError,match=expected[failure]):
        QualityAgent()({'output':str(path),'slide_count':2,'topics':[], 'rendered_quotes':quotes})
