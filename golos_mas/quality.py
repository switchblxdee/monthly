"""Checks that do not require sending local data to a model."""
from pathlib import Path
import posixpath
from zipfile import ZipFile, BadZipFile
import xml.etree.ElementTree as ET
from .template_render import P, A, R, rel_path, part_from_target, forbidden_embedded_parts, product_key
from .excerpts import MAX_PHRASE_LENGTH, phrase_key
from .ooxml import drawingml_errors

class QualityAgent:
    def __call__(self,state):
        try:
            return self._inspect(state)
        except BaseException:
            if state.get('staging_target'): Path(state['output']).unlink(missing_ok=True)
            raise

    def _inspect(self,state):
        warnings=list(state.get('warnings',[])); path=Path(state['output'])
        try:
            with ZipFile(path) as deck:
                if deck.testzip(): raise ValueError('PPTX содержит повреждённый файл')
                names=set(deck.namelist())
                if forbidden_embedded_parts(names): raise ValueError('PPTX содержит запрещённые встроенные части')
                for rel_file in (n for n in names if n.endswith('.rels')):
                    if rel_file=='_rels/.rels': owner=''
                    else:
                        parent,filename=posixpath.split(rel_file)
                        if not parent.endswith('/_rels'): continue
                        owner=posixpath.join(parent[:-6],filename[:-5])
                    relationships=list(ET.fromstring(deck.read(rel_file)))
                    ids=[r.get('Id') for r in relationships]
                    if len(ids)!=len(set(ids)): raise ValueError(f'{rel_file}: повтор идентификатора связи')
                    for relation in relationships:
                        if relation.get('TargetMode')=='External': continue
                        target=part_from_target(owner,relation.get('Target',''))
                        if target not in names: raise ValueError(f'{rel_file}: отсутствует связанная часть {target}')
                pres=ET.fromstring(deck.read('ppt/presentation.xml'))
                actual=len(pres.findall(f'.//{{{P}}}sldId'))
                if actual != state['slide_count']: raise ValueError(f'Ожидалось {state["slide_count"]} слайдов, найдено {actual}')
                quote_texts={}
                for i in range(1,actual+1):
                    slide=f'ppt/slides/slide{i}.xml'
                    if slide not in names: raise ValueError(f'Не найден {slide}')
                    root=ET.fromstring(deck.read(slide)); rel=rel_path(slide)
                    if errors:=drawingml_errors(root):
                        raise ValueError(f'{slide}: {errors[0]}')
                    quote_texts[i]={node.text for node in root.iter(f'{{{A}}}t')}
                    for para in root.iter(f'{{{A}}}p'):
                        children=list(para)
                        ends=[i for i,child in enumerate(children) if child.tag==f'{{{A}}}endParaRPr']
                        if ends and (len(ends)>1 or ends[0]!=len(children)-1):
                            raise ValueError(f'{slide}: некорректный порядок элементов абзаца')
                    valid={x.get('Id') for x in ET.fromstring(deck.read(rel))} if rel in names else set()
                    referenced={v for el in root.iter() for k,v in el.attrib.items() if k.startswith('{'+R+'}')}
                    if referenced-valid: raise ValueError(f'{slide}: отсутствуют связи {sorted(referenced-valid)}')
                topic_slides={};topic_phrases={};product_phrases={}
                topic_products={(topic['sheet'],topic['row']):(product_key(topic.get('owner')),product_key(topic.get('product'))) for topic in state.get('topics',[])}
                approved = {
                    (t['sheet'],t['row']): {(p['sheet'],p['row'],p['text']) for p in t['selected_phrases']}
                    for t in state.get('topics',[]) if 'selected_phrases' in t
                }
                for quote in state.get('rendered_quotes') or []:
                    if len(quote['text'])>MAX_PHRASE_LENGTH:
                        raise ValueError('В презентацию попала слишком длинная цитата')
                    reference=quote['topic_reference']
                    topic=(reference['sheet'],reference['row'])
                    source = quote.get('source_reference', {})
                    if topic in approved and (source.get('sheet'),source.get('row'),quote['text']) not in approved[topic]:
                        raise ValueError(f'{topic[0]}!{topic[1]}: фраза или её источник отличаются от выбора GigaChat')
                    previous_slide=topic_slides.setdefault(topic,quote['slide'])
                    if previous_slide!=quote['slide']:
                        raise ValueError(f'{topic[0]}!{topic[1]}: примеры одной темы разделены между слайдами')
                    phrases=topic_phrases.setdefault(topic,set());key=phrase_key(quote['text'])
                    if key in phrases:
                        raise ValueError(f'{topic[0]}!{topic[1]}: повторяется текст примера')
                    phrases.add(key)
                    if topic in topic_products:
                        product=topic_products[topic];used=product_phrases.setdefault(product,set())
                        if key in used: raise ValueError('Одна и та же цитата повторяется в слайдах продукта')
                        used.add(key)
                    if 'source_phrase_span' in quote:
                        left,right=quote['source_phrase_span']
                        if quote['source_message_text'][left:right]!=quote['text']:
                            raise ValueError('Пример не совпадает с целой фразой исходного пользователя')
                    if f'«{quote["text"]}»' not in quote_texts.get(quote['slide'],set()):
                        raise ValueError('Цитата в аудите не совпадает с текстом на слайде')
        except (BadZipFile,KeyError,ET.ParseError) as error:
            raise ValueError(f'Невозможно проверить презентацию: {error}') from error
        owners_by_product={}
        for t in state['topics']:
            if t.get('owner'):
                key=product_key(t['product'])
                entry=owners_by_product.setdefault(key,{'owners':set(),'ref':f"{t['sheet']}!{t['row']}"})
                entry['owners'].add(product_key(t['owner']))
        for entry in owners_by_product.values():
            if len(entry['owners'])>1:
                warnings.append(f"{entry['ref']}: одно название продукта встречается у нескольких владельцев; в общем количестве названий продукт учтён один раз")
        from .product_metrics import product_metrics, product_signal_values, report_product_signals
        from .source_inventory import product_source_rows
        products={}
        for topic in state['topics']:
            products.setdefault((product_key(topic.get('owner')),product_key(topic.get('product'))),[]).append(topic)
        for topics in products.values():
            product=product_key(topics[0]['product'])
            refs=product_source_rows(topics,state.get('signals',[]),len(owners_by_product.get(product,{}).get('owners',set()))<=1)
            if any(ref['basis']=='product' for ref in refs):
                warnings.append(f"{topics[0]['sheet']}!{topics[0]['row']}: источники дополнены по названию продукта; связи отдельных обращений с темами не предполагаются")
            if len(product_signal_values(topics)) > 1:
                warnings.append(f"{topics[0]['sheet']}!{topics[0]['row']}: конфликт значений в столбце «Количество сигналов по продукту»")
            signal_count=report_product_signals(state,topics,len(owners_by_product.get(product,{}).get('owners',set()))<=1)
            if signal_count['value'] is None and any(t.get('zone')=='высокое внимание' for t in topics):
                warnings.append(f"{topics[0]['sheet']}!{topics[0]['row']}: достоверный итог сигналов отсутствует ({signal_count['basis']}); показан прочерк, причины указаны в product_sources.signal_count")
            for field,detail in product_metrics(topics).items():
                if detail['conflict'] or detail['invalid_references']:
                    warnings.append(f"{topics[0]['sheet']}!{topics[0]['row']}: {field}: есть некорректные или различающиеся значения по продукту. Сверьте наблюдаемые значения в product_metrics аудита")
        for t in state['topics']:
            if len(str(t.get('topic') or ''))>250:
                warnings.append(f"{t['sheet']}!{t['row']}: длинная тема может не поместиться на слайде; проверьте визуально")
            if len(str(t.get('product') or ''))>45:
                warnings.append(f"{t['sheet']}!{t['row']}: длинное название продукта может не поместиться на слайде")
        for t in state['topics']:
            for quote in t.get('quotes',[]):
                if len(str(quote.get('source') or ''))>50:
                    warnings.append(f"{quote['sheet']}!{quote['row']}: длинное название источника может не поместиться на слайде")
            status=t.get('status_record',{})
            if len(status.get('deadline',''))+len(status.get('version',''))>25:
                warnings.append(f"{t['sheet']}!{t['row']}: длинные срок или версия могут не поместиться на слайде")
        return {'warnings':warnings}
