"""Optional, explicit mitigation metadata. No statuses are inferred from text."""
import json
import re
from collections import Counter
from pathlib import Path
from .agents import norm

CONTROLS={'aibolit','promise_monitor','pain_candidate','backlog'}
MITIGATIONS={'done','analysis','release','limitations'}
RECURRENCE={'new','two','long','resumed'}
FIELDS={'product','topic','controls','mitigation','deadline','version','promnenie','after_close','recurrence','summary_text'}
CONTROL_LABELS = {'айболит+': 'aibolit', 'мониторинг обещаний': 'promise_monitor',
                  'кандидат на боль': 'pain_candidate', 'бэклог команды': 'backlog'}
MITIGATION_LABELS = {'выполнено': 'done', 'на анализе': 'analysis',
                     'релиз': 'release', 'текущие ограничения': 'limitations'}


def excel_status(topic, status, warnings):
    """Excel values take precedence over the optional JSON for these fields."""
    location = f"{topic['sheet']}!{topic['row']}"
    status = dict(status)
    if norm(topic.get('control')):
        raw = norm(topic['control'])
        labels = re.split(r'\s*(?:[,;/&\n]|\s+и\s+)\s*', str(topic['control']).strip(), flags=re.IGNORECASE)
        codes = [CONTROL_LABELS.get(norm(label)) for label in labels if norm(label)]
        if None in codes:
            warnings.append(f'{location}: неизвестное значение в столбце «Контроль» ({raw})')
        status['controls'] = list(dict.fromkeys(code for code in codes if code))
    if (presence := topic.get('opinion_presence')) is not None and str(presence).strip():
        status['promnenie'] = not isinstance(presence, bool) and (presence == 1 or str(presence).strip() == '1')
    if (term := topic.get('mitigation_term')) is not None and (text := str(term).strip()):
        for field in ('mitigation', 'deadline', 'version'):
            status.pop(field, None)
        if norm(text) in ('повтор после закрытия','повторное возникновение после закрытия'):
            status['after_close']=True
        elif norm(text) in MITIGATION_LABELS:
            status['mitigation'] = MITIGATION_LABELS[norm(text)]
        elif release := re.fullmatch(r'релиз\s+(.+)', text, flags=re.IGNORECASE | re.DOTALL):
            status['mitigation'] = 'release'
            status['version'] = release[1].strip()
        else:
            status['deadline'] = text
    return status

class StatusAgent:
    def __call__(self,state):
        path=state.get('statuses_json')
        records=json.loads(Path(path).read_text(encoding='utf8')) if path else []
        if not isinstance(records,list): raise ValueError('Файл статусов должен содержать JSON-массив')
        bykey={}
        for i,record in enumerate(records,1):
            if not isinstance(record,dict): raise ValueError(f'Статус {i}: ожидается объект')
            unknown=set(record)-FIELDS
            if unknown: raise ValueError(f'Статус {i}: неизвестные поля {sorted(unknown)}')
            if not isinstance(record.get('product'),str) or not record['product'].strip() or not isinstance(record.get('topic'),str) or not record['topic'].strip(): raise ValueError(f'Статус {i}: нужны product и topic')
            key=(norm(record['product']),norm(record['topic']))
            if key in bykey: raise ValueError(f'Статус {i}: продукт и тема повторяются')
            controls=record.get('controls',[])
            if not isinstance(controls,list) or any(not isinstance(x,str) or x not in CONTROLS for x in controls) or len(set(controls))!=len(controls): raise ValueError(f'Статус {i}: недопустимые controls')
            if record.get('recurrence') is not None and (not isinstance(record['recurrence'],str) or record['recurrence'] not in RECURRENCE): raise ValueError(f'Статус {i}: недопустимая recurrence')
            if record.get('mitigation') is not None and (not isinstance(record['mitigation'],str) or record['mitigation'] not in MITIGATIONS): raise ValueError(f'Статус {i}: недопустимая mitigation')
            for field in ('promnenie','after_close'):
                if field in record and not isinstance(record[field],bool): raise ValueError(f'Статус {i}: {field} должен быть boolean')
            for field in ('deadline','version','summary_text'):
                if field in record and not isinstance(record[field],str): raise ValueError(f'Статус {i}: {field} должен быть строкой')
            bykey[key]=(i,record)
        counts=Counter((norm(t['product']),norm(t['topic'])) for t in state['topics'])
        used=set();topics=[];warnings=list(state.get('warnings',[]))
        for topic in state['topics']:
            t=dict(topic);key=(norm(t['product']),norm(t['topic']))
            if key in bykey and counts[key]==1:
                n,status=bykey[key];t['status_record']=dict(status);t['status_source']={'file':str(path),'record':n};used.add(key)
                recurrence=status.get('recurrence');duration=t.get('duration')
                if recurrence:
                    from .template_render import recurrence_code
                    if recurrence != recurrence_code(t):
                        warnings.append(f"{t['sheet']}!{t['row']}: повторяемость в файле статусов отличается от Excel; значок определён по длительности и комментарию Excel")
            elif key in bykey:
                warnings.append(f"{t['sheet']}!{t['row']}: статус не применён, тема неоднозначна в приоритетах")
            status = excel_status(t, t.get('status_record', {}), warnings)
            if status:
                t['status_record'] = status
            topics.append(t)
        for key,(i,_) in bykey.items():
            if key not in used: warnings.append(f'Статус #{i} не сопоставлен однозначно с темой текущего периода')
        return {'topics':topics,'warnings':warnings}
