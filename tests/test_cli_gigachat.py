import json
import os
import subprocess
import sys
from pathlib import Path

import pytest
from openpyxl import Workbook


@pytest.mark.skipif(not os.environ.get('GOLOS_TEST_TEMPLATE'), reason='Set GOLOS_TEST_TEMPLATE to the original example deck')
def test_cli_configures_model_and_processes_selected_evidence(tmp_path):
    import golos_mas
    fake=tmp_path/'langchain_gigachat.py'
    fake.write_text('''import json, os\nfrom types import SimpleNamespace\nfrom langchain_core.messages import AIMessage\nclass GigaChat:\n def __init__(self, **kwargs):\n  self.__dict__.update(kwargs)\n  open(os.environ["FAKE_GIGA_LOG"], "w").write(json.dumps(kwargs))\n def invoke(self, messages):\n  return SimpleNamespace(content=\'{"номера":[1]}\', usage_metadata={"total_tokens": 1250})\n''',encoding='utf8')
    w=Workbook();s=w.active;s.title='P';s.append(['владелец','продукт','тема','общий балл']);s.append(['Команда','Продукт','Ошибка',9])
    d=w.create_sheet('SW');d.append(['источник','продукт','тема','Маскированный текст из источника','лайки','сигнал']);d.append(['Чат','Продукт','Ошибка','Тестовое обращение',7,8])
    book=tmp_path/'input.xlsx';w.save(book);out=tmp_path/'out.pptx';log=tmp_path/'constructor.json'
    env=dict(os.environ,PYTHONPATH=os.pathsep.join([str(tmp_path),str(Path(golos_mas.__file__).resolve().parent.parent)]),
             GIGACHAT_BASE_URL='https://model.internal/v1',GIGACHAT_AUTH_URL='https://auth.internal/token',
             GIGACHAT_CREDENTIALS='fake',GIGACHAT_MODEL='Internal-GigaChat',FAKE_GIGA_LOG=str(log))
    cmd=[sys.executable,'-m','golos_mas.cli',str(book),'--current-sheet','P','--period','месяц',
         '--template',os.environ['GOLOS_TEST_TEMPLATE'],'--gigachat','--gigachat-quotes','--output',str(out)]
    result=subprocess.run(cmd,env=env,capture_output=True,text=True,timeout=120)
    assert result.returncode==0,result.stderr
    assert json.loads(log.read_text())=={'base_url':'https://model.internal/v1','auth_url':'https://auth.internal/token','model':'Internal-GigaChat'}
    audit=json.loads(out.with_suffix('.audit.json').read_text(encoding='utf8'))
    assert audit['topics'][0]['quote_selection']=='gigachat' and audit['topics'][0]['quotes'][0]['row']==2
    quote=audit['topics'][0]['quotes'][0]
    assert quote['likes']==7 and quote['likes_for_ordering']==7 and quote['signal']==8
    assert audit['monthly_summary']['current_signal_rows'] == [{'sheet':'SW','row':2}]
    assert audit['monthly_summary']['current_total'] == 8
    assert [entry['model_calls'] for entry in audit['agent_decisions']] == [0, 0, 1, 0]
    assert 'токены GigaChat: 1 250; оценка стоимости: 1,0000 ₽' in result.stdout

    log.unlink()
    env['GIGACHAT_BASE_URL'] = ''
    cmd.remove('--gigachat-quotes')
    result=subprocess.run(cmd,env=env,capture_output=True,text=True,timeout=120)
    assert result.returncode==0,result.stderr
    assert not log.exists()
    audit=json.loads(out.with_suffix('.audit.json').read_text(encoding='utf8'))
    assert [entry['model_calls'] for entry in audit['agent_decisions']] == [0, 0, 0, 0]
    assert 'токены GigaChat: 0; оценка стоимости: 0,0000 ₽' in result.stdout


def test_cli_rejects_ignored_endpoint_before_model_request_or_report_write(tmp_path):
    import golos_mas
    fake=tmp_path/'langchain_gigachat.py'
    fake.write_text('''import os\nclass GigaChat:\n def __init__(self, **kwargs): self.base_url=kwargs["base_url"]\n def invoke(self, messages): open(os.environ["FAKE_GIGA_LOG"], "w").write("called")\n''',encoding='utf8')
    out=tmp_path/'existing.pptx';out.write_bytes(b'previous report');log=tmp_path/'called'
    env=dict(os.environ,PYTHONPATH=os.pathsep.join([str(tmp_path),str(Path(golos_mas.__file__).resolve().parent.parent)]),
             GIGACHAT_BASE_URL='https://model.internal/v1',GIGACHAT_AUTH_URL='https://auth.internal/token',
             GIGACHAT_CREDENTIALS='fake-secret',FAKE_GIGA_LOG=str(log))
    cmd=[sys.executable,'-m','golos_mas.cli',str(tmp_path/'unread.xlsx'),'--current-sheet','P','--period','месяц','--gigachat','--gigachat-quotes','--output',str(out)]
    result=subprocess.run(cmd,env=env,capture_output=True,text=True,timeout=30)
    assert result.returncode!=0 and 'не подтвердила параметр auth_url' in result.stderr
    assert 'auth.internal' not in result.stderr and 'fake-secret' not in result.stderr
    assert not log.exists() and out.read_bytes()==b'previous report'


def test_token_usage_sums_reported_totals_and_marks_missing_data():
    from types import SimpleNamespace
    from golos_mas.cli import MeteredModel

    replies = iter([
        SimpleNamespace(),
        SimpleNamespace(usage_metadata={'total_tokens': 400_000},
                        response_metadata={'token_usage': {'total_tokens': 400_000}}),
        SimpleNamespace(response_metadata={'token_usage': {'total_tokens': 600_000}}),
    ])
    usage = MeteredModel(SimpleNamespace(invoke=lambda messages: next(replies)))
    usage.invoke([])
    assert 'оценка стоимости недоступна' in usage.format_summary()
    usage.invoke([])
    usage.invoke([])
    summary = usage.format_summary()
    assert 'токены GigaChat: 1 000 000; оценка стоимости: 800,0000 ₽' in summary
    assert 'без статистики: 1' in summary
