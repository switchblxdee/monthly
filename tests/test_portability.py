"""Format/embedding regressions using generated test fonts, never corporate fonts."""
import copy
from dataclasses import replace
import hashlib
import os
from pathlib import Path
import struct
from zipfile import ZipFile
import xml.etree.ElementTree as ET
import pytest
pytest.importorskip('fontTools')

from golos_mas.compatibility import A,P,R,N,inspect_package,required_fonts
from golos_mas.font_embedding import inspect_font,eot_data,inspect_eot,FontEmbeddingError,embed_package_fonts
from golos_mas.ooxml import set_solid_fill,drawingml_errors
from golos_mas.text_styles import explicit_text_styles
from golos_mas.typography import FontCatalog


def test_font(path, family='Golos Unit Test Font',fs_type=0,advance=480):
    from fontTools.fontBuilder import FontBuilder
    from fontTools.pens.ttGlyphPen import TTGlyphPen
    points=list(range(32,256))+list(range(0x400,0x530))+list(range(0x2000,0x2800))
    names=['.notdef']+[f'u{c:04X}' for c in points]
    pen=TTGlyphPen(None);pen.moveTo((40,0));pen.lineTo((420,0));pen.lineTo((420,680));pen.lineTo((40,680));pen.closePath();glyph=pen.glyph()
    blank=TTGlyphPen(None).glyph()
    font=FontBuilder(1000,isTTF=True);font.setupGlyphOrder(names)
    font.setupCharacterMap({c:n for c,n in zip(points,names[1:])})
    font.setupGlyf({name:blank if name=='u0020' else glyph for name in names})
    font.setupHorizontalMetrics({name:(advance,0) for name in names})
    font.setupHorizontalHeader(ascent=800,descent=-200)
    font.setupNameTable({'familyName':family,'styleName':'Regular','uniqueFontIdentifier':family+' TEST ONLY',
                         'fullName':family,'psName':family.replace(' ','-'),'version':'Version 1.0; UNIT TEST ONLY'})
    font.setupOS2(sTypoAscender=800,sTypoDescender=-200,usWinAscent=800,usWinDescent=200,fsType=fs_type)
    font.setupPost();font.save(path)
    return inspect_font(path)
test_font.__test__=False


@pytest.mark.parametrize('kind',['tcPr','rPr','ln','spPr'])
def test_fill_replacement_keeps_one_choice_in_schema_order(kind):
    prop=ET.fromstring(f'<a:{kind} xmlns:a="{A}"><a:noFill/><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:extLst/></a:{kind}>')
    set_solid_fill(prop,'FFFFFF')
    assert len(prop.findall('a:solidFill',N))==1 and prop.find('a:noFill',N) is None
    assert prop[-1].tag==f'{{{A}}}extLst'
    assert not drawingml_errors(prop)


def test_invalid_table_fill_is_reported():
    prop=ET.fromstring(f'<a:tcPr xmlns:a="{A}"><a:noFill/><a:solidFill/></a:tcPr>')
    assert drawingml_errors(prop)


def test_eot_contains_the_complete_unchanged_font(tmp_path):
    face=test_font(tmp_path/'font.ttf');payload=eot_data(face);info=inspect_eot(payload)
    assert info['family']==face.family and info['fs_type']==0
    assert info['version']==0x20001 and not info['flags']
    assert info['sfnt_sha256']==face.sha256==hashlib.sha256(face.path.read_bytes()).hexdigest()
    assert payload[-info['font_size']:]==face.path.read_bytes()


@pytest.mark.parametrize('fs_type',[2,4,512])
def test_restricted_embedding_is_refused(tmp_path,fs_type):
    with pytest.raises(FontEmbeddingError,match='не разрешает'):
        eot_data(test_font(tmp_path/'font.ttf',fs_type=fs_type))


@pytest.mark.parametrize('data',[b'',b'0'*100])
def test_invalid_eot_is_refused(data):
    with pytest.raises(FontEmbeddingError):inspect_eot(data)


def test_truncated_eot_names_are_refused(tmp_path):
    data=bytearray(eot_data(test_font(tmp_path/'font.ttf')));struct.pack_into('<H',data,82,65534)
    with pytest.raises(FontEmbeddingError):inspect_eot(data)


def test_missing_glyph_does_not_silently_substitute(tmp_path):
    face=test_font(tmp_path/'font.ttf');catalog=FontCatalog([tmp_path],include_system=False)
    with pytest.raises(FontEmbeddingError,match='U\\+1F9EA'):catalog.require_characters(face,'🧪')


def test_font_source_modified_after_index_is_refused(tmp_path):
    face=test_font(tmp_path/'font.ttf');face.path.write_bytes(face.path.read_bytes()+b'changed')
    with pytest.raises(FontEmbeddingError,match='изменился'):eot_data(face)


def test_embedding_records_styles_and_correct_content_type(tmp_path):
    from golos_mas.render import PresentationAgent
    face=test_font(tmp_path/'font.ttf');path=tmp_path/'report.pptx'
    PresentationAgent()({'output':str(path),'period':'Test','topics':[]})
    with ZipFile(path) as archive:parts={n:archive.read(n) for n in archive.namelist()}
    # This is a format test, not a corporate-font rendering test.
    from unittest.mock import patch
    with patch('golos_mas.compatibility.required_fonts',return_value=[dict(family=face.family,bold=False,italic=False,characters=set('Тест'))]):
        report=embed_package_fonts(parts,catalog=FontCatalog([tmp_path/'font.ttf'],include_system=False))
    assert len(report['embedded_faces'])==1
    font_part=report['embedded_faces'][0]['part']
    assert font_part.endswith('.fntdata') and parts[font_part]==eot_data(face)
    assert b'application/x-fontdata' in parts['[Content_Types].xml']
    assert b'embedTrueTypeFonts="1"' in parts['ppt/presentation.xml']


@pytest.mark.skipif(not os.environ.get('GOLOS_TEST_TEMPLATE'),reason='Set GOLOS_TEST_TEMPLATE')
def test_placeholder_font_is_resolved_and_made_explicit(tmp_path):
    from golos_mas.graph import create_graph
    from openpyxl import Workbook
    book=Workbook();sheet=book.active;sheet.title='P';sheet.append(['продукт','тема','общий балл']);sheet.append(['Сервис','Сбой входа',9]);book.save(tmp_path/'in.xlsx')
    path=tmp_path/'report.pptx'
    create_graph().invoke(dict(workbook=str(tmp_path/'in.xlsx'),current_sheet='P',template=os.environ['GOLOS_TEST_TEMPLATE'],output=str(path),period='Ноябрь'))
    with ZipFile(path) as archive:parts={n:archive.read(n) for n in archive.namelist()}
    before=required_fonts(parts);assert any(entry['inherited_runs'] for entry in before)
    assert any(entry['family']=='SB Sans Display Semibold' for entry in before)
    explicit_text_styles(parts)
    assert all(not entry['inherited_runs'] for entry in required_fonts(parts))
    assert [(e['family'],e['bold'],e['italic'],e['characters']) for e in required_fonts(parts)]==[(e['family'],e['bold'],e['italic'],e['characters']) for e in before]
    target=tmp_path/'explicit.pptx'
    with ZipFile(target,'w') as archive:
        for n,data in parts.items():archive.writestr(n,data)
    assert inspect_package(target)['structural_errors']==0
    assert inspect_package(target)['svg_without_raster_fallback']==0


def test_failed_compatibility_stage_removes_staging_and_keeps_published_file(tmp_path):
    from golos_mas.portable import CompatibilityAgent
    target=tmp_path/'old.pptx';target.write_bytes(b'old published file')
    staging=tmp_path/'staging.pptx';staging.write_bytes(b'invalid zip')
    with pytest.raises(Exception):CompatibilityAgent()({'output':str(staging),'staging_target':str(target)})
    assert target.read_bytes()==b'old published file' and not staging.exists()


def test_paragraph_edge_spacing_flag_is_respected(tmp_path):
    from golos_mas.text_bounds import measure_body
    test_font(tmp_path/'font.ttf');catalog=FontCatalog([tmp_path],include_system=False)
    class Styles:
        def run(self,run,paragraph):return dict(size=10,family='Golos Unit Test Font',bold=False,italic=False,attrs={})
    body=ET.fromstring(f'<a:txBody xmlns:a="{A}"><a:bodyPr spcFirstLastPara="0"/><a:p><a:pPr><a:spcBef><a:spcPts val="300"/></a:spcBef><a:spcAft><a:spcPts val="400"/></a:spcAft></a:pPr><a:r><a:t>Тема</a:t></a:r></a:p></a:txBody>')
    before=measure_body(body,100,Styles(),catalog)[0]
    body.find('a:bodyPr',N).set('spcFirstLastPara','1')
    assert measure_body(body,100,Styles(),catalog)[0]==pytest.approx(before+7)


def test_no_font_preflight_fails_before_model_calls(tmp_path,monkeypatch):
    from golos_mas.graph import create_graph
    monkeypatch.setattr('golos_mas.typography.index_fonts',lambda *a,**k:([],[]))
    template=tmp_path/'template.pptx'
    with ZipFile(template,'w') as archive:
        archive.writestr('ppt/presentation.xml', '<root/>')
        archive.writestr('ppt/_rels/presentation.xml.rels', '<Relationships/>')
        for i in (1,2,3,4,5,6,12,47):archive.writestr(f'ppt/slides/slide{i}.xml','<root/>')
    class Model:
        def invoke(self,*args):pytest.fail('No model calls are allowed before font validation')
    with pytest.raises(FontEmbeddingError,match='Не найдены шрифты'):
        create_graph(Model(),use_model_quotes=True,use_model_matching=True).invoke(dict(template=str(template),font_dirs=[str(tmp_path)],workbook='not-read.xlsx',output=str(tmp_path/'out.pptx')))
    assert not (tmp_path/'out.pptx').exists()


def test_serialization_keeps_libreoffice_p14_choice_namespace():
    from golos_mas.template_render import serial,P14
    from io import BytesIO
    value=f'<root xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:p14="{P14}"><mc:AlternateContent><mc:Choice Requires="p14"/></mc:AlternateContent></root>'
    root=ET.fromstring(value)
    for with_element in (False,True):
        if with_element:ET.SubElement(root,f'{{{P14}}}media')
        data=serial(root)
        ET.fromstring(data)  # No duplicate namespace attribute when p14 is used.
        assert data.count(b'xmlns:p14=')==1
        assert ('start-ns',('p14',P14)) in list(ET.iterparse(BytesIO(data),events=('start-ns',)))


@pytest.mark.skipif(not os.environ.get('GOLOS_TEST_TEMPLATE'),reason='Set GOLOS_TEST_TEMPLATE')
def test_single_template_profile_keeps_original_fonts(tmp_path):
    from openpyxl import Workbook
    from golos_mas.graph import create_graph
    book=Workbook()
    book.active.title='приоритет ноябрь'
    book.active.append(['владелец','продукт','тема','общий балл'])
    book.active.append(['SberWorks','Сервис','Пропали настройки',9])
    book.save(tmp_path/'input.xlsx')
    state=create_graph().invoke(dict(workbook=str(tmp_path/'input.xlsx'),report_month='2026-11',
        template=os.environ['GOLOS_TEST_TEMPLATE'],output=str(tmp_path/'report.pptx')))
    info=state['compatibility']
    assert info['font_policy']=='template' and 'target_platform' not in info
    assert 'SB Sans Display Light' in info['font_families']
    assert info['structural_errors']==0
