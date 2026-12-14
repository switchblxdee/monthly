"""Read-only PPTX diagnostics. Structural checks are not a native PowerPoint test."""
import argparse
from collections import Counter
from io import BytesIO
import json
from pathlib import Path
import posixpath
import xml.etree.ElementTree as ET
from zipfile import ZipFile, BadZipFile

from .font_embedding import inspect_eot,FontEmbeddingError
from .ooxml import drawingml_errors

P='http://schemas.openxmlformats.org/presentationml/2006/main'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
CT='http://schemas.openxmlformats.org/package/2006/content-types'
MC='http://schemas.openxmlformats.org/markup-compatibility/2006'
N={'p':P,'a':A,'r':R}
COMMON_WINDOWS_FONTS={'arial','calibri','cambria','times new roman','courier new','symbol','wingdings','tahoma','verdana','segoe ui'}


def _relationships(parts,part):
    parent,name=posixpath.split(part)
    path=posixpath.join(parent,'_rels',name+'.rels') if part else '_rels/.rels'
    if path not in parts:return {}
    return {element.get('Id'):element for element in ET.fromstring(parts[path])}


def _target(part,target):
    from urllib.parse import unquote
    target=unquote(target)
    return posixpath.normpath(target.lstrip('/') if target.startswith('/') else posixpath.join(posixpath.dirname(part),target))


def slide_parts(parts):
    pres=ET.fromstring(parts['ppt/presentation.xml']);rels=_relationships(parts,'ppt/presentation.xml')
    return [_target('ppt/presentation.xml',rels[item.get(f'{{{R}}}id')].get('Target',''))
            for item in pres.findall('p:sldIdLst/p:sldId',N)]


def _theme_fonts(parts,part,seen=None):
    seen=set() if seen is None else seen
    if part in seen:return ('Arial','Arial')
    seen.add(part)
    relationships=_relationships(parts,part)
    for relation in relationships.values():
        if relation.get('Type','').endswith('/theme'):
            root=ET.fromstring(parts[_target(part,relation.get('Target',''))])
            major=root.find('.//a:fontScheme/a:majorFont/a:latin',N)
            minor=root.find('.//a:fontScheme/a:minorFont/a:latin',N)
            return (major.get('typeface','Arial') if major is not None else 'Arial',
                    minor.get('typeface','Arial') if minor is not None else 'Arial')
    for relation in relationships.values():
        if relation.get('Type','').endswith(('/slideLayout','/slideMaster')):
            return _theme_fonts(parts,_target(part,relation.get('Target','')),seen)
    return ('Arial','Arial')


def text_font_usage(root,theme=('Arial','Arial')):
    """Resolve explicit run/list properties; flag unresolved inheritance separately."""
    parents={child:parent for parent in root.iter() for child in parent};result=[]
    for paragraph in root.iter(f'{{{A}}}p'):
        body=parents.get(paragraph);properties=paragraph.find('a:pPr',N)
        level=int(properties.get('lvl','0')) if properties is not None else 0
        default=properties.find('a:defRPr',N) if properties is not None else None
        list_default=body.find(f'a:lstStyle/a:lvl{level+1}pPr/a:defRPr',N) if body is not None else None
        for run in paragraph:
            if run.tag not in (f'{{{A}}}r',f'{{{A}}}fld'):continue
            text=run.find('a:t',N)
            if text is None or not text.text or not text.text.strip():continue
            props=run.find('a:rPr',N)
            choices=[item for item in (props,default,list_default) if item is not None]
            family=next((font.get('typeface') for item in choices if (font:=item.find('a:latin',N)) is not None and font.get('typeface')),None)
            inherited=family is None
            family=family or '+mn-lt'
            if family.startswith('+mj-'):family=theme[0]
            elif family.startswith('+mn-'):family=theme[1]
            bold=next((item.get('b') in ('1','true') for item in choices if item.get('b') is not None),False)
            italic=next((item.get('i') in ('1','true') for item in choices if item.get('i') is not None),False)
            result.append({'family':family,'bold':bold,'italic':italic,'characters':set(text.text),'inherited':inherited})
    return result


def required_fonts(parts):
    from .text_styles import SlideStyles
    fonts={}
    for part in slide_parts(parts):
        styles=SlideStyles(parts,part)
        for paragraph in styles.root.iter(f'{{{A}}}p'):
            for run in paragraph:
                if run.tag not in (f'{{{A}}}r',f'{{{A}}}fld'):continue
                text=run.find('a:t',N)
                if text is None or not text.text or not text.text.strip():continue
                usage=styles.run(run,paragraph)
                key=(usage['family'],usage['bold'],usage['italic'])
                entry=fonts.setdefault(key,{'family':key[0],'bold':key[1],'italic':key[2],'characters':set(),'inherited_runs':0})
                entry['characters'].update(text.text);entry['inherited_runs']+=usage['inherited']
    return list(fonts.values())


def inspect_package(path):
    with ZipFile(path) as archive:
        names=archive.namelist();duplicates=[name for name,count in Counter(names).items() if count>1]
        if duplicates:raise ValueError('Повторяющиеся части ZIP: '+', '.join(duplicates[:5]))
        broken=archive.testzip()
        if broken:raise ValueError('Повреждённая часть ZIP: '+broken)
        parts={name:archive.read(name) for name in names if not name.endswith('/')}
    issues=[]
    def issue(code,detail,part=None,slide=None,severity='error'):
        issues.append({'code':code,'detail':detail,'part':part,'slide':slide,'severity':severity})
    for needed in ('[Content_Types].xml','_rels/.rels','ppt/presentation.xml','ppt/_rels/presentation.xml.rels'):
        if needed not in parts:raise ValueError('Отсутствует обязательная часть PPTX: '+needed)
    types=ET.fromstring(parts['[Content_Types].xml']);defaults={};overrides={}
    for element in types:
        if element.tag==f'{{{CT}}}Default':
            key=element.get('Extension','').casefold()
            if key in defaults:issue('duplicate_content_type','Повтор расширения в Content Types')
            defaults[key]=element.get('ContentType')
        elif element.tag==f'{{{CT}}}Override':
            key=element.get('PartName','').lstrip('/')
            if key in overrides:issue('duplicate_content_type','Повтор PartName в Content Types',key)
            overrides[key]=element.get('ContentType')
            if key not in parts:issue('missing_content_part','Content Types ссылается на отсутствующую часть',key)
    for part in parts:
        if part!='[Content_Types].xml' and part not in overrides and part.rsplit('.',1)[-1].casefold() not in defaults:
            issue('missing_content_type','Для части отсутствует тип содержимого',part)
        if part.endswith('.rels'):
            if part=='_rels/.rels':owner=''
            else:
                parent,name=posixpath.split(part);owner=posixpath.join(parent[:-6],name[:-5])
            ids=[]
            for relation in ET.fromstring(parts[part]):
                ids.append(relation.get('Id'))
                if relation.get('TargetMode')!='External':
                    target=_target(owner,relation.get('Target',''))
                    if target not in parts:issue('missing_relationship_target','Отсутствует внутренняя цель связи',part)
                    if target.startswith('../') or '\\' in relation.get('Target',''):issue('invalid_part_uri','Недопустимый URI части',part)
            if len(ids)!=len(set(ids)):issue('duplicate_relationship_id','Повтор Id связи',part)
    try:slides=slide_parts(parts)
    except (KeyError,ET.ParseError) as exc:raise ValueError('Не удалось прочитать порядок слайдов') from exc
    if len(slides)!=len(set(slides)):issue('duplicate_slide','Одна часть слайда используется несколько раз')
    fit=Counter();shape_count=0;svg_without_fallback=0
    for number,part in enumerate(slides,1):
        if part not in parts:continue
        root=ET.fromstring(parts[part]);relationships=_relationships(parts,part)
        ids=[element.get('id') for element in root.findall('.//p:cNvPr',N)];shape_count+=len(ids)
        if None in ids or len(ids)!=len(set(ids)):issue('drawing_ids','Повтор или отсутствие Id фигуры',part,number)
        for error in drawingml_errors(root):issue('drawingml_fill',error,part,number)
        for element in root.iter():
            local=element.tag.rsplit('}',1)[-1]
            if local in ('normAutofit','noAutofit','spAutoFit'):fit[local]+=1
            for key,value in element.attrib.items():
                if key.startswith('{'+R+'}') and value not in relationships:
                    issue('unresolved_relationship','Ссылка из XML не найдена в связях слайда',part,number)
            if local=='spTgt' and element.get('spid') not in ids:issue('orphan_animation','Анимация ссылается на удалённую фигуру',part,number)
        for blip in root.findall('.//a:blip',N):
            rid=blip.get(f'{{{R}}}embed');relation=relationships.get(rid)
            if relation is not None:
                target=_target(part,relation.get('Target',''))
                if target.casefold().endswith('.svg'):
                    svg_without_fallback+=1
                    issue('svg_base_image','Основное изображение SVG не имеет растрового резервного варианта',part,number,'warning')
        # Prefix names stored as attribute values must remain bound after serialization.
        scopes=[];pending=[]
        for event,item in ET.iterparse(BytesIO(parts[part]),events=('start-ns','start','end')):
            if event=='start-ns':pending.append(item)
            elif event=='start':
                scope=dict(scopes[-1]) if scopes else {}
                scope.update(pending);pending=[];scopes.append(scope)
                available=set(scope)
                for key in (f'{{{MC}}}Ignorable','Requires',f'{{{MC}}}MustUnderstand'):
                    for prefix in item.get(key,'').split():
                        if prefix not in available:issue('unbound_compatibility_prefix','Префикс совместимости не объявлен: '+prefix,part,number)
            elif event=='end':scopes.pop()
    pres=ET.fromstring(parts['ppt/presentation.xml']);prels=_relationships(parts,'ppt/presentation.xml');embedded=[]
    for element in pres.findall('p:embeddedFontLst/p:embeddedFont',N):
        font=element.find('p:font',N);family=font.get('typeface') if font is not None else None
        for style in ('regular','bold','italic','boldItalic'):
            entry=element.find('p:'+style,N)
            if entry is None:continue
            relation=prels.get(entry.get(f'{{{R}}}id'))
            target=_target('ppt/presentation.xml',relation.get('Target','')) if relation is not None else None
            if not target or target not in parts:
                issue('embedded_font_reference','Не найдена часть встроенного шрифта');continue
            try:
                info=inspect_eot(parts[target]);embedded.append({**info,'family':family,'eot_family':info['family'],'style':style,'part':target})
                if info['fs_type'] & (2|512):issue('font_embedding_restricted','Недопустимые флаги встроенного шрифта',target)
            except (FontEmbeddingError,UnicodeError,ValueError) as exc:issue('invalid_font_data',str(exc),target)
    usage=required_fonts(parts);families=sorted({entry['family'] for entry in usage})
    embedded_styles={(entry['family'],entry['style']) for entry in embedded}
    missing_styles=[{'family':u['family'],'style':'boldItalic' if u['bold'] and u['italic'] else 'bold' if u['bold'] else 'italic' if u['italic'] else 'regular'}
                    for u in usage if u['family'].casefold() not in COMMON_WINDOWS_FONTS]
    missing_styles=[u for u in missing_styles if (u['family'],u['style']) not in embedded_styles]
    missing_custom=sorted({u['family'] for u in missing_styles})
    for family in missing_custom:issue('custom_font_not_embedded','Нет встроенного шрифта '+family,severity='warning')
    if fit['spAutoFit']:issue('shape_auto_resize',f'Текст может менять размеры фигур: {fit["spAutoFit"]} блоков',severity='warning')
    return {'format_version':1,'slide_count':len(slides),'shape_count':shape_count,
            'fonts':[{k:v for k,v in entry.items() if k!='characters'}|{'character_count':len(entry['characters'])} for entry in usage],
            'font_families':families,'embedded_fonts':embedded,'missing_custom_fonts':missing_custom,'missing_font_styles':missing_styles,
            'text_auto_fit':dict(fit),'svg_without_raster_fallback':svg_without_fallback,'issues':issues,
            'structural_errors':sum(item['severity']=='error' for item in issues),
            'native_powerpoint_windows':{'verified':False,'reason':'requires_actual_windows_powerpoint_run'},
            'validation_scope':'OPC links, content types and selected DrawingML checks; not full XSD validation'}


def main():
    parser=argparse.ArgumentParser(description='Проверить структуру PPTX и риски переноса в PowerPoint для Windows')
    parser.add_argument('presentation');parser.add_argument('--output',help='Сохранить диагностический JSON')
    args=parser.parse_args()
    if args.output and Path(args.output).resolve()==Path(args.presentation).resolve():parser.error('Отчёт не должен совпадать с презентацией')
    try:report=inspect_package(args.presentation)
    except (OSError,ValueError,KeyError,ET.ParseError,BadZipFile) as exc:parser.exit(2,f'Не удалось проверить PPTX: {exc}\n')
    if args.output:
        output=Path(args.output);output.parent.mkdir(parents=True,exist_ok=True)
        output.write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
    print(f'Слайдов: {report["slide_count"]}; ошибок структуры: {report["structural_errors"]}; встроенных начертаний: {len(report["embedded_fonts"])}')
    if report['missing_custom_fonts']:print('Не встроены: '+', '.join(report['missing_custom_fonts']))
    print('Проверка настоящим PowerPoint на Windows ещё не выполнена.')
    if report['structural_errors']:raise SystemExit(1)


if __name__=='__main__':main()
