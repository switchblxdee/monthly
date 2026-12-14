"""Read static font metadata and build uncompressed EOT data for PowerPoint."""
from dataclasses import dataclass
import hashlib
from io import BytesIO
from pathlib import Path
import struct
import subprocess
import sys


class FontEmbeddingError(ValueError):
    pass


@dataclass(frozen=True)
class FontFace:
    path: Path
    family: str
    subfamily: str
    full_name: str
    aliases: frozenset[str]
    bold: bool
    italic: bool
    fs_type: int
    variable: bool
    true_type: bool
    sha256: str

    @property
    def editable_embedding(self):
        return not (self.fs_type & (0x0002 | 0x0200)) and not (self.fs_type & 0x0004 and not self.fs_type & 0x0008)


def _ttfont(source):
    try:
        from fontTools.ttLib import TTFont
    except ImportError as exc:
        raise FontEmbeddingError('Для работы со шрифтами установите проект с дополнительными зависимостями: python -m pip install -e ".[portable]"') from exc
    return TTFont(source,lazy=False,recalcBBoxes=False,recalcTimestamp=False)


def _name(font, name_id, fallback=''):
    table=font['name']
    records=[record for record in table.names if record.nameID==name_id]
    records.sort(key=lambda r:(r.platformID!=3,r.langID not in (0x409,0)))
    for record in records:
        try: return record.toUnicode()
        except (UnicodeError,LookupError): continue
    return fallback


def inspect_font(path):
    path=Path(path).resolve();data=path.read_bytes()
    if len(data)>32*1024*1024: raise FontEmbeddingError('Слишком большой файл шрифта')
    if data[:4]==b'ttcf':raise FontEmbeddingError('Коллекция TTC не поддерживается для встраивания; укажите отдельные статические TTF')
    font=_ttfont(BytesIO(data))
    try:
        os2=font.get('OS/2');selection=getattr(os2,'fsSelection',0)
        family=_name(font,1);subfamily=_name(font,2,'Regular');full=_name(font,4,family)
        aliases=frozenset(filter(None,(_name(font,key) for key in (1,4,6,16))))
        if not family:raise FontEmbeddingError('В шрифте отсутствует имя семейства')
        return FontFace(path,family,subfamily,full,aliases,
                        bool(selection & 0x20) or getattr(os2,'usWeightClass',400)>=600,
                        bool(selection & 1),getattr(os2,'fsType',0),'fvar' in font,'glyf' in font,
                        hashlib.sha256(data).hexdigest())
    finally:font.close()


def system_font_files():
    files=set()
    try:
        result=subprocess.run(['fc-list','--format','%{file}\n'],capture_output=True,text=True,timeout=10)
        if result.returncode==0:files.update(Path(line) for line in result.stdout.splitlines() if line)
    except (FileNotFoundError,subprocess.TimeoutExpired):pass
    roots=[Path.home()/'.fonts',Path.home()/'.local/share/fonts',Path('/usr/share/fonts'),Path('/usr/local/share/fonts')]
    if sys.platform=='darwin':roots += [Path('/System/Library/Fonts'),Path('/Library/Fonts'),Path.home()/'Library/Fonts']
    if sys.platform=='win32':
        import os
        roots += [Path(os.environ.get('WINDIR','C:/Windows'))/'Fonts',Path(os.environ.get('LOCALAPPDATA',str(Path.home())))/'Microsoft/Windows/Fonts']
    for root in roots:
        if root.is_dir():files.update(path for path in root.rglob('*') if path.suffix.casefold() in ('.ttf','.otf'))
    return sorted(files)


def index_fonts(paths=(), *, include_system=True):
    try:from fontTools.ttLib import TTFont  # Fail explicitly instead of swallowing a missing dependency per file.
    except ImportError as exc:raise FontEmbeddingError('Установите зависимости: python -m pip install -e ".[portable]"') from exc
    preferred=set()
    for value in paths:
        path=Path(value).expanduser().resolve()
        if path.is_file():preferred.add(path)
        elif path.is_dir():preferred.update(p for p in path.rglob('*') if p.suffix.casefold() in ('.ttf','.otf'))
        else:raise FontEmbeddingError(f'Путь к шрифтам не найден: {path}')
    faces=[];failures=[]
    files=sorted(preferred)+sorted(set(system_font_files() if include_system else ())-preferred)
    for path in files:
        try:faces.append(inspect_font(path))
        except Exception as exc:failures.append({'path':str(path),'error':str(exc)})
    return faces,failures


def match_font(faces, typeface, bold=False, italic=False):
    key=typeface.strip().casefold()
    candidates=[face for face in faces if any(alias.casefold()==key for alias in face.aliases)]
    if not candidates:return None
    candidates.sort(key=lambda face:(face.italic!=italic,face.bold!=bold,face.family.casefold()!=key,faces.index(face)))
    return candidates[0]


def eot_data(face):
    """Use EOT 2.1, preserving all characters and editable embedding flags."""
    if not face.editable_embedding:raise FontEmbeddingError(f'{face.full_name}: шрифт не разрешает редактируемое встраивание (fsType={face.fs_type})')
    if face.variable:raise FontEmbeddingError(f'{face.full_name}: нужен статический шрифт вместо variable font')
    if not face.true_type:raise FontEmbeddingError(f'{face.full_name}: для этого профиля нужен статический OpenType/TrueType с контурами TrueType')
    data=face.path.read_bytes()
    if hashlib.sha256(data).hexdigest()!=face.sha256:raise FontEmbeddingError('Файл шрифта изменился после проверки')
    font=_ttfont(BytesIO(data))
    try:
        os2=font['OS/2'];panose=os2.panose
        panose=bytes(getattr(panose,key,0) for key in ('bFamilyType','bSerifStyle','bWeight','bProportion','bContrast','bStrokeVariation','bArmStyle','bLetterForm','bMidline','bXHeight'))
        names=[_name(font,1),_name(font,2,'Regular'),_name(font,5,'Version 1.0'),_name(font,4,face.family)]
        strings=b''
        for name in names:
            encoded=name.encode('utf-16le')
            if len(encoded)>65535:raise FontEmbeddingError('Слишком длинное имя шрифта')
            strings += struct.pack('<HH',0,len(encoded))+encoded
        strings += struct.pack('<HH',0,0)  # Padding5, empty document root string.
        values=[len(data),0x00020001,0,panose,1,int(face.italic),os2.usWeightClass,os2.fsType,0x504C]
        ranges=[getattr(os2,'ulUnicodeRange'+str(i),0) for i in range(1,5)]
        ranges += [getattr(os2,'ulCodePageRange'+str(i),0) for i in (1,2)]
        ranges += [font['head'].checkSumAdjustment,0,0,0,0]
        header_size=80+len(strings)
        header=struct.pack('<4I10sBBI2H11I',header_size+len(data),*values,*ranges)
        assert len(header)==80
        return header+strings+data
    finally:font.close()


def inspect_eot(data):
    if len(data)<100:raise FontEmbeddingError('Повреждённые данные встроенного шрифта')
    total,font_size,version,flags=struct.unpack_from('<4I',data)
    if total!=len(data) or version not in (0x00010000,0x00020001,0x00020002) or struct.unpack_from('<H',data,34)[0]!=0x504C:
        raise FontEmbeddingError('Неверный заголовок EOT')
    if font_size>len(data)-80:raise FontEmbeddingError('Неверная длина данных EOT')
    names=[];offset=80
    for _ in range(4):
        if offset+4>len(data)-font_size:raise FontEmbeddingError('Оборван заголовок имён EOT')
        padding,size=struct.unpack_from('<HH',data,offset);offset+=4
        if padding or size%2 or offset+size>len(data)-font_size:raise FontEmbeddingError('Повреждены имена EOT')
        names.append(data[offset:offset+size].decode('utf-16le'));offset+=size
    if version>=0x20001:
        if offset+4>len(data)-font_size:raise FontEmbeddingError('Оборван RootString EOT')
        padding,size=struct.unpack_from('<HH',data,offset);offset+=4+size
        if padding or offset>len(data)-font_size:raise FontEmbeddingError('Повреждён RootString EOT')
    if not flags & 4 and data[-font_size:][:4] not in (b'\x00\x01\x00\x00',b'true',b'OTTO'):
        raise FontEmbeddingError('В EOT отсутствуют корректные данные OpenType')
    return {'version':version,'flags':flags,'family':names[0],'subfamily':names[1],
            'full_name':names[3],'font_size':font_size,'fs_type':struct.unpack_from('<H',data,32)[0],
            'sfnt_sha256':hashlib.sha256(data[-font_size:]).hexdigest() if not flags & 4 else None}


def embed_package_fonts(parts, paths=(), *, catalog=None):
    """Embed every custom face used by visible slide text; fail before publishing."""
    import xml.etree.ElementTree as ET
    from .compatibility import required_fonts,_relationships,P,R,CT,COMMON_WINDOWS_FONTS,N
    from .template_render import serial
    faces,unreadable=(catalog.faces,catalog.unreadable) if catalog is not None else index_fonts(paths)
    usage=required_fonts(parts)
    needed=[entry for entry in usage if entry['family'].casefold() not in COMMON_WINDOWS_FONTS]
    selected=[];missing=[]
    for entry in needed:
        face=match_font(faces,entry['family'],entry['bold'],entry['italic'])
        if face is None:missing.append(entry['family']);continue
        if catalog is not None:catalog.require_characters(face,entry['characters'])
        selected.append((entry,face,eot_data(face)))
    if missing:
        raise FontEmbeddingError('Не найдены файлы нужных шрифтов: '+', '.join(sorted(set(missing)))+'. Укажите --font-dir с установленными статическими TTF SB Sans. Презентация для Windows не опубликована.')
    pres=ET.fromstring(parts['ppt/presentation.xml'])
    rels=ET.fromstring(parts['ppt/_rels/presentation.xml.rels'])
    types=ET.fromstring(parts['[Content_Types].xml'])
    font_list=pres.find('p:embeddedFontLst',N)
    if font_list is None:
        font_list=ET.Element(f'{{{P}}}embeddedFontLst')
        later={'custShowLst','photoAlbum','custDataLst','kinsoku','defaultTextStyle','modifyVerifier','extLst'}
        index=next((i for i,element in enumerate(pres) if element.tag.rsplit('}',1)[-1] in later),len(pres))
        pres.insert(index,font_list)
    existing_ids={element.get('Id') for element in rels}
    records={element.find('p:font',N).get('typeface'):element for element in font_list if element.find('p:font',N) is not None}
    overrides={element.get('PartName') for element in types}
    report=[]
    for entry,face,data in selected:
        family=entry['family'];style='boldItalic' if entry['bold'] and entry['italic'] else 'bold' if entry['bold'] else 'italic' if entry['italic'] else 'regular'
        element=records.get(family)
        if element is None:
            element=ET.SubElement(font_list,f'{{{P}}}embeddedFont')
            ET.SubElement(element,f'{{{P}}}font',{'typeface':family});records[family]=element
        old=element.find('p:'+style,N)
        if old is not None:element.remove(old)
        part=f'ppt/fonts/golos-{face.sha256[:24]}.fntdata'
        relation_id=next((relation.get('Id') for relation in rels if relation.get('Type','').endswith('/font') and relation.get('Target')=='fonts/'+part.rsplit('/',1)[1]),None)
        if relation_id is None:
            number=1
            while (relation_id:=f'rIdGolosFont{number}') in existing_ids:number+=1
            existing_ids.add(relation_id)
            ET.SubElement(rels,'{http://schemas.openxmlformats.org/package/2006/relationships}Relationship',{'Id':relation_id,'Type':R+'/font','Target':'fonts/'+part.rsplit('/',1)[1]})
        child=ET.Element(f'{{{P}}}{style}',{f'{{{R}}}id':relation_id})
        order={'font':0,'regular':1,'bold':2,'italic':3,'boldItalic':4}
        position=next((i for i,node in enumerate(element) if order.get(node.tag.rsplit('}',1)[-1],99)>order[style]),len(element))
        element.insert(position,child)
        parts[part]=data
        if '/'+part not in overrides:
            ET.SubElement(types,f'{{{CT}}}Override',{'PartName':'/'+part,'ContentType':'application/x-fontdata'});overrides.add('/'+part)
        report.append({'typeface':family,'style':style,'font_family':face.family,'font_subfamily':face.subfamily,
                       'source_path':str(face.path),'sha256':face.sha256,'part':part,'fs_type':face.fs_type,
                       'simulated_bold':face.bold!=entry['bold'],'simulated_italic':face.italic!=entry['italic']})
    pres.set('embedTrueTypeFonts','1');pres.set('saveSubsetFonts','0')
    parts['ppt/presentation.xml']=serial(pres)
    parts['ppt/_rels/presentation.xml.rels']=serial(rels)
    parts['[Content_Types].xml']=serial(types)
    return {'embedded_faces':report,'unreadable_font_files':unreadable,
            'common_windows_families':sorted({u['family'] for u in usage if u['family'].casefold() in COMMON_WINDOWS_FONTS})}
