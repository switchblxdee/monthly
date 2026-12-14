"""Deterministic Windows handoff stage; never calls an LLM or a network API."""
from pathlib import Path
import os
import tempfile
from zipfile import ZipFile,ZIP_DEFLATED
import xml.etree.ElementTree as ET

from .compatibility import A,required_fonts,inspect_package
from .font_embedding import FontEmbeddingError,embed_package_fonts

# These are stray template UI/default faces, not a replacement for SB Sans.
LEGACY_FONTS={'tw cen mt':'SB Sans Display Light','calibri':'SB Sans Display'}


class CompatibilityError(ValueError):
    def __init__(self,message,report):
        super().__init__(message)
        self.report=report


def normalize_brand_fonts(parts):
    from .template_render import serial
    changed=0
    for part in list(parts):
        if not part.endswith('.xml') or not part.startswith(('ppt/slides/','ppt/slideLayouts/','ppt/slideMasters/','ppt/theme/')):continue
        root=ET.fromstring(parts[part]);count=0
        for node in root.iter():
            if node.tag in (f'{{{A}}}latin',f'{{{A}}}cs') and node.get('typeface','').casefold() in LEGACY_FONTS:
                node.set('typeface',LEGACY_FONTS[node.get('typeface').casefold()]);count+=1
        if count:parts[part]=serial(root);changed+=count
    return changed


def normalize_windows_fonts(parts):
    """Use actual Windows font names; never label a Linux font as embedded Arial."""
    from .template_render import serial
    changed=0
    for part in list(parts):
        if not part.endswith('.xml') or not part.startswith('ppt/'):continue
        root=ET.fromstring(parts[part]);parents={c:p for p in root.iter() for c in p};count=0
        for node in root.iter():
            name=node.get('typeface','').casefold()
            if name.startswith('sb sans') or name in ('calibri','tw cen mt','liberation sans','liberation serif','times new roman'):
                node.set('typeface','Arial');count+=1
                for key in ('panose','pitchFamily','charset'):node.attrib.pop(key,None)
                parent=parents.get(node)
                if 'semibold' in name and node.tag==f'{{{A}}}latin' and parent is not None and parent.tag.rsplit('}',1)[-1] in ('rPr','defRPr','endParaRPr'):
                    parent.set('b','1')
        if count:parts[part]=serial(root);changed+=count
    return changed


def clear_font_embeddings(parts):
    """Do not carry SB Sans font payloads into a standard-font export."""
    from .compatibility import N,CT,_target
    from .template_render import serial
    pres=ET.fromstring(parts['ppt/presentation.xml'])
    for node in pres.findall('p:embeddedFontLst',N):pres.remove(node)
    pres.set('embedTrueTypeFonts','0');pres.set('saveSubsetFonts','0')
    rels=ET.fromstring(parts['ppt/_rels/presentation.xml.rels']);removed=set()
    for rel in list(rels):
        if rel.get('Type','').endswith('/font'):
            target=_target('ppt/presentation.xml',rel.get('Target',''));removed.add(target);parts.pop(target,None);rels.remove(rel)
    types=ET.fromstring(parts['[Content_Types].xml'])
    for node in list(types):
        if node.get('PartName','').lstrip('/') in removed:types.remove(node)
    parts['ppt/presentation.xml']=serial(pres);parts['ppt/_rels/presentation.xml.rels']=serial(rels);parts['[Content_Types].xml']=serial(types)


def resolve_target_platform(target=None, windows_ready=False):
    import sys
    if windows_ready:
        return 'windows'
    if target in (None, 'native'):
        return {'win32': 'windows', 'darwin': 'macos'}.get(sys.platform, 'linux')
    if target not in ('windows', 'linux', 'macos'):
        raise ValueError(f'Неизвестная целевая платформа {target!r}')
    return target


class WindowsFontPreflight:
    def __call__(self,state):
        target = resolve_target_platform(state.get('target_platform'), state.get('windows_ready'))
        profile = {'target_platform': target, 'windows_ready': target == 'windows'}
        if target != 'windows' or state.get('font_catalog') is not None:
            return profile
        from .typography import FontCatalog
        standard=state.get('windows_font_policy','standard')=='standard'
        if not state.get('template') and not standard:
            raise FontEmbeddingError('--keep-sb-sans требует --template с фирменным оформлением SB Sans.')
        if state.get('template'):
            if not Path(state['template']).is_file():raise FontEmbeddingError('Не найден файл шаблона: '+str(state['template']))
            with ZipFile(state['template']) as archive:
                if not all(f'ppt/slides/slide{i}.xml' in archive.namelist() for i in (1,2,3,4,5,6,12,47)):
                    raise FontEmbeddingError('Шаблон не содержит ожидаемых слайдов образца «Голос IT».')
        catalog=FontCatalog(state.get('font_dirs',[]),windows_standard=standard)
        if standard:
            catalog.validate([dict(family='Arial',bold=b,italic=i,characters=set()) for b,i in ((False,False),(True,False),(False,True),(True,True))],require_embedding=False)
            return {**profile, 'font_catalog': catalog}
        with ZipFile(state['template']) as archive:parts={n:archive.read(n) for n in archive.namelist()}
        normalize_brand_fonts(parts)
        # Check recurring output families before any optional GigaChat calls.
        # Fonts belonging only to unused template examples are checked later if
        # they actually appear in the generated report.
        core={'SB Sans Display','SB Sans Display Light','SB Sans Display Semibold','SB Sans Text'}
        usage=[{**entry,'characters':set()} for entry in required_fonts(parts) if entry['family'] in core]
        present={item['family'] for item in usage}
        usage.extend(dict(family=family,bold=False,italic=False,characters=set()) for family in core-present)
        catalog.validate(usage,custom_only=True)
        return {**profile, 'font_catalog': catalog}


class WindowsCompatibilityAgent:
    def __call__(self,state):
        path=Path(state['output']);profile=bool(state.get('windows_ready'));details={}
        try:
            if profile:
                from .text_styles import explicit_text_styles
                from .text_bounds import freeze_and_check
                from .typography import FontCatalog
                with ZipFile(path) as archive:parts={n:archive.read(n) for n in archive.namelist()}
                standard=state.get('windows_font_policy','standard')=='standard'
                catalog=state.get('font_catalog') or FontCatalog(state.get('font_dirs',[]),windows_standard=standard)
                details['font_policy']='windows-standard-arial' if standard else 'embedded-sb-sans'
                if standard:clear_font_embeddings(parts)
                details['font_declarations_normalized']=(normalize_windows_fonts if standard else normalize_brand_fonts)(parts)
                details.update(explicit_text_styles(parts))
                # The bounds model wraps long technical identifiers at character
                # boundaries. Make that same behavior explicit in PowerPoint.
                from .compatibility import N,slide_parts
                from .template_render import serial
                for part in slide_parts(parts):
                    root=ET.fromstring(parts[part])
                    for props in root.findall('.//a:pPr',N):props.set('latinLnBrk','1')
                    parts[part]=serial(root)
                catalog.validate(required_fonts(parts),custom_only=not standard,require_embedding=not standard)
                details['text_bounds']=freeze_and_check(parts,catalog)
                bounds=details['text_bounds']
                if bounds['overflows']:
                    first=bounds['overflows'][0]
                    raise CompatibilityError(f'Проверка вёрстки остановила публикацию: слайд {first["slide"]}, блок {first["block"]}.',details)
                if bounds['unsupported_blocks']:
                    raise CompatibilityError('Не все текстовые блоки удалось измерить.',details)
                from .compatibility import COMMON_WINDOWS_FONTS
                if any(u['family'].casefold() not in COMMON_WINDOWS_FONTS for u in required_fonts(parts)):
                    details['font_embedding']=embed_package_fonts(parts,catalog=catalog)
                else:details['font_embedding']={'embedded_faces':[],'reason':'standard Windows fonts; no custom font payload required'}
                details['font_metrics_substitutions']=dict(catalog.metric_substitutions)
                details['font_metrics_files']=[{'family':face.family,'subfamily':face.subfamily,'file':face.path.name,'sha256':face.sha256}
                                               for face in sorted(catalog.used_faces.values(),key=lambda f:(f.family,f.subfamily))]
                with tempfile.NamedTemporaryFile(prefix='.golos-fonts-',suffix='.pptx',dir=path.parent,delete=False) as handle:temporary=Path(handle.name)
                try:
                    with ZipFile(temporary,'w',ZIP_DEFLATED) as archive:
                        for name,data in parts.items():archive.writestr(name,data)
                    os.replace(temporary,path)
                finally:temporary.unlink(missing_ok=True)
            report=inspect_package(path)
            import sys
            from . import __version__
            report.update(generator_version=__version__,build_platform=sys.platform,target_platform=state.get('target_platform'))
            report.update(profile='windows-ready' if profile else 'standard',**details)
            if report['structural_errors']:raise CompatibilityError('Ошибки структуры PPTX.',report)
            if profile and (report['missing_font_styles'] or report['svg_without_raster_fallback'] or report['text_auto_fit'].get('spAutoFit')):
                raise CompatibilityError('Проверка переносимости не пройдена: не встроены шрифты или остались зависимые от приложения объекты.',report)
            warnings=list(state.get('warnings',[]))
            if not profile and report['missing_custom_fonts']:
                warnings.append('Шрифты не встроены: '+', '.join(report['missing_custom_fonts'])+'. Для передачи в PowerPoint используйте --windows-ready --font-dir /путь/к/SB-Sans.')
            return {'compatibility':report,'warnings':warnings}
        except BaseException:
            if state.get('staging_target'):path.unlink(missing_ok=True)
            raise
