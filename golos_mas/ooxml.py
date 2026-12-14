"""Small DrawingML edits that preserve schema choice and sequence constraints."""
import xml.etree.ElementTree as ET

A='http://schemas.openxmlformats.org/drawingml/2006/main'
FILL_NAMES={'noFill','solidFill','gradFill','blipFill','pattFill','grpFill'}


def set_solid_fill(properties, color, *, scheme=False):
    """Replace the fill choice, rather than appending a second choice."""
    for child in list(properties):
        if child.tag.startswith('{'+A+'}') and child.tag.rsplit('}',1)[-1] in FILL_NAMES:
            properties.remove(child)
    fill=ET.Element(f'{{{A}}}solidFill')
    ET.SubElement(fill,f'{{{A}}}{"schemeClr" if scheme else "srgbClr"}',{'val':color})
    kind=properties.tag.rsplit('}',1)[-1]
    if kind=='tcPr':
        index=next((i for i,child in enumerate(properties) if child.tag.rsplit('}',1)[-1] in ('headers','extLst')),len(properties))
    elif kind=='ln':
        index=0
    elif kind=='rPr':
        index=1 if len(properties) and properties[0].tag==f'{{{A}}}ln' else 0
    elif kind=='spPr':
        index=next((i for i,child in enumerate(properties) if child.tag.rsplit('}',1)[-1] in ('ln','effectLst','effectDag','scene3d','sp3d','extLst')),len(properties))
    else:
        raise ValueError(f'Unsupported DrawingML fill container: {kind}')
    properties.insert(index,fill)
    return fill


def drawingml_errors(root):
    """Check concrete repair-prone mistakes without claiming full XSD validation."""
    errors=[]
    for node in root.iter():
        if node.tag not in {f'{{{A}}}{name}' for name in ('tcPr','rPr','ln','spPr')}:
            continue
        children=[child.tag.rsplit('}',1)[-1] for child in node]
        if sum(name in FILL_NAMES for name in children)>1:
            errors.append('Несколько взаимоисключающих заливок в '+node.tag.rsplit('}',1)[-1])
        if node.tag==f'{{{A}}}tcPr':
            fill=next((i for i,name in enumerate(children) if name in FILL_NAMES),None)
            if fill is not None and any(name not in ('headers','extLst') for name in children[fill+1:]):
                errors.append('Неверный порядок элементов заливки ячейки')
    return errors
