"""Read presentation order, text, notes and embedded OLE relationships using OOXML."""
import posixpath
import xml.etree.ElementTree as ET
import zipfile
import struct
import uuid

# Origin95.Graph CLSID observed in the installed COM registry and reference files.
ORIGIN_GRAPH_CLSID = '64cc80b2-4fa1-4f7b-9d6f-1bfacf5715dc'


def origin_payload(data, prog_id):
    if not prog_id.startswith('Origin'):
        return False
    try:
        size=1<<struct.unpack_from('<H',data,30)[0]
        first=struct.unpack_from('<I',data,48)[0]
        offset=(first+1)*size
        actual=str(uuid.UUID(bytes_le=data[offset+80:offset+96]))
        expected=ORIGIN_GRAPH_CLSID
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT,prog_id+'\\CLSID') as key:
                expected=str(uuid.UUID(winreg.QueryValue(key,None).strip('{}')))
        except (ImportError,OSError):
            pass
        return actual==expected
    except (ValueError,struct.error,OverflowError):
        return False

NS = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}


def xml_part(z, part):
    root = ET.fromstring(z.read(part))
    mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
    def normalize(parent):
        for child in list(parent):
            if child.tag == '{' + mc + '}AlternateContent':
                branch = child.find('{' + mc + '}Fallback')
                if branch is None:
                    branch = child.find('{' + mc + '}Choice')
                at = list(parent).index(child)
                parent.remove(child)
                if branch is not None:
                    for offset, item in enumerate(list(branch)):
                        parent.insert(at+offset,item)
                        normalize(item)
            else:
                normalize(child)
    normalize(root)
    return root


def relationships(z, part):
    folder, name = posixpath.split(part)
    path = posixpath.join(folder, '_rels', name + '.rels')
    if path not in z.namelist():
        return {}
    result = {}
    for rel in ET.fromstring(z.read(path)):
        target = rel.attrib['Target']
        external = rel.get('TargetMode') == 'External'
        result[rel.attrib['Id']] = dict(type=rel.attrib['Type'], external=external,
            target=target if external else posixpath.normpath(
                target.lstrip('/') if target.startswith('/') else posixpath.join(folder, target)))
    return result


def ordered_parts(z):
    rels = relationships(z, 'ppt/presentation.xml')
    root = ET.fromstring(z.read('ppt/presentation.xml'))
    return [rels[node.attrib['{' + NS['r'] + '}id']]['target']
            for node in root.findall('p:sldIdLst/p:sldId', NS)]


def paragraphs(root):
    """Runs form words; a:br forms a line break. XML entities are decoded by ET."""
    result = []
    for para in root.findall('.//a:p', NS):
        text = ''.join((node.text or '') if node.tag == '{' + NS['a'] + '}t' else '\n'
                       for node in para.iter()
                       if node.tag in ('{' + NS['a'] + '}t', '{' + NS['a'] + '}br'))
        if text.strip():
            result.append(text)
    return result


def read_pages(path):
    pages = []
    with zipfile.ZipFile(path) as z:
        for part in ordered_parts(z):
            root = xml_part(z, part)
            rels = relationships(z, part)
            lines = []
            for rel in rels.values():
                if rel['type'].endswith('/notesSlide') and not rel['external']:
                    notes = xml_part(z, rel['target'])
                    for shape in notes.findall('.//p:sp', NS):
                        if shape.find('.//p:ph[@type="sldNum"]', NS) is None:
                            lines.extend('\n'.join(paragraphs(shape)).splitlines())
            lines = [s.strip() for s in lines if s.strip()]
            keys, errors = [], []
            for i, line in enumerate(lines):
                if line.startswith('txt2deck '):
                    try:
                        n = int(line.split()[1])
                        keys = lines[i + 1:i + 1 + n]
                        if n < 0 or len(keys) != n or len(set(keys)) != n:
                            errors.append('invalid graph marker count')
                    except (ValueError, IndexError):
                        errors.append('invalid graph marker')
                    break
            ole = []
            for node in root.findall('.//p:oleObj', NS):
                rid = node.get('{' + NS['r'] + '}id')
                rel = rels.get(rid)
                if not rel or rel['external'] or rel['target'] not in z.namelist():
                    errors.append('missing or external OLE relationship')
                    continue
                data = z.read(rel['target'])
                if not data.startswith(bytes.fromhex('d0cf11e0a1b11ae1')):
                    errors.append('invalid OLE compound file')
                if not origin_payload(data,node.get('progId','')):
                    errors.append('OLE is not an embedded Origin graph')
                if node.find('p:embed',NS) is None:
                    errors.append('OLE graph is linked rather than embedded')
                ole.append(rel['target'])
            pages.append(dict(part=part, texts=paragraphs(root), keys=keys, ole=ole,
                              errors=errors))
    return pages


def check_structure(path, planned_slides=None):
    pages = read_pages(path)
    errors, seen = [], set()
    for i, page in enumerate(pages, 1):
        errors.extend(f'page {i}: {e}' for e in page['errors'])
        if len(page['ole'])!=len(set(page['ole'])):
            errors.append(f'page {i}: two frames reference the same embedded graph')
        keys = frozenset(page['keys'])
        if keys:
            if keys in seen:
                errors.append(f'page {i}: duplicate graph page')
            seen.add(keys)
            if len(page['ole']) != len(keys):
                errors.append(f'page {i}: OLE count differs from marker count')
        if planned_slides is not None and i <= len(planned_slides):
            want = frozenset(it['graph'] for it in planned_slides[i - 1].get('items', []))
            if keys != want:
                errors.append(f'page {i}: graph keys/order differ from plan')
    if planned_slides is not None and len(pages) != len(planned_slides):
        errors.append('presentation page count differs from plan')
    return errors
