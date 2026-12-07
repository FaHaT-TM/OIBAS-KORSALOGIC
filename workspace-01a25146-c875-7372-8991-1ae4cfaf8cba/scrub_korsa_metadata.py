from __future__ import annotations

from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from xml.etree import ElementTree as ET
import os
import posixpath
import tempfile

ROOT = Path('/home/user/OIBAS_KORSALOGIC_T1')

# Office package property namespaces.  The files keep their schema roots, but
# every property value is removed so the Info/Properties panels remain blank.
CORE_NS = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties'
DC_NS = 'http://purl.org/dc/elements/1.1/'
DCTERMS_NS = 'http://purl.org/dc/terms/'
DCTYPE_NS = 'http://purl.org/dc/dcmitype/'
XSI_NS = 'http://www.w3.org/2001/XMLSchema-instance'
APP_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties'
VT_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'
REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'

for prefix, uri in [
    ('cp', CORE_NS), ('dc', DC_NS), ('dcterms', DCTERMS_NS),
    ('dcmitype', DCTYPE_NS), ('xsi', XSI_NS), ('', APP_NS),
    ('vt', VT_NS), ('rel', REL_NS), ('ct', CT_NS),
]:
    ET.register_namespace(prefix, uri)

CUSTOM_PART = 'docProps/custom.xml'


def _xml_bytes(root: ET.Element) -> bytes:
    return ET.tostring(root, encoding='UTF-8', xml_declaration=True)


def _blank_property_part(data: bytes, part_name: str) -> bytes:
    root = ET.fromstring(data)
    root.text = None
    root.tail = None
    root.attrib.clear()

    # HeadingPairs/TitlesOfParts contain lists of headings and sheet names,
    # not user content. Remove those value-bearing structures altogether.
    if part_name == 'docProps/app.xml':
        for child in list(root):
            local = child.tag.rsplit('}', 1)[-1]
            if local in {'HeadingPairs', 'TitlesOfParts'}:
                root.remove(child)
            else:
                child.clear()
    else:
        # Core properties are scalar fields (title, author, description,
        # keywords, etc.). Keep the string fields present but empty. Date and
        # numeric fields are removed rather than left as invalid empty values.
        for child in list(root):
            local = child.tag.rsplit('}', 1)[-1]
            if local in {'created', 'modified', 'revision'}:
                root.remove(child)
            else:
                child.clear()
    return _xml_bytes(root)


def _remove_custom_relationships(data: bytes) -> bytes:
    root = ET.fromstring(data)
    changed = False
    for rel in list(root):
        target = rel.get('Target', '').replace('\\', '/')
        resolved = posixpath.normpath(posixpath.join('', target)).lstrip('./')
        rel_type = rel.get('Type', '').lower()
        if resolved == CUSTOM_PART or resolved.endswith('/' + CUSTOM_PART) or rel_type.endswith('/custom-properties'):
            root.remove(rel)
            changed = True
    return _xml_bytes(root) if changed else data


def _remove_custom_content_type(data: bytes) -> bytes:
    root = ET.fromstring(data)
    changed = False
    for item in list(root):
        if item.tag.rsplit('}', 1)[-1] == 'Override' and item.get('PartName', '').lstrip('/') == CUSTOM_PART:
            root.remove(item)
            changed = True
    return _xml_bytes(root) if changed else data


def _scrub_ooxml(path: Path) -> None:
    temp = path.with_name(path.name + '.metadata-clean.tmp')
    with ZipFile(path, 'r') as source, ZipFile(temp, 'w', ZIP_DEFLATED) as target:
        for info in source.infolist():
            name = info.filename
            if name == CUSTOM_PART:
                continue
            data = source.read(name)
            if name in {'docProps/core.xml', 'docProps/app.xml'}:
                data = _blank_property_part(data, name)
            elif name == '_rels/.rels':
                data = _remove_custom_relationships(data)
            elif name == '[Content_Types].xml':
                data = _remove_custom_content_type(data)
            target.writestr(info, data)
    os.replace(temp, path)
    with ZipFile(path, 'r') as check:
        assert CUSTOM_PART not in check.namelist(), f'Custom properties remain: {path}'
        for part_name in ('docProps/core.xml', 'docProps/app.xml'):
            if part_name not in check.namelist():
                continue
            root = ET.fromstring(check.read(part_name))
            for element in root.iter():
                assert not (element.text or '').strip(), f'Nonblank OOXML property in {path}:{part_name}'
                assert not element.attrib, f'OOXML property attributes remain in {path}:{part_name}'


def _scrub_pdf(path: Path) -> None:
    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import IndirectObject, NameObject

    reader = PdfReader(path, strict=False)
    if reader.is_encrypted:
        raise RuntimeError(f'Encrypted PDF needs manual handling: {path}')
    page_count = len(reader.pages)
    page_text = [page.extract_text() or '' for page in reader.pages]
    page_boxes = [tuple(float(v) for v in page.mediabox) for page in reader.pages]

    writer = PdfWriter()
    writer.clone_document_from_reader(reader)
    # Remove the complete document-info dictionary (Author, Creator, Producer,
    # Title, Subject, dates, keywords, and any additional Info keys).
    writer.metadata = None
    writer._ID = None

    # Remove XMP metadata from the catalog and null its object as well, so the
    # original producer/creator text is not left as an unreferenced PDF object.
    metadata_ref = writer.root_object.get(NameObject('/Metadata'))
    if isinstance(metadata_ref, IndirectObject):
        writer._objects[metadata_ref.idnum - 1] = None
    writer.root_object.pop(NameObject('/Metadata'), None)

    temp = path.with_name(path.name + '.metadata-clean.tmp')
    writer.write(temp)
    check = PdfReader(temp, strict=False)
    if len(check.pages) != page_count:
        temp.unlink(missing_ok=True)
        raise AssertionError(f'Page count changed while cleaning metadata: {path}')
    if [page.extract_text() or '' for page in check.pages] != page_text:
        temp.unlink(missing_ok=True)
        raise AssertionError(f'Visible/extractable PDF text changed while cleaning metadata: {path}')
    cleaned_boxes = [tuple(float(v) for v in page.mediabox) for page in check.pages]
    if any(abs(a - b) > 1e-3 for before, after in zip(page_boxes, cleaned_boxes) for a, b in zip(before, after)):
        temp.unlink(missing_ok=True)
        raise AssertionError(f'PDF page size changed while cleaning metadata: {path}')
    if check.metadata is not None or check.xmp_metadata is not None or check.trailer['/Root'].get('/Metadata') is not None or check.trailer.get('/ID') is not None:
        temp.unlink(missing_ok=True)
        raise AssertionError(f'PDF metadata remains after cleanup: {path}')
    os.replace(temp, path)


def main() -> dict:
    if not ROOT.exists():
        raise FileNotFoundError(ROOT)
    office = [p for p in ROOT.rglob('*') if p.suffix.lower() in {'.docx', '.xlsx', '.pptx', '.docm', '.xlsm', '.pptm'}]
    pdfs = list(ROOT.rglob('*.pdf'))
    for path in office:
        _scrub_ooxml(path)
    for path in pdfs:
        _scrub_pdf(path)
    return {'office_packages_cleaned': len(office), 'pdfs_cleaned': len(pdfs)}


if __name__ == '__main__':
    print(main())
