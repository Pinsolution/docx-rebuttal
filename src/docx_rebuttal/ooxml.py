"""Low-level lossless OOXML ZIP & ElementTree utilities for Word and WPS .docx files."""

from __future__ import annotations

import os
import re
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from .models import DocxLockedError, DocxRebuttalError

# Standard Word / WPS OOXML namespaces
NAMESPACES: dict[str, str] = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "w16cid": "http://schemas.microsoft.com/office/word/2016/wordml/cid",
    "w16cex": "http://schemas.microsoft.com/office/word/2018/wordml/cex",
    "w16se": "http://schemas.microsoft.com/office/word/2015/wordml/symex",
    "w16sdtdh": "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "v": "urn:schemas-microsoft-com:vml",
    "o": "urn:schemas-microsoft-com:office:office",
    "w10": "urn:schemas-microsoft-com:office:word",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "wp14": "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
    "wpc": "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
    "wpg": "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    "wpi": "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
    "wne": "http://schemas.microsoft.com/office/word/2006/wordml",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "wpsCustomData": "http://www.wps.cn/officeDocument/2013/wpsCustomData",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "cx": "http://schemas.microsoft.com/office/drawing/2014/chartex",
}

XML_NS = "http://www.w3.org/XML/1998/namespace"
XML_SPACE = f"{{{XML_NS}}}space"

CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
PACKAGE_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
REL_COMMENTS_EXTENDED = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended"
REL_PEOPLE = "http://schemas.microsoft.com/office/2011/relationships/people"

CT_COMMENTS = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
CT_COMMENTS_EXTENDED = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"
)
CT_PEOPLE = "application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"

XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'

_ROOT_TAG_RE = re.compile(r"<([A-Za-z_][A-Za-z0-9_.:-]*)(\s[^>]*?)?(/?)>", re.DOTALL)
_XMLNS_DECL_RE = re.compile(r"""xmlns:([A-Za-z_][A-Za-z0-9_.-]*)\s*=\s*["']([^"']+)["']""")
_HEX8_RE = re.compile(r"^[0-9A-Fa-f]{8}$")


def register_all_namespaces() -> None:
    """Register all standard OOXML prefixes with ElementTree."""
    for prefix, uri in NAMESPACES.items():
        ET.register_namespace(prefix, uri)


register_all_namespaces()


def qn(prefix: str, local: str) -> str:
    """Build Clark-notation tag or attribute name `{uri}local`."""
    return f"{{{NAMESPACES[prefix]}}}{local}"


def extract_root_xmlns(raw_xml: bytes) -> dict[str, str]:
    """Extract all `xmlns:prefix="uri"` bindings declared on the root opening tag."""
    text = raw_xml.decode("utf-8", errors="replace")
    pos = 0
    if text.startswith("\ufeff"):
        pos = 1
    if text.startswith("<?xml", pos):
        end_decl = text.find("?>", pos)
        if end_decl != -1:
            pos = end_decl + 2
    match = _ROOT_TAG_RE.search(text, pos)
    if not match:
        return {}
    attrs_blob = match.group(2) or ""
    result: dict[str, str] = {}
    for pfx, uri in _XMLNS_DECL_RE.findall(attrs_blob):
        result[pfx] = uri
    return result


def parse_xml_bytes(raw_xml: bytes) -> tuple[ET.Element, dict[str, str]]:
    """Parse an OOXML part while capturing and registering its root xmlns map."""
    ns_map = extract_root_xmlns(raw_xml)
    for prefix, uri in ns_map.items():
        if prefix != "xml":
            ET.register_namespace(prefix, uri)
    try:
        root = ET.fromstring(raw_xml)
    except ET.ParseError as exc:
        raise DocxRebuttalError(f"Malformed XML in .docx archive: {exc}") from exc
    return root, ns_map


def serialize_xml_part(
    root: ET.Element,
    original_ns_map: dict[str, str] | None = None,
    ensure_prefixes: Iterable[str] = (),
) -> bytes:
    """Serialize an OOXML part with Word-compatible declaration and preserved root xmlns bindings.

    Crucially, Word refuses to open an XML part if `mc:Ignorable` lists any prefix
    whose `xmlns:<prefix>` binding was stripped by ElementTree during serialization.
    """
    register_all_namespaces()
    combined_ns: dict[str, str] = {}
    if original_ns_map:
        for pfx, uri in original_ns_map.items():
            combined_ns[pfx] = uri
            if pfx != "xml":
                ET.register_namespace(pfx, uri)
    for pfx in ensure_prefixes:
        if pfx in NAMESPACES and pfx not in combined_ns:
            combined_ns[pfx] = NAMESPACES[pfx]

    mc_ignorable_attr = qn("mc", "Ignorable")
    ignorable_val = root.get(mc_ignorable_attr)
    if ignorable_val:
        ignorable_prefixes = ignorable_val.split()
        for pfx in ignorable_prefixes:
            if pfx not in combined_ns and pfx in NAMESPACES:
                combined_ns[pfx] = NAMESPACES[pfx]

    xml_body = ET.tostring(root, encoding="unicode")

    # Re-inject any original or mc:Ignorable root xmlns declarations dropped by ElementTree
    if combined_ns:
        match = _ROOT_TAG_RE.match(xml_body)
        if match:
            tag_name = match.group(1)
            attrs_blob = match.group(2) or ""
            self_close = match.group(3) or ""
            present_prefixes = {pfx for pfx, _ in _XMLNS_DECL_RE.findall(attrs_blob)}
            missing_decls = [
                f' xmlns:{pfx}="{uri}"'
                for pfx, uri in combined_ns.items()
                if pfx not in present_prefixes and pfx != "xml"
            ]
            if missing_decls:
                new_open = f"<{tag_name}{attrs_blob}{''.join(missing_decls)}{self_close}>"
                xml_body = new_open + xml_body[match.end() :]

    return (XML_DECLARATION + xml_body).encode("utf-8")


def serialize_default_ns_xml(root: ET.Element, default_ns: str) -> bytes:
    """Serialize `[Content_Types].xml` or `.rels` with an unprefixed default namespace."""
    def _strip_ns(elem: ET.Element) -> ET.Element:
        tag = elem.tag
        if tag.startswith(f"{{{default_ns}}}"):
            tag = tag[len(default_ns) + 2 :]
        clean_elem = ET.Element(tag, dict(elem.attrib))
        clean_elem.text = elem.text
        clean_elem.tail = elem.tail
        for child in elem:
            clean_elem.append(_strip_ns(child))
        return clean_elem

    stripped = _strip_ns(root)
    stripped.set("xmlns", default_ns)
    xml_body = ET.tostring(stripped, encoding="unicode")
    return (XML_DECLARATION + xml_body).encode("utf-8")


def is_valid_para_id(value: str | None) -> bool:
    """Check whether `value` is a valid `[MS-DOCX]` 8-char hex paraId (`0 < id < 0x80000000`)."""
    if not value or not _HEX8_RE.match(value):
        return False
    num = int(value, 16)
    return 0 < num < 0x80000000


class ParaIdAllocator:
    """Deterministic, collision-free `[MS-DOCX]` 8-digit uppercase hex `w14:paraId` allocator."""

    def __init__(self, used_ids: Iterable[str] = (), seed: int = 0x24A10001) -> None:
        self._used: set[str] = {uid.upper() for uid in used_ids if uid}
        self._counter = max(0x10000001, seed & 0x7FFFFFFE)

    def register(self, para_id: str | None) -> None:
        if para_id:
            self._used.add(para_id.upper())

    def scan_element(self, root: ET.Element | None) -> None:
        if root is None:
            return
        attr_para = qn("w14", "paraId")
        attr_text = qn("w14", "textId")
        attr_w15_para = qn("w15", "paraId")
        attr_w15_parent = qn("w15", "paraIdParent")
        for elem in root.iter():
            for attr in (attr_para, attr_text, attr_w15_para, attr_w15_parent):
                val = elem.get(attr)
                if val:
                    self._used.add(val.upper())

    def allocate(self) -> str:
        """Allocate a fresh 8-char uppercase hex ID strictly within `(0, 0x80000000)`."""
        while True:
            # Step with an odd multiplier mod 0x6FFFFFFF + 0x10000000 for clean visual distinctness
            candidate_int = 0x10000000 + (self._counter % 0x6FFFFFFE)
            self._counter += 0x0013579B
            candidate = f"{candidate_int:08X}"
            if candidate not in self._used:
                self._used.add(candidate)
                return candidate


def check_output_writable(path: Path) -> None:
    """Check whether `path` is locked by Word/WPS before attempting to write."""
    if path.exists():
        try:
            with open(path, "r+b"):
                pass
        except PermissionError as exc:
            raise DocxLockedError(
                f"Target file '{path}' is currently locked (likely open in Microsoft Word or WPS Office). "
                f"Close the document in Word/WPS or write to a new '-o' filename."
            ) from exc
    else:
        parent = path.parent
        if parent and not parent.exists():
            parent.mkdir(parents=True, exist_ok=True)


@dataclass
class _ArchiveEntry:
    info: zipfile.ZipInfo | None
    filename: str
    data: bytes
    modified: bool = False


class DocxPackage:
    """In-memory lossless `.docx` archive preserving untouched parts byte-for-byte."""

    def __init__(self, entries: list[_ArchiveEntry], source_path: Path | None = None) -> None:
        self._entries: list[_ArchiveEntry] = entries
        self._index: dict[str, _ArchiveEntry] = {e.filename: e for e in entries}
        self.source_path = source_path
        self.bootstrapped_parts: list[str] = []

    @classmethod
    def open(cls, path: str | Path) -> DocxPackage:
        docx_path = Path(path)
        if not docx_path.exists():
            raise DocxRebuttalError(f"Input .docx file does not exist: {docx_path}")
        try:
            with zipfile.ZipFile(docx_path, "r") as zf:
                entries = [
                    _ArchiveEntry(info=info, filename=info.filename, data=zf.read(info.filename))
                    for info in zf.infolist()
                ]
        except zipfile.BadZipFile as exc:
            raise DocxRebuttalError(f"File is not a valid .docx ZIP archive: {docx_path}") from exc

        pkg = cls(entries=entries, source_path=docx_path)
        if not pkg.has_part("word/document.xml"):
            raise DocxRebuttalError(
                f"Invalid .docx archive '{docx_path}': missing 'word/document.xml'."
            )
        return pkg

    def namelist(self) -> list[str]:
        return [e.filename for e in self._entries]

    def has_part(self, part_name: str) -> bool:
        return part_name in self._index

    def read_bytes(self, part_name: str) -> bytes:
        if part_name not in self._index:
            raise KeyError(f"Archive part not found: {part_name}")
        return self._index[part_name].data

    def write_bytes(self, part_name: str, data: bytes) -> None:
        if part_name in self._index:
            entry = self._index[part_name]
            entry.data = data
            entry.modified = True
        else:
            entry = _ArchiveEntry(info=None, filename=part_name, data=data, modified=True)
            self._entries.append(entry)
            self._index[part_name] = entry

    def read_xml(self, part_name: str) -> tuple[ET.Element, dict[str, str]]:
        return parse_xml_bytes(self.read_bytes(part_name))

    def write_xml(
        self,
        part_name: str,
        root: ET.Element,
        original_ns_map: dict[str, str] | None = None,
        ensure_prefixes: Iterable[str] = (),
    ) -> None:
        raw = serialize_xml_part(
            root, original_ns_map=original_ns_map, ensure_prefixes=ensure_prefixes
        )
        self.write_bytes(part_name, raw)

    def ensure_content_type_override(self, part_name: str, content_type: str) -> None:
        """Ensure `[Content_Types].xml` declares an `<Override>` for `part_name`."""
        ct_path = "[Content_Types].xml"
        if not self.has_part(ct_path):
            raise DocxRebuttalError("Invalid .docx archive: missing '[Content_Types].xml'.")
        root = ET.fromstring(self.read_bytes(ct_path))
        normalized = part_name if part_name.startswith("/") else f"/{part_name}"
        for child in root:
            if child.tag.endswith("Override") and child.get("PartName") == normalized:
                return
        override = ET.SubElement(root, f"{{{CONTENT_TYPES_NS}}}Override")
        override.set("PartName", normalized)
        override.set("ContentType", content_type)
        self.write_bytes(ct_path, serialize_default_ns_xml(root, CONTENT_TYPES_NS))

    def ensure_document_relationship(self, rel_type: str, target: str) -> str:
        """Ensure `word/_rels/document.xml.rels` contains `(rel_type, target)`."""
        rels_path = "word/_rels/document.xml.rels"
        if self.has_part(rels_path):
            root = ET.fromstring(self.read_bytes(rels_path))
        else:
            root = ET.Element(f"{{{PACKAGE_RELS_NS}}}Relationships")

        used_ids: set[str] = set()
        max_num = 0
        for child in root:
            if child.tag.endswith("Relationship"):
                rid = child.get("Id", "")
                used_ids.add(rid)
                if rid.startswith("rId") and rid[3:].isdigit():
                    max_num = max(max_num, int(rid[3:]))
                if child.get("Type") == rel_type:
                    return rid

        new_rid = f"rId{max_num + 1}"
        while new_rid in used_ids:
            max_num += 1
            new_rid = f"rId{max_num + 1}"

        rel = ET.SubElement(root, f"{{{PACKAGE_RELS_NS}}}Relationship")
        rel.set("Id", new_rid)
        rel.set("Type", rel_type)
        rel.set("Target", target)
        self.write_bytes(rels_path, serialize_default_ns_xml(root, PACKAGE_RELS_NS))
        return new_rid

    def ensure_comments_xml(self) -> tuple[ET.Element, dict[str, str]]:
        """Return parsed `word/comments.xml`, bootstrapping it cleanly if absent."""
        part = "word/comments.xml"
        if not self.has_part(part):
            bootstrap = (
                XML_DECLARATION
                + f'<w:comments xmlns:mc="{NAMESPACES["mc"]}" '
                + f'xmlns:r="{NAMESPACES["r"]}" '
                + f'xmlns:w="{NAMESPACES["w"]}" '
                + f'xmlns:w14="{NAMESPACES["w14"]}" '
                + f'xmlns:w15="{NAMESPACES["w15"]}" '
                + 'mc:Ignorable="w14 w15"/>'
            ).encode("utf-8")
            self.write_bytes(part, bootstrap)
            self.ensure_document_relationship(REL_COMMENTS, "comments.xml")
            self.ensure_content_type_override("/word/comments.xml", CT_COMMENTS)
            self.bootstrapped_parts.append(part)
        return self.read_xml(part)

    def ensure_comments_extended_xml(self) -> tuple[ET.Element, dict[str, str]]:
        """Return parsed `word/commentsExtended.xml`, bootstrapping it cleanly if absent."""
        part = "word/commentsExtended.xml"
        if not self.has_part(part):
            bootstrap = (
                XML_DECLARATION
                + f'<w15:commentsEx xmlns:mc="{NAMESPACES["mc"]}" '
                + f'xmlns:w15="{NAMESPACES["w15"]}" '
                + 'mc:Ignorable="w15"/>'
            ).encode("utf-8")
            self.write_bytes(part, bootstrap)
            self.ensure_document_relationship(REL_COMMENTS_EXTENDED, "commentsExtended.xml")
            self.ensure_content_type_override("/word/commentsExtended.xml", CT_COMMENTS_EXTENDED)
            self.bootstrapped_parts.append(part)
        return self.read_xml(part)

    def ensure_people_xml(self) -> tuple[ET.Element, dict[str, str]]:
        """Return parsed `word/people.xml`, bootstrapping it cleanly if absent."""
        part = "word/people.xml"
        if not self.has_part(part):
            bootstrap = (
                XML_DECLARATION
                + f'<w15:people xmlns:mc="{NAMESPACES["mc"]}" '
                + f'xmlns:w15="{NAMESPACES["w15"]}" '
                + 'mc:Ignorable="w15"/>'
            ).encode("utf-8")
            self.write_bytes(part, bootstrap)
            self.ensure_document_relationship(REL_PEOPLE, "people.xml")
            self.ensure_content_type_override("/word/people.xml", CT_PEOPLE)
            self.bootstrapped_parts.append(part)
        return self.read_xml(part)

    def save(self, output_path: str | Path) -> Path:
        """Atomically write the `.docx` archive, keeping untouched parts byte-identical."""
        dest = Path(output_path)
        check_output_writable(dest)

        fd, tmp_name = tempfile.mkstemp(
            prefix=".docx_rebuttal_",
            suffix=".tmp.docx",
            dir=str(dest.parent if dest.parent.exists() else Path.cwd()),
        )
        os.close(fd)
        tmp_path = Path(tmp_name)
        try:
            with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                for entry in self._entries:
                    if entry.info is not None and not entry.modified:
                        # Preserve original ZipInfo metadata and exact uncompressed/compressed semantics
                        zi = zipfile.ZipInfo(
                            filename=entry.info.filename,
                            date_time=entry.info.date_time,
                        )
                        zi.compress_type = entry.info.compress_type
                        zi.external_attr = entry.info.external_attr
                        zi.create_system = entry.info.create_system
                        zf.writestr(zi, entry.data)
                    else:
                        zf.writestr(entry.filename, entry.data, compress_type=zipfile.ZIP_DEFLATED)
            os.replace(tmp_path, dest)
        except PermissionError as exc:
            if tmp_path.exists():
                tmp_path.unlink(missing_ok=True)
            raise DocxLockedError(
                f"Cannot overwrite '{dest}' because it is open in Word or WPS Office. "
                f"Please close the file and try again."
            ) from exc
        except Exception:
            if tmp_path.exists():
                tmp_path.unlink(missing_ok=True)
            raise
        return dest
