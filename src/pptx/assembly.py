"""Assemble a new presentation from selected pages of one or more source decks.

This module provides the :func:`assemble_presentation` entry point.  Unlike
``Slides.add_slide()``, which only creates a fresh slide from a layout, this module copies
the actual slide content -- text, shapes, pictures, and internal slide-jump actions -- from
the source package together with the slide layout, master, and theme it depends on.
"""

from __future__ import annotations

import contextlib
import io
import os
import posixpath
import re
import zipfile
import zlib
from dataclasses import asdict, dataclass, field
from typing import Any, Dict, Iterable, List, Mapping, Optional, Sequence, Tuple

from lxml import etree
from PIL import Image as PILImage

from pptx.opc.constants import CONTENT_TYPE as CT
from pptx.opc.constants import RELATIONSHIP_TARGET_MODE as RTM
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement

__all__ = [
    "AssemblyReport",
    "DeliveredPage",
    "LinkFailure",
    "RejectedPage",
    "SourceProblem",
    "assemble",
    "assemble_presentation",
]


_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_VML_REL_NS = "urn:schemas-microsoft-com:office:office"
_REL_ATTRS = {
    f"{{{_REL_NS}}}{name}"
    for name in ("id", "embed", "link", "pict", "dm", "lo", "qs", "cs", "href")
}
_REL_ATTRS.add(f"{{{_VML_REL_NS}}}relid")

_IMAGE_CONTENT_TYPES = {
    CT.BMP,
    CT.GIF,
    CT.JPEG,
    CT.PNG,
    CT.TIFF,
    CT.X_EMF,
    CT.X_WMF,
    CT.MS_PHOTO,
}


# ---------------------------------------------------------------------------
# report types
# ---------------------------------------------------------------------------


@dataclass
class DeliveredPage:
    """A selected source page that was placed in the assembled presentation."""

    source: str
    page: int
    output_page: int

    def as_dict(self) -> Dict[str, Any]:
        return asdict(self)

    def __getitem__(self, key: str) -> Any:
        return getattr(self, key)


@dataclass
class RejectedPage:
    """A selected source page that could not be restored."""

    source: str
    page: int
    reason: str
    member: Optional[str] = None
    reference: Optional[str] = None

    def as_dict(self) -> Dict[str, Any]:
        return asdict(self)

    def __getitem__(self, key: str) -> Any:
        return getattr(self, key)


@dataclass
class SourceProblem:
    """A source package that could not supply any pages."""

    source: str
    reason: str
    member: Optional[str] = None

    def as_dict(self) -> Dict[str, Any]:
        return asdict(self)

    def __getitem__(self, key: str) -> Any:
        return getattr(self, key)


@dataclass
class LinkFailure:
    """A shape click-action whose original target could not be carried over."""

    source: str
    page: int
    shape: str
    target: str
    reason: str
    output_page: Optional[int] = None
    shape_id: Optional[int] = None
    member: Optional[str] = None

    def as_dict(self) -> Dict[str, Any]:
        return asdict(self)

    def __getitem__(self, key: str) -> Any:
        return getattr(self, key)


@dataclass
class AssemblyReport:
    """Outcome of an assembly request.

    ``delivered`` contains one entry per page written to the output, in output order.
    ``rejected`` accounts for selected pages that could not be restored.  ``source_problems``
    reports packages that were entirely unreadable (for example, an unreadable ZIP directory),
    and ``link_failures`` reports slide-jump actions that had to be dropped.
    """

    output_path: Optional[str] = None
    written: bool = False
    delivered: List[DeliveredPage] = field(default_factory=list)
    rejected: List[RejectedPage] = field(default_factory=list)
    source_problems: List[SourceProblem] = field(default_factory=list)
    link_failures: List[LinkFailure] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        """True when every selected page was delivered and every link was carried over."""
        return not (self.rejected or self.source_problems or self.link_failures)

    @property
    def has_errors(self) -> bool:
        """True when a page or source could not be delivered."""
        return bool(self.rejected or self.source_problems)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "output_path": self.output_path,
            "written": self.written,
            "delivered": [p.as_dict() for p in self.delivered],
            "rejected": [p.as_dict() for p in self.rejected],
            "source_problems": [p.as_dict() for p in self.source_problems],
            "link_failures": [p.as_dict() for p in self.link_failures],
        }

    def __getitem__(self, key: str) -> Any:
        if key in {
            "delivered",
            "rejected",
            "source_problems",
            "link_failures",
            "output_path",
            "written",
        }:
            return getattr(self, key)
        return self.to_dict()[key]


# ---------------------------------------------------------------------------
# internal value types
# ---------------------------------------------------------------------------


class _ResourceError(Exception):
    """A package member could not be read or parsed."""

    def __init__(self, member: str, reason: str):
        super().__init__(reason)
        self.member = member
        self.reason = reason


@dataclass
class _Rel:
    rId: str
    reltype: str
    target_ref: str
    is_external: bool
    target_partname: Optional[PackURI] = None


class _CopyError(Exception):
    """A part needed for the output could not be copied."""

    def __init__(self, member: Optional[str], reference: Optional[str], reason: str):
        super().__init__(reason)
        self.member = member
        self.reference = reference
        self.reason = reason


# ---------------------------------------------------------------------------
# low-level ZIP access
# ---------------------------------------------------------------------------


def _norm_member(name: str) -> str:
    return name.lstrip("/")


class _SourcePackage:
    """Read-only access to the physical members of one source ``.pptx`` package.

    All XML and image reads are validated here so that corrupt members are detected at the
    granularity of the page that needs them.  Nothing in the source package is ever modified.
    """

    def __init__(self, name: str, path: str):
        self.name = name
        self.path = path
        self._zip: Optional[zipfile.ZipFile] = None
        self._raw: Dict[str, bytes] = {}
        self._xml: Dict[str, etree._Element] = {}
        self.open_error: Optional[str] = None
        try:
            self._zip = zipfile.ZipFile(path, "r")
            # -- force the central directory to be read now, so an unreadable or truncated
            # -- directory is reported as a whole-source problem rather than per page.
            self._zip.infolist()
        except (zipfile.BadZipFile, OSError, ValueError, EOFError) as e:
            self.open_error = f"ZIP directory is not readable: {e}"
            self._zip = None

    def close(self) -> None:
        if self._zip is not None:
            with contextlib.suppress(Exception):
                self._zip.close()
            self._zip = None

    def has(self, member: str) -> bool:
        member = _norm_member(member)
        if self._zip is None:
            return False
        try:
            self._zip.getinfo(member)
            return True
        except KeyError:
            return False

    def read(self, member: str) -> bytes:
        """Return the bytes of `member`, raising `_ResourceError` for any read failure."""
        member = _norm_member(member)
        if member in self._raw:
            return self._raw[member]
        if self._zip is None:
            raise _ResourceError(member, self.open_error or "package could not be opened")
        try:
            data = self._zip.read(member)
        except KeyError:
            raise _ResourceError(member, "member is missing from the package")
        except (zipfile.BadZipFile, zlib.error) as e:
            raise _ResourceError(member, f"ZIP data is corrupt (CRC/compression error): {e}")
        except (OSError, ValueError, EOFError) as e:
            raise _ResourceError(member, f"member could not be read: {e}")
        self._raw[member] = data
        return data

    def xml(self, member: str) -> etree._Element:
        """Return parsed XML for `member`, raising `_ResourceError` if it cannot be parsed."""
        member = _norm_member(member)
        if member in self._xml:
            return self._xml[member]
        data = self.read(member)
        if not data or not data.strip():
            raise _ResourceError(member, "member is truncated (empty XML stream)")
        try:
            elm = parse_xml(data)
        except etree.XMLSyntaxError as e:
            raise _ResourceError(member, f"XML could not be parsed: {e}")
        self._xml[member] = elm
        return elm

    def rels(self, partname: str) -> List[_Rel]:
        """Return relationships for `partname`.

        Raises `_ResourceError` when the relationships part exists but cannot be parsed.
        A missing ``.rels`` member simply means no relationships.
        """
        if partname in ("/", ""):
            rels_member = "_rels/.rels"
        else:
            rels_member = PackURI("/" + _norm_member(partname)).rels_uri.membername
        if not self.has(rels_member):
            return []
        elm = self.xml(rels_member)
        return _parse_rels(elm, partname, rels_member)

    def validate_image(self, member: str, content_type: Optional[str]) -> None:
        """Raise `_ResourceError` if the image stream is truncated or otherwise unusable."""
        data = self.read(member)
        if not data:
            raise _ResourceError(member, "image is truncated (zero-length stream)")
        if content_type in (CT.X_EMF, CT.X_WMF):
            # -- vector formats are not decoded by Pillow; require a plausible header --
            if len(data) < 16:
                raise _ResourceError(member, "image is truncated")
            return
        try:
            with PILImage.open(io.BytesIO(data)) as im:
                im.load()
        except Exception as e:
            raise _ResourceError(member, f"image data could not be decoded: {e}")


def _iter_slide_rel_ids(
    rels_by_id: Mapping[str, _Rel],
    used: Mapping[str, Sequence[Tuple[etree._Element, bool]]],
) -> List[str]:
    """Return source rIds a copied slide must model, in a stable order.

    References found in the slide XML come first, then relationships that are required for
    the page even when no XML attribute names them (slide layout above all).
    """
    result: List[str] = list(used)
    for rId, rel in rels_by_id.items():
        if rId in result:
            continue
        if rel.reltype in (RT.SLIDE_LAYOUT,):
            result.append(rId)
    return result


def _split_target(source_partname: str, target_ref: str) -> str:
    """Return the absolute membername a relative relationship target refers to."""
    if target_ref.startswith("/"):
        return target_ref
    base = posixpath.dirname(source_partname)
    joined = posixpath.normpath(posixpath.join("/" + base, target_ref))
    return "/" + _norm_member(joined)


def _parse_rels(elm: etree._Element, source_partname: str, rels_member: str) -> List[_Rel]:
    rels: List[_Rel] = []
    for rel_elm in elm:
        if etree.QName(rel_elm).localname != "Relationship":
            continue
        rId = rel_elm.get("Id")
        reltype = rel_elm.get("Type")
        target_ref = rel_elm.get("Target")
        if rId is None or reltype is None or target_ref is None:
            raise _ResourceError(rels_member, "relationship element is missing Id, Type, or Target")
        is_external = (rel_elm.get("TargetMode") or RTM.INTERNAL) == RTM.EXTERNAL
        target_partname: Optional[PackURI] = None
        if not is_external:
            if target_ref.startswith("#"):
                # -- an intra-document reference, e.g. an OLE link; no package target --
                target_ref_abs = target_ref
            else:
                target_ref_abs = _split_target(source_partname, target_ref)
                target_partname = PackURI(target_ref_abs)
            rels.append(_Rel(rId, reltype, target_ref_abs, is_external, target_partname))
            continue
        rels.append(_Rel(rId, reltype, target_ref, is_external, None))
    return rels


def _rel_by_id(rels: Sequence[_Rel], rId: str) -> Optional[_Rel]:
    for rel in rels:
        if rel.rId == rId:
            return rel
    return None


# ---------------------------------------------------------------------------
# source presentation model
# ---------------------------------------------------------------------------


class _ContentTypes:
    """Content-type lookup for the members of one source package."""

    def __init__(self, overrides: Mapping[str, str], defaults: Mapping[str, str]):
        self._overrides = {k.lower(): v for k, v in overrides.items()}
        self._defaults = {k.lower(): v for k, v in defaults.items()}

    def __getitem__(self, member: str) -> str:
        member = "/" + _norm_member(member)
        content_type = self._overrides.get(member.lower())
        if content_type is not None:
            return content_type
        ext = posixpath.splitext(member)[1].lstrip(".").lower()
        if ext in self._defaults:
            return self._defaults[ext]
        if ext == "rels":
            return CT.OPC_RELATIONSHIPS
        if ext == "xml":
            return CT.XML
        raise KeyError(f"no content-type for member {member!r}")


def _read_content_types(pkg: _SourcePackage) -> _ContentTypes:
    elm = pkg.xml("/[Content_Types].xml")
    overrides: Dict[str, str] = {}
    defaults: Dict[str, str] = {}
    for child in elm:
        localname = etree.QName(child).localname
        if localname == "Override":
            partname = child.get("PartName")
            content_type = child.get("ContentType")
            if partname and content_type:
                overrides["/" + _norm_member(partname)] = content_type
        elif localname == "Default":
            ext = child.get("Extension")
            content_type = child.get("ContentType")
            if ext and content_type:
                defaults[ext.lower()] = content_type
    return _ContentTypes(overrides, defaults)


def _read_presentation(pkg: _SourcePackage) -> Tuple[etree._Element, _ContentTypes]:
    """Return the `p:presentation` element and content types for `pkg`."""
    content_types = _read_content_types(pkg)
    root_rels = pkg.rels("/")
    office_doc_rel = next((rel for rel in root_rels if rel.reltype == RT.OFFICE_DOCUMENT), None)
    if office_doc_rel is None:
        raise _ResourceError("/_rels/.rels", "no officeDocument relationship")
    if office_doc_rel.is_external or office_doc_rel.target_partname is None:
        raise _ResourceError("/_rels/.rels", "officeDocument relationship is not internal")
    pres_partname = office_doc_rel.target_partname
    pres_elm = pkg.xml(pres_partname)
    return pres_elm, content_types


def _slide_partnames(
    pres_elm: etree._Element, pres_partname: PackURI, pkg: _SourcePackage
) -> List[PackURI]:
    rels = pkg.rels(pres_partname)
    partnames: List[PackURI] = []
    sld_id_lst = pres_elm.find(qn("p:sldIdLst"))
    if sld_id_lst is None:
        return partnames
    for sld_id in sld_id_lst.findall(qn("p:sldId")):
        rId = sld_id.get(f"{{{_REL_NS}}}id")
        rel = _rel_by_id(rels, rId) if rId else None
        partnames.append(rel.target_partname if rel else None)  # type: ignore[arg-type]
    return partnames


def _canvas_size(pres_elm: etree._Element) -> Optional[Tuple[int, int]]:
    sld_sz = pres_elm.find(qn("p:sldSz"))
    if sld_sz is None:
        return None
    try:
        return int(sld_sz.get("cx")), int(sld_sz.get("cy"))
    except (TypeError, ValueError):
        return None


# ---------------------------------------------------------------------------
# output package construction
# ---------------------------------------------------------------------------


class _OutPart:
    """A part staged for the output package."""

    __slots__ = ("member", "content_type", "blob", "xml", "rels", "finalize")

    def __init__(
        self,
        member: str,
        content_type: str,
        blob: Optional[bytes] = None,
        xml: Optional[etree._Element] = None,
        finalize: Optional[Any] = None,
    ):
        self.member = member
        self.content_type = content_type
        self.blob = blob
        self.xml = xml
        self.rels: Dict[str, Tuple[str, str, bool]] = {}
        self.finalize = finalize

    def add_rel(self, rId: str, reltype: str, target: str, is_external: bool) -> None:
        existing = self.rels.get(rId)
        if existing is None:
            self.rels[rId] = (reltype, target, is_external)
            return
        if existing != (reltype, target, is_external):
            # -- an rId may only name one target; remap the caller's reference --
            raise _CopyError(
                self.member,
                rId,
                "relationship id is reused for two different targets",
            )

    def drop_rel(self, rId: str) -> None:
        self.rels.pop(rId, None)

    def blob_bytes(self) -> bytes:
        if self.xml is None:
            return self.blob if self.blob is not None else b""
        return etree.tostring(
            self.xml, xml_declaration=True, encoding="UTF-8", standalone=True
        )


class _OutputPackage:
    """In-memory output package with transactional part allocation."""

    def __init__(self) -> None:
        self.parts: Dict[str, _OutPart] = {}
        self.masters: List[_OutPart] = []
        self.slides: List[_OutPart] = []
        self._next_idx: Dict[str, int] = {}

    # -- part collection ----------------------------------------------------

    def add(self, part: _OutPart) -> _OutPart:
        if part.member in self.parts:
            raise _CopyError(part.member, None, "two output parts received the same name")
        self.parts[part.member] = part
        return part

    def find(self, member: str) -> Optional[_OutPart]:
        return self.parts.get(member)

    # -- naming -------------------------------------------------------------

    def allocate(self, source_member: str) -> str:
        """Return a fresh output member name modeled on `source_member`."""
        source_member = "/" + _norm_member(source_member)
        directory = posixpath.dirname(source_member)
        filename = posixpath.basename(source_member)
        stem, ext = posixpath.splitext(filename)
        prefix = re.sub(r"\d+$", "", stem) or stem
        if not prefix:
            prefix = "part"
        key = directory + "/" + prefix
        n = self._next_idx.get(key, 1)
        while True:
            member = f"{directory}/{prefix}{n}{ext}"
            if member not in self.parts:
                self._next_idx[key] = n + 1
                return member
            n += 1

    def allocate_slide(self) -> str:
        n = 1
        while f"/ppt/slides/slide{n}.xml" in self.parts:
            n += 1
        return f"/ppt/slides/slide{n}.xml"

    # -- transactions -------------------------------------------------------

    def snapshot(self) -> Tuple[Dict[str, _OutPart], int, int]:
        return dict(self.parts), len(self.masters), len(self.slides)

    def restore(self, snapshot: Tuple[Dict[str, _OutPart], int, int]) -> None:
        parts, n_masters, n_slides = snapshot
        self.parts = dict(parts)
        del self.masters[n_masters:]
        del self.slides[n_slides:]
        # -- keep counters monotonic; skipping a few part numbers is harmless --

    # -- serialization ------------------------------------------------------

    def write(self, output_path: str) -> None:
        for part in self.parts.values():
            if part.finalize is not None:
                part.finalize(part)
        with zipfile.ZipFile(
            output_path, "x", compression=zipfile.ZIP_DEFLATED, strict_timestamps=False
        ) as zf:
            zf.writestr("[Content_Types].xml", self._content_types_xml())
            zf.writestr("_rels/.rels", self._package_rels_xml())
            for member, part in self.parts.items():
                zf.writestr(member.lstrip("/"), part.blob_bytes())
                if part.rels:
                    zf.writestr(_rels_member(member), _rels_xml(member, part.rels))

    def _content_types_xml(self) -> bytes:
        ns = "http://schemas.openxmlformats.org/package/2006/content-types"
        root = etree.Element("{%s}Types" % ns, nsmap={None: ns})
        default = etree.SubElement(root, "{%s}Default" % ns)
        default.set("Extension", "rels")
        default.set("ContentType", CT.OPC_RELATIONSHIPS)
        for member in sorted(self.parts):
            part = self.parts[member]
            override = etree.SubElement(root, "{%s}Override" % ns)
            override.set("PartName", member)
            override.set("ContentType", part.content_type)
        return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    def _package_rels_xml(self) -> bytes:
        rels = {
            "rId1": (RT.OFFICE_DOCUMENT, "ppt/presentation.xml", False),
        }
        return _rels_xml("/", rels)


def _rels_member(part_member: str) -> str:
    partname = PackURI(part_member)
    return partname.rels_uri.membername


def _rels_xml(part_member: str, rels: Mapping[str, Tuple[str, str, bool]]) -> bytes:
    ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    root = etree.Element("{%s}Relationships" % ns, nsmap={None: ns})
    base_uri = "/" if part_member == "/" else PackURI(part_member).baseURI
    for rId in sorted(rels, key=_rid_sort_key):
        reltype, target, is_external = rels[rId]
        rel_elm = etree.SubElement(root, "{%s}Relationship" % ns)
        rel_elm.set("Id", rId)
        rel_elm.set("Type", reltype)
        if is_external:
            rel_elm.set("Target", target)
            rel_elm.set("TargetMode", RTM.EXTERNAL)
        else:
            rel_elm.set("Target", _relative_ref(target, base_uri))
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _rid_sort_key(rId: str) -> Tuple[int, str]:
    if rId.startswith("rId") and rId[3:].isdigit():
        return int(rId[3:]), rId
    return 10**9, rId


def _relative_ref(target_member: str, base_uri: str) -> str:
    target_member = "/" + _norm_member(target_member)
    if base_uri == "/":
        return target_member.lstrip("/")
    return posixpath.relpath(target_member, base_uri)


# ---------------------------------------------------------------------------
# relationship remapping
# ---------------------------------------------------------------------------


class _RelMapper:
    """Copies source parts into the output package, rewriting rId references as needed.

    Each output part gets its own fresh rId namespace.  The mapper records, per source part,
    a mapping from source rId to output rId so that copied XML can be rewritten correctly.
    A source part is only ever copied once, so two sources that use the same partname or the
    same image number still keep their own meaning.
    """

    def __init__(self, out: _OutputPackage):
        self._out = out
        self._copied: Dict[Tuple[int, str], _OutPart] = {}
        self._rid_maps: Dict[Tuple[int, str], Dict[str, str]] = {}
        self._reserved: Dict[int, set] = {}

    # -- public API ---------------------------------------------------------

    def copy(
        self,
        pkg: _SourcePackage,
        content_types: _ContentTypes,
        source_member: str,
    ) -> _OutPart:
        """Return the output part corresponding to `source_member` in `pkg`."""
        source_member = "/" + _norm_member(source_member)
        key = (id(pkg), source_member)
        if key in self._copied:
            return self._copied[key]
        if not pkg.has(source_member):
            raise _CopyError(source_member, None, "member is missing from the source package")
        try:
            content_type = content_types[source_member]
        except KeyError:
            raise _CopyError(source_member, None, "no content-type recorded for member")

        is_image = content_type in _IMAGE_CONTENT_TYPES
        is_xml = content_type.endswith("+xml") or content_type == CT.XML
        if not is_image and not is_xml:
            raise _CopyError(
                source_member,
                None,
                f"unsupported part content type {content_type!r} (only text, shapes, PNG "
                "images, layouts, masters, and themes are supported)",
            )

        if is_image:
            try:
                pkg.validate_image(source_member, content_type)
            except _ResourceError as e:
                raise _CopyError("/" + _norm_member(e.member), None, e.reason)
            blob = pkg.read(source_member)
            member = self._out.allocate(source_member)
            part = self._out.add(_OutPart(member, content_type, blob=blob))
            self._copied[key] = part
            return part

        try:
            elm = _clone(pkg.xml(source_member))
            source_rels = pkg.rels(source_member)
        except _ResourceError as e:
            raise _CopyError("/" + _norm_member(e.member), None, e.reason)

        member = self._out.allocate(source_member)
        part = self._out.add(_OutPart(member, content_type, xml=elm))
        self._copied[key] = part
        self._rid_maps[key] = {}

        # -- copy each related part, then create the corresponding output relationship --
        for rel in source_rels:
            if rel.is_external:
                out_target = rel.target_ref
            else:
                if rel.target_partname is None:
                    continue
                target_member = str(rel.target_partname)
                try:
                    target_part = self.copy(pkg, content_types, target_member)
                except _CopyError as e:
                    raise _CopyError(source_member, rel.target_ref, e.reason)
                out_target = target_part.member
            out_rId = self._add_rel(part, rel.reltype, out_target, rel.is_external)
            self._rid_maps[key][rel.rId] = out_rId

        return part

    def relate(
        self, part: _OutPart, reltype: str, target_member: str, is_external: bool = False
    ) -> str:
        return self._add_rel(part, reltype, target_member, is_external)

    # -- internals ----------------------------------------------------------

    def _add_rel(self, part: _OutPart, reltype: str, target: str, is_external: bool) -> str:
        # -- reuse an identical existing relationship, otherwise allocate the next rId --
        for rId, existing in part.rels.items():
            if existing == (reltype, target, is_external):
                return rId
        rId = self._next_rid(part)
        part.rels[rId] = (reltype, target, is_external)
        return rId

    def _next_rid(self, part: _OutPart) -> str:
        """Return the next output rId not already used or reserved on `part`."""
        reserved = self._reserved.setdefault(id(part), set())
        n = 1
        while f"rId{n}" in part.rels or f"rId{n}" in reserved:
            n += 1
        return f"rId{n}"


def _rewrite_rel_attrs(elm: etree._Element, rid_map: Mapping[str, str]) -> None:
    """Remap relationship-id attributes throughout `elm` in place.

    Each attribute is looked up once against the source map and written once, so swapped
    mappings (``rId1 -> rId2`` and ``rId2 -> rId1``) resolve correctly.
    """
    pending: List[Tuple[etree._Element, str, str]] = []
    for node in elm.iter():
        for attr_name in _REL_ATTRS:
            value = node.get(attr_name)
            if value is None:
                continue
            replacement = rid_map.get(value)
            if replacement is not None and replacement != value:
                pending.append((node, attr_name, replacement))
    for node, attr_name, replacement in pending:
        node.set(attr_name, replacement)


# ---------------------------------------------------------------------------
# staged source model
# ---------------------------------------------------------------------------


class _SourceDeck:
    """A source deck with its presentation model resolved."""

    def __init__(self, name: str, pkg: _SourcePackage):
        self.name = name
        self.pkg = pkg
        # -- identity of the physical file; two names for the same file share it so that
        # -- internal jump targets resolve no matter which name selected the page.
        self.file_key = os.path.abspath(pkg.path)
        self.presentation_elm: Optional[etree._Element] = None
        self.presentation_partname: Optional[PackURI] = None
        self.content_types: Optional[_ContentTypes] = None
        self.page_partnames: List[Optional[PackURI]] = []
        self.canvas: Optional[Tuple[int, int]] = None
        self.error: Optional[str] = None

    def load(self) -> None:
        if self.pkg.open_error is not None:
            self.error = self.pkg.open_error
            return
        try:
            self.presentation_elm, self.content_types = _read_presentation(self.pkg)
            root_rels = self.pkg.rels("/")
            office_doc_rel = next(
                (rel for rel in root_rels if rel.reltype == RT.OFFICE_DOCUMENT), None
            )
            if office_doc_rel is None or office_doc_rel.target_partname is None:
                raise _ResourceError("/_rels/.rels", "no officeDocument relationship")
            self.presentation_partname = office_doc_rel.target_partname
            main_type = self.content_types[self.presentation_partname]
            if main_type == CT.PML_PRES_MACRO_MAIN:
                raise _ResourceError(
                    str(self.presentation_partname),
                    "macro-enabled presentations are not supported",
                )
            if main_type not in (
                CT.PML_PRESENTATION_MAIN,
                CT.PML_TEMPLATE_MAIN,
                CT.PML_SLIDESHOW_MAIN,
            ):
                raise _ResourceError(
                    str(self.presentation_partname),
                    f"main part is not a PowerPoint presentation (content type {main_type!r})",
                )
            self.page_partnames = _slide_partnames(
                self.presentation_elm, self.presentation_partname, self.pkg
            )
            self.canvas = _canvas_size(self.presentation_elm)
        except _ResourceError as e:
            self.error = f"{e.reason} ({e.member})"

    @property
    def page_count(self) -> int:
        return len(self.page_partnames)

    def page_partname(self, page: int) -> Optional[PackURI]:
        return self.page_partnames[page - 1]


@dataclass
class _PendingJump:
    out_slide: _OutPart
    deck: _SourceDeck
    source_slide_member: str
    source_page: int
    source_rId: str
    out_rId: str
    shape_name: str
    shape_id: Optional[int]
    target_member: Optional[str]
    target_page: Optional[int]
    target_desc: str
    reason: Optional[str] = None
    broken: bool = False
    node: Optional[etree._Element] = None


class _Builder:
    """Stages output parts for selected source pages."""

    def __init__(self, out: _OutputPackage, mapper: _RelMapper):
        self._out = out
        self._mapper = mapper
        self._masters: Dict[Tuple[int, str], _OutPart] = {}
        self._layouts: Dict[Tuple[int, str], _OutPart] = {}
        self._layout_errors: Dict[Tuple[int, str], str] = {}
        self._master_errors: Dict[Tuple[int, str], str] = {}
        self._themes: Dict[Tuple[int, str], _OutPart] = {}
        self.master_entries: List[str] = []
        self.slide_rids: List[str] = []
        self.theme_parts: List[_OutPart] = []
        self.pending_jumps: List[_PendingJump] = []

    # -- transactional staging ---------------------------------------------

    def snapshot(self) -> Any:
        return (
            self._out.snapshot(),
            dict(self._mapper._copied),
            {k: dict(v) for k, v in self._mapper._rid_maps.items()},
            dict(self._masters),
            dict(self._layouts),
            dict(self._layout_errors),
            dict(self._master_errors),
            dict(self._themes),
            len(self.theme_parts),
            len(self.pending_jumps),
            {k: set(v) for k, v in self._mapper._reserved.items()},
        )

    def restore(self, snapshot: Any) -> None:
        (
            out_snapshot,
            copied,
            rid_maps,
            masters,
            layouts,
            layout_errors,
            master_errors,
            themes,
            n_themes,
            n_jumps,
            reserved,
        ) = snapshot
        self._out.restore(out_snapshot)
        self._mapper._copied = dict(copied)
        self._mapper._rid_maps = {k: dict(v) for k, v in rid_maps.items()}
        self._masters = dict(masters)
        self._layouts = dict(layouts)
        self._layout_errors = dict(layout_errors)
        self._master_errors = dict(master_errors)
        self._themes = dict(themes)
        del self.theme_parts[n_themes:]
        del self.pending_jumps[n_jumps:]
        self._mapper._reserved = {k: set(v) for k, v in reserved.items()}

    # -- page staging -------------------------------------------------------

    def stage_page(self, deck: _SourceDeck, page: int) -> _OutPart:
        pkg, content_types = deck.pkg, deck.content_types
        assert content_types is not None
        assert deck.presentation_partname is not None
        slide_member = deck.page_partname(page)
        if slide_member is None:
            raise _CopyError(None, None, "page entry does not refer to a slide part")
        slide_member = str(slide_member)
        if not pkg.has(slide_member):
            raise _CopyError(slide_member, None, "member is missing from the source package")
        try:
            source_slide_elm = pkg.xml(slide_member)
            slide_rels = pkg.rels(slide_member)
        except _ResourceError as e:
            raise _CopyError("/" + _norm_member(e.member), None, e.reason)


        # -- the layout (and, through it, the master and theme) is required before the slide
        # -- itself can be staged.
        layout_rel = next((rel for rel in slide_rels if rel.reltype == RT.SLIDE_LAYOUT), None)
        if layout_rel is None or layout_rel.is_external or layout_rel.target_partname is None:
            raise _CopyError(
                slide_member, "slideLayout", "slide has no valid slide-layout relationship"
            )
        layout_member = str(layout_rel.target_partname)
        self._stage_layout_with_master(pkg, content_types, layout_member)
        out_layout = self._layouts.get((id(pkg), layout_member))
        if out_layout is None:  # pragma: no cover - defensive
            raise _CopyError(slide_member, layout_member, "slide layout could not be staged")

        elm = _clone(source_slide_elm)
        slide_part = self._out.add(
            _OutPart(self._out.allocate_slide(), CT.PML_SLIDE, xml=elm)
        )
        self._out.slides.append(slide_part)
        self._mapper._copied[(id(pkg), slide_member)] = slide_part
        rid_map: Dict[str, str] = {}

        rels_by_id = {rel.rId: rel for rel in slide_rels}
        used = _used_rel_ids(elm)
        self._record_unidentifiable_jumps(deck, slide_part, slide_member, elm)
        for rId in _iter_slide_rel_ids(rels_by_id, used):
            uses = used.get(rId, [])
            rel = rels_by_id.get(rId)
            if rel is None:
                if all(droppable for _, droppable in uses):
                    rid_map[rId] = self._defer_broken_jump(
                        deck,
                        slide_part,
                        slide_member,
                        rId,
                        uses,
                        rId,
                        f"relationship {rId} referenced by the page is missing from "
                        "the source slide",
                    )
                    continue
                raise _CopyError(
                    slide_member,
                    rId,
                    f"relationship {rId} referenced by the page is missing from the source slide",
                )
            try:
                out_rId, _deferred = self._copy_slide_rel(
                    deck, content_types, slide_part, slide_member, rel, uses
                )
            except _CopyError as e:
                e.member = e.member or slide_member
                raise
            if out_rId is not None:
                rid_map[rId] = out_rId

        # -- relationship to the slide layout is not expressed in the slide XML --
        out_rId = self._mapper.relate(slide_part, RT.SLIDE_LAYOUT, out_layout.member)
        rid_map[layout_rel.rId] = out_rId

        _rewrite_rel_attrs(elm, rid_map)
        # -- the slide's own relationships were already modeled on the output part, so no
        # -- further rel rewrite is needed for this member.
        return slide_part

    def _copy_slide_rel(
        self,
        deck: _SourceDeck,
        content_types: _ContentTypes,
        slide_part: _OutPart,
        slide_member: str,
        rel: _Rel,
        uses: Sequence[Tuple[etree._Element, bool]],
    ) -> Tuple[Optional[str], bool]:
        pkg = deck.pkg
        all_droppable = all(droppable for _, droppable in uses)

        if rel.reltype == RT.SLIDE_LAYOUT:
            # -- handled explicitly by the caller; ignore if some XML happens to reference it --
            out_layout_member = self._layouts[
                (id(pkg), str(rel.target_partname))
            ].member
            return self._mapper.relate(slide_part, RT.SLIDE_LAYOUT, out_layout_member), False

        if rel.reltype == RT.SLIDE:
            target_member = str(rel.target_partname) if rel.target_partname else None
            target_page = None
            if target_member is not None:
                for idx, partname in enumerate(deck.page_partnames, start=1):
                    if partname is not None and str(partname) == target_member:
                        target_page = idx
                        break
            if target_member is None:
                target_desc = "target relationship is external"
                reason = "target is not a slide page of the source deck"
            elif target_page is None:
                target_desc = f"slide part {target_member} (not a page of this deck)"
                reason = "target is not a slide page of the source deck"
            else:
                target_desc = f"page {target_page}"
                reason = None
            out_rId = self._reserve_rid(slide_part)
            self.pending_jumps.append(
                _PendingJump(
                    slide_part,
                    deck,
                    slide_member,
                    self._page_of(deck, slide_member),
                    rel.rId,
                    out_rId,
                    *self._shape_for(slide_part.xml, rel.rId),
                    target_member,
                    target_page,
                    target_desc,
                    reason,
                )
            )
            return out_rId, True

        if rel.reltype == RT.IMAGE and rel.target_partname is not None:
            try:
                image_part = self._mapper.copy(
                    pkg, content_types, str(rel.target_partname)
                )
            except _CopyError as e:
                raise _CopyError(e.member or str(rel.target_partname), rel.target_ref, e.reason)
            return self._mapper.relate(slide_part, RT.IMAGE, image_part.member), False

        if rel.reltype == RT.HYPERLINK and rel.is_external:
            return self._mapper.relate(slide_part, RT.HYPERLINK, rel.target_ref, True), False

        if all_droppable:
            # -- an existing but unusable link target; keep the page, break the link --
            out_rId = self._defer_broken_jump(
                deck,
                slide_part,
                slide_member,
                rel.rId,
                uses,
                rel.target_ref,
                f"link target of type {rel.reltype.rsplit('/', 1)[-1]!r} cannot be carried over",
            )
            return out_rId, True

        raise _CopyError(
            slide_member,
            rel.target_ref,
            f"page uses unsupported relationship type {rel.reltype!r}",
        )

    def _record_unidentifiable_jumps(
        self,
        deck: _SourceDeck,
        slide_part: _OutPart,
        slide_member: str,
        elm: etree._Element,
    ) -> None:
        """Report shape click-actions that claim a slide jump but name no target."""
        for node in elm.iter():
            if etree.QName(node).localname not in ("hlinkClick", "hlinkHover"):
                continue
            action = node.get("action") or ""
            if action.split("?")[0] != "ppaction://hlinksldjump":
                continue
            if any(node.get(attr) for attr in _REL_ATTRS):
                continue
            shape_name, shape_id = self._enclosing_shape(elm, node)
            self.pending_jumps.append(
                _PendingJump(
                    slide_part,
                    deck,
                    slide_member,
                    self._page_of(deck, slide_member),
                    "",
                    "",
                    shape_name,
                    shape_id,
                    None,
                    None,
                    "(no target relationship)",
                    "click action names no slide target",
                    broken=True,
                    node=node,
                )
            )

    def _enclosing_shape(
        self, elm: etree._Element, node: etree._Element
    ) -> Tuple[str, Optional[int]]:
        shape_tags = {
            qn("p:sp"),
            qn("p:pic"),
            qn("p:cxnSp"),
            qn("p:graphicFrame"),
            qn("p:grpSp"),
        }
        ancestor = node.getparent()
        while ancestor is not None and ancestor.tag not in shape_tags:
            ancestor = ancestor.getparent()
        if ancestor is None:
            return "", None
        cNvPr = ancestor.find(".//" + qn("p:cNvPr"))
        if cNvPr is None:
            return "", None
        name = cNvPr.get("name") or ""
        try:
            return name, int(cNvPr.get("id")) if cNvPr.get("id") is not None else None
        except ValueError:
            return name, None

    # -- broken links -------------------------------------------------------

    def _defer_broken_jump(
        self,
        deck: _SourceDeck,
        slide_part: _OutPart,
        slide_member: str,
        rId: str,
        uses: Sequence[Tuple[etree._Element, bool]],
        target_desc: str,
        reason: str,
    ) -> str:
        shape_name, shape_id = self._shape_for(slide_part.xml, rId)
        out_rId = self._reserve_rid(slide_part)
        self.pending_jumps.append(
            _PendingJump(
                slide_part,
                deck,
                slide_member,
                self._page_of(deck, slide_member),
                rId,
                out_rId,
                shape_name,
                shape_id,
                None,
                None,
                target_desc,
                reason,
                broken=True,
            )
        )
        return out_rId

    def _shape_for(self, elm: etree._Element, rId: str) -> Tuple[str, Optional[int]]:
        """Return `(name, id)` of the shape carrying a reference to `rId`."""
        for node in elm.iter():
            if any(node.get(attr) == rId for attr in _REL_ATTRS):
                return self._enclosing_shape(elm, node)
        return "", None

    def _page_of(self, deck: _SourceDeck, slide_member: str) -> int:
        for idx, partname in enumerate(deck.page_partnames, start=1):
            if partname is not None and str(partname) == slide_member:
                return idx
        return 0

    def _reserve_rid(self, part: _OutPart) -> str:
        rId = self._mapper._next_rid(part)
        self._mapper._reserved.setdefault(id(part), set()).add(rId)
        return rId

    # -- layout, master, theme ---------------------------------------------

    def _stage_layout_with_master(
        self, pkg: _SourcePackage, content_types: _ContentTypes, layout_member: str
    ) -> None:
        if (id(pkg), layout_member) in self._layouts:
            return
        if (id(pkg), layout_member) in self._layout_errors:
            raise _CopyError(
                layout_member, None, self._layout_errors[(id(pkg), layout_member)]
            )
        if not pkg.has(layout_member):
            raise _CopyError(layout_member, None, "slide layout member is missing")
        try:
            pkg.xml(layout_member)
            layout_rels = pkg.rels(layout_member)
        except _ResourceError as e:
            raise _CopyError("/" + _norm_member(e.member), None, e.reason)
        master_rel = next((rel for rel in layout_rels if rel.reltype == RT.SLIDE_MASTER), None)
        if master_rel is None or master_rel.is_external or master_rel.target_partname is None:
            raise _CopyError(
                layout_member, "slideMaster", "layout has no valid slide-master relationship"
            )
        self._stage_master(pkg, content_types, str(master_rel.target_partname), layout_member)
        if (id(pkg), layout_member) not in self._layouts:
            raise _CopyError(
                layout_member,
                None,
                self._layout_errors.get(
                    (id(pkg), layout_member), "slide layout could not be staged"
                ),
            )

    def _stage_master(
        self,
        pkg: _SourcePackage,
        content_types: _ContentTypes,
        master_member: str,
        required_layout: str,
    ) -> _OutPart:
        have_master = (id(pkg), master_member) in self._masters
        key = (id(pkg), master_member)
        if have_master:
            if (id(pkg), required_layout) not in self._layouts:
                raise _CopyError(
                    required_layout,
                    None,
                    self._layout_errors.get(
                        (id(pkg), required_layout), "slide layout could not be staged"
                    ),
                )
            return self._masters[key]

        if key in self._master_errors:
            raise _CopyError(master_member, None, self._master_errors[key])
        if not pkg.has(master_member):
            raise _CopyError(master_member, None, "slide master member is missing")
        try:
            ms_elm = _clone(pkg.xml(master_member))
            master_rels = pkg.rels(master_member)
        except _ResourceError as e:
            self._master_errors[key] = e.reason
            raise _CopyError("/" + _norm_member(e.member), None, e.reason)

        access = _inherit_access_checks(ms_elm)
        if access is not None:
            self._master_errors[key] = access
            raise _CopyError(master_member, None, access)

        theme_rel = next((rel for rel in master_rels if rel.reltype == RT.THEME), None)
        if theme_rel is None or theme_rel.is_external or theme_rel.target_partname is None:
            raise _CopyError(master_member, "theme", "master has no valid theme relationship")
        out_theme = self._stage_theme(pkg, content_types, str(theme_rel.target_partname))

        out_master = self._out.add(
            _OutPart(self._out.allocate(master_member), CT.PML_SLIDE_MASTER, xml=ms_elm)
        )
        self._masters[key] = out_master
        self._out.masters.append(out_master)
        self._mapper.relate(out_master, RT.THEME, out_theme.member)

        rels_by_id = {rel.rId: rel for rel in master_rels}
        layout_rel_ids = {
            rel.rId: rel.target_partname
            for rel in master_rels
            if rel.reltype == RT.SLIDE_LAYOUT and rel.target_partname is not None
        }
        listed_rids: List[str] = []
        sld_layout_id_lst = ms_elm.find(qn("p:sldLayoutIdLst"))
        if sld_layout_id_lst is not None:
            for child in list(sld_layout_id_lst):
                rId = child.get(f"{{{_REL_NS}}}id")
                if rId is None:
                    sld_layout_id_lst.remove(child)
                    continue
                listed_rids.append(rId)

        ordered_rids = listed_rids + [
            rId for rId in layout_rel_ids if rId not in listed_rids
        ]
        copied_layouts: Dict[str, _OutPart] = {}
        for rId in ordered_rids:
            layout_member = layout_rel_ids.get(rId)
            if layout_member is None:
                continue
            layout_member = str(layout_member)
            try:
                out_layout = self._copy_layout(pkg, content_types, layout_member, out_master)
            except _CopyError as e:
                self._layout_errors.setdefault((id(pkg), layout_member), e.reason)
                continue
            copied_layouts[rId] = out_layout

        # -- rewrite the master's layout list to include only layouts that could be copied --
        next_id = 2147483649
        if sld_layout_id_lst is None:
            sld_layout_id_lst = OxmlElement("p:sldLayoutIdLst")
            ms_elm.insert(
                _index_after(ms_elm, qn("p:cSld"), qn("p:clrMap")), sld_layout_id_lst
            )
        for child in list(sld_layout_id_lst):
            sld_layout_id_lst.remove(child)
        for rId in ordered_rids:
            out_layout = copied_layouts.get(rId)
            if out_layout is None:
                continue
            out_rId = self._mapper.relate(out_master, RT.SLIDE_LAYOUT, out_layout.member)
            entry = etree.SubElement(sld_layout_id_lst, qn("p:sldLayoutId"))
            entry.set("id", str(next_id))
            entry.set(f"{{{_REL_NS}}}id", out_rId)
            next_id += 1

        # -- ensure the page's own layout is present even if the master does not list it --
        if (id(pkg), required_layout) not in self._layouts:
            out_layout = self._copy_layout(pkg, content_types, required_layout, out_master)
            out_rId = self._mapper.relate(out_master, RT.SLIDE_LAYOUT, out_layout.member)
            entry = etree.SubElement(sld_layout_id_lst, qn("p:sldLayoutId"))
            entry.set("id", str(next_id))
            entry.set(f"{{{_REL_NS}}}id", out_rId)

        # -- copy other master relationships (images and the like) --
        used = _used_rel_ids(ms_elm)
        for rId, uses in used.items():
            rel = rels_by_id.get(rId)
            if rel is None:
                if all(droppable for _, droppable in uses):
                    continue
                raise _CopyError(
                    master_member,
                    rId,
                    f"relationship {rId} referenced by the master is missing",
                )
            if rel.reltype in (RT.SLIDE_LAYOUT, RT.THEME):
                continue
            try:
                self._copy_inherited_rel(
                    pkg, content_types, out_master, master_member, rel, uses
                )
            except _CopyError:
                raise

        return out_master

    def _copy_layout(
        self,
        pkg: _SourcePackage,
        content_types: _ContentTypes,
        layout_member: str,
        out_master: _OutPart,
    ) -> _OutPart:
        key = (id(pkg), layout_member)
        if key in self._layouts:
            return self._layouts[key]
        if key in self._layout_errors:
            raise _CopyError(layout_member, None, self._layout_errors[key])
        if not pkg.has(layout_member):
            raise _CopyError(layout_member, None, "slide layout member is missing")
        try:
            layout_elm = _clone(pkg.xml(layout_member))
            layout_rels = pkg.rels(layout_member)
        except _ResourceError as e:
            raise _CopyError("/" + _norm_member(e.member), None, e.reason)
        access = _inherit_access_checks(layout_elm)
        if access is not None:
            raise _CopyError(layout_member, None, access)

        out_layout = self._out.add(
            _OutPart(self._out.allocate(layout_member), CT.PML_SLIDE_LAYOUT, xml=layout_elm)
        )
        self._layouts[key] = out_layout
        self._mapper.relate(out_layout, RT.SLIDE_MASTER, out_master.member)

        rels_by_id = {rel.rId: rel for rel in layout_rels}
        rid_map: Dict[str, str] = {}
        used = _used_rel_ids(layout_elm)
        for rId, uses in used.items():
            rel = rels_by_id.get(rId)
            if rel is None:
                if all(droppable for _, droppable in uses):
                    continue
                raise _CopyError(
                    layout_member,
                    rId,
                    f"relationship {rId} referenced by the layout is missing",
                )
            if rel.reltype == RT.SLIDE_MASTER:
                continue
            out_rId = self._copy_inherited_rel(
                pkg, content_types, out_layout, layout_member, rel, uses
            )
            if out_rId is not None:
                rid_map[rId] = out_rId
        _rewrite_rel_attrs(layout_elm, rid_map)
        return out_layout

    def _copy_inherited_rel(
        self,
        pkg: _SourcePackage,
        content_types: _ContentTypes,
        out_part: _OutPart,
        source_member: str,
        rel: _Rel,
        uses: Sequence[Tuple[etree._Element, bool]],
    ) -> Optional[str]:
        """Copy one relationship needed by a layout, master, or theme."""
        if rel.reltype == RT.IMAGE and rel.target_partname is not None:
            try:
                image_part = self._mapper.copy(pkg, content_types, str(rel.target_partname))
            except _CopyError as e:
                raise _CopyError(source_member, str(rel.target_partname), e.reason)
            return self._mapper.relate(out_part, RT.IMAGE, image_part.member)
        if rel.reltype == RT.HYPERLINK and rel.is_external:
            return self._mapper.relate(out_part, RT.HYPERLINK, rel.target_ref, True)
        if all(droppable for _, droppable in uses):
            # -- a link in inherited content that cannot be carried over; drop the link --
            return None
        raise _CopyError(
            source_member,
            rel.target_ref,
            f"inherited content uses unsupported relationship type {rel.reltype!r}",
        )

    def _stage_theme(
        self, pkg: _SourcePackage, content_types: _ContentTypes, theme_member: str
    ) -> _OutPart:
        key = (id(pkg), theme_member)
        if key in self._themes:
            return self._themes[key]
        if not pkg.has(theme_member):
            raise _CopyError(theme_member, None, "theme member is missing")
        try:
            theme_elm = _clone(pkg.xml(theme_member))
            theme_rels = pkg.rels(theme_member)
        except _ResourceError as e:
            raise _CopyError("/" + _norm_member(e.member), None, e.reason)

        access = _inherit_access_checks(theme_elm)
        if access is not None:
            raise _CopyError(theme_member, None, access)

        out_theme = self._out.add(
            _OutPart(self._out.allocate(theme_member), CT.OFC_THEME, xml=theme_elm)
        )
        self._themes[key] = out_theme
        self.theme_parts.append(out_theme)

        rels_by_id = {rel.rId: rel for rel in theme_rels}
        rid_map: Dict[str, str] = {}
        used = _used_rel_ids(theme_elm)
        for rId, uses in used.items():
            rel = rels_by_id.get(rId)
            if rel is None:
                if all(droppable for _, droppable in uses):
                    continue
                raise _CopyError(
                    theme_member,
                    rId,
                    f"relationship {rId} referenced by the theme is missing",
                )
            out_rId = self._copy_inherited_rel(
                pkg, content_types, out_theme, theme_member, rel, uses
            )
            if out_rId is not None:
                rid_map[rId] = out_rId
        _rewrite_rel_attrs(theme_elm, rid_map)
        return out_theme


def _inherit_access_checks(elm: etree._Element) -> Optional[str]:
    """Return a reason string when inherited content needs something unsupported.

    Layout, master, and theme content must stay fully faithful: there is no meaningful way
    to drop a shape or effect from them without changing every page that inherits it.  Only
    click links may be dropped; anything else unsupported makes the inheriting page
    unrestorable.
    """
    for node in elm.iter():
        if etree.QName(node).localname in ("oleObj", "video", "audio", "audioFile"):
            return f"inherited content contains unsupported media ({etree.QName(node).localname})"
    return None

def _clone(elm: etree._Element) -> etree._Element:
    """Return an independent parse of `elm`'s XML, preserving namespace declarations.

    A plain deep copy would retain the source document's ``nsmap`` fine, but re-parsing
    normalizes the result and avoids lxml quirks when elements are re-parented.
    """
    return parse_xml(etree.tostring(elm))


def _index_after(elm: etree._Element, *predecessors: str) -> int:
    """Return the child index just after the last child whose tag is in `predecessors`."""
    index = 0
    for child in elm:
        if child.tag in predecessors:
            index = elm.index(child) + 1
    return index


def _used_rel_ids(elm: etree._Element) -> Dict[str, List[Tuple[etree._Element, bool]]]:
    """Return `{rId: [(element, is_droppable), ...]}` for relationship attributes in `elm`.

    ``is_droppable`` is True when the reference sits on an ``a:hlinkClick`` /
    ``a:hlinkHover`` element (a shape or text click action) or in a non-visual property
    list, e.g. a ``p:controls`` entry.  Dropping such a reference leaves a page that still
    opens and whose visible content is unchanged; any other missing reference makes the
    page unrestorable.
    """
    used: Dict[str, List[Tuple[etree._Element, bool]]] = {}
    for node in elm.iter():
        for attr_name in _REL_ATTRS:
            value = node.get(attr_name)
            if not value:
                continue
            is_droppable = _is_droppable_reference(node)
            used.setdefault(value, []).append((node, is_droppable))
    return used


_DROPPABLE_LOCALNAMES = frozenset(("hlinkClick", "hlinkHover"))


def _is_droppable_reference(node: etree._Element) -> bool:
    localname = etree.QName(node).localname
    if localname in _DROPPABLE_LOCALNAMES:
        return True
    # -- refs held in non-visual property lists (controls, customer data, extensions) --
    ancestor = node.getparent()
    while ancestor is not None:
        if etree.QName(ancestor).localname in ("nvPr", "extLst", "custDataLst", "controls"):
            return True
        ancestor = ancestor.getparent()
    return False


# ---------------------------------------------------------------------------
# selection normalization
# ---------------------------------------------------------------------------


def _as_source_name(name: Any) -> str:
    if hasattr(name, "name") and not isinstance(name, (str, int)):
        candidate = getattr(name, "name")
        if isinstance(candidate, str):
            return candidate
    return str(name)


def _parse_selection_item(item: Any) -> Tuple[str, int]:
    """Return `(source_name, page_number)` for one selection entry."""
    if isinstance(item, Mapping):
        source = None
        for key in ("source", "deck", "name", "file", "path", "presentation"):
            if key in item:
                source = item[key]
                break
        page = None
        for key in ("page", "slide", "index", "number", "page_number", "slide_number"):
            if key in item:
                page = item[key]
                break
        if source is None or page is None:
            raise ValueError("selection entry must provide a source name and a page number")
        return _as_source_name(source), int(page)
    if isinstance(item, (tuple, list)) and len(item) >= 2:
        return _as_source_name(item[0]), int(item[1])
    raise ValueError("selection entry must be a (source, page) pair")


def _normalize_paths(sources: Any) -> Dict[str, str]:
    """Return `{source_name: file_path}` from a mapping or sequence of name/path pairs."""
    result: Dict[str, str] = {}
    if isinstance(sources, Mapping):
        for name, path in sources.items():
            if hasattr(path, "read") or hasattr(path, "getvalue"):
                raise ValueError("source presentations must be filesystem paths")
            result[str(name)] = os.fspath(path)
        return result
    for entry in sources:
        if isinstance(entry, (tuple, list)) and len(entry) == 2:
            result[str(entry[0])] = os.fspath(entry[1])
        elif hasattr(entry, "name") and hasattr(entry, "path"):
            result[str(entry.name)] = os.fspath(entry.path)
        else:
            raise ValueError(
                "sources must be a mapping of name to path or a sequence of (name, path) pairs"
            )
    return result


# ---------------------------------------------------------------------------
# top-level assembly
# ---------------------------------------------------------------------------


def assemble_presentation(
    sources: Any,
    selection: Any,
    output_path: Any,
) -> AssemblyReport:
    """Assemble a presentation from selected pages of named source ``.pptx`` files.

    :param sources: mapping of source name to file path, or a sequence of
        ``(name, path)`` pairs.
    :param selection: ordered sequence of ``(source_name, page_number)`` pairs, where
        ``page_number`` is 1-based.  A mapping with ``source`` and ``page`` keys is also
        accepted per entry.
    :param output_path: filesystem path at which to write the assembled presentation.  It
        must not already exist.
    :returns: :class:`AssemblyReport` describing delivered pages, rejected pages, unusable
        sources, and link failures.

    Pages are delivered in selection order, skipping any page that cannot be restored.
    When no page can be delivered, no output file is written and only the report is
    returned.
    """
    report = AssemblyReport()
    output_path = os.fspath(output_path)
    report.output_path = output_path

    if os.path.exists(output_path):
        raise FileExistsError(f"output path already exists: {output_path!r}")
    parent = os.path.dirname(os.path.abspath(output_path))
    if not os.path.isdir(parent):
        raise FileNotFoundError(f"output directory does not exist: {parent!r}")

    try:
        path_by_name = _normalize_paths(sources)
    except ValueError as e:
        report.source_problems.append(SourceProblem("<sources>", str(e)))
        return report

    try:
        items = [_parse_selection_item(item) for item in selection]
    except (TypeError, ValueError) as e:
        report.rejected.append(RejectedPage("<selection>", 0, f"invalid selection: {e}"))
        return report

    # -- open each physical file exactly once, even if it is named more than once --
    decks: Dict[str, _SourceDeck] = {}
    deck_by_path: Dict[str, _SourceDeck] = {}
    for name, path in path_by_name.items():
        key = os.path.abspath(path)
        deck = deck_by_path.get(key)
        if deck is None:
            pkg = _SourcePackage(name, path)
            deck = _SourceDeck(name, pkg)
            deck.load()
            deck_by_path[key] = deck
        decks[name] = deck

    try:
        written = _assemble(decks, items, output_path, report)
        report.written = written
    finally:
        for deck in decks.values():
            deck.pkg.close()
    return report


def _assemble(
    decks: Mapping[str, _SourceDeck],
    items: Sequence[Tuple[str, int]],
    output_path: str,
    report: AssemblyReport,
) -> bool:
    # -- validate sources and selection before touching the output --
    seen: set = set()
    usable: List[Tuple[_SourceDeck, int]] = []
    reported_sources: set = set()
    canvases: Dict[Tuple[int, int], str] = {}

    for name, page in items:
        deck = decks.get(name)
        if deck is None:
            report.source_problems.append(
                SourceProblem(name, "source name is not among the supplied presentations")
            )
            continue
        if deck.error is not None:
            if name not in reported_sources:
                report.source_problems.append(SourceProblem(name, deck.error))
                reported_sources.add(name)
            continue
        if page < 1 or page > deck.page_count:
            report.rejected.append(
                RejectedPage(name, page, f"page number is out of range (1..{deck.page_count})")
            )
            continue
        if deck.canvas is not None:
            if not canvases:
                canvases[deck.canvas] = name
            elif deck.canvas not in canvases:
                other_canvas, other_name = next(iter(canvases.items()))
                report.rejected.append(
                    RejectedPage(
                        name,
                        page,
                        f"canvas size {deck.canvas[0]}x{deck.canvas[1]} EMU differs from "
                        f"source {other_name!r} ({other_canvas[0]}x{other_canvas[1]} EMU)",
                    )
                )
                continue
        key = (name, page)
        if key in seen:
            raise ValueError(f"page {page} of source {name!r} is selected more than once")
        seen.add(key)
        usable.append((deck, page))

    if not any(deck.canvas is not None for deck, _ in usable):
        # -- no usable source at all --
        for deck, page in usable:
            report.rejected.append(
                RejectedPage(
                    deck.name,
                    page,
                    "source presentation does not define a slide size (p:sldSz)",
                )
            )
        return False

    canvas = next(deck.canvas for deck, _ in usable if deck.canvas is not None)

    out = _OutputPackage()
    mapper = _RelMapper(out)
    builder = _Builder(out, mapper)
    out.add(_OutPart("/ppt/presentation.xml", CT.PML_PRESENTATION_MAIN))

    # -- first pass: stage each page; a failure rejects only that page --
    staged: List[Tuple[_SourceDeck, int, _OutPart]] = []
    for deck, page in usable:
        snapshot = builder.snapshot()
        try:
            slide_part = builder.stage_page(deck, page)
        except _CopyError as e:
            builder.restore(snapshot)
            report.rejected.append(
                RejectedPage(deck.name, page, e.reason, member=e.member, reference=e.reference)
            )
            continue
        except Exception as e:  # pragma: no cover - defensive
            builder.restore(snapshot)
            report.rejected.append(
                RejectedPage(deck.name, page, f"page could not be restored: {e}")
            )
            continue
        staged.append((deck, page, slide_part))

    if not staged:
        return False

    # -- second pass: resolve internal jump actions against delivered pages --
    _resolve_jumps(builder, staged, report)

    # -- finalize presentation part --
    pres_part = out.parts["/ppt/presentation.xml"]
    _relate_output_masters_and_slides(mapper, builder, pres_part, staged)
    pres_part.xml = _presentation_xml(canvas, [part for _, _, part in staged], builder)

    # -- write output --
    out.write(output_path)
    for index, (deck, page, _) in enumerate(staged, start=1):
        report.delivered.append(DeliveredPage(deck.name, page, index))
    return True


def _resolve_jumps(
    builder: _Builder,
    staged: Sequence[Tuple[_SourceDeck, int, _OutPart]],
    report: AssemblyReport,
) -> None:
    delivered = {(deck.file_key, page): part for deck, page, part in staged}
    delivered_parts = set(delivered.values())
    for jump in builder.pending_jumps:
        if jump.out_slide not in delivered_parts:
            # -- the page carrying this action was itself rejected; nothing to report --
            continue
        slide_part = jump.out_slide
        # -- the node that carried the source rId now carries the reserved output rId --
        nodes = (
            [jump.node]
            if jump.node is not None
            else [
                node
                for node in slide_part.xml.iter()
                if any(node.get(attr) == jump.out_rId for attr in _REL_ATTRS)
            ]
        )
        hlink_nodes = [
            node
            for node in nodes
            if etree.QName(node).localname in ("hlinkClick", "hlinkHover")
        ] or nodes
        target_key = (
            (jump.deck.file_key, jump.target_page)
            if jump.target_page is not None and jump.target_member is not None
            else None
        )
        target_part = delivered.get(target_key) if target_key is not None else None
        if jump.broken or jump.reason is not None or target_part is None:
            reason = jump.reason
            if reason is None:
                reason = "target page was not delivered (not selected, or rejected)"
            if reason is None:
                reason = "target could not be identified"
            for node in hlink_nodes:
                _strip_jump(node)
            _report_jump(report, jump, reason)
            continue
        out_rId = builder._mapper.relate(slide_part, RT.SLIDE, target_part.member)
        for node in hlink_nodes:
            node.set(f"{{{_REL_NS}}}id", out_rId)
            node.set("action", "ppaction://hlinksldjump")


def _report_jump(report: AssemblyReport, jump: _PendingJump, reason: str) -> None:
    report.link_failures.append(
        LinkFailure(
            jump.deck.name,
            jump.source_page,
            jump.shape_name,
            jump.target_desc,
            reason,
            shape_id=jump.shape_id,
            member=jump.source_slide_member,
        )
    )


def _strip_jump(node: etree._Element) -> None:
    """Neutralize a click action that can no longer reach a page."""
    for attr_name in (f"{{{_REL_NS}}}id", "action"):
        if node.get(attr_name) is not None:
            del node.attrib[attr_name]


def _relate_output_masters_and_slides(
    mapper: _RelMapper,
    builder: _Builder,
    pres_part: _OutPart,
    staged: Sequence[Tuple[_SourceDeck, int, _OutPart]],
) -> None:
    """Create presentation relationships for each master and delivered slide."""
    builder.master_entries = []
    for master in _ordered_unique(part.member for part in builder._out.masters):
        rId = mapper.relate(pres_part, RT.SLIDE_MASTER, master)
        builder.master_entries.append(rId)
    builder.slide_rids = []
    for _, _, slide_part in staged:
        rId = mapper.relate(pres_part, RT.SLIDE, slide_part.member)
        builder.slide_rids.append(rId)


def _ordered_unique(items: Iterable[str]) -> List[str]:
    seen: set = set()
    result: List[str] = []
    for item in items:
        if item in seen:
            continue
        seen.add(item)
        result.append(item)
    return result


def _presentation_xml(
    canvas: Tuple[int, int], slides: Sequence[_OutPart], builder: _Builder
) -> etree._Element:
    ns_p = "http://schemas.openxmlformats.org/presentationml/2006/main"
    ns_a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    ns_r = _REL_NS
    root = etree.Element(
        "{%s}presentation" % ns_p,
        nsmap={"p": ns_p, "a": ns_a, "r": ns_r},
    )
    master_id_lst = etree.SubElement(root, "{%s}sldMasterIdLst" % ns_p)
    for index, master in enumerate(builder.master_entries, start=1):
        entry = etree.SubElement(master_id_lst, "{%s}sldMasterId" % ns_p)
        entry.set("id", str(2147483648 + index - 1))
        entry.set("{%s}id" % ns_r, master)
    sld_sz = etree.SubElement(root, "{%s}sldSz" % ns_p)
    sld_sz.set("cx", str(canvas[0]))
    sld_sz.set("cy", str(canvas[1]))
    notes_sz = etree.SubElement(root, "{%s}notesSz" % ns_p)
    notes_sz.set("cx", "6858000")
    notes_sz.set("cy", "9144000")
    sld_id_lst = etree.SubElement(root, "{%s}sldIdLst" % ns_p)
    for index, rId in enumerate(builder.slide_rids, start=1):
        sld_id = etree.SubElement(sld_id_lst, "{%s}sldId" % ns_p)
        sld_id.set("id", str(255 + index))
        sld_id.set("{%s}id" % ns_r, rId)
    return root


# ---------------------------------------------------------------------------
# public entry points
# ---------------------------------------------------------------------------


def assemble(sources: Any, selection: Any, output_path: Any) -> AssemblyReport:
    """Alias for :func:`assemble_presentation`."""
    return assemble_presentation(sources, selection, output_path)
