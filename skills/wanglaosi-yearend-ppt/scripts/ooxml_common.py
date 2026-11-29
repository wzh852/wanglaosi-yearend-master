#!/usr/bin/env python3
"""
Shared pure-Python OOXML helpers preserving 100% of XML namespaces, prefixes,
local default namespaces, and Markup Compatibility (mc:Ignorable / Requires) attributes.
"""

from __future__ import annotations

import copy
import errno
import os
import re
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple
from xml.parsers import expat


def extract_xml_decl(xml_bytes: bytes) -> str:
    """Return leading XML declaration normalized to UTF-8 since output bytes are UTF-8."""
    m = re.match(br"^\s*(<\?xml\b[^?]*\?>)", xml_bytes)
    if not m:
        return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    decl = m.group(1).decode("utf-8", errors="replace")
    decl = re.sub(
        r'''encoding\s*=\s*(["'])([^"']+)\1''',
        'encoding="UTF-8"',
        decl,
        flags=re.IGNORECASE,
    )
    return decl


def parse_raw_xml(xml_bytes: bytes) -> Tuple[ET.Element, str]:
    """
    Parse XML using Expat with namespace expansion disabled so every element tag
    and attribute name keeps its exact original QName and xmlns:* declarations.
    """
    decl = extract_xml_decl(xml_bytes)
    builder = ET.TreeBuilder(insert_comments=True, insert_pis=True)
    parser = expat.ParserCreate()
    parser.StartElementHandler = builder.start
    parser.EndElementHandler = builder.end
    parser.CharacterDataHandler = builder.data
    parser.CommentHandler = builder.comment
    parser.ProcessingInstructionHandler = builder.pi
    parser.Parse(xml_bytes, True)
    return builder.close(), decl


def serialize_raw_xml(root: ET.Element, decl: str) -> bytes:
    """Serialize raw-QName ElementTree back to UTF-8 bytes with its declaration."""
    body = ET.tostring(root, encoding="utf-8", xml_declaration=False)
    return f"{decl}\n".encode("utf-8") + body


def child_path(parent_path: Tuple[int, ...], index: int) -> Tuple[int, ...]:
    return (*parent_path, index)


def resolve_path(root: ET.Element, path: Iterable[int]) -> ET.Element:
    cur = root
    for idx in path:
        cur = list(cur)[idx]
    return cur


def is_element(el: ET.Element) -> bool:
    """Return False for ElementTree Comment / ProcessingInstruction sentinel nodes."""
    return isinstance(el.tag, str)


def iter_element_children(el: ET.Element) -> Iterable[Tuple[int, ET.Element]]:
    """Yield (raw_child_index, child) skipping ET Comment/PI nodes while preserving indices."""
    for idx, ch in enumerate(list(el)):
        if not isinstance(ch.tag, str):
            continue
        yield idx, ch


def local_name(tag: Any) -> str:
    if not isinstance(tag, str):
        return ""
    if "}" in tag:
        return tag.rsplit("}", 1)[1]
    if ":" in tag:
        return tag.split(":", 1)[1]
    return tag


def get_prefix(el: ET.Element, fallback: str = "w") -> str:
    if isinstance(el.tag, str) and ":" in el.tag:
        return el.tag.split(":", 1)[0]
    return fallback


def attr_local(el: ET.Element, name: str, default: str = "") -> str:
    """Look up an attribute value by exact name or local name (e.g. 'w:fldCharType' -> 'fldCharType')."""
    if name in el.attrib:
        return el.attrib[name]
    for k, v in el.attrib.items():
        if local_name(k) == name:
            return v
    return default


REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def find_rel_prefix(el: ET.Element, default: str = "r") -> str:
    """Find the xmlns prefix bound to the OOXML relationships URI on el, else default."""
    for k, v in el.attrib.items():
        if v == REL_NS and k.startswith("xmlns:"):
            return k.split(":", 1)[1]
    return default


def collect_active_ns_path(root: ET.Element, target: ET.Element) -> Optional[Dict[str, str]]:
    """Return active prefix -> namespace URI map at target along ancestor chain from root."""
    def dfs(node: ET.Element, cur_ns: Dict[str, str]) -> Optional[Dict[str, str]]:
        if not isinstance(node.tag, str):
            return None
        nxt = cur_ns.copy()
        for k, v in node.attrib.items():
            if k == "xmlns":
                nxt[""] = v
            elif k.startswith("xmlns:"):
                nxt[k.split(":", 1)[1]] = v
        if node is target:
            return nxt
        for ch in node:
            res = dfs(ch, nxt)
            if res is not None:
                return res
        return None

    return dfs(root, {})


def preserve_inherited_ns(
    cloned_el: ET.Element,
    source_ns: Dict[str, str],
    container_ns: Dict[str, str],
) -> None:
    """Declare any ancestor xmlns bindings needed by cloned_el or its subtree inside container_ns."""
    for pfx, uri in source_ns.items():
        if container_ns.get(pfx) == uri:
            continue
        attr = f"xmlns:{pfx}" if pfx else "xmlns"
        if attr not in cloned_el.attrib:
            cloned_el.attrib[attr] = uri


OPC_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"


def validate_opc_content_types(ct_root: ET.Element, path_hint: Path) -> None:
    """Validate [Content_Types].xml has OPC <Types> root and at least one OPC <Default>/<Override> child."""
    ct_ns_map = collect_active_ns_path(ct_root, ct_root) or {}
    root_pfx = get_prefix(ct_root, "")
    if local_name(ct_root.tag) != "Types" or ct_ns_map.get(root_pfx) != OPC_CT_NS:
        raise ValueError(f"Invalid [Content_Types].xml structure in {path_hint}")
    has_valid_entry = False
    for _, ch in iter_element_children(ct_root):
        if local_name(ch.tag) in ("Default", "Override"):
            ch_ns_map = collect_active_ns_path(ct_root, ch) or ct_ns_map
            ch_pfx = get_prefix(ch, "")
            if ch_ns_map.get(ch_pfx) != OPC_CT_NS:
                raise ValueError(f"Non-OPC child element '{ch.tag}' in [Content_Types].xml of {path_hint}")
            has_valid_entry = True
    if not has_valid_entry:
        raise ValueError(f"Empty [Content_Types].xml without Default/Override entries in {path_hint}")


def ensure_ns_prefix(
    root: ET.Element,
    target_el: ET.Element,
    ns_uri: str,
    preferred_prefix: str = "a",
) -> str:
    """
    Find a non-empty XML prefix currently bound to ns_uri in target_el's active scope,
    or bind an unused prefix directly on target_el so ancestor scopes cannot shadow it.
    """
    active = collect_active_ns_path(root, target_el)
    if active is None:
        active = {}
        for k, v in root.attrib.items():
            if k.startswith("xmlns:"):
                active[k.split(":", 1)[1]] = v
        for k, v in target_el.attrib.items():
            if k.startswith("xmlns:"):
                active[k.split(":", 1)[1]] = v
    for pfx, uri in active.items():
        if pfx and uri == ns_uri:
            return pfx
    cand = preferred_prefix
    n = 1
    while cand in active:
        cand = f"{preferred_prefix}{n}"
        n += 1
    target_el.attrib[f"xmlns:{cand}"] = ns_uri
    return cand


def find_ns_prefix(
    root: ET.Element,
    ns_uri: str,
    el: Optional[ET.Element] = None,
    default: str = "a",
) -> str:
    """Find the xmlns prefix bound to ns_uri on el, root, or descendants, else default."""
    nodes: List[ET.Element] = []
    if el is not None:
        nodes.append(el)
    nodes.append(root)
    for node in nodes:
        for k, v in node.attrib.items():
            if v == ns_uri and k.startswith("xmlns:"):
                return k.split(":", 1)[1]
    for node in root.iter():
        if not isinstance(node.tag, str):
            continue
        for k, v in node.attrib.items():
            if v == ns_uri and k.startswith("xmlns:"):
                return k.split(":", 1)[1]
    return default


def build_rel_scope_map(root: ET.Element) -> Dict[int, List[str]]:
    """
    Traverse XML tree collecting active REL_NS prefixes in scope at every element id(el),
    ordered innermost-first so descendant xmlns:* declarations override ancestors.
    """
    scope_map: Dict[int, List[str]] = {}

    def walk(el: ET.Element, cur_ns: Dict[str, str]) -> None:
        if not isinstance(el.tag, str):
            return
        local_decls = {
            k.split(":", 1)[1]: v
            for k, v in el.attrib.items()
            if k.startswith("xmlns:")
        }
        nxt_ns = {**cur_ns, **local_decls} if local_decls else cur_ns
        rel_pfxs = [
            pfx for pfx, uri in reversed(list(nxt_ns.items()))
            if uri == REL_NS
        ]
        scope_map[id(el)] = rel_pfxs
        for ch in el:
            walk(ch, nxt_ns)

    walk(root, {})
    return scope_map


def rel_id_key(
    el: ET.Element,
    rel_pfx: Optional[str] = None,
    scope_map: Optional[Dict[int, List[str]]] = None,
) -> Optional[str]:
    """Return the exact attribute key holding a relationship ID using full ancestor scope."""
    local_pfxs = [
        k.split(":", 1)[1]
        for k, v in el.attrib.items()
        if v == REL_NS and k.startswith("xmlns:")
    ]
    scoped_pfxs = scope_map.get(id(el), []) if scope_map is not None else []
    candidates: List[str] = []
    for pfx in [*local_pfxs, *scoped_pfxs]:
        if pfx and pfx not in candidates:
            candidates.append(pfx)
    if rel_pfx and rel_pfx not in candidates:
        candidates.append(rel_pfx)
    for pfx in candidates:
        cand = f"{pfx}:id"
        if cand in el.attrib:
            return cand
    if scope_map is not None or rel_pfx is not None:
        # If explicit scope or prefix knew any REL_NS prefixes, never fall back to arbitrary *:id (e.g. x:id)
        if candidates:
            return None
    if "r:id" in el.attrib:
        return "r:id"
    for k in el.attrib:
        if k.endswith(":id") and not k.startswith("w:"):
            return k
    return "id" if "id" in el.attrib else None


def rel_id(
    el: ET.Element,
    rel_pfx: Optional[str] = None,
    default: str = "",
    scope_map: Optional[Dict[int, List[str]]] = None,
) -> str:
    """Look up a relationship ID attribute using its declared relationships namespace prefix."""
    k = rel_id_key(el, rel_pfx=rel_pfx, scope_map=scope_map)
    return el.attrib.get(k, default) if k else default


def clone_el(el: ET.Element) -> ET.Element:
    return copy.deepcopy(el)


def _assert_safe_output_target(template_path: Path, out_path: Path, allow_overwrite: bool) -> None:
    if out_path.is_symlink():
        raise ValueError(f"Refusing to write through symlink output path: {out_path}")
    src_res = template_path.resolve(strict=True)
    out_res = out_path.resolve()
    if src_res == out_res:
        raise ValueError(f"Refusing to overwrite source template: {out_path}")
    if out_path.exists() and os.path.samefile(template_path, out_path):
        raise ValueError(f"Refusing to overwrite source template alias: {out_path}")
    if not allow_overwrite and out_path.exists():
        raise FileExistsError(f"Refusing to overwrite existing output file: {out_path}")


def write_atomic_bytes(
    template_path: Path,
    out_path: Path,
    data: bytes,
    allow_overwrite: bool = False,
) -> Path:
    """
    Safely persist generated bytes without ever mutating template_path or following symlinks.
    Uses the exclusive file descriptor returned by mkstemp (never closes and reopens by path).
    """
    _assert_safe_output_target(template_path, out_path, allow_overwrite=allow_overwrite)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(dir=out_path.parent, prefix=f".{out_path.stem}_", suffix=".tmp")
    tmp_p = Path(tmp_name)
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        if allow_overwrite:
            os.replace(tmp_p, out_path)
        else:
            try:
                os.link(tmp_p, out_path)
                tmp_p.unlink()
            except OSError as exc:
                if exc.errno == errno.EEXIST:
                    raise
                if out_path.exists():
                    raise FileExistsError(f"Output file already exists: {out_path}") from exc
                os.replace(tmp_p, out_path)
    except Exception:
        if tmp_p.exists():
            tmp_p.unlink()
        raise
    return out_path


def prepare_atomic_output(template_path: Path, out_path: Path) -> Path:
    """
    Verify out_path never aliases template_path (including symlinks/hardlinks),
    ensure parent directory exists, and allocate a sibling temporary file for atomic replace.
    """
    _assert_safe_output_target(template_path, out_path, allow_overwrite=True)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(dir=out_path.parent, prefix=f".{out_path.stem}_", suffix=".tmp")
    os.close(fd)
    return Path(tmp_name)


def validate_xml_bytes(xml_bytes: bytes) -> None:
    """Validate XML well-formedness and MC namespace bindings via namespace-aware Expat."""
    scopes: List[Dict[str, str]] = [{}]
    pending: List[Tuple[str, str]] = []
    parser = expat.ParserCreate(namespace_separator="|")

    def start_ns(prefix: Optional[str], uri: str) -> None:
        pending.append((prefix or "", uri))

    def start_el(name: str, attrs: Dict[str, str]) -> None:
        cur = scopes[-1].copy()
        for pfx, uri in pending:
            cur[pfx] = uri
        pending.clear()
        scopes.append(cur)
        mc_uri = "http://schemas.openxmlformats.org/markup-compatibility/2006|"
        for k, v in attrs.items():
            if k == mc_uri + "Ignorable" or (name == mc_uri + "Choice" and k == "Requires"):
                for pfx in v.split():
                    if pfx and not cur.get(pfx):
                        raise ValueError(f"Unbound MC namespace prefix '{pfx}' on {name}")

    parser.StartNamespaceDeclHandler = start_ns
    parser.StartElementHandler = start_el
    parser.EndElementHandler = lambda _name: scopes.pop()
    parser.Parse(xml_bytes, True)
