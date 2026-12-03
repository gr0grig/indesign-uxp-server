"""Prepare a portable InDesign XML export while retaining comments, namespaces and mixed content."""
import hashlib
import json
import shutil
from pathlib import Path
import sys
from urllib.parse import quote, unquote
from xml.dom import Node, minidom

AID = "http://ns.adobe.com/AdobeInDesign/4.0/"
AID5 = "http://ns.adobe.com/AdobeInDesign/5.0/"
XMLNS = "http://www.w3.org/2000/xmlns/"


def children(node):
    return [child for child in node.childNodes if child.nodeType == Node.ELEMENT_NODE]


def locate(root, path):
    node = root
    for name, occurrence in path:
        peers = [child for child in children(node) if child.tagName == name]
        if occurrence >= len(peers):
            raise ValueError(f"Native XML export omitted {name}")
        node = peers[occurrence]
    return node


def apply_styles(node, runs):
    doc = node.ownerDocument
    root = doc.documentElement

    def attribute(element, key, value):
        if not value or element.hasAttributeNS(AID, key):
            return
        prefix = "aid"
        # Namespaced attributes must use a prefix that remains in scope locally.
        suffix = 0
        while True:
            ancestor = element
            binding = None
            while ancestor and ancestor.nodeType == Node.ELEMENT_NODE:
                if ancestor.hasAttribute(f"xmlns:{prefix}"):
                    binding = ancestor.getAttribute(f"xmlns:{prefix}")
                    break
                ancestor = ancestor.parentNode
            if binding in (None, AID):
                break
            suffix += 1
            prefix = f"aid{suffix}"
        if binding is None:
            element.setAttributeNS(XMLNS, "xmlns:" + prefix, AID)
        element.setAttributeNS(AID, prefix + ":" + key, value)

    runs = [r for r in runs if r["text"]]
    if not runs:
        return
    mixed = {}
    for key, name in (("p", "pstyle"), ("c", "cstyle")):
        values = {r[key] for r in runs}
        if len(values) == 1:
            attribute(node, name, values.pop())
        else:
            mixed[key] = name
    if not mixed:
        return

    # Collect offsets across inline tags, preserving original markup and text order.
    segments = []
    def walk(parent):
        for child in parent.childNodes:
            if child.nodeType in (Node.TEXT_NODE, Node.CDATA_SECTION_NODE):
                segments.append(child)
            elif child.nodeType == Node.ELEMENT_NODE:
                walk(child)
    walk(node)
    if "".join(c.data for c in segments) != "".join(r["text"] for r in runs):
        return  # Native representations of tables and anchored objects have their own XML elements.
    idx = used = 0
    for segment in segments:
        pos = 0
        while pos < len(segment.data):
            run = runs[idx]
            size = min(len(run["text"]) - used, len(segment.data) - pos)
            if segment.parentNode is node:
                part = doc.createTextNode(segment.data[pos:pos + size])
                styles = [(name, run[key]) for key, name in mixed.items() if run[key]]
                if styles:
                    span = doc.createElement("span")
                    node.insertBefore(span, segment)
                    for name, style in styles:
                        attribute(span, name, style)
                    span.appendChild(part)
                else:
                    node.insertBefore(part, segment)
            pos += size
            used += size
            if used == len(run["text"]):
                idx += 1
                used = 0
        if segment.parentNode is node:
            node.removeChild(segment)


def prepare(directory):
    meta = json.loads((directory / "metadata.json").read_text("utf-8"))
    doc = minidom.parse(str(directory / "native.xml"))
    root = doc.documentElement
    nodes = [(locate(root, i["path"]), i) for i in meta["info"]]
    exports = {}
    for node, entry in nodes:
        if entry["graphic"]:
            if meta["includeImages"]:
                href = unquote(node.getAttribute("href").removeprefix("file://"))
                src = (directory / href).resolve()
                if not src.is_relative_to(directory / "images") or not src.is_file():
                    raise ValueError(f"InDesign did not supply the tagged image: {href}")
                exports.setdefault(src, []).append(node)
            elif node.hasAttribute("href"):
                node.removeAttribute("href")
        if entry["runs"]:
            apply_styles(node, entry["runs"])
    if not meta["includeStyles"]:
        for node in doc.getElementsByTagName("*"):
            for attr in list(node.attributes.values()):
                if attr.namespaceURI in (AID, AID5) and attr.localName in ("pstyle", "cstyle", "tablestyle", "cellstyle", "tstyle"):
                    node.removeAttributeNode(attr)
    files = []
    if exports:
        # Content addressing lets simultaneous exports publish a complete image set before the XML.
        digest = hashlib.sha256()
        for src in sorted(exports):
            digest.update(src.name.encode("utf-8") + b"\0")
            with src.open("rb") as stream:
                digest.update(hashlib.file_digest(stream, "sha256").digest())
        folder = Path(meta["name"]).stem + "-images-" + digest.hexdigest()[:20]
        target = directory.parent / folder
        for src, elements in exports.items():
            for node in elements:
                # InDesign resolves portable image references with its file:// prefix.
                node.setAttribute("href", "file://" + quote(folder + "/" + src.name))
            files.append(str(target / src.name))
        staging = directory / "publish"
        staging.mkdir()
        for src in exports:
            shutil.copyfile(src, staging / src.name)
        try:
            staging.rename(target)
        except OSError:
            if not target.is_dir() or target.is_symlink():
                raise
            for src in exports:
                existing = target / src.name
                if existing.is_symlink() or not existing.is_file():
                    raise ValueError(f"Image bundle conflict at {existing}")
                with existing.open("rb") as a, src.open("rb") as b:
                    if hashlib.file_digest(a,"sha256").digest() != hashlib.file_digest(b,"sha256").digest():
                        raise ValueError(f"Image bundle conflict at {existing}")
    output = doc.toxml(encoding="UTF-8", standalone=doc.standalone) if doc.standalone is not None else doc.toxml(encoding="UTF-8")
    (directory / "result.xml").write_bytes(output)
    return files


if __name__ == "__main__":
    print(json.dumps(prepare(Path(sys.argv[1]).resolve()), ensure_ascii=True))

