"""Preserve internal image dependencies of Rich Data relationship parts."""

from __future__ import annotations

import posixpath
from pathlib import PurePosixPath
from typing import Any, Iterator
from zipfile import ZipFile

from openpyxl.xml.functions import fromstring, tostring

RICH_DATA_PART_PREFIX = "xl/richData/"
IMAGE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"


def _image_relationships(parts: dict[str, bytes]) -> Iterator[tuple[str, Any, list]]:
    for name, data in parts.items():
        if not (
            name.startswith(RICH_DATA_PART_PREFIX)
            and name.endswith(".rels")
            and "/_rels/" in name
        ):
            continue
        parent = str(PurePosixPath(name).parent.parent)
        root = fromstring(data)
        refs = []
        for rel in root:
            target = rel.get("Target")
            if (
                rel.get("Type") != IMAGE_REL
                or rel.get("TargetMode") == "External"
                or not target
            ):
                continue
            path = (
                target.lstrip("/")
                if target.startswith("/")
                else posixpath.normpath(posixpath.join(parent, target))
            )
            if path.startswith("xl/media/"):
                refs.append((rel, path))
        if refs:
            yield name, root, refs


def discover_rich_data_media(
    archive: ZipFile, rich_parts: dict[str, bytes]
) -> dict[str, bytes]:
    names = set(archive.namelist())
    return {
        path: archive.read(path)
        for _, _, refs in _image_relationships(rich_parts)
        for _, path in refs
        if path in names
    }


def restore_rich_data_media(
    archive: ZipFile,
    replacements: dict[str, bytes],
    media: dict[str, bytes],
    content_types: dict[str, dict[str, str]],
) -> None:
    # Existing original drawing parts are already preserved by the drawing
    # subsystem. A newly serialized drawing may otherwise reuse a Rich Data
    # image name. In that case relocate only the Rich Data image and update
    # its internal image relationships, not the drawing or its media.
    names = set(archive.namelist())
    reserved = names | set(replacements) | set(media)
    relocated = {}
    for path, data in media.items():
        if path in replacements and replacements[path] == data:
            continue
        destination = path
        if path in replacements or (
            path in names and archive.read(path) != data
        ):
            source = PurePosixPath(path)
            index = 1
            while True:
                destination = str(
                    source.with_name(f"{source.stem}-rich-{index}{source.suffix}")
                )
                if destination not in reserved:
                    break
                index += 1
            overrides = content_types.get("overrides", {})
            override = overrides.get("/" + path)
            if override is not None:
                if path not in replacements:
                    overrides.pop("/" + path)
                overrides["/" + destination] = override
            relocated[path] = destination
        replacements[destination] = data
        reserved.add(destination)

    if relocated:
        for name, root, refs in list(_image_relationships(replacements)):
            changed = False
            for rel, path in refs:
                if path in relocated:
                    target = rel.get("Target")
                    parent = str(PurePosixPath(name).parent.parent)
                    rel.set(
                        "Target",
                        "/" + relocated[path] if target.startswith("/")
                        else posixpath.relpath(relocated[path], parent),
                    )
                    changed = True
            if changed:
                replacements[name] = tostring(root)
