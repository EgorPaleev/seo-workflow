"""Inspect or fill a PowerPoint template in place within a new PPTX package."""

import argparse
from hashlib import sha256
import json
from pathlib import Path, PurePosixPath
import posixpath
import tempfile
from zipfile import ZipFile

from lxml import etree


A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def q(namespace, name):
    return f"{{{namespace}}}{name}"


def xml(package, name):
    return etree.fromstring(package.read(name), etree.XMLParser(resolve_entities=False, no_network=True))


def relationship_part(part):
    path = PurePosixPath(part)
    return str(path.parent / "_rels" / (path.name + ".rels"))


def relationships(root):
    return {element.get("Id"): element for element in root}


def resolve(part, relationship):
    if relationship.get("TargetMode") == "External":
        raise ValueError(f"{part}: external relationship")
    target = relationship.get("Target")
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target)).lstrip("/")


def slide_parts(package):
    part = "ppt/presentation.xml"
    rels = relationships(xml(package, relationship_part(part)))
    return [
        resolve(part, rels[slide.get(q(R, "id"))])
        for slide in xml(package, part).find(q(P, "sldIdLst"))
    ]


def paragraphs(slide):
    return [
        nodes for paragraph in slide.iter(q(A, "p"))
        if (nodes := list(paragraph.iter(q(A, "t"))))
    ]


def pictures(slide):
    return [
        blip for picture in slide.iter(q(P, "pic"))
        if (blip := picture.find(f".//{q(A, 'blip')}")) is not None and blip.get(q(R, "embed"))
    ]


def content(nodes):
    return [node.text or "" for node in nodes]


def digest(data):
    return sha256(data).hexdigest()


def inspect(package):
    slides = []
    for number, part in enumerate(slide_parts(package), 1):
        slide = xml(package, part)
        images = pictures(slide)
        rels = relationships(xml(package, relationship_part(part))) if images else {}
        images = [resolve(part, rels[blip.get(q(R, "embed"))]) for blip in images]
        slides.append({
            "slide": number,
            "part": part,
            "paragraphs": [
                {"index": index, "runs": content(nodes)}
                for index, nodes in enumerate(paragraphs(slide), 1)
            ],
            "images": [
                {"index": index, "part": image, "sha256": digest(package.read(image))}
                for index, image in enumerate(images, 1)
            ],
        })
    return slides


def select(items, index, label, seen):
    if type(index) is not int or not 1 <= index <= len(items) or index in seen:
        raise ValueError(f"{label}: invalid or duplicate index {index}")
    seen.add(index)
    return items[index - 1]


def fill(package, plan, assets):
    parts = slide_parts(package)
    entries = plan["slides"]
    if [entry["slide"] for entry in entries] != list(range(1, len(parts) + 1)):
        raise ValueError("List every template slide in presentation order")
    replacements = {}
    new_images = {}
    for part, entry in zip(parts, entries):
        slide_number = entry["slide"]
        if not str(entry.get("source", "")).strip() or not str(entry.get("review", "")).strip():
            raise ValueError(f"Slide {slide_number}: source and review are required")
        changes = entry.get("paragraphs", [])
        images = entry.get("images", [])
        if not changes and not images:
            continue
        slide = xml(package, part)
        seen = set()
        targets = paragraphs(slide)
        for edit in changes:
            index = edit["index"]
            label = f"Slide {slide_number}, paragraph {index}"
            nodes = select(targets, index, label, seen)
            if content(nodes) != edit["before"] or len(nodes) != len(edit["after"]):
                raise ValueError(f"{label}: text mismatch or run count differs")
            for node, value in zip(nodes, edit["after"]):
                node.text = value
        if images:
            seen = set()
            targets = pictures(slide)
            rel_part = relationship_part(part)
            root = xml(package, rel_part)
            rels = relationships(root)
            for edit in images:
                index = edit["index"]
                label = f"Slide {slide_number}, picture {index}"
                target = select(targets, index, label, seen)
                old_rel = rels[target.get(q(R, "embed"))]
                old_path = resolve(part, old_rel)
                asset = assets / edit["file"]
                suffix = PurePosixPath(old_path).suffix
                if digest(package.read(old_path)) != edit["before_sha256"] or asset.suffix.lower() != suffix.lower():
                    raise ValueError(f"{label}: template image or file format differs")
                image_part = f"ppt/media/report-slide-{slide_number}-picture-{index}{suffix}"
                if image_part in package.namelist():
                    raise ValueError(f"{label}: output image name already exists")
                new_images[image_part] = asset.read_bytes()
                rel_id = f"rIdReportImage{index}"
                while rel_id in rels:
                    rel_id += "_"
                rels[rel_id] = etree.SubElement(
                    root, old_rel.tag, Id=rel_id, Type=old_rel.get("Type"),
                    Target=posixpath.relpath(image_part, posixpath.dirname(part)),
                )
                target.set(q(R, "embed"), rel_id)
            replacements[rel_part] = etree.tostring(root, encoding="UTF-8")
        replacements[part] = etree.tostring(slide, encoding="UTF-8")
    return replacements, new_images


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("template", type=Path)
    commands = parser.add_subparsers(dest="command", required=True)
    commands.add_parser("inspect")
    render = commands.add_parser("fill")
    render.add_argument("plan", type=Path)
    render.add_argument("output", type=Path)
    args = parser.parse_args()
    with ZipFile(args.template) as package:
        if args.command == "inspect":
            print(json.dumps(inspect(package), ensure_ascii=False, indent=2))
            return
        if args.template.resolve() == args.output.resolve():
            parser.error("Choose an output path distinct from the original template")
        plan = json.loads(args.plan.read_text(encoding="utf-8"))
        replacements, images = fill(package, plan, args.plan.parent)
        with tempfile.TemporaryDirectory(dir=args.output.parent) as stage:
            path = Path(stage) / "report.pptx"
            with ZipFile(path, "w") as result:
                for member in package.infolist():
                    data = replacements[member.filename] if member.filename in replacements else package.read(member)
                    result.writestr(member, data)
                for name, data in images.items():
                    result.writestr(name, data)
            path.replace(args.output)


if __name__ == "__main__":
    main()
