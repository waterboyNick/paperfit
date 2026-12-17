"""Turn reviewed static numeric tokens into SEQ / REF fields in a separate DOCX copy."""

from collections import defaultdict
from copy import deepcopy
from io import BytesIO
from pathlib import Path
import re
from zipfile import ZipFile

from lxml import etree as ET

from ..crossref_gate import PART, W, active, read_xml, digest


def text_run(template, value):
    run = deepcopy(template)
    for tab in list(run.findall(W + "tab")):
        run.remove(tab)
    node = run.find(W + "t")
    node.text = value
    node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return run


def convert_numbering(source, candidate, plan):
    """All offsets are in one approved w:t. Supply separate families for appendices."""
    source, candidate = Path(source), Path(candidate)
    raw = source.read_bytes()
    if digest(raw) != plan["source_sha256"]:
        raise ValueError("Reviewed source version changed")
    conversions = plan["tokens"]
    if not conversions:
        raise ValueError("No reviewed numeric tokens")
    with ZipFile(BytesIO(raw)) as src:
        root = read_xml(src, PART)
        ns = {k: v for k, v in root.nsmap.items() if k}
        ns["w"] = W[1:-1]
        known = {}
        targets = {}
        grouped = defaultdict(list)
        order = {node: i for i, node in enumerate(root.iter(W + "t"))}
        bookmarks = list(root.iter(W + "bookmarkStart"))
        next_id = max((int(n.get(W + "id")) for n in bookmarks), default=0) + 1
        used_names = {n.get(W + "name") for n in bookmarks}
        for token in conversions:
            found = root.xpath(token["xpath"], namespaces=ns)
            if (
                len(found) != 1
                or getattr(found[0], "tag", None) != W + "t"
                or not active(found[0])
            ):
                raise ValueError("Token does not identify one visible text node")
            node = found[0]
            run = node.getparent()
            children = [n.tag for n in run if n.tag != W + "rPr"]
            permitted = children == [W + "t"] or (
                plan.get("preserve_tabs") is True and len(children) >= 2
                and children[-1] == W + "t" and all(t == W + "tab" for t in children[:-1])
            )
            if run.tag != W + "r" or run.getparent().tag != W + "p" or not permitted:
                raise ValueError("Token requires review of a structured or mixed run")
            # Complex field content can span siblings. Do not rewrite even its cached value.
            p = run.getparent()
            if any(
                n.tag in {W + "fldChar", W + "fldSimple", W + "instrText"}
                for n in p.iter()
            ):
                raise ValueError("Target paragraph already contains fields")
            start, end = token["start"], token["end"]
            value = token["expected"]
            if not (
                isinstance(value, str)
                and re.fullmatch(r"[1-9][0-9]*", value)
                and 0 <= start < end <= len(node.text or "")
                and node.text[start:end] == value
            ):
                raise ValueError("Static number or offsets differ from reviewed source")
            if (start and node.text[start - 1].isdigit()) or (
                end < len(node.text) and node.text[end].isdigit()
            ):
                raise ValueError("Token selects only part of a number")
            role = token["role"]
            key = token["target_id"]
            if role == "label":
                family = token["series"]
                name = "AW13_" + key
                if (
                    not re.fullmatch(r"[A-Za-z][A-Za-z0-9_]{0,30}", key)
                    or name in used_names
                ):
                    raise ValueError("Invalid or repeated target bookmark")
                if not re.fullmatch(r"AW13[A-Za-z0-9_]{1,24}", family):
                    raise ValueError("Use a distinct, named AW13 numbering series")
                known[key] = (family, value, next_id, name)
                targets.setdefault(family, []).append((order[node], start, int(value)))
                used_names.add(name)
                next_id += 1
            elif role != "reference":
                raise ValueError("Unknown token role")
            grouped[node].append(token)
        codes = [n.text or "" for n in root.iter(W + "instrText")]
        codes.extend(n.get(W + "instr", "") for n in root.iter(W + "fldSimple"))
        for family, items in targets.items():
            if any(re.search(r"\bSEQ\s+" + family + r"\b", c, re.I) for c in codes):
                raise ValueError("An existing sequence uses the requested name")
            if [v for _, _, v in sorted(items)] != list(range(1, len(items) + 1)):
                raise ValueError(
                    "New sequence must start at one and follow document order"
                )
        for node, items in grouped.items():
            run = node.getparent()
            parent = run.getparent()
            position = parent.index(run)
            parts = []
            if run.findall(W + "tab"):
                prefix = deepcopy(run)
                prefix.remove(prefix.find(W + "t"))
                parts.append(prefix)
            cursor = 0
            for item in sorted(items, key=lambda z: z["start"]):
                if item["start"] < cursor:
                    raise ValueError("Overlapping approved tokens")
                key = item["target_id"]
                if key not in known or item["expected"] != known[key][1]:
                    raise ValueError(
                        "Reference does not identify the approved printed label"
                    )
                family, value, num, name = known[key]
                if item["start"] > cursor:
                    parts.append(text_run(run, node.text[cursor : item["start"]]))
                label = item["role"] == "label"
                if label:
                    begin = ET.Element(
                        W + "bookmarkStart",
                        attrib={W + "id": str(num), W + "name": name},
                    )
                    parts.append(begin)
                field = ET.Element(W + "fldSimple")
                instruction = rf" SEQ {family} \* ARABIC " if label else f" REF {name} "
                if not label and plan.get("hyperlink_refs") is True:
                    instruction = instruction.rstrip() + r" \h "
                field.set(W + "instr", instruction)
                field.set(W + "dirty", "true")
                field.append(text_run(run, value))
                parts.append(field)
                if label:
                    parts.append(
                        ET.Element(W + "bookmarkEnd", attrib={W + "id": str(num)})
                    )
                cursor = item["end"]
            if cursor < len(node.text):
                parts.append(text_run(run, node.text[cursor:]))
            parent.remove(run)
            for index, part in enumerate(parts, position):
                parent.insert(index, part)
        buf = BytesIO()
        with ZipFile(buf, "w") as out:
            for member in src.infolist():
                value = (
                    ET.tostring(
                        root, encoding="utf-8", xml_declaration=True, standalone=True
                    )
                    if member.filename == PART
                    else src.read(member)
                )
                out.writestr(member, value)
    with candidate.open("xb") as file:
        file.write(buf.getvalue())
    return dict(
        source_sha256=digest(raw),
        candidate_sha256=digest(buf.getvalue()),
        labels=len(known),
        references=len(conversions) - len(known),
        changed_part=PART,
    )
