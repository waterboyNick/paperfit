"""Fit objects from the published MathType writer into manuscript placeholders.

The package exposes a collection writer. Its DOCX is the interchange format for
the preview and VML object. All relationship IDs are rebound in the destination.
"""

from importlib.metadata import PackageNotFoundError, version
from io import BytesIO
from copy import copy
from pathlib import Path
from .runtime import staging, math_collection
from zipfile import ZipFile, ZIP_DEFLATED
import posixpath

from lxml import etree
from PIL import Image

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V = "urn:schemas-microsoft-com:vml"
O = "urn:schemas-microsoft-com:office:office"
P = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"


def q(ns, local):
    return f"{{{ns}}}{local}"


from .mathtype_release import VERSION as PIN
INSTALL_HINT = (f"Install PaperFit with its math extra (python -m pip install '.[math]'), "
                f"or install academic-mathtype-engine=={PIN}. "
                "Do not silently downgrade or reconstruct formulas.")

def require_backend():
    """Check the pinned distribution before loading it; no automatic network I/O."""
    try:
        actual = version("academic-mathtype-engine")
    except PackageNotFoundError as exc:
        raise RuntimeError("MathType dependency unavailable. " + INSTALL_HINT) from exc
    if actual != PIN:
        raise ValueError(f"Manuscript adapter requires academic-mathtype-engine=={PIN}; found {actual}. " + INSTALL_HINT)
    try:
        import academic_mathtype as backend
    except ImportError as exc:
        raise RuntimeError("Cannot import the installed MathType dependency. " + INSTALL_HINT) from exc
    if getattr(backend, "__version__", None) != PIN:
        raise ValueError("MathType import does not match the pinned distribution. " + INSTALL_HINT)
    return backend


# Preserve the adapter's existing callable interface, including for other modules.
def build_docx(*args, **kwargs):
    return require_backend().build_docx(*args, **kwargs)


def compile_latex(*args, **kwargs):
    return require_backend().compile_latex(*args, **kwargs)


def pack_ole(*args, **kwargs):
    return require_backend().pack_ole(*args, **kwargs)


def validate_docx(*args, **kwargs):
    return require_backend().validate_docx(*args, **kwargs)


def preflight(equations):
    """Compile the exact authored LaTeX and report every grammar failure.

    Do not silently replace symbols, drop units, change the manuscript, or
    emit partial Word output. This gate checks syntax; preview generation and
    OLE validation still occur in the subsequent build.
    """
    if not equations:
        return {}
    backend = require_backend()
    if len(equations) > 1000:
        raise ValueError(f"The {PIN} document validator supports at most 1000 objects")
    bodies, errors, failures = {}, {}, []
    for item in equations:
        source = item["latex"]
        if source not in bodies and source not in errors:
            try:
                bodies[source] = backend.compile_latex(source)
            except ValueError as exc:
                errors[source] = str(exc)
        if source in errors:
            failures.append("Formula " + item["id"] + ": " + errors[source])
    if failures:
        raise ValueError(
            f"MathType syntax preflight failed ({len(failures)}/{len(equations)} formulas). "
            "Review the exact source notation; no automatic substitution.\n"
            + "\n".join(failures)
        )
    return bodies


def normalize_preview_shape(obj):
    """Keep the native OLE and image binding; use a VML picture frame.

    LibreOffice renders the published backend's unfilled custom path as blank.
    Restrict this adapter to an actual MathType embedded object with a preview.
    """
    ole = obj.find(q(O, "OLEObject"))
    shape = obj.find(q(V, "shape"))
    if (ole is None or ole.get("ProgID") != "Equation.DSMT4" or
            shape is None or shape.find(q(V, "imagedata")) is None):
        raise ValueError("Unexpected native MathType preview structure")
    for attribute in ("path", "coordsize", "filled", "stroked"):
        shape.attrib.pop(attribute, None)


def normalize_collection_preview(source, output, expected):
    """Adapt the official collection writer without changing its native data.

    Only the VML shape attributes in document.xml may change. This function
    accepts a freshly generated, validated donor; the caller stages both files.
    """
    source, output = Path(source), Path(output)
    if source.resolve() == output.resolve() or output.exists():
        raise ValueError("Use a new output path")
    validate_docx(source, expected)
    part = "word/document.xml"
    with ZipFile(source) as original:
        root = etree.fromstring(original.read(part), parser=etree.XMLParser(
            resolve_entities=False, no_network=True, load_dtd=False))
        objects = list(root.iter(q(W, "object")))
        if len(objects) != expected:
            raise ValueError("Unexpected MathType object count")
        for obj in objects:
            normalize_preview_shape(obj)
        updated = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
        with ZipFile(output, "w", ZIP_DEFLATED) as target:
            for item in original.infolist():
                target.writestr(copy(item), updated if item.filename == part else original.read(item))
        with ZipFile(output) as target:
            if original.namelist() != target.namelist() or any(
                original.read(n) != target.read(n) for n in original.namelist() if n != part
            ):
                raise ValueError("Collection package parts changed unexpectedly")
    validate_docx(output, expected)


def prepare(equations):
    if not equations:
        return
    bodies = preflight(equations)
    cases = {}
    for item in equations:
        key = (item["latex"], item["inline"])
        if key not in cases:
            cases[key] = {
                "id": item["id"],
                "label": item["id"],
                "latex": key[0],
                "inline": key[1],
            }
    with staging() as folder:
        donor = Path(folder) / "objects.docx"
        try:
            render_report = math_collection(list(cases.values()), donor)
        except ValueError as exc:
            raise ValueError("Formula " + str(exc).removeprefix("Case ")) from exc
        with ZipFile(donor) as z:
            document = etree.fromstring(z.read("word/document.xml"))
            rels = {
                r.get("Id"): r.get("Target")
                for r in etree.fromstring(z.read("word/_rels/document.xml.rels"))
            }

            def data(node):
                target = rels[node.get(q(R, "id"))]
                return z.read(posixpath.join("word", target).lstrip("/"))

            prepared = {}
            for key, obj in zip(cases, document.iter(q(W, "object")), strict=True):
                normalize_preview_shape(obj)
                body = bodies[key[0]]
                ole = data(obj.find(q(O, "OLEObject")))
                if ole != pack_ole(body, inline=key[1]):
                    raise ValueError(
                        f"Formula {cases[key]['id']}: donor payload mismatch"
                    )
                png = data(obj.find(f"{q(V, 'shape')}/{q(V, 'imagedata')}"))
                with Image.open(BytesIO(png)) as image:
                    pixels = image.size
                prepared[key] = dict(
                    body=body, ole=ole, png=png, pixels=pixels, object_xml=obj
                )
    for item in equations:
        item.update(prepared[(item["latex"], item["inline"])])
    measurements = {key: row for key, row in zip(cases, render_report["formulas"], strict=True)}
    render_report["formulas"] = [{**measurements[(item["latex"], item["inline"])], "id": item["id"]}
                                 for item in equations]
    return render_report
