"""Internal subprocess entry; use only the installed, pinned MathType API."""
import hashlib
from io import BytesIO
import json
import re
import os
from pathlib import Path
import shutil
import sys
import tempfile
from zipfile import ZipFile

from .runtime import failure, RuntimeIssue


def probe_upstream_temp(output_parent):
    """Test the actual tempfile behavior required by upstream 1.1.0."""
    expected = Path(os.environ["TMPDIR"]).resolve()
    try:
        if Path(tempfile.gettempdir()).resolve() != expected:
            raise RuntimeError("Python selected a different temporary directory")
        for parent in (None, output_parent):
            with tempfile.TemporaryDirectory(dir=parent) as name:
                p = Path(name) / "probe"
                p.write_bytes(b"probe")
                if p.read_bytes() != b"probe":
                    raise RuntimeError("Temporary directory readback mismatch")
            if Path(name).exists():
                raise RuntimeError("Temporary directory was not removed")
    except Exception as exc:
        raise RuntimeIssue("UPSTREAM_TEMP_FAILED", "upstream_temp", str(exc)) from exc


def preview_metrics(png, shape, case_id):
    """Bounded diagnostic metrics, not a math-to-image equivalence test."""
    from PIL import Image, ImageChops
    with Image.open(BytesIO(png), formats=["PNG"]) as image:
        if image.width * image.height > 16_000_000:
            raise RuntimeIssue("PREVIEW_INVALID", "preview", "Oversized preview: " + case_id)
        rgb = image.convert("RGB")
        ink = ImageChops.difference(rgb, Image.new("RGB", rgb.size, "white")).getbbox()
        if ink is None:
            raise RuntimeIssue("PREVIEW_BLANK", "preview", "Blank preview: " + case_id)
        pixels = list(rgb.size)
    extent = re.fullmatch(r"width:([0-9.]+)pt;height:([0-9.]+)pt", shape.get("style", ""))
    if extent is None or any(float(x) <= 0 for x in extent.groups()):
        raise RuntimeIssue("PREVIEW_INVALID", "preview", "Invalid object size: " + case_id)
    return {"preview_pixels": pixels, "ink_bbox_pixels": list(ink),
            "donor_object_points": [float(x) for x in extent.groups()],
            "preview_sha256": hashlib.sha256(png).hexdigest()}


def execute(cases, output):
    from . import released_math as adapter
    backend = adapter.require_backend()
    probe_upstream_temp(output.parent)
    # This is the pinned 1.1.0 selection rule, not an independent backend switch.
    selected = "tex" if shutil.which("latex") and shutil.which("dvipng") else "mathtext"
    backend.build_docx(cases, output)
    if not backend.validate_docx(output, len(cases)):
        raise RuntimeIssue("NATIVE_VALIDATION_FAILED", "native_structure", "Official validator did not pass")
    from lxml import etree
    with ZipFile(output) as z:
        root = etree.fromstring(z.read("word/document.xml"))
        rels = {r.get("Id"): r.get("Target") for r in etree.fromstring(z.read("word/_rels/document.xml.rels"))}
        def payload(node):
            target = rels[node.get(adapter.q(adapter.R, "id"))]
            return z.read(target.lstrip("/") if target.startswith("/") else "word/" + target)
        metrics = []
        for case, container in zip(cases, root.iter(adapter.q(adapter.W, "object")), strict=True):
            obj = container.find(adapter.q(adapter.O, "OLEObject"))
            shape = container.find(adapter.q(adapter.V, "shape"))
            expected = backend.pack_ole(backend.compile_latex(case["latex"]), inline=case.get("inline", False))
            native = payload(obj)
            if native != expected:
                raise RuntimeIssue("NATIVE_PAYLOAD_MISMATCH", "native_payload", "Formula " + case["id"])
            metrics.append({"id": case["id"], "backend": selected, "fallback": "NONE",
                            "ole_sha256": hashlib.sha256(native).hexdigest(),
                            **preview_metrics(payload(shape.find(adapter.q(adapter.V, "imagedata"))), shape, case["id"])})
    return {"status": "PASS", "backend_version": backend.__version__, "preview_backend": selected,
            "upstream_temp": "PASS", "native_structure": "PASS", "native_payload": "PASS",
            "preview_generated": "PASS", "preview_quality": "NOT_RUN", "desktop_editing": "NOT_RUN",
            "formulas": metrics}


def main():
    request, output, response = map(Path, sys.argv[1:])
    try:
        result = execute(json.loads(request.read_text(encoding="utf-8")), output)
    except Exception as exc:
        result = failure(exc, "math_generation")
        result["preview_backend_expected"] = "tex" if shutil.which("latex") and shutil.which("dvipng") else "mathtext"
    response.write_text(json.dumps(result, ensure_ascii=False), encoding="utf-8")
    return int(result["status"] != "PASS")


if __name__ == "__main__":
    raise SystemExit(main())
