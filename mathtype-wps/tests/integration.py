"""Opt-in Windows/WPS integration test. Uses only fresh synthetic DOCX files."""
import hashlib
import json
import os
from pathlib import Path
import re
import subprocess
import tempfile
from xml.etree import ElementTree as ET
from zipfile import ZipFile

HERE = Path(__file__).resolve().parent
SERVER = Path(os.environ.get("MATHTYPE_TEST_SERVER", HERE.parent / "server.cjs")).resolve()
ROOT = Path(tempfile.mkdtemp(prefix="mathtype-wps-"))
print("Test directory:", ROOT, flush=True)


def fixture(*names):
    subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-STA",
                    "-File", HERE / "fixture.ps1", *(ROOT / n for n in names)], check=True)


def inspect(filename, count, numbers=(), refs=()):
    with ZipFile(ROOT / filename) as z:
        root = ET.fromstring(z.read("word/document.xml"))
        assert len(root.findall(".//{*}OLEObject")) == count
        assert len([n for n in z.namelist() if n.startswith("word/embeddings/") and n.endswith(".bin")]) == count
    labels, links = [], []
    for p in root.iterfind(".//{*}p"):
        code = "".join(t.text or "" for t in p.findall(".//{*}instrText"))
        if "MTPlaceRef" in code and "SEQ MTEqn" in code:
            labels.append("-".join(re.findall(r"MERGEFORMAT\s+(\d+)", code)))
            assert len(p.findall(".//{*}tab")) >= 2
        if "REF MTX_" in code:
            links.extend(re.findall(r"\((\d+-\d+)\)", code))
    assert labels == list(numbers), labels
    assert links == list(refs), links


def rpc(method, params):
    rpc.seq += 1
    message = dict(jsonrpc="2.0", id=rpc.seq, method=method, params=params)
    proc.stdin.write(json.dumps(message) + "\n")
    proc.stdin.flush()
    while True:
        line = proc.stdout.readline()
        assert line, "MCP exited before returning a response"
        msg = json.loads(line)
        if msg.get("id") == rpc.seq:
            assert "error" not in msg, msg
            return msg["result"]


def call(tool, source, output=None, fail=None, **args):
    args["input_path"] = str(ROOT / source)
    if output:
        args["output_path"] = str(ROOT / output)
    result = rpc("tools/call", dict(name="wps_mathtype_" + tool, arguments=args))
    text = result["content"][0]["text"]
    if fail:
        assert result.get("isError") and fail.lower() in text.lower(), text
        assert not (ROOT / output).exists()
    else:
        assert not result.get("isError"), text
    print(tool, output, "OK", flush=True)
    if not fail:
        return json.loads(text)["equations"]


def run():
    fixture("seed.docx")
    orig = hashlib.sha256((ROOT / "seed.docx").read_bytes()).digest()
    call("insert", "seed.docx", "one.docx", marker="[[MT:k]]", latex="k")
    inspect("one.docx", 1)
    call("insert_right", "seed.docx", "fixed.docx", marker="[[MT:fixed]]",
         latex=r"\frac{1}{R}", number="(4-1)")
    inspect("fixed.docx", 1)
    call("insert", "seed.docx", "duplicate.docx", "not unique", marker="[[MT:dup]]", latex="x")
    ops = [
        dict(kind="chapter", marker="[[MT:c2]]", chapter=2),
        dict(kind="insert", marker="[[MT:first]]", id="a", latex="x^2+y^2=r^2"),
        dict(kind="chapter", marker="[[MT:c3]]", chapter=3),
        dict(kind="insert", marker="[[MT:second]]", id="b", latex="d_i"),
        dict(kind="ref", marker="[[MT:ref1]]", id="a"),
        dict(kind="ref", marker="[[MT:ref2]]", id="b"),
    ]
    for tag, tex in zip(("k", "di", "gj", "nw"), ("k", "d_i", "G_{j}", "N_w")):
        ops.append(dict(kind="inline", marker="[[MT:" + tag + "]]", latex=tex))
    call("native", "seed.docx", "mixed.docx", operations=ops)
    labels = ("2-1", "3-1")
    inspect("mixed.docx", 6, labels, labels)
    call("native", "mixed.docx", "before.docx", operations=[
        dict(kind="before", before_id="b", id="tmp", latex="a+b=c")])
    inspect("before.docx", 7, ("2-1", "3-1", "3-2"), ("2-1", "3-2"))
    call("native", "before.docx", "after.docx", operations=[dict(kind="delete", id="tmp")])
    inspect("after.docx", 6, labels, labels)
    call("native", "mixed.docx", "blocked.docx", "still referenced",
         operations=[dict(kind="delete", id="a")])
    call("native", "mixed.docx", "redirect.docx", operations=[
        {"kind": "retarget", "from": "b", "id": "a"}, dict(kind="delete", id="b")])
    inspect("redirect.docx", 5, ("2-1",), ("2-1", "2-1"))
    eq = call("list", "mixed.docx")[0]
    call("replace", "mixed.docx", "wrong.docx", "mismatch",
         shape_index=eq["index"], expected_start=eq["start"] + 1, latex="k")
    call("replace", "mixed.docx", "replaced.docx", shape_index=eq["index"],
         expected_start=eq["start"], latex=r"\frac{1}{N}\sum_{i=1}^N d_i^2")
    inspect("replaced.docx", 6, labels, labels)
    fixture("legacy.docx", "mixed.docx")
    first = call("list", "legacy.docx")[0]
    call("native", "legacy.docx", "repair.docx", operations=[
        dict(kind="bind", id="old", shape_index=first["index"], expected_start=first["start"]),
        dict(kind="insert", id="last", marker="[[MT:fixed]]", latex=r"\Delta\kappa_{i}")])
    inspect("repair.docx", 7, ("1-1", "2-1", "2-2"), ("2-1",))
    call("native", "repair.docx", "removed.docx", operations=[dict(kind="delete", id="old")])
    inspect("removed.docx", 6, ("2-1", "2-2"), ("2-1",))
    assert hashlib.sha256((ROOT / "seed.docx").read_bytes()).digest() == orig


rpc.seq = 0
with subprocess.Popen(["node", SERVER], stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                      text=True, encoding="utf-8") as proc:
    try:
        rpc("initialize", dict(protocolVersion="2025-03-26", capabilities={},
                               clientInfo=dict(name="wps-test", version="1.0")))
        proc.stdin.write('{"jsonrpc":"2.0","method":"notifications/initialized"}\n')
        run()
    finally:
        proc.stdin.close()
        proc.wait(timeout=15)
