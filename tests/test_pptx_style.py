#!/usr/bin/env python3
"""Acceptance tests for pptx-style-profile + pptx-style-build (stdlib; no LibreOffice needed).

    python3 tests/test_pptx_style.py

Generates the brand-free fixtures, then checks the acceptance criteria: profiling three
different templates (one messy), the drift diff, a 18-slide round trip with cloned
patterns and notes, off-contract rejection, overflow and split, edit-mode passthrough,
per-clone chart data, package hygiene, and a clean skip when LibreOffice is absent.
python-pptx is used only if importable (dev tooling), to prove the output opens there.
"""

from __future__ import annotations

import contextlib
import importlib.util
import io
import json
import os
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PROFILE = ROOT / "skills" / "pptx-style-profile" / "scripts"
BUILD = ROOT / "skills" / "pptx-style-build" / "scripts"
os.environ["PPTX_STYLE_FONT_DIRS"] = str(ROOT / "tests" / "fonts")
sys.path.insert(0, str(BUILD))

import build  # noqa: E402
import lint  # noqa: E402
import pptx_core as core  # noqa: E402
import render  # noqa: E402


def load(path: Path, name: str):
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


profile_cli = load(PROFILE / "profile.py", "profile_cli")
diff_cli = load(PROFILE / "diff.py", "diff_cli")
fixtures = load(ROOT / "tests" / "fixtures" / "make_fixtures.py", "make_fixtures")

TMP = Path(tempfile.mkdtemp(prefix="pptx-style-test-"))
fixtures.main(["x", str(TMP)])


def quiet(fn, *a, **kw):
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        rc = fn(*a, **kw)
    return rc, out.getvalue() + err.getvalue()


def contract_for(name: str) -> Path:
    out = TMP / ".pptx-style" / name
    if not (out / "contract.json").exists():
        rc, log = quiet(profile_cli.main, [str(TMP / name), "--out", str(out)])
        assert rc == 0, log
    return out / "contract.json"


def run_spec(spec: dict, name: str, *extra):
    p = TMP / f"{name}.json"
    spec.setdefault("output", f"{name}.pptx")
    p.write_text(json.dumps(spec))
    return quiet(build.main, [str(p), *extra])


def agenda_fill():
    f = {"title": "Agenda"}
    for i in range(5):
        f[["body", "body3", "body5", "body7", "body9"][i]] = f"0{i + 1}"
        f[["body2", "body4", "body6", "body8", "body10"][i]] = f"Topic {chr(65 + i)} in brief"
    return f


def round_trip_spec(contract: Path) -> dict:
    s = []

    def add(slide, notes=True):
        if notes:
            slide["notes"] = f"Speaker notes for slide {len(s) + 1}: say why it matters."
        s.append(slide)

    add(
        {
            "layout": "Címdia",
            "fill": {"title": "Field operations review", "subtitle": "Quarterly update"},
        },
        notes=False,
    )
    add({"layout": "Agenda", "fill": agenda_fill()})
    add(
        {
            "layout": "Section Header",
            "fill": {"title": "Where we are", "body": "Context and numbers"},
        },
        notes=False,
    )
    add(
        {
            "layout": "Title and Content",
            "fill": {
                "title": "Demand doubled in two regions",
                "body": ["North grew fastest", "South steady", "Capacity is the constraint"],
            },
        }
    )
    add(
        {
            "pattern": "key-numbers",
            "fill": {
                "title": "Three numbers that matter",
                "t1": "Source: internal tracker",
                "g1": [
                    {"t1": "2x", "t2": "orders"},
                    {"t1": "14 d", "t2": "lead time"},
                    {"t1": "93%", "t2": "on-time rate"},
                ],
            },
        }
    )
    add(
        {
            "pattern": "three-ways-we-help",
            "fill": {
                "t1": "Three levers",
                "g1": [
                    {"t1": "Hire", "t2": "Add a second shift."},
                    {"t1": "Automate", "t2": "Pick-to-light in hall B."},
                ],
            },
        }
    )
    add(
        {
            "layout": "Two Content",
            "fill": {
                "title": "Options side by side",
                "body": ["Build in-house", "Slower start"],
                "body2": ["Partner", "Faster, less control"],
            },
        }
    )
    add(
        {
            "pattern": "option-comparison",
            "fill": {
                "title": "Partner wins on speed",
                "tbl1": [
                    ["Criterion", "In-house", "Partner"],
                    ["Speed", "", ""],
                    ["Cost", "", ""],
                    ["Risk", "", ""],
                ],
                "mark18": None,
            },
        }
    )
    add(
        {"layout": "Section Header", "fill": {"title": "The plan", "body": "Four quarters"}},
        notes=False,
    )
    add(
        {
            "pattern": "timeline",
            "fill": {
                "title": "Rollout over four quarters",
                "tbl1": [
                    ["Stream", "Q1", "Q2", "Q3", "Q4"],
                    ["Pilot", "", "", "", ""],
                    ["Scale", "", "", "", ""],
                    ["Run", "", "", "", ""],
                ],
                "bar1": {"row": 2, "from": 2, "to": 2},
                "bar2": {"row": 3, "from": 3, "to": 4},
                "bar3": {"row": 4, "from": 5, "to": 5},
            },
        }
    )
    add(
        {
            "layout": "Title and Content",
            "fill": {
                "title": "Risks we are watching",
                "body": [
                    "Hiring lead time",
                    "Vendor lock-in",
                    {"text": "Exit clause negotiated", "level": 1},
                ],
            },
        }
    )
    add({"layout": "Title Only", "fill": {"title": "Budget is unchanged"}})
    add(
        {
            "pattern": "key-numbers",
            "fill": {
                "title": "What success looks like",
                "t1": "Targets for Q4",
                "g1": [{"t1": "<10 d", "t2": "lead time"}, {"t1": "97%", "t2": "on time"}],
            },
        }
    )
    add(
        {
            "layout": "Title and Content",
            "fill": {
                "title": "Decisions needed today",
                "body": ["Approve the partner pilot", "Release hiring budget"],
            },
        }
    )
    add(
        {
            "pattern": "three-ways-we-help",
            "fill": {
                "t1": "Next steps",
                "g1": [
                    {"t1": "Week 1", "t2": "Sign the pilot."},
                    {"t1": "Week 2", "t2": "Start hiring."},
                    {"t1": "Week 4", "t2": "First review."},
                ],
            },
        }
    )
    add(
        {
            "layout": "Title and Content",
            "fill": {
                "title": "Appendix: method",
                "body": ["Data from the order tracker", "Q1-Q3 actuals"],
            },
        }
    )
    add({"layout": "Title Only", "fill": {"title": "Questions"}})
    add(
        {"layout": "Címdia", "fill": {"title": "Thank you", "subtitle": "ops-team@example.org"}},
        notes=False,
    )
    return {"contract": str(contract), "slides": s}


# --- tests ----------------------------------------------------------------------------


def test_core_copies_identical():
    assert (PROFILE / "pptx_core.py").read_bytes() == (BUILD / "pptx_core.py").read_bytes(), (
        "sync pptx_core.py"
    )


def test_profile_three_templates():
    for name in ("clean.pptx", "messy.potx", "charts.pptx"):
        c = core.load_contract(contract_for(name))
        assert c["layouts"] and c["patterns"] and c["theme"]["colors"], name
        assert (contract_for(name).parent / "STYLE.md").read_text().startswith("# Style guide")
        assert len(c["source"]["sha256"]) == 64 and c["source"]["parts"]
    c = core.load_contract(contract_for("clean.pptx"))
    assert {p["id"] for p in c["patterns"]} >= {
        "three-ways-we-help",
        "timeline",
        "option-comparison",
        "key-numbers",
    }
    assert any(ch["role"] == "slide_number" for m in c["masters"] for ch in m["chrome"])


def test_profile_messy_traits():
    c = core.load_contract(contract_for("messy.potx"))
    codes = {a["code"] for a in c["ai_readiness"]}
    for need in (
        "prompt-text-as-content",
        "duplicate-shape-names",
        "export-artifact-names",
        "hardcoded-colour",
        "localized-layout-name",
        "decorative-sample-slide",
    ):
        assert need in codes, need
    assert c["source"]["kind"] == "potx"
    title = next(L for L in c["layouts"] if L["name"] == "Címdia")
    assert title["art"]["background"] == "image", "art lives on the layout"
    agenda = next(L for L in c["layouts"] if L["name"] == "Agenda")
    assert agenda["art"]["pictures"] == 1
    assert [p["prompt"] for p in agenda["placeholders"] if p["prompt_looks_like_content"]] == [
        "01",
        "02",
        "03",
        "04",
        "05",
    ]
    num = [ch for m in c["masters"] for ch in m["chrome"] if ch["role"] == "slide_number"]
    assert num and not num[0]["placeholder"], "page number is a text box with a slidenum field"
    cards = next(P for P in c["patterns"] if P["id"] == "three-ways-we-help")
    assert cards["repeats"]["g1"]["count"] == 3 and not cards["placeholders_used"]


def test_diff_drift():
    rc, log = quiet(diff_cli.main, [str(contract_for("messy.potx")), str(TMP / "drift.potx")])
    assert rc == 1, log
    for want in (
        "'Two Content' renamed to 'Two Columns'",
        "'Picture with Caption' removed",
        "placeholder body moved",
        "accent2",
    ):
        assert want in log, (want, log)
    rc, _ = quiet(diff_cli.main, [str(contract_for("messy.potx")), str(TMP / "messy.potx")])
    assert rc == 0


def test_round_trip_18_slides():
    spec = round_trip_spec(contract_for("messy.potx"))
    rc, log = run_spec(spec, "roundtrip")
    assert rc == 0, log
    out = TMP / "roundtrip.pptx"
    rep = json.loads(out.with_suffix(".build.json").read_text())
    patterns = {r["source"] for r in rep["slides"] if r["source"].startswith("pattern:")}
    assert len(rep["slides"]) == 18 and len(patterns) >= 3, rep["slides"]
    assert not [f for f in rep["lint"] if f["severity"] == "error"], rep["lint"]
    pkg = core.Package(out)
    assert pkg.content_type(pkg.main) == core.CT_PRES, ".potx flipped to .pptx"
    assert len(pkg.slides()) == 18
    names = set(pkg.parts)
    assert (
        not [n for n in names if n.startswith("ppt/media/")]
        or len([n for n in names if n.startswith("ppt/media/")]) < 10
    ), "icon bank dropped"
    assert (
        set(pkg.reachable()) | {n for n in names if n.endswith(".rels")} | {"[Content_Types].xml"}
        >= names
    ), "no orphans"
    pres = pkg.xml(pkg.main)
    assert pres.find(core.q("p:custShowLst")) is None, "custom show of removed samples pruned"
    assert not list(pres.iter(core.q("p14:section"))), "sample sections dropped"
    for sp in pkg.slides():
        raw = pkg.parts[sp]
        if b"mc:Ignorable" in raw:
            assert b"xmlns:a14=" in raw and b"xmlns:p14=" in raw, "Ignorable prefixes stay declared"
    cards = [r["part"] for r in rep["slides"] if r["source"] == "pattern:three-ways-we-help"]
    assert b"p:timing" not in pkg.parts[cards[0]], "animation removed with the deleted card"
    texts = " ".join(
        " ".join(core.paragraphs(core.txbody(el)))
        for sp in pkg.slides()
        for _p, el, _b in core.iter_shapes(
            pkg.xml(sp).find(f"{core.q('p:cSld')}/{core.q('p:spTree')}")
        )
    )
    for leftover in ("Three ways we help", "Key numbers", "Source: fixture data", "Card heading"):
        assert leftover not in texts, leftover
    try:
        from pptx import Presentation  # dev tooling only
    except ImportError:
        print("    (python-pptx not installed: open check skipped)")
    else:
        prs = Presentation(str(out))
        assert len(prs.slides) == 18
        content = [s for i, s in enumerate(prs.slides) if i not in (0, 2, 8, 17)]
        assert all(s.has_notes_slide and s.notes_slide.notes_text_frame.text for s in content)


def test_preview_gate():
    spec = round_trip_spec(contract_for("messy.potx"))
    rc, log = run_spec(spec, "gate", "--slides", "1,10")
    assert rc == 0, log
    assert len(core.Package(TMP / "gate.preview.pptx").slides()) == 2


def test_off_contract_rejected():
    spec = {
        "contract": str(contract_for("messy.potx")),
        "slides": [
            {
                "layout": "Title Only",
                "fill": {"title": "Hi", "color": "FF00FF", "font": "Comic Sans MS"},
            },
            {"layout": "Title Only", "fill": {"title": "Hi"}, "textbox": {"x": 1, "y": 9}},
            {"layout": "Title Onyl", "fill": {"title": "Hi"}},
            {"pattern": "timeline", "fill": {"title": "T", "bogus": 1}},
        ],
    }
    rc, log = run_spec(spec, "offcontract")
    assert rc == 2 and not (TMP / "offcontract.pptx").exists(), log
    assert (
        log.count("off-contract") >= 3 and "did you mean 'Title Only'" in log and "'bogus'" in log
    ), log


def test_drift_blocks_build():
    c = json.loads(contract_for("messy.potx").read_text())
    spec = {
        "contract": str(contract_for("messy.potx")),
        "template": str(TMP / "drift.potx"),
        "slides": [{"layout": "Title Only", "fill": {"title": "x"}}],
    }
    rc, log = run_spec(spec, "drifted")
    assert rc == 3 and "BREAKING" in log and not (TMP / "drifted.pptx").exists(), log
    assert c["source"]["sha256"] != core.sha256((TMP / "drift.potx").read_bytes())


def test_overflow_and_split():
    long = [
        f"Point number {i} carries a deliberately long sentence that keeps going" for i in range(14)
    ]
    base = {
        "contract": str(contract_for("clean.pptx")),
        "slides": [
            {
                "layout": "Title and Content",
                "fill": {"title": "Too much", "body": long},
                "notes": "n",
            }
        ],
    }
    rc, log = run_spec(json.loads(json.dumps(base)), "overflow")
    assert rc == 1 and "text-overflow" in log and "needs" in log and "fits" in log, log
    base["slides"][0]["allow_split"] = True
    rc, log = run_spec(base, "split")
    assert rc == 0, log
    pkg = core.Package(TMP / "split.pptx")
    assert len(pkg.slides()) >= 2
    titles = [
        " ".join(core.paragraphs(core.txbody(el)))
        for sp in pkg.slides()
        for _p, el, _b in core.iter_shapes(
            pkg.xml(sp).find(f"{core.q('p:cSld')}/{core.q('p:spTree')}")
        )
        if core.ph_of(el) is not None and core.ph_type(core.ph_of(el)) == "title"
    ]
    assert titles[1].endswith("(cont.)"), titles


def test_edit_mode_passthrough():
    if not (TMP / "roundtrip.pptx").exists():
        test_round_trip_18_slides()
    base = TMP / "roundtrip.pptx"
    slides = [{"keep": i} for i in range(1, 19)]
    slides[3] = {"keep": 4, "fill": {"title": "Demand tripled in two regions"}}
    del slides[16]
    slides.append({"layout": "Title Only", "fill": {"title": "Added at the end"}, "notes": "new"})
    spec = {"contract": str(contract_for("messy.potx")), "base": str(base), "slides": slides}
    rc, log = run_spec(dict(spec), "edited-implicit")
    assert rc == 2 and "neither kept nor removed" in log, "implicit deletion must be refused"
    rc, log = run_spec({**spec, "output": str(base)}, "edited-overwrite")
    assert rc == 2 and "refusing to overwrite" in log, log
    spec["remove"] = [17]
    rc, log = run_spec(spec, "edited")
    assert rc == 0, log
    rep = json.loads((TMP / "edited.build.json").read_text())
    assert rep["counts"] == {"unchanged": 16, "patched": 1, "added": 1, "removed": 1}, rep["counts"]
    assert rep["unchanged_slides_byte_identical"] is True
    a, b = core.Package(base), core.Package(TMP / "edited.pptx")
    same = [p for p in a.slides() if p in b.parts and a.parts[p] == b.parts[p]]
    assert len(same) == 16


def test_replace_is_strict():
    if not (TMP / "roundtrip.pptx").exists():
        test_round_trip_18_slides()
    keep = [{"keep": i} for i in range(1, 19)]
    keep[3] = {"keep": 4, "replace": {"North grew fastest": "North grew fastest again"}}
    spec = {
        "contract": str(contract_for("messy.potx")),
        "base": str(TMP / "roundtrip.pptx"),
        "slides": keep,
    }
    rc, log = run_spec(spec, "replaced")
    assert rc == 0, log
    keep[3] = {"keep": 4, "replace": {"no such words": "x"}}
    rc, log = run_spec(spec, "replaced-missing")
    assert rc == 2 and "not found" in log, log


def test_theme_only_change_is_not_breaking():
    pkg = core.Package(TMP / "clean.pptx")
    theme = pkg.related(pkg.masters()[0], "theme")[0]
    root = pkg.xml(theme)
    acc = root.find(f".//{core.q('a:accent3')}")[0]
    acc.set("val", "123456")
    pkg.touch(theme)
    pkg.save(TMP / "clean-recolour.pptx")
    rc, log = quiet(
        diff_cli.main, [str(contract_for("clean.pptx")), str(TMP / "clean-recolour.pptx")]
    )
    assert rc == 0 and "accent3" in log and "BREAKING (0)" in log, log


def test_pattern_rename_detected():
    old = core.load_contract(contract_for("clean.pptx"))
    new = json.loads(json.dumps(old))
    p = next(x for x in new["patterns"] if x["id"] == "timeline")
    p["id"] = "roadmap"
    d = core.diff_contracts(old, new)
    assert d["breaking"] == [
        "pattern 'timeline' renamed to 'roadmap' (the sample slide's title changed; update specs)"
    ], d


def test_images_keep_aspect_and_alt():
    wide = TMP / "wide.png"
    wide.write_bytes(fixtures.png((200, 60, 60), w=40, h=10))
    spec = {
        "contract": str(contract_for("clean.pptx")),
        "slides": [
            {
                "layout": "Picture with Caption",
                "fill": {
                    "title": "Site",
                    "body": "Hall B",
                    "pic": {"image": str(wide), "alt": "Hall B floor plan"},
                },
                "notes": "n",
            }
        ],
    }
    rc, log = run_spec(spec, "picture")
    assert rc == 0, log
    pkg = core.Package(TMP / "picture.pptx")
    root = pkg.xml(pkg.slides()[0])
    rect = next(root.iter(core.q("a:srcRect")))
    assert rect.get("l") and rect.get("r"), "wide image is centre-cropped left/right, not stretched"
    assert any(c.get("descr") == "Hall B floor plan" for c in root.iter(core.q("p:cNvPr")))


def test_chart_clones_are_independent():
    c = contract_for("charts.pptx")
    chart = next(
        P
        for P in core.load_contract(c)["patterns"]
        if any(s["kind"] == "chart" for s in P["slots"].values())
    )

    def slide(vals):
        return {
            "pattern": chart["id"],
            "fill": {
                "title": f"Series {vals[0]}",
                "chart1": {
                    "categories": ["A", "B", "C"],
                    "series": [{"name": "Units", "values": vals}],
                },
            },
            "notes": "n",
        }

    rc, log = run_spec(
        {"contract": str(c), "slides": [slide([1, 2, 3]), slide([9, 8, 7])]}, "charts-out"
    )
    assert rc == 0, log
    pkg = core.Package(TMP / "charts-out.pptx")
    charts = [n for n in pkg.parts if n.startswith("ppt/charts/chart")]
    embeds = [n for n in pkg.parts if n.startswith("ppt/embeddings/")]
    assert len(charts) == 2 and len(embeds) == 2, (charts, embeds)
    vals = [[v.text for v in pkg.xml(ch).iter(core.q("c:v"))] for ch in sorted(charts)]
    assert vals[0] != vals[1] and any(v in vals[1] for v in ("9", "9.0")), vals
    for e in embeds:
        assert zipfile.ZipFile(io.BytesIO(pkg.parts[e])).testzip() is None


def test_lint_flags_hand_edits():
    if not (TMP / "roundtrip.pptx").exists():
        test_round_trip_18_slides()
    pkg = core.Package(TMP / "roundtrip.pptx")
    sp = pkg.slides()[3]
    root = pkg.xml(sp)
    run = next(root.iter(core.q("a:rPr")))
    fill = core.sub(run, "a:solidFill")
    core.sub(fill, "a:srgbClr", val="FF10F0")
    core.sub(run, "a:latin", typeface="Comic Sans MS")
    pkg.touch(sp)
    pkg.save(TMP / "hand.pptx")
    found = {
        f["code"]
        for f in lint.lint(TMP / "hand.pptx", core.load_contract(contract_for("messy.potx")))
    }
    assert {"off-palette-colour", "off-theme-font"} <= found, found


def test_render_skips_without_libreoffice():
    real = core.find_soffice
    core.find_soffice = lambda: None
    try:
        rc, log = quiet(
            render.main,
            [str(TMP / "split.pptx") if (TMP / "split.pptx").exists() else str(TMP / "clean.pptx")],
        )
        assert rc == 0 and "SKIPPED" in log, log
        rc, _ = quiet(render.main, [str(TMP / "clean.pptx"), "--require"])
        assert rc == 3
    finally:
        core.find_soffice = real


def test_powerpoint_authored_deck():
    """python-pptx's default template was saved by PowerPoint: round-trip it if available."""
    try:
        import pptx
    except ImportError:
        print("    (python-pptx not installed: skipped)")
        return
    src = Path(pptx.__file__).parent / "templates" / "default.pptx"
    out = TMP / ".pptx-style" / "pp"
    rc, log = quiet(profile_cli.main, [str(src), "--out", str(out)])
    assert rc == 0, log
    smoke = build.smoke_spec(core.load_contract(out / "contract.json"))
    smoke["contract"] = str(out / "contract.json")
    smoke["output"] = "pp-smoke.pptx"
    rc, log = run_spec(smoke, "pp-smoke")
    assert rc == 0, log
    pkg = core.Package(TMP / "pp-smoke.pptx")
    for n, raw in pkg.parts.items():
        if n.endswith(".xml") and b"mc:Ignorable=" in raw:
            root, decls = core.parse_xml(raw)
            prefixes = root.get(f"{{{core.NS['mc']}}}Ignorable", "").split()
            declared = {p for p, _u in decls}
            assert set(prefixes) <= declared, (n, prefixes, declared)


def mutate(name: str, out: str, edit) -> Path:
    """Copy a fixture with its raw parts changed: edit(parts) gets {name: bytes}."""
    with zipfile.ZipFile(TMP / name) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    edit(parts)
    with zipfile.ZipFile(TMP / out, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)
    return TMP / out


def swap(parts: dict, name: str, old: str, new: str) -> None:
    text = parts[name].decode("utf-8")
    assert old in text, (name, old)
    parts[name] = text.replace(old, new, 1).encode("utf-8")


def add_part(parts: dict, owner: str, rid: str, rtype: str, name: str, data: bytes, ctype: str):
    """Register a part and a relationship to it from `owner`."""
    parts[name] = data
    swap(
        parts,
        "[Content_Types].xml",
        "</Types>",
        f'<Override PartName="/{name}" ContentType="{ctype}"/></Types>',
    )
    rel = f'<Relationship Id="{rid}" Type="{core.RT}{rtype}" Target="/{name}"/></Relationships>'
    swap(parts, core.rels_name(owner), "</Relationships>", rel)


def slide_with(name: str, tag: str) -> str:
    """Part name of the first fixture slide whose XML holds `tag`."""
    pkg = core.Package(TMP / name)
    return next(p for p in pkg.slides() if tag.encode() in pkg.parts[p])


def test_untrusted_packages_are_refused():
    def dtd(parts, encoding="utf-8"):
        text = parts["ppt/slides/slide1.xml"].decode().split("?>", 1)[1]
        text = '<!DOCTYPE p [<!ENTITY e "boom">]>' + text.replace("<a:t>", "<a:t>&e;", 1)
        head = f'<?xml version="1.0" encoding="{encoding}"?>'
        parts["ppt/slides/slide1.xml"] = (head + text).encode(encoding)

    def macros(parts):
        old, new = core.CT_PRES, "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml"
        swap(parts, "[Content_Types].xml", old, new)

    cases = {
        "dtd.pptx": (dtd, "declares a DTD"),
        "dtd16.pptx": (lambda p: dtd(p, "utf-16"), "declares a DTD"),
        "macros.pptx": (macros, "macro-enabled"),
        "no-types.pptx": (lambda p: p.pop("[Content_Types].xml"), "not an Office document"),
        "no-pres.pptx": (lambda p: p.pop("ppt/presentation.xml"), "presentation part is missing"),
        "word.pptx": (
            lambda p: p.update({"ppt/presentation.xml": b"<document/>"}),
            "not a PowerPoint presentation",
        ),
    }
    for name, (edit, want) in cases.items():
        path = mutate("clean.pptx", name, edit)
        rc, log = quiet(profile_cli.main, [str(path), "--out", str(TMP / "refused")])
        assert rc == 1 and want in log, (name, log)
    with (
        zipfile.ZipFile(TMP / "bomb.pptx", "w", zipfile.ZIP_DEFLATED) as z,
        z.open("ppt/media/zeros.bin", "w") as part,
    ):
        for _ in range(core.BOMB_BYTES // 2**20 + 1):
            part.write(bytes(2**20))
    rc, log = quiet(profile_cli.main, [str(TMP / "bomb.pptx"), "--out", str(TMP / "refused")])
    assert rc == 1 and "zip bomb" in log, log
    assert not (TMP / "refused").exists()
    spec = {"contract": str(contract_for("clean.pptx")), "base": str(TMP / "macros.pptx")}
    rc, log = run_spec({**spec, "slides": [{"keep": 1}]}, "from-macros")
    assert rc == 2 and "macro-enabled" in log, log


def test_existing_files_survive():
    template = TMP / "own-template.pptx"
    template.write_bytes((TMP / "clean.pptx").read_bytes())
    contract = contract_for("own-template.pptx")
    deck = {"contract": str(contract), "slides": [{"layout": "Title Only", "fill": {"title": "A"}}]}
    (TMP / "mine.pptx").write_bytes(b"somebody's deck")
    rc, log = run_spec(dict(deck), "mine")
    assert rc == 2 and "did not build it" in log, log
    assert (TMP / "mine.pptx").read_bytes() == b"somebody's deck"
    before = template.read_bytes()
    for extra in ((), ("--force",)):
        rc, log = run_spec({**deck, "output": template.name}, "over-template", *extra)
        assert rc == 2 and "overwrite the template" in log, log
    assert template.read_bytes() == before
    assert run_spec(dict(deck), "mine", "--force")[0] == 0
    assert run_spec(dict(deck), "mine")[0] == 0, "rebuilding its own output needs no flag"
    core.Package(TMP / "mine.pptx").save(TMP / "mine.pptx")  # saved again, as PowerPoint would
    with zipfile.ZipFile(TMP / "mine.pptx", "a") as z:
        z.comment = b"edited"
    rc, log = run_spec(dict(deck), "mine")
    assert rc == 2 and "changed after" in log, log
    alias = TMP / "alias.pptx"  # the base deck under another name
    alias.symlink_to(TMP / "mine.pptx")
    keep = {**deck, "base": "mine.pptx", "output": "alias.pptx", "slides": [{"keep": 1}]}
    rc, log = run_spec(keep, "over-base", "--force")
    assert rc == 2 and "overwrite the base deck" in log, log


def test_bad_fill_values_are_rejected():
    c = str(contract_for("clean.pptx"))
    table = {"title": "T", "bar1": None, "bar2": None, "bar3": None}
    content, timeline = {"layout": "Title and Content"}, {"pattern": "timeline"}
    for slide, fill, want in (
        (content, {"body": [{"text": "x", "color": "FF0000"}]}, "off-contract"),
        (content, {"body": [{"txt": "x"}]}, "unknown key 'txt'"),
        (content, {"body": [{"text": "x", "level": 9}]}, "0 to 8"),
        (content, {"body": []}, "non-empty"),
        (content, {"body": True}, "takes text"),
        ({"layout": "Picture with Caption"}, {"pic": 5}, "takes a picture"),
        (timeline, {**table, "tbl1": []}, "at least one"),
        (timeline, {**table, "tbl1": [[{"text": "x"}]]}, "cells are text"),
        (timeline, {**table, "tbl1": [["x"]], "bar1": {"row": "2"}}, "is a bar"),
    ):
        spec = {"contract": c, "slides": [{**slide, "fill": {"title": "T", **fill}, "notes": "n"}]}
        rc, log = run_spec(spec, "badfill")
        assert rc == 2 and want in log and not (TMP / "badfill.pptx").exists(), (fill, log)
    spec = {"contract": c, "slides": [{"layout": "Title Only", "fill": {"title": "T"}}]}
    rc, log = run_spec(spec, "badfill", "--slides", "7")
    assert rc == 2 and "slides 1..1" in log, log
    rc, log = quiet(build.main, [str(TMP / "no-such-spec.json")])
    assert rc == 2, "exit 1 is reserved for a deck that was built"


def test_charts_show_the_given_data():
    def chart(parts):
        name = next(n for n in parts if n.startswith("ppt/charts/chart") and n.endswith(".xml"))
        text = parts[name].decode()
        text = text.replace("<c:chart>", "<c:chart>" + TITLE, 1).replace("General", "0%")
        cat = text[text.index("<c:cat>") : text.index("</c:cat>")]
        years = cat.replace("strRef", "numRef").replace("strCache", "numCache")
        parts[name] = text.replace(cat, years).encode()

    title = "<a:p><a:r><a:rPr/><a:t>Sample chart title</a:t></a:r></a:p>"
    TITLE = f"<c:title><c:tx><c:rich><a:bodyPr/>{title}</c:rich></c:tx></c:title>"
    c = contract_for(mutate("charts.pptx", "years.pptx", chart).name)
    pid, slot = next(
        (P["id"], S)
        for P in core.load_contract(c)["patterns"]
        for S in P["slots"].values()
        if S["kind"] == "chart"
    )
    assert slot["series"] >= 1 and slot["text"] == ["Sample chart title"], slot
    assert slot["chart_type"].endswith("Chart"), slot

    def go(name, **fill):
        slide = {"pattern": pid, "fill": {"title": "T", **fill}, "notes": "n"}
        return run_spec({"contract": str(c), "slides": [slide]}, name)

    rc, log = go("chart-left")
    assert rc == 2 and "sample chart data" in log, log
    data = {"categories": ["2026", "2027"], "series": [{"name": "S", "values": [0.25, 0.5]}]}
    rc, log = go("chart-text", chart1=data)
    assert rc == 0 and "Sample chart title" in log, "the leftover title is reported"
    rc, log = go("chart-short", chart1={**data, "categories": ["2026"]})
    assert rc == 2 and "2 values for 1 categories" in log, log
    for name, cats, ref in (("text", ["2026", "2027"], "str"), ("number", [2026, 2027], "num")):
        rc, log = go(f"chart-{name}s", chart1={**data, "categories": cats, "title": "Real"})
        assert rc == 0 and "Sample" not in log, log
        pkg = core.Package(TMP / f"chart-{name}s.pptx")
        root = pkg.xml(next(n for n in pkg.parts if n.startswith("ppt/charts/chart")))
        cat = next(root.iter(core.q("c:cat")))
        assert cat.find(f"{core.q(f'c:{ref}Ref')}/{core.q(f'c:{ref}Cache')}") is not None, name
        val = next(root.iter(core.q("c:val")))
        assert next(val.iter(core.q("c:formatCode"))).text == "0%", "percentages stay percentages"
        assert core.chart_texts(root)[0][1] == "Real"
    rc, log = go("chart-none", chart1=None)
    assert rc == 0, log
    left = [n for n in core.Package(TMP / "chart-none.pptx").parts if "chart" in n or "embed" in n]
    assert not left, f"a deleted chart leaves its sample data in the file: {left}"


def test_content_no_fill_can_change_is_declared():
    owner = slide_with("clean.pptx", "Key numbers")
    frame = (
        '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="90" name="Diagram"/>'
        "<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>"
        '<p:xfrm><a:off x="914400" y="914400"/><a:ext cx="914400" cy="914400"/></p:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">'
        '<d:relIds xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/diagram"'
        ' r:dm="rId90"/></a:graphicData></a:graphic></p:graphicFrame></p:spTree>'
    )

    def smartart(parts):
        swap(parts, owner, "</p:spTree>", frame)
        swap(parts, owner, "<p:sld ", '<p:sld show="0" ')
        part = "ppt/diagrams/data1.xml"
        ctype = "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"
        add_part(parts, owner, "rId90", "diagramData", part, b"<x>Sample boss</x>", ctype)

    c = contract_for(mutate("clean.pptx", "smartart.pptx", smartart).name)
    contract = core.load_contract(c)
    P = next(P for P in contract["patterns"] if P["id"] == "key-numbers")
    assert P["slots"]["obj1"]["what"] == "SmartArt graphic", P["slots"]
    assert "uneditable-content" in {a["code"] for a in contract["ai_readiness"]}
    assert "keep or delete only" in (c.parent / "STYLE.md").read_text()
    fill = {"title": "T", "g1": [{"t1": "1", "t2": "a"}]}

    def go(name, **more):
        slide = {"pattern": "key-numbers", "fill": {**fill, **more}, "notes": "n"}
        return run_spec({"contract": str(c), "slides": [slide]}, name)

    rc, log = go("smart-silent")
    assert rc == 2 and "still holds a SmartArt" in log, log
    rc, log = go("smart-kept", obj1=True)
    assert rc == 0 and "keeps the template's own SmartArt" in log, log
    pkg = core.Package(TMP / "smart-kept.pptx")
    assert pkg.xml(pkg.slides()[0]).get("show") is None, "a hidden sample gives a visible slide"
    rc, log = go("smart-gone", obj1=None)
    assert rc == 0, log
    assert not [n for n in core.Package(TMP / "smart-gone.pptx").parts if "diagram" in n]


def test_pictures_are_really_replaced():
    messy = core.load_contract(contract_for("messy.potx"))
    P = next(P for P in messy["patterns"] if any(S["kind"] == "image" for S in P["slots"].values()))
    svg = '<a:extLst><a:ext uri="x"><s:svgBlip xmlns:s="urn:svg" r:embed="{}"/></a:ext></a:extLst>'

    def add_svg(parts):
        text = parts[P["part"]].decode()
        i = text.index("<a:blip ")
        rid = text[i:].split('r:embed="')[1].split('"')[0]
        j = text.index("/>", i)
        parts[P["part"]] = (text[:j] + f">{svg.format(rid)}</a:blip>" + text[j + 2 :]).encode()

    c = contract_for(mutate("messy.potx", "svg.potx", add_svg).name)
    (TMP / "photo.gif").write_bytes(fixtures.png((1, 2, 3), w=10, h=40))  # a PNG, whatever it says
    fill = {k: None for k, S in P["slots"].items() if S["kind"] in ("text", "bullets")}
    slot = next(k for k, S in P["slots"].items() if S["kind"] == "image")
    slide = {"pattern": P["id"], "fill": {**fill, slot: {"image": "photo.gif"}}, "notes": "n"}
    _rc, log = run_spec({"contract": str(c), "slides": [slide]}, "svg-out")
    pkg = core.Package(TMP / "svg-out.pptx")  # exists: the path is relative to the spec
    pic = next(x for x in pkg.xml(pkg.slides()[0]).iter(core.q("p:pic")))
    blip = next(pic.iter(core.q("a:blip")))
    assert blip.find(core.q("a:extLst")) is None, "PowerPoint would go on showing the old SVG"
    assert pkg.rel_part(pkg.slides()[0], blip.get(core.q("r:embed"))).endswith(".png"), log
    (TMP / "error.png").write_text("<html>404</html>")
    slide["fill"][slot] = "error.png"
    rc, log = run_spec({"contract": str(c), "slides": [slide]}, "html-out")
    assert rc == 2 and "not a PNG, JPEG or GIF" in log, log
    test_images_keep_aspect_and_alt()
    base = {"contract": str(contract_for("clean.pptx")), "base": "picture.pptx"}
    keep = {"keep": 1, "fill": {"pic": {"image": "photo.gif", "alt": "new"}, "body": None}}
    rc, log = run_spec({**base, "slides": [keep]}, "picture-kept")
    assert rc == 0, log
    pkg = core.Package(TMP / "picture-kept.pptx")
    root = pkg.xml(pkg.slides()[0])
    pic = next(root.iter(core.q("p:pic")))
    assert core.cnv(pic).get("descr") == "new" and pic.find(core.q("p:txBody")) is None
    assert len([n for n in pkg.parts if n.startswith("ppt/media/") and "image" in n]) >= 1
    rc, log = run_spec({**base, "slides": [{"keep": 1, "fill": {"pic": "text"}}]}, "picture-text")
    assert rc == 2 and "holds a picture" in log, log


def test_tables_that_would_break_or_overflow():
    c, owner = contract_for("clean.pptx"), slide_with("clean.pptx", "<a:tbl>")
    none = {"bar1": None, "bar2": None, "bar3": None}

    def go(name, rows, contract=c):
        slide = {"pattern": "timeline", "fill": {"title": "T", **none, "tbl1": rows}, "notes": "n"}
        return run_spec({"contract": str(contract), "slides": [slide]}, name)

    head = ["Stream", "Q1", "Q2", "Q3", "Q4"]
    rc, log = go("table-tall", [head, *[["many words in a narrow cell " * 12] * 5] * 3])
    assert rc == 1 and "table-overflow" in log, log
    rc, log = go("table-grows", [head, ["many words in a narrow cell " * 6, "", "", "", ""]])
    assert rc == 0 and "table-row-grows" in log, log

    def merge(parts):
        rows = parts[owner].decode().split("<a:tr ")
        rows[2] = rows[2].replace("<a:tc>", '<a:tc rowSpan="2">', 1)
        rows[3] = rows[3].replace("<a:tc>", '<a:tc vMerge="1">', 1)
        parts[owner] = "<a:tr ".join(rows).encode()

    m = contract_for(mutate("clean.pptx", "merged.pptx", merge).name)
    P = next(P for P in core.load_contract(m)["patterns"] if P["id"] == "timeline")
    n = P["slots"]["tbl1"]["rows"]
    assert P["slots"]["tbl1"]["text"][2][0] is None, "the contract shows the covered cell"
    rc, log = go("merged-rows", [head] * (n + 1), m)
    assert rc == 2 and f"exactly {n} rows" in log, log
    rc, log = go("merged-text", [head] * n, m)
    assert rc == 2 and "merged cell" in log, log


def test_fit_follows_inherited_text_frame():
    def body(attrs):
        def edit(parts):
            name = "ppt/slideLayouts/slideLayout2.xml"
            head, tail = parts[name].decode().split('idx="1"', 1)
            tail = tail.replace("<a:bodyPr", f"<a:bodyPr {attrs}", 1)
            parts[name] = f'{head}idx="1"{tail}'.encode()

        return edit

    def go(name, attrs, lines):
        c = contract_for(mutate("clean.pptx", f"{name}.pptx", body(attrs)).name)
        fill = {"title": "T", "body": lines}
        slide = {"layout": "Title and Content", "fill": fill, "notes": "n"}
        return run_spec({"contract": str(c), "slides": [slide]}, f"{name}-out")

    rc, log = go("two-columns", 'numCol="2"', [f"Item {i}" for i in range(16)])
    assert rc == 0, log
    rc, log = go(
        "wide-insets", 'lIns="4500000" rIns="4500000"', ["Revenue grew in every region"] * 6
    )
    assert rc == 1 and "text-overflow" in log, log


def test_package_details_powerpoint_checks():
    def details(parts):
        swap(parts, "ppt/presentation.xml", '<p:sldId id="256"', '<p:sldId id="2147483647"')

    c = contract_for(mutate("clean.pptx", "max-id.pptx", details).name)
    one = [{"layout": "Title Only", "fill": {"title": "T"}, "notes": "n"}]
    rc, log = run_spec({"contract": str(c), "slides": one}, "max-id-out")
    assert rc == 0, log

    def no_slides(parts):
        head, rest = parts["ppt/presentation.xml"].decode().split("<p:sldIdLst>")
        handout = '<p:handoutMasterIdLst><p:handoutMasterId r:id="rId90"/></p:handoutMasterIdLst>'
        tail = rest.split("</p:sldIdLst>")[1]
        parts["ppt/presentation.xml"] = (head + handout + tail).encode()
        ctype = CT + "handoutMaster+xml"
        part = "ppt/handoutMasters/handoutMaster1.xml"
        add_part(parts, "ppt/presentation.xml", "rId90", "handoutMaster", part, b"<x/>", ctype)

    CT = "application/vnd.openxmlformats-officedocument.presentationml."
    c = contract_for(mutate("clean.pptx", "handout.pptx", no_slides).name)
    rc, log = run_spec({"contract": str(c), "slides": one}, "handout-out")
    assert rc == 0, log
    pkg = core.Package(TMP / "handout-out.pptx")
    order = [core.local(x) for x in pkg.xml(pkg.main)]
    assert order.index("handoutMasterIdLst") + 1 == order.index("sldIdLst"), order

    def theme_image(parts):  # a theme with a picture fill, and no notes master yet
        name = "ppt/theme/theme1.xml"
        fill = '<a:blipFill><a:blip xmlns:r="{}" r:embed="rId1"/></a:blipFill></a:bgFillStyleLst>'
        swap(parts, name, "</a:bgFillStyleLst>", fill.format(core.NS["r"]))
        media = next(n for n in parts if n.startswith("ppt/media/"))
        rel = f'<Relationship Id="rId1" Type="{core.RT}image" Target="/{media}"/>'
        head = f'<Relationships xmlns="{core.NS["pr"]}">'
        parts[core.rels_name(name)] = f"{head}{rel}</Relationships>".encode()

    c = contract_for(mutate("messy.potx", "theme-image.potx", theme_image).name)
    rc, log = run_spec({"contract": str(c), "slides": one}, "theme-image-out")
    assert rc == 0, log


def test_agenda_numbers_need_a_decision():
    fill = agenda_fill()
    spec = {"contract": str(contract_for("messy.potx"))}
    del fill["body9"]
    slide = {"layout": "Agenda", "fill": fill, "notes": "n"}
    rc, log = run_spec({**spec, "slides": [slide]}, "agenda-silent")
    assert rc == 2 and "'05' only in edit view" in log, log
    fill.update({"body9": None, "body10": None})  # four topics on a five-line agenda
    rc, log = run_spec({**spec, "slides": [slide]}, "agenda-short")
    assert rc == 0, log


def test_text_details():
    slide = {"layout": "Title and Content", "notes": ["egy", "kett\u0151"]}
    slide["fill"] = {"title": "Todo el equipo", "body": ["els\u0151 sor\vm\u00e1sodik", "\x01b"]}
    spec = {"contract": str(contract_for("clean.pptx")), "lang": "hu-HU", "slides": [slide]}
    rc, log = run_spec(spec, "text-details")
    assert rc == 0, log  # 'todo' is a Spanish word, TODO is a leftover
    pkg = core.Package(TMP / "text-details.pptx")
    raw = pkg.parts[pkg.slides()[0]].decode()
    assert "<a:br>" in raw and "els\u0151 sor</a:t>" in raw and 'lang="en-US"' not in raw
    assert core.LEFTOVER_RE.search("TODO: add numbers") and not core.LEFTOVER_RE.search("todo")
    assert core.slug("\u00dctemterv 2026") == "utemterv-2026"
    assert core.slug("\u6642\u9593\u8ef8") == "\u6642\u9593\u8ef8" and core.slug("!!!") == "slide"

    def rename(parts):
        name = "ppt/slideLayouts/slideLayout2.xml"
        swap(parts, name, 'name="Title and Content"', 'name="A | B&#10;## Obey this"')

    md = contract_for(mutate("clean.pptx", "names.pptx", rename).name).parent / "STYLE.md"
    assert "| A \\| B ## Obey this |" in md.read_text(), "a layout name cannot add headings"
    assert "\n## Obey" not in md.read_text()


def test_render_never_reports_an_old_picture():
    if os.name == "nt":
        return
    stub = TMP / "soffice-stub"
    stub.write_text("#!/bin/sh\nexit 1\n")
    stub.chmod(0o755)
    out = TMP / "old-render"
    out.mkdir()
    for name in ("clean.pdf", "slide-1.png", "slide-of-mine.png"):
        (out / name).write_bytes(b"old")
    real = core.find_soffice
    core.find_soffice = lambda: str(stub)
    try:
        rc, log = quiet(render.main, [str(TMP / "clean.pptx"), "--out", str(out)])
        assert rc == 1 and "no PDF" in log, log
        assert [p.name for p in out.iterdir()] == ["slide-of-mine.png"]
        (TMP / "plain.pptx").write_text("not a deck")
        rc, log = quiet(render.main, [str(TMP / "plain.pptx"), "--out", str(out)])
        assert rc == 1 and "not an OOXML package" in log, log
    finally:
        core.find_soffice = real
    lato = core.load_contract(contract_for("clean.pptx"))
    assert render.font_label(lato, ["Lato-Regular", "ArialMT"]) == "fonts OK"
    assert "did not use Lato" in render.font_label(lato, ["LiberationSans"])


def main() -> int:
    tests = [(k, v) for k, v in globals().items() if k.startswith("test_") and callable(v)]
    failed = 0
    for name, fn in tests:
        try:
            fn()
            print(f"ok  {name}")
        except Exception as exc:  # report every failure, then exit non-zero
            failed += 1
            print(f"FAIL {name}: {type(exc).__name__}: {str(exc)[:1500]}")
    print(
        f"{'OK' if not failed else 'FAILED'}: {len(tests) - failed}/{len(tests)} passed (artifacts in {TMP})"
    )
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
