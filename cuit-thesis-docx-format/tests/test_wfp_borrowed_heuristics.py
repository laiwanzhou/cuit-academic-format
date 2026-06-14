import importlib.util
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


def load_module():
    module_path = ROOT / "scripts" / "cuit_thesis_docx_format.py"
    spec = importlib.util.spec_from_file_location("cuit_wfp_mod", module_path)
    mod = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    sys.modules[spec.name] = mod
    spec.loader.exec_module(mod)
    return mod


def _add_outline_level(mod, paragraph, value: int) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    outline = ppr.find(mod.qn("w:outlineLvl"))
    if outline is None:
        outline = mod.OxmlElement("w:outlineLvl")
        ppr.append(outline)
    outline.set(mod.qn("w:val"), str(value))


def _add_fake_drawing(mod, paragraph) -> None:
    run = paragraph.add_run()
    run._r.append(mod.OxmlElement("w:drawing"))


def test_experimental_heading_fallback_is_disabled_by_default():
    mod = load_module()
    document = mod.Document()
    paragraph = document.add_paragraph("课题背景")
    _add_outline_level(mod, paragraph, 1)

    key = mod.classify_checked_paragraph(paragraph, 0, "课题背景", "body", {})

    assert key == "body"


def test_experimental_heading_fallback_uses_outline_after_strict_rules():
    mod = load_module()
    document = mod.Document()
    paragraph = document.add_paragraph("课题背景")
    _add_outline_level(mod, paragraph, 1)
    config = mod.ExperimentalHeuristicsConfig(enabled=True)

    key = mod.classify_checked_paragraph(paragraph, 0, "课题背景", "body", {}, experimental_config=config)

    assert key == "heading2"


def test_style_heading_key_still_wins_over_experimental_outline_fallback():
    mod = load_module()
    document = mod.Document()
    paragraph = document.add_paragraph("2 相关技术")
    paragraph.style = document.styles["Heading 2"]
    _add_outline_level(mod, paragraph, 0)
    config = mod.ExperimentalHeuristicsConfig(enabled=True)

    key = mod.classify_checked_paragraph(paragraph, 0, "2 相关技术", "body", {}, experimental_config=config)

    assert key == "heading2"


def test_outline_level_helpers_read_and_write_ooxml_values():
    mod = load_module()
    document = mod.Document()
    paragraph = document.add_paragraph("第一章 绪论")

    assert mod.paragraph_outline_level(paragraph) is None

    mod.set_paragraph_outline_level(paragraph, 2)

    assert mod.paragraph_outline_level(paragraph) == 1
    outline = paragraph._p.get_or_add_pPr().find(mod.qn("w:outlineLvl"))
    assert outline.get(mod.qn("w:val")) == "1"


def test_contextual_caption_overrides_figure_caption_near_previous_image():
    mod = load_module()
    document = mod.Document()
    image_paragraph = document.add_paragraph()
    _add_fake_drawing(mod, image_paragraph)
    document.add_paragraph("说明文字")
    document.add_paragraph("图 2-1 系统结构")
    regions = ["body"] * len(document.paragraphs)

    overrides = mod.build_contextual_caption_overrides(document, regions)

    assert overrides[2] == "figure_caption"


def test_contextual_caption_overrides_table_caption_near_following_table():
    mod = load_module()
    document = mod.Document()
    document.add_paragraph("表 2-1 实验结果")
    document.add_paragraph("单位说明")
    document.add_table(rows=1, cols=1)
    regions = ["body"] * len(document.paragraphs)

    overrides = mod.build_contextual_caption_overrides(document, regions)

    assert overrides[0] == "table_caption"


def test_special_payload_detection_includes_fields_drawings_objects_and_math():
    mod = load_module()
    document = mod.Document()
    paragraph = document.add_paragraph("域代码")
    paragraph._p.append(mod.OxmlElement("w:fldSimple"))

    assert mod.paragraph_has_field_code(paragraph)
    assert mod.paragraph_has_special_payload(paragraph)

    drawing = document.add_paragraph()
    _add_fake_drawing(mod, drawing)
    assert mod.paragraph_has_embedded_object(drawing)
    assert mod.paragraph_has_special_payload(drawing)


def test_inline_heading_body_split_rebuilds_runs_conservatively():
    mod = load_module()
    document = mod.Document()
    paragraph = document.add_paragraph("1.1 研究背景。这里是正文内容。")

    changed = mod.split_inline_heading_body_runs(paragraph, "heading2")

    assert changed is True
    assert [run.text for run in paragraph.runs] == ["1.1 研究背景。", "这里是正文内容。"]
    assert paragraph.runs[0].bold is True
    assert paragraph.runs[1].bold is False
