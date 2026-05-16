import importlib.util
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


class SkillIntegrityTests(unittest.TestCase):
    def load_checker_module(self):
        module_path = ROOT / "scripts" / "cuit_thesis_docx_format.py"
        spec = importlib.util.spec_from_file_location("cuit_thesis_docx_format", module_path)
        module = importlib.util.module_from_spec(spec)
        assert spec.loader is not None
        sys.modules[spec.name] = module
        spec.loader.exec_module(module)
        return module

    def test_rules_json_is_utf8_and_contains_chinese_rules(self):
        rules_path = ROOT / "references" / "rules.json"
        data = json.loads(rules_path.read_text(encoding="utf-8"))

        self.assertEqual(data["source"], "成都信息工程大学学士学位论文规范.docx")
        self.assertEqual(data["rules"]["cover_title_zh"]["font_east_asia"], "宋体")
        self.assertIn("中文论文题目", data["rules"]["cover_title_zh"]["expected"])
        self.assertIn("参考文献", data["rules"]["reference_title"]["expected"])

    def test_checker_help_does_not_require_docx_dependencies(self):
        script = ROOT / "scripts" / "cuit_thesis_docx_format.py"

        proc = subprocess.run(
            [sys.executable, str(script), "--help"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )

        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertIn("--renderer", proc.stdout)
        self.assertIn("--screenshots", proc.stdout)

    def test_stdout_json_is_ascii_safe_and_round_trips_chinese(self):
        module = self.load_checker_module()

        payload = {"input": "成都市育龄人口生育意愿.docx", "excerpt": "摘 要"}
        stdout = module.stdout_json(payload)

        stdout.encode("ascii")
        self.assertEqual(json.loads(stdout), payload)

    def test_comment_message_is_short_actionable_and_hides_run_details(self):
        module = self.load_checker_module()
        issue = module.Issue(
            paragraph_index=1,
            rule_key="keywords_runs",
            text_type="keywords paragraph run formatting",
            text_excerpt="关键词：数据可视化；爬虫；Mysql数据库；疫情监测系统",
            current="文字片段='关键词：'; 中文字体=Times New Roman Regular; 西文字体=Times New Roman Regular; 字号=12.0pt | 文字片段='Mysql'; 中文字体=Times New Roman Regular",
            expected="关键词段落宋体小四12pt，英文Times New Roman 12pt，关键词标签加粗，关键词之间用分号隔开。",
            message="",
            category="run-format",
        )

        message = module.comment_message_for_issue(issue)

        self.assertIn("关键词段落格式不符合要求。", message)
        self.assertIn("正确格式：", message)
        self.assertIn("本处问题：", message)
        self.assertNotIn("文字片段", message)
        self.assertNotIn("中文字体=", message)

    def test_body_comment_uses_concrete_spacing_values(self):
        module = self.load_checker_module()
        issue = module.Issue(
            paragraph_index=1,
            rule_key="body",
            text_type="body paragraph",
            text_excerpt="正文段落",
            current="段前 16.35pt",
            expected="正文：中文宋体小四12pt，英文和数字Times New Roman 12pt，两端对齐或左对齐，首行缩进2个汉字符，段前段后0磅，固定20磅行距。",
            message="",
            category="body",
            location="paragraph 1",
        )

        message = module.comment_message_for_issue(issue)

        self.assertIn("正确格式：", message)
        self.assertIn("本处问题：", message)
        self.assertIn("段前 16.35pt", message)

    def test_body_indent_is_written_as_two_character_units_not_centimeters(self):
        module = self.load_checker_module()
        document = module.Document()
        paragraph = document.add_paragraph("正文段落内容足够长，用于测试首行缩进字符单位。")
        rule = module.RULES["body"]

        module.apply_rule(paragraph, rule)

        ind = paragraph._p.get_or_add_pPr().find(module.qn("w:ind"))
        self.assertEqual(ind.get(module.qn("w:firstLineChars")), "200")
        self.assertIsNone(ind.get(module.qn("w:firstLine")))
        self.assertTrue(module.paragraph_matches(paragraph, rule))

    def test_comment_issues_merge_paragraph_and_run_format_for_same_paragraph(self):
        module = self.load_checker_module()
        paragraph_issue = module.Issue(
            paragraph_index=7,
            rule_key="keywords",
            text_type="keywords paragraph",
            text_excerpt="关键词：数据可视化；爬虫；Mysql数据库；疫情监测系统",
            current="固定行距不符合要求",
            expected="关键词段落宋体小四12pt，英文Times New Roman 12pt，关键词标签加粗，关键词之间用分号隔开。",
            message="",
            category="abstract",
        )
        run_issue = module.Issue(
            paragraph_index=7,
            rule_key="keywords_runs",
            text_type="keywords paragraph run formatting",
            text_excerpt="关键词：数据可视化；爬虫；Mysql数据库；疫情监测系统",
            current="文字片段='Mysql'; 中文字体=Times New Roman Regular",
            expected=paragraph_issue.expected,
            message="",
            category="run-format",
        )

        merged = module.issues_for_comments([paragraph_issue, run_issue])

        self.assertEqual(len(merged), 2)
        merged_text = module._merge_comment_message(merged)
        self.assertIn("固定行距不符合要求", merged_text)
        self.assertIn("中文字体使用了Times New Roman Regular，应改为宋体。", merged_text)

    def test_body_date_is_not_classified_as_cover_submission_date(self):
        module = self.load_checker_module()

        key = module.classify_paragraph(
            "（2020 年 1 月 22 日）启动了全球第一个实时新冠病毒监测系统，使用 Python 进行数据处理。",
            in_body=True,
            region="body",
        )

        self.assertEqual(key, "body")

    def test_word_heading_styles_are_classified_even_when_number_text_is_missing_or_compact(self):
        module = self.load_checker_module()
        document = module.Document()
        heading2 = document.add_paragraph("课题背景")
        heading2.style = document.styles["Heading 2"]
        chapter = document.add_paragraph("2相关理论及技术")
        chapter.style = document.styles["Heading 1"]

        self.assertEqual(module.style_heading_key(heading2, "body"), "heading2")
        self.assertEqual(module.style_heading_key(chapter, "body"), "chapter")

    def test_heading_half_line_spacing_is_written_as_line_units_not_points(self):
        module = self.load_checker_module()
        document = module.Document()
        paragraph = document.add_paragraph("1.1 课题背景")
        rule = module.RULES["heading2"]

        module.apply_rule(paragraph, rule)

        spacing = paragraph._p.get_or_add_pPr().find(module.qn("w:spacing"))
        self.assertEqual(spacing.get(module.qn("w:beforeLines")), "50")
        self.assertEqual(spacing.get(module.qn("w:afterLines")), "50")
        self.assertIsNone(spacing.get(module.qn("w:before")))
        self.assertIsNone(spacing.get(module.qn("w:after")))
        self.assertTrue(module.paragraph_matches(paragraph, rule))

    def test_caption_spacing_lines_follow_updated_rules(self):
        module = self.load_checker_module()
        document = module.Document()
        for key, text in [("figure_caption", "图2-1 示例图"), ("table_caption", "表2-1 示例表")]:
            with self.subTest(key=key):
                paragraph = document.add_paragraph(text)
                rule = module.RULES[key]
                module.apply_rule(paragraph, rule)
                spacing = paragraph._p.get_or_add_pPr().find(module.qn("w:spacing"))
                ind = paragraph._p.get_or_add_pPr().find(module.qn("w:ind"))
                if key == "figure_caption":
                    self.assertEqual(spacing.get(module.qn("w:afterLines")), "100")
                if key == "table_caption":
                    self.assertEqual(spacing.get(module.qn("w:beforeLines")), "100")
                self.assertEqual(ind.get(module.qn("w:firstLineChars")), "0")
                self.assertIsNone(ind.get(module.qn("w:firstLine")))
                self.assertTrue(module.paragraph_matches(paragraph, rule))

    def test_reference_entry_uses_word_hanging_indent_chars_not_twips(self):
        module = self.load_checker_module()
        document = module.Document()
        paragraph = document.add_paragraph("[1] 作者. 题名[J]. 期刊名, 2020, 12(3): 15-20.")
        rule = module.RULES["reference_entry"]

        module.apply_rule(paragraph, rule)

        ind = paragraph._p.get_or_add_pPr().find(module.qn("w:ind"))
        self.assertEqual(ind.get(module.qn("w:hangingChars")), "200")
        self.assertIsNone(ind.get(module.qn("w:hanging")))
        self.assertTrue(module.paragraph_matches(paragraph, rule))

    def test_reference_entry_twips_hanging_is_not_strictly_accepted(self):
        module = self.load_checker_module()
        document = module.Document()
        paragraph = document.add_paragraph("[1] 作者. 题名[J]. 期刊名, 2020, 12(3): 15-20.")
        rule = module.RULES["reference_entry"]

        ppr = paragraph._p.get_or_add_pPr()
        ind = ppr.find(module.qn("w:ind"))
        if ind is None:
            ind = module.OxmlElement("w:ind")
            ppr.append(ind)
        ind.set(module.qn("w:hanging"), "420")
        if module.qn("w:hangingChars") in ind.attrib:
            del ind.attrib[module.qn("w:hangingChars")]

        self.assertFalse(module.paragraph_matches(paragraph, rule))

    def test_toc_indents_match_specification(self):
        module = self.load_checker_module()

        self.assertAlmostEqual(module.RULES["toc_level2"].first_line_indent_cm, 0.74, places=2)
        self.assertAlmostEqual(module.RULES["toc_level3"].first_line_indent_cm, 1.48, places=2)

    def test_back_matter_titles_follow_chapter_spacing(self):
        module = self.load_checker_module()

        for key in ["reference_title", "appendix_title", "author_bio_title", "acknowledgement_title"]:
            with self.subTest(key=key):
                self.assertEqual(module.RULES[key].space_before_lines, 0.5)
                self.assertEqual(module.RULES[key].space_after_lines, 0.5)

    def test_body_alignment_is_justified_per_spec(self):
        module = self.load_checker_module()
        document = module.Document()
        paragraph = document.add_paragraph("正文段落内容足够长，用于测试对齐方式。")
        rule = module.RULES["body"]
        module.apply_rule(paragraph, rule)

        self.assertEqual(paragraph.alignment, module.WD_ALIGN_PARAGRAPH.JUSTIFY)
        self.assertTrue(module.paragraph_matches(paragraph, rule))

    def test_rules_json_body_alignment_is_justified(self):
        rules_path = ROOT / "references" / "rules.json"
        data = json.loads(rules_path.read_text(encoding="utf-8"))
        self.assertEqual(data["rules"]["body"]["alignment"], "justified")

    def test_normalize_body_cjk_spacing_removes_spaces_around_cjk(self):
        module = self.load_checker_module()
        self.assertEqual(
            module.normalize_body_cjk_spacing("在 Web 实现层面， Flask 由于核心简洁"),
            "在Web实现层面，Flask由于核心简洁",
        )
        self.assertEqual(module.normalize_body_cjk_spacing("Flask 由于核心简洁"), "Flask由于核心简洁")
        self.assertEqual(module.normalize_body_cjk_spacing("使用 3 个模块"), "使用3个模块")
        self.assertEqual(module.normalize_body_cjk_spacing("2025 年完成"), "2025年完成")

    def test_normalize_body_cjk_spacing_keeps_non_cjk_internal_spaces(self):
        module = self.load_checker_module()
        self.assertEqual(module.normalize_body_cjk_spacing("Machine Learning 方法"), "Machine Learning方法")
        self.assertEqual(module.normalize_body_cjk_spacing("Times New Roman 字体"), "Times New Roman字体")
        self.assertEqual(module.normalize_body_cjk_spacing("210 mm 宽"), "210 mm宽")
        self.assertEqual(module.normalize_body_cjk_spacing("20 pt 字号"), "20 pt字号")

    def test_body_spacing_issue_only_for_body_paragraph(self):
        module = self.load_checker_module()
        document = module.Document()
        document.add_paragraph("第一章 绪论")
        heading2 = document.add_paragraph("1.1 研究背景")
        heading2.style = document.styles["Heading 2"]
        document.add_paragraph("在 Web 实现层面， Flask 由于核心简洁")
        document.add_paragraph("Key words: Machine Learning")

        issues = module.collect_issues(document)
        spacing_issues = [issue for issue in issues if issue.rule_key == "body_cjk_spacing"]

        self.assertEqual(len(spacing_issues), 1)
        self.assertEqual(spacing_issues[0].paragraph_index, 2)
        self.assertIn("应改为", spacing_issues[0].message)

    def test_short_body_paragraphs_are_checked(self):
        module = self.load_checker_module()

        self.assertEqual(
            module.classify_paragraph("主页：在主页里查看公告以及系统信息。", in_body=True, region="body"),
            "body",
        )

    def test_dot_numbered_figure_caption_is_not_body(self):
        module = self.load_checker_module()

        self.assertEqual(
            module.classify_paragraph("图3.5 后台管理模块-普通用户设计图", in_body=True, region="body"),
            "figure_caption",
        )

    def test_cover_submission_date_requires_cover_region_and_label(self):
        module = self.load_checker_module()

        self.assertEqual(
            module.classify_paragraph("论文提交日期：2023 年 6 月", in_body=False, region="cover"),
            "cover_date",
        )
        self.assertNotEqual(
            module.classify_paragraph("2023 年 6 月", in_body=False, region="cover"),
            "cover_date",
        )

    def test_structure_analysis_reports_missing_optional_sections(self):
        module = self.load_checker_module()
        texts = [
            "成都信息工程大学学位论文",
            "摘 要",
            "关键词：数据可视化；爬虫",
            "ABSTRACT",
            "Key words: Visualization; Spider",
            "目 录",
            "第一章 绪论",
            "1.1 研究背景",
            "参考文献",
            "[1] 作者. 题名[J]. 期刊, 2020.",
            "致 谢",
            "感谢老师。",
        ]

        analysis = module.analyze_section_sequence(texts)
        warnings = "\n".join(analysis["warnings"])

        self.assertEqual(analysis["regions"][7], "body")
        self.assertIn("符号说明", warnings)
        self.assertIn("附录", warnings)

    def test_structure_analysis_handles_inline_abstract_and_numbered_intro(self):
        module = self.load_checker_module()
        texts = [
            "成都信息工程大学学位论文",
            "摘要：本文研究疫情监测平台的设计与实现。",
            "关键词：数据可视化；爬虫",
            "Abstract: This paper studies an epidemic monitoring platform.",
            "Key words: Visualization; Spider",
            "1 引 言",
            "正文第一段包含足够长的文本，用于确认已经进入正文区域。",
            "参考文献",
            "1 作者. 题名. 期刊, 2020.",
            "致 谢",
        ]
        analysis = module.analyze_section_sequence(texts)
        self.assertEqual(analysis["regions"][1], "abstract_zh")
        self.assertEqual(analysis["regions"][3], "abstract_en")
        self.assertEqual(analysis["regions"][5], "body")
        self.assertEqual(analysis["regions"][6], "body")

    def test_inline_abstract_label_reports_missing_standalone_title(self):
        module = self.load_checker_module()
        document = module.Document()
        document.add_paragraph("摘要：本文研究疫情监测平台的设计与实现。")
        document.add_paragraph("关键词：数据可视化；爬虫")

        issues = module.collect_abstract_title_issues(document)

        self.assertEqual(len(issues), 1)
        self.assertEqual(issues[0].rule_key, "abstract_title_zh_missing")
        self.assertIn("摘 要", issues[0].expected)

    def test_abstract_page_thesis_titles_are_kept_and_standalone_titles_are_required(self):
        module = self.load_checker_module()
        texts = [
            "基于Python的疫情监测平台的设计与实现",
            "摘要：随着新冠肺炎疫情的爆发和蔓延，疫情对人们的生活方式产生影响。",
            "关键词：数据可视化；爬虫",
            "Design and Implementation of an Epidemic Monitoring Platform Based on Python",
            "Abstract: With the outbreak and spread of the COVID-19, the epidemic has had a profound impact.",
            "Key words: Visualization; Spider",
        ]

        overrides = module.detect_abstract_thesis_titles(texts)

        self.assertEqual(overrides[0], "thesis_title_zh")
        self.assertEqual(overrides[3], "thesis_title_en")
        self.assertIn("thesis_title_zh", module.RULES)
        self.assertIn("thesis_title_en", module.RULES)

    def test_front_page_number_field_cache_uses_lowercase_roman(self):
        module = self.load_checker_module()
        source = ROOT.parent / "蒋若楸-20230516.docx"
        if not source.exists():
            self.skipTest("sample thesis not available")
        document = module.Document(str(source))

        module.apply_page_number_formats(document)

        visible_text, field_text = module._footer_field_info(document.sections[1])
        fmt, _start = module._section_page_number_format(document.sections[1])
        self.assertEqual(fmt, "lowerRoman")
        self.assertIn("roman", field_text)
        self.assertNotRegex(visible_text, r"\d|[IVXLCDM]")

    def test_page_number_formats_split_front_section_before_body(self):
        module = self.load_checker_module()
        source = ROOT.parent / "蒋若楸-20230516.docx"
        if not source.exists():
            self.skipTest("sample thesis not available")
        document = module.Document(str(source))

        module.ensure_body_starts_new_page_number_section(document)
        module.apply_page_number_formats(document)
        texts = [module.paragraph_text(paragraph) for paragraph in document.paragraphs]
        ranges = module.section_paragraph_ranges(document)
        regions = module.analyze_section_sequence(texts)["regions"]

        for section_idx, (start, end) in enumerate(ranges):
            if start > end:
                continue
            section_regions = set(regions[start : end + 1])
            fmt, _start_no = module._section_page_number_format(document.sections[section_idx])
            if "body" in section_regions:
                self.assertEqual(fmt, "decimal")
            elif {"abstract_zh", "abstract_en", "toc"} & section_regions:
                visible_text, field_text = module._footer_field_info(document.sections[section_idx])
                self.assertEqual(fmt, "lowerRoman")
                self.assertIn("roman", field_text)
                self.assertNotIn("Arabic", field_text)

    def test_reference_checks_include_heuristics(self):
        module = self.load_checker_module()
        document = module.Document()
        document.add_paragraph("参考文献")
        document.add_paragraph("1 作者. 题名. 期刊, 2020.")

        issues = module.collect_reference_issues(document)
        rule_keys = {issue.rule_key for issue in issues}

        self.assertIn("reference_type_marker", rule_keys)

    def test_page_number_requirement_distinguishes_front_and_main_matter(self):
        module = self.load_checker_module()

        self.assertIsNotNone(module.validate_front_page_number("decimal", "I", "PAGE"))
        self.assertIsNone(module.validate_front_page_number("lowerRoman", "i", "PAGE"))
        self.assertIsNotNone(module.validate_main_page_number("lowerRoman", "i", "PAGE"))
        self.assertIsNone(module.validate_main_page_number("decimal", "第1页 共35页", "PAGE NUMPAGES"))

    def test_batch_folder_names_preserve_chinese_stems_and_dedupe(self):
        module_path = ROOT / "scripts" / "run_batch_matrix.py"
        spec = importlib.util.spec_from_file_location("run_batch_matrix", module_path)
        module = importlib.util.module_from_spec(spec)
        assert spec.loader is not None
        spec.loader.exec_module(module)

        used: set[str] = set()
        first = module.safe_folder_name(Path("成都市育龄人口生育意愿及其影响因素研究吴文雯.docx"), used)
        second = module.safe_folder_name(Path("成都市育龄人口生育意愿及其影响因素研究吴文雯.docx"), used)

        self.assertEqual(first, "成都市育龄人口生育意愿及其影响因素研究吴文雯")
        self.assertEqual(second, "成都市育龄人口生育意愿及其影响因素研究吴文雯_2")


    def test_reference_summary_has_visual_index_and_numbering_source(self):
        module = self.load_checker_module()
        document = module.Document()
        document.add_paragraph("参考文献")
        paragraph = document.add_paragraph("韩珂, 李相霏, 顾波. 基于Python语言的疫情大数据可视化方法:, CN202111256294.0[P]. 2022.")
        paragraph.style = document.styles["List Number"]
        texts = [module.paragraph_text(p) for p in document.paragraphs]
        entries, _ = module._reference_entries_from_regions(document.paragraphs, texts, ["references", "references"])
        summary = module._reference_272_check_summary(entries)
        item = summary["entries"][0]
        self.assertIn("visual_index", item)
        self.assertIn("numbering_source", item)
        self.assertIn("paragraph_index", item)


if __name__ == "__main__":
    unittest.main()

class EnvSafetyTests(unittest.TestCase):
    def test_gitignore_contains_env(self):
        root_gitignore = ROOT.parent / ".gitignore"
        self.assertTrue(root_gitignore.exists())
        content = root_gitignore.read_text(encoding="utf-8")
        self.assertIn(".env", content)

    def test_env_example_exists_without_real_key(self):
        env_example = ROOT.parent / ".env.example"
        self.assertTrue(env_example.exists())
        content = env_example.read_text(encoding="utf-8")
        self.assertIn("your_dashscope_api_key_here", content)
        self.assertIn("DASHSCOPE_DOC_MODEL=qwen-long", content)
        self.assertIn("DASHSCOPE_REVIEW_MODEL=qwen3.6-plus", content)
        self.assertNotIn("sk-", content)

    def test_local_spec_docx_is_gitignored_or_allowed(self):
        root_gitignore = ROOT.parent / ".gitignore"
        self.assertTrue(root_gitignore.exists())
        content = root_gitignore.read_text(encoding="utf-8")
        self.assertIn("成都信息工程大学学士学位论文规范.docx", content)

class DashScopeFileIdMessageTests(unittest.TestCase):
    def test_build_qwen_long_docx_review_messages_uses_plain_fileid_messages(self):
        module_path = ROOT / "scripts" / "dashscope_doc_review.py"
        spec = importlib.util.spec_from_file_location("dashscope_doc_review", module_path)
        module = importlib.util.module_from_spec(spec)
        assert spec.loader is not None
        spec.loader.exec_module(module)

        messages = module.build_qwen_long_docx_review_messages("file-fe-spec", "file-fe-target", "check")
        self.assertEqual(messages[1]["content"], "fileid://file-fe-spec")
        self.assertEqual(messages[2]["content"], "fileid://file-fe-target")
        self.assertNotIn("这是", messages[1]["content"])
        self.assertNotIn("这是", messages[2]["content"])

    def test_summarize_uploaded_file_does_not_prefix_fileid_label(self):
        script = ROOT / "examples" / "dashscope" / "summarize_uploaded_file.py"
        text = script.read_text(encoding="utf-8")
        self.assertNotIn("目标文件：fileid://", text)


class LLMReviewHtmlFallbackRenderTests(unittest.TestCase):
    def load_checker_module(self):
        module_path = ROOT / "scripts" / "cuit_thesis_docx_format.py"
        spec = importlib.util.spec_from_file_location("cuit_thesis_docx_format", module_path)
        module = importlib.util.module_from_spec(spec)
        assert spec.loader is not None
        spec.loader.exec_module(module)
        return module

    def test_llm_review_html_renders_string_issue_and_manual_items(self):
        module = self.load_checker_module()
        with tempfile.TemporaryDirectory() as tmpdir:
            html_path = Path(tmpdir) / "llm_review.html"
            module.write_llm_review_separate_html(
                {
                    "provider": "dashscope",
                    "model": "qwen-long",
                    "actual_review_model": "qwen3.6-plus",
                    "review": {
                        "basis": {
                            "document_upload_status": "fallback_text",
                            "fallback_used": True,
                            "fallback_reason": "doc_model_error:APIError",
                        },
                        "issues": ["页眉缺失", "参考文献格式风险"],
                        "manual_review_items": ["人工核对目录页码"],
                    },
                },
                html_path,
            )
            html_text = html_path.read_text(encoding="utf-8")
            self.assertIn("页眉缺失", html_text)
            self.assertIn("参考文献格式风险", html_text)
            self.assertIn("人工核对目录页码", html_text)

    def test_llm_review_html_shows_attempted_and_actual_model(self):
        module = self.load_checker_module()
        with tempfile.TemporaryDirectory() as tmpdir:
            html_path = Path(tmpdir) / "llm_review.html"
            module.write_llm_review_separate_html(
                {
                    "provider": "dashscope",
                    "model": "qwen-long",
                    "actual_review_model": "qwen3.6-plus",
                    "review": {
                        "basis": {
                            "document_upload_status": "fallback_text",
                            "fallback_used": True,
                            "fallback_reason": "doc_model_error:APIError",
                            "doc_model_attempted": "qwen-long",
                            "fallback_model": "qwen3.6-plus",
                        },
                        "issues": [],
                        "manual_review_items": [],
                    },
                },
                html_path,
            )
            html_text = html_path.read_text(encoding="utf-8")
            self.assertIn("主链路尝试模型", html_text)
            self.assertIn("实际审查模型", html_text)
            self.assertIn("qwen3.6-plus", html_text)
            self.assertIn("回退为文本摘要审查", html_text)



class LightweightFileIdPromptTests(unittest.TestCase):
    def load_checker_module(self):
        module_path = ROOT / "scripts" / "cuit_thesis_docx_format.py"
        spec = importlib.util.spec_from_file_location("cuit_thesis_docx_format", module_path)
        module = importlib.util.module_from_spec(spec)
        assert spec.loader is not None
        spec.loader.exec_module(module)
        return module

    def test_evidence_first_prompt_excludes_long_text_fields(self):
        """_build_evidence_first_fileid_prompt must not contain long text fields."""
        module = self.load_checker_module()
        prompt = module._build_evidence_first_fileid_prompt()
        forbidden = [
            "spec_text=",
            "target_docx_structure=",
            "deterministic_summary=",
            "risk_summary=",
            "fixed_docx_structure",
            "Specification text",
            "High risk findings",
        ]
        for term in forbidden:
            self.assertNotIn(term, prompt, f"Lightweight prompt must not contain '{term}'")

    def test_lightweight_prompt_contains_evidence_rules(self):
        """Lightweight prompt should contain evidence-first instructions."""
        module = self.load_checker_module()
        prompt = module._build_evidence_first_fileid_prompt()
        required = [
            "证据规则",
            "text_verified_issues",
            "逐字原文证据",
            "manual_layout_checks",
            "不得编造",
            "rejected_or_unverified_claims",
        ]
        for term in required:
            self.assertIn(term, prompt, f"Lightweight prompt must contain '{term}'")

    def test_lightweight_prompt_returns_valid_json_prefix(self):
        """Lightweight prompt starts with JSON schema."""
        module = self.load_checker_module()
        prompt = module._build_evidence_first_fileid_prompt()
        self.assertTrue(prompt.strip().startswith("{"), "Prompt should start with JSON schema")
        self.assertIn('"text_verified_issues"', prompt[:2000])


class QwenLongPromptSeparationTests(unittest.TestCase):
    def load_checker_module(self):
        module_path = ROOT / "scripts" / "cuit_thesis_docx_format.py"
        spec = importlib.util.spec_from_file_location("cuit_thesis_docx_format", module_path)
        module = importlib.util.module_from_spec(spec)
        assert spec.loader is not None
        spec.loader.exec_module(module)
        return module

    def test_build_llm_user_prompt_is_only_for_fallback(self):
        """_build_llm_user_prompt must contain long text fields (for fallback use only)."""
        module = self.load_checker_module()
        prompt = module._build_llm_user_prompt(
            {
                "spec_text": "test spec",
                "summary": {},
                "table_risks": [],
                "figure_risks": [],
                "blank_or_page_risks": [],
            },
            fallback_used=True,
        )
        self.assertIn("spec_text=", prompt)
        self.assertIn("deterministic_summary=", prompt)

    def test_review_mode_qwen_long_vs_fallback(self):
        """Verify review_mode is set correctly for each path."""
        import tempfile
        module = self.load_checker_module()
        with tempfile.TemporaryDirectory() as td:
            spec = Path(td) / "spec.docx"
            fixed = Path(td) / "fixed.docx"
            spec.write_bytes(b"pk")
            fixed.write_bytes(b"pk")

            # Case 1: upload fails -> fallback_summary
            module.probe_dashscope_document_upload_support = lambda *_a, **_k: {
                "supported": False,
                "reason": "upload_error",
            }
            module.call_openai_compatible_chat = lambda **_k: {
                "choices": [{"message": {"content": '{"overall_result":"needs_manual_review","overall_risk":"medium","basis":{}}'}}]
            }
            out = module.run_qwen_docx_review(
                config=module.LLMReviewConfig(enabled=True),
                api_key="k",
                candidates={"spec_docx_path": str(spec), "summary": {"fixed_docx": str(fixed)}},
            )
            self.assertEqual(out["status"], "ok")
            self.assertEqual(out["review"]["basis"]["review_mode"], "fallback_summary")

            # Case 2: upload succeeds -> qwen_long_fileid_docx
            module.probe_dashscope_document_upload_support = lambda *_a, **_k: {
                "supported": True,
                "method": "file_upload",
                "file_ids": {"spec": "file-fe-spec", "target": "file-fe-target"},
            }
            module.run_qwen_long_docx_review = lambda **_k: '{"overall_result":"pass","overall_risk":"low","basis":{}}'
            out = module.run_qwen_docx_review(
                config=module.LLMReviewConfig(enabled=True),
                api_key="k",
                candidates={"spec_docx_path": str(spec), "summary": {"fixed_docx": str(fixed)}},
            )
            self.assertEqual(out["status"], "ok")
            self.assertEqual(out["review"]["basis"]["review_mode"], "qwen_long_fileid_docx")


class LlmReviewHtmlModeMessagesTests(unittest.TestCase):
    def load_checker_module(self):
        module_path = ROOT / "scripts" / "cuit_thesis_docx_format.py"
        spec = importlib.util.spec_from_file_location("cuit_thesis_docx_format", module_path)
        module = importlib.util.module_from_spec(spec)
        assert spec.loader is not None
        spec.loader.exec_module(module)
        return module

    def test_html_qwen_long_success_shows_correct_message(self):
        """When qwen-long file-id succeeds, HTML should show the success message."""
        import tempfile
        module = self.load_checker_module()
        with tempfile.TemporaryDirectory() as tmpdir:
            html_path = Path(tmpdir) / "llm.html"
            module.write_llm_review_separate_html(
                {
                    "provider": "dashscope",
                    "model": "qwen-long",
                    "actual_review_model": "qwen-long",
                    "review": {
                        "basis": {
                            "review_mode": "qwen_long_fileid_docx",
                            "document_upload_status": "ok",
                            "fallback_used": False,
                            "fallback_reason": "",
                        },
                        "issues": [],
                        "manual_review_items": [],
                    },
                },
                html_path,
            )
            html_text = html_path.read_text(encoding="utf-8")
            self.assertIn("已成功读取规范文件和目标论文", html_text)
            self.assertNotIn("本次未能通过 API 直接提交 Word 文档", html_text)

    def test_html_fallback_shows_correct_message(self):
        """When fallback is used, HTML should show fallback message, not qwen-long success."""
        import tempfile
        module = self.load_checker_module()
        with tempfile.TemporaryDirectory() as tmpdir:
            html_path = Path(tmpdir) / "llm.html"
            module.write_llm_review_separate_html(
                {
                    "provider": "dashscope",
                    "model": "qwen3.6-plus",
                    "actual_review_model": "qwen3.6-plus",
                    "review": {
                        "basis": {
                            "review_mode": "fallback_summary",
                            "document_upload_status": "fallback_text",
                            "fallback_used": True,
                            "fallback_reason": "doc_model_error:APIError",
                        },
                        "issues": [],
                        "manual_review_items": [],
                    },
                },
                html_path,
            )
            html_text = html_path.read_text(encoding="utf-8")
            self.assertIn("fallback_summary", html_text)
            self.assertIn("回退文本摘要模式", html_text)
            self.assertNotIn("qwen-long 读取规范文件 file-id 和论文 file-id 后生成", html_text)



class ManualReviewItemsFieldCompatibilityTests(unittest.TestCase):
    def load_checker_module(self):
        module_path = ROOT / "scripts" / "cuit_thesis_docx_format.py"
        spec = importlib.util.spec_from_file_location("cuit_thesis_docx_format", module_path)
        module = importlib.util.module_from_spec(spec)
        assert spec.loader is not None
        spec.loader.exec_module(module)
        return module

    def test_manual_review_items_new_fields_rendered(self):
        import tempfile
        module = self.load_checker_module()
        with tempfile.TemporaryDirectory() as tmpdir:
            html_path = Path(tmpdir) / "llm.html"
            module.write_llm_review_separate_html(
                {
                    "provider": "dashscope",
                    "model": "qwen-long",
                    "actual_review_model": "qwen-long",
                    "review": {
                        "basis": {
                            "review_mode": "qwen_long_fileid_docx",
                            "document_upload_status": "ok",
                            "fallback_used": False,
                        },
                        "issues": [],
                        "manual_review_items": [
                            {
                                "issue_type": "formatting",
                                "category": "section_numbering",
                                "description": "正文中出现非标准节编号",
                                "evidence_text": "1.a. 课题背景",
                                "source": "论文原文证据",
                                "severity": "high",
                                "recommendation": "改为 1.1 课题背景",
                            }
                        ],
                        "validation_warnings": [],
                    },
                },
                html_path,
            )
            html_text = html_path.read_text(encoding="utf-8")
            self.assertIn("正文中出现非标准节编号", html_text)
            self.assertIn("1.a. 课题背景", html_text)
            self.assertIn("改为 1.1 课题背景", html_text)
            self.assertIn("section_numbering", html_text)
            self.assertIn("high", html_text)
            self.assertIn("论文原文证据", html_text)

    def test_empty_issues_shows_manual_review_hint(self):
        import tempfile
        module = self.load_checker_module()
        with tempfile.TemporaryDirectory() as tmpdir:
            html_path = Path(tmpdir) / "llm.html"
            module.write_llm_review_separate_html(
                {
                    "provider": "dashscope",
                    "model": "qwen-long",
                    "actual_review_model": "qwen-long",
                    "review": {
                        "basis": {
                            "review_mode": "qwen_long_fileid_docx",
                            "document_upload_status": "ok",
                            "fallback_used": False,
                        },
                        "issues": [],
                        "manual_review_items": [],
                        "validation_warnings": [],
                    },
                },
                html_path,
            )
            html_text = html_path.read_text(encoding="utf-8")
            self.assertIn("未发现通过本地证据校验", html_text)
            self.assertIn("人工版式复核", html_text)

    def test_old_fields_still_compatible(self):
        import tempfile
        module = self.load_checker_module()
        with tempfile.TemporaryDirectory() as tmpdir:
            html_path = Path(tmpdir) / "llm.html"
            module.write_llm_review_separate_html(
                {
                    "provider": "dashscope",
                    "model": "qwen3.6-plus",
                    "actual_review_model": "qwen3.6-plus",
                    "review": {
                        "basis": {
                            "review_mode": "fallback_summary",
                            "document_upload_status": "fallback_text",
                            "fallback_used": True,
                        },
                        "issues": [],
                        "manual_review_items": [
                            {
                                "page": "unknown",
                                "reason": "目录页码需要人工复核",
                                "suggestion": "在 Word 中更新目录",
                            }
                        ],
                        "validation_warnings": [],
                    },
                },
                html_path,
            )
            html_text = html_path.read_text(encoding="utf-8")
            self.assertIn("目录页码需要人工复核", html_text)
            self.assertIn("在 Word 中更新目录", html_text)

    def test_manual_review_items_explanation_note_present(self):
        import tempfile
        module = self.load_checker_module()
        with tempfile.TemporaryDirectory() as tmpdir:
            html_path = Path(tmpdir) / "llm.html"
            module.write_llm_review_separate_html(
                {
                    "provider": "dashscope",
                    "model": "qwen-long",
                    "actual_review_model": "qwen-long",
                    "review": {
                        "basis": {
                            "review_mode": "qwen_long_fileid_docx",
                            "document_upload_status": "ok",
                            "fallback_used": False,
                        },
                        "issues": [],
                        "manual_review_items": [],
                        "validation_warnings": [],
                    },
                },
                html_path,
            )
            html_text = html_path.read_text(encoding="utf-8")
            self.assertIn("需要人工打开文档核对", html_text)
            self.assertIn("不会自动执行修改", html_text)


class LLMReportQualityTests(unittest.TestCase):
    """Tests for page matching, Chinese localization, table border checks."""

    def load_checker_module(self):
        module_path = ROOT / "scripts" / "cuit_thesis_docx_format.py"
        spec = importlib.util.spec_from_file_location("cuit_thesis_docx_format", module_path)
        module = importlib.util.module_from_spec(spec)
        assert spec.loader is not None
        sys.modules[spec.name] = module
        spec.loader.exec_module(module)
        return module

    # ---- Page field prompt tests ----

    def test_page_field_in_prompt(self):
        """Prompt must include page/location_hint instructions."""
        module = self.load_checker_module()
        prompt = module._build_evidence_first_fileid_prompt()
        self.assertIn("page", prompt.lower())
        self.assertIn("location_hint", prompt)
        self.assertIn("不得编造页码", prompt)

    # ---- Page display tests ----

    def test_zh_page_unknown(self):
        module = self.load_checker_module()
        self.assertEqual(module._zh_page("unknown"), "页码未知")
        self.assertEqual(module._zh_page(""), "页码未知")
        self.assertEqual(module._zh_page(None), "页码未知")

    def test_zh_page_number(self):
        module = self.load_checker_module()
        self.assertEqual(module._zh_page("3"), "第 3 页")
        self.assertEqual(module._zh_page("12"), "第 12 页")

    # ---- Error type Chinese tests ----

    def test_zh_issue_type_maps_known_keys(self):
        module = self.load_checker_module()
        self.assertEqual(module._zh_issue_type("incorrect_title_format"), "标题编号或标题格式不规范")
        self.assertEqual(module._zh_issue_type("figure_caption_format"), "图题格式不规范")
        self.assertEqual(module._zh_issue_type("table_caption_format"), "表题格式不规范")
        self.assertEqual(module._zh_issue_type("section_numbering_format"), "章节编号格式不规范")
        self.assertEqual(module._zh_issue_type("whitespace_error"), "文本空白或间距异常")

    def test_html_body_no_english_type_names(self):
        """HTML body should not expose raw English type keys."""
        import tempfile
        module = self.load_checker_module()
        with tempfile.TemporaryDirectory() as tmpdir:
            html_path = Path(tmpdir) / "llm.html"
            module.write_llm_review_separate_html(
                {
                    "provider": "dashscope",
                    "model": "qwen-long",
                    "actual_review_model": "qwen-long",
                    "review": {
                        "basis": {
                            "review_mode": "qwen_long_fileid_docx",
                            "document_upload_status": "ok",
                            "fallback_used": False,
                        },
                        "text_verified_issues": [
                            {
                                "type": "incorrect_title_format",
                                "severity": "high",
                                "page": "unknown",
                                "evidence_exact_quote": "第1章 绪论",
                                "spec_basis": "规范要求",
                                "suggestion": "修改标题编号",
                            }
                        ],
                        "manual_layout_checks": [],
                        "rejected_or_unverified_claims": [],
                    },
                },
                html_path,
            )
            html_text = html_path.read_text(encoding="utf-8")
            # The Chinese label should appear
            self.assertIn("标题编号或标题格式不规范", html_text)
            # The detail card shows original_type in muted style - this is intentional
            self.assertIn("原始类型", html_text)
            # But the summary table should not show raw English type
            # Split at the detail cards section to check the summary table area
            body_before_cards = html_text.split("文本证据明确问题详情")[0]
            self.assertNotIn("incorrect_title_format", body_before_cards)
            self.assertNotIn("missing_figure_caption_format", body_before_cards)
            self.assertNotIn("missing_table_caption_format", body_before_cards)
            self.assertNotIn("inconsistent_chapter_title", body_before_cards)

    # ---- Evidence page matching tests ----

    def test_assign_pages_to_text_issues_normalized_match(self):
        """Normalized evidence should match against page texts."""
        module = self.load_checker_module()
        review = {
            "text_verified_issues": [
                {
                    "evidence_exact_quote": "2 . 1  开发环境",
                    "type": "title_format",
                }
            ]
        }
        page_texts = [
            {"page": 3, "text": "2.1 开发环境 本章介绍开发所使用的工具和环境配置。"},
        ]
        module._assign_pages_to_text_issues(review, page_texts)
        issue = review["text_verified_issues"][0]
        self.assertEqual(issue["page"], "3")
        self.assertEqual(issue["page_match_source"], "rendered_page_text")
        self.assertEqual(issue["page_match_mode"], "normalized")

    def test_assign_pages_to_text_issues_no_match(self):
        """When evidence doesn't match, page stays unknown."""
        module = self.load_checker_module()
        review = {
            "text_verified_issues": [
                {
                    "evidence_exact_quote": "完全不存在的文本内容",
                    "type": "title_format",
                }
            ]
        }
        page_texts = [
            {"page": 1, "text": "一些完全不相关的内容。"},
        ]
        module._assign_pages_to_text_issues(review, page_texts)
        issue = review["text_verified_issues"][0]
        self.assertEqual(issue["page"], "unknown")
        self.assertEqual(issue["page_match_source"], "unknown")

    # ---- Three-line table detection tests ----

    def test_inspect_table_borders_detects_inside_v(self):
        """A table with insideV border should be not_three_line_candidate."""
        module = self.load_checker_module()
        from lxml import etree
        nsmap = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        tbl_xml = (
            '<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:tblPr>'
            '<w:tblBorders>'
            '<w:top w:val="single" w:sz="12"/>'
            '<w:bottom w:val="single" w:sz="12"/>'
            '<w:insideH w:val="single" w:sz="6"/>'
            '<w:insideV w:val="single" w:sz="4"/>'
            '</w:tblBorders>'
            '</w:tblPr>'
            '<w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr>'
            '</w:tbl>'
        )
        tbl = etree.fromstring(tbl_xml.encode("utf-8"))

        class MockTable:
            _tbl = tbl

        result = module._inspect_table_borders(MockTable())
        self.assertEqual(result["status"], "not_three_line_candidate")
        self.assertIn("竖向边框", result["reason"])

    def test_inspect_table_borders_cell_inside_v(self):
        """Cell-level vertical borders should also trigger not_three_line_candidate."""
        module = self.load_checker_module()
        from lxml import etree
        tbl_xml = (
            '<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:tblPr><w:tblBorders><w:top w:val="single"/></w:tblBorders></w:tblPr>'
            '<w:tr>'
            '<w:tc>'
            '<w:tcPr>'
            '<w:tcBorders>'
            '<w:top w:val="single"/>'
            '<w:bottom w:val="single"/>'
            '<w:right w:val="single"/>'
            '<w:left w:val="single"/>'
            '</w:tcBorders>'
            '</w:tcPr>'
            '<w:p><w:r><w:t>Cell</w:t></w:r></w:p>'
            '</w:tc>'
            '</w:tr>'
            '</w:tbl>'
        )
        tbl = etree.fromstring(tbl_xml.encode("utf-8"))

        class MockTable:
            _tbl = tbl

        result = module._inspect_table_borders(MockTable())
        self.assertEqual(result["status"], "not_three_line_candidate")
        self.assertIn("竖向边框", result["reason"])

    def test_inspect_table_borders_no_borders_is_unknown(self):
        """Table with no border info should be unknown."""
        module = self.load_checker_module()
        from lxml import etree
        tbl_xml = (
            '<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:tblPr></w:tblPr>'
            '<w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr>'
            '</w:tbl>'
        )
        tbl = etree.fromstring(tbl_xml.encode("utf-8"))

        class MockTable:
            _tbl = tbl

        result = module._inspect_table_borders(MockTable())
        self.assertEqual(result["status"], "unknown")
        self.assertIn("未在直接 OOXML", result["reason"])

    # ---- Manual layout checks merge test ----

    def test_table_border_checks_in_html(self):
        """Deterministic table border checks should appear in manual_layout_checks in HTML."""
        import tempfile
        module = self.load_checker_module()
        with tempfile.TemporaryDirectory() as tmpdir:
            html_path = Path(tmpdir) / "llm.html"
            module.write_llm_review_separate_html(
                {
                    "provider": "dashscope",
                    "model": "qwen-long",
                    "actual_review_model": "qwen-long",
                    "review": {
                        "basis": {
                            "review_mode": "qwen_long_fileid_docx",
                            "document_upload_status": "ok",
                            "fallback_used": False,
                        },
                        "text_verified_issues": [],
                        "manual_layout_checks": [
                            {
                                "item": "表格三线表格式",
                                "reason": "表 3.1 用户数据表：检测到竖向边框，可能不是三线表。",
                                "check_method": "在 Word/WPS 中打开该表，确认是否只保留顶线、表头下线和底线。",
                                "risk_level": "medium",
                                "table_index": 0,
                                "caption": "表 3.1 用户数据表",
                                "source": "deterministic_ooxml_table_border_check",
                            }
                        ],
                        "rejected_or_unverified_claims": [],
                    },
                },
                html_path,
            )
            html_text = html_path.read_text(encoding="utf-8")
            self.assertIn("表 3.1 用户数据表", html_text)
            self.assertIn("可能不是三线表", html_text)
            # Should NOT show generic "三线表格式" alone but with specific table info
            body = html_text.split("<details>")[0]
            # The item "表格三线表格式" itself is fine; check reason has specific table info
            self.assertIn("表 3.1", body)

    # ---- HTML body Chinese-only test ----

    def test_html_body_no_english_labels(self):
        """HTML visible body (before foldable JSON) should not contain English field names."""
        import tempfile
        module = self.load_checker_module()
        with tempfile.TemporaryDirectory() as tmpdir:
            html_path = Path(tmpdir) / "llm.html"
            module.write_llm_review_separate_html(
                {
                    "provider": "dashscope",
                    "model": "qwen-long",
                    "actual_review_model": "qwen-long",
                    "review": {
                        "basis": {
                            "review_mode": "qwen_long_fileid_docx",
                            "document_upload_status": "ok",
                            "fallback_used": False,
                        },
                        "overall_result": "needs_manual_review",
                        "overall_risk": "low",
                        "text_verified_issues": [
                            {
                                "type": "title_format",
                                "severity": "medium",
                                "page": "5",
                                "evidence_exact_quote": "测试证据",
                                "spec_basis": "规范",
                                "suggestion": "修改建议",
                            }
                        ],
                        "manual_layout_checks": [],
                        "rejected_or_unverified_claims": [],
                    },
                },
                html_path,
            )
            html_text = html_path.read_text(encoding="utf-8")
            # Split before the first <details> (which contains the foldable JSON section)
            body = html_text.split("<details>")[0]
            # These English field names should NOT appear in the visible body
            # (except in muted debug notes intentionally showing original_type)
            forbidden = [
                "review_mode",
                "target_docx_source",
                "document_upload_status",
                "fallback_used",
                "overall_result",
                "overall_risk",
                "text_verified_issues",
                "manual_layout_checks",
                "rejected_or_unverified_claims",
                "debug_warnings",
                "read_check",
                "evidence_exact_quote",
                "spec_basis",
                "page_match_source",
                "page_match_mode",
            ]
            for term in forbidden:
                self.assertNotIn(term, body, f"HTML visible body must not contain '{term}'")
            # True/False should not appear as bare words in visible body
            self.assertNotIn("True", body)
            self.assertNotIn("False", body)
            # Risk levels should not appear as English
            self.assertNotIn("low", body)
            # But Chinese equivalents should appear
            self.assertIn("审查结论", body)
            self.assertIn("审查对象", body)
            self.assertIn("总体结论", body)
            self.assertIn("总体风险", body)
            self.assertIn("文档读取信息", body)
            self.assertIn("低", body)
            self.assertIn("是", body)
            self.assertIn("否", body)


    # ---- CSS rendering tests ----

    def test_css_no_double_braces(self):
        """Generated HTML must not contain double-brace CSS."""
        import tempfile
        module = self.load_checker_module()
        with tempfile.TemporaryDirectory() as tmpdir:
            html_path = Path(tmpdir) / "llm.html"
            module.write_llm_review_separate_html(
                {
                    "provider": "dashscope",
                    "model": "qwen-long",
                    "actual_review_model": "qwen-long",
                    "review": {
                        "basis": {
                            "review_mode": "qwen_long_fileid_docx",
                            "document_upload_status": "ok",
                            "fallback_used": False,
                        },
                        "text_verified_issues": [],
                        "manual_layout_checks": [],
                        "rejected_or_unverified_claims": [],
                    },
                },
                html_path,
            )
            html_text = html_path.read_text(encoding="utf-8")
            # CSS braces must NOT be doubled in output
            self.assertNotIn("body {{", html_text)
            self.assertNotIn("table {{", html_text)
            self.assertNotIn("th, td {{", html_text)

    def test_css_contains_valid_table_styles(self):
        """CSS must contain valid table styling."""
        import tempfile
        module = self.load_checker_module()
        with tempfile.TemporaryDirectory() as tmpdir:
            html_path = Path(tmpdir) / "llm.html"
            module.write_llm_review_separate_html(
                {
                    "provider": "dashscope",
                    "model": "qwen-long",
                    "actual_review_model": "qwen-long",
                    "review": {
                        "basis": {
                            "review_mode": "qwen_long_fileid_docx",
                            "document_upload_status": "ok",
                            "fallback_used": False,
                        },
                        "text_verified_issues": [],
                        "manual_layout_checks": [],
                        "rejected_or_unverified_claims": [],
                    },
                },
                html_path,
            )
            html_text = html_path.read_text(encoding="utf-8")
            self.assertIn("border-collapse: collapse", html_text)
            self.assertIn("border: 1px solid", html_text)
            self.assertIn(".summary-card {", html_text)
            self.assertIn(".issue-card {", html_text)

    def test_html_has_multiple_tables(self):
        """HTML must contain at least 3 tables."""
        import tempfile
        module = self.load_checker_module()
        with tempfile.TemporaryDirectory() as tmpdir:
            html_path = Path(tmpdir) / "llm.html"
            module.write_llm_review_separate_html(
                {
                    "provider": "dashscope",
                    "model": "qwen-long",
                    "actual_review_model": "qwen-long",
                    "review": {
                        "basis": {
                            "review_mode": "qwen_long_fileid_docx",
                            "document_upload_status": "ok",
                            "fallback_used": False,
                        },
                        "text_verified_issues": [
                            {"type": "title_format", "severity": "medium", "evidence_exact_quote": "test", "spec_basis": "spec", "suggestion": "fix"}
                        ],
                        "manual_layout_checks": [
                            {"item": "test", "reason": "test", "check_method": "test", "risk_level": "low"}
                        ],
                        "rejected_or_unverified_claims": [
                            {"claim": "test", "rejected_reason": "test", "reject_category": "debug_only"}
                        ],
                    },
                },
                html_path,
            )
            html_text = html_path.read_text(encoding="utf-8")
            table_count = html_text.count("<table")
            self.assertGreaterEqual(table_count, 3, f"Expected at least 3 tables, got {table_count}")

    def test_html_has_card_classes(self):
        """HTML must use card CSS classes."""
        import tempfile
        module = self.load_checker_module()
        with tempfile.TemporaryDirectory() as tmpdir:
            html_path = Path(tmpdir) / "llm.html"
            module.write_llm_review_separate_html(
                {
                    "provider": "dashscope",
                    "model": "qwen-long",
                    "actual_review_model": "qwen-long",
                    "review": {
                        "basis": {
                            "review_mode": "qwen_long_fileid_docx",
                            "document_upload_status": "ok",
                            "fallback_used": False,
                        },
                        "text_verified_issues": [
                            {"type": "title_format", "severity": "medium", "evidence_exact_quote": "test", "spec_basis": "spec", "suggestion": "fix"}
                        ],
                        "manual_layout_checks": [],
                        "rejected_or_unverified_claims": [],
                    },
                },
                html_path,
            )
            html_text = html_path.read_text(encoding="utf-8")
            self.assertIn('class="summary-card"', html_text)
            self.assertIn('class="issue-card"', html_text)

