import json
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import tkinter as tk
from tkinter import ttk
from tkinter.font import nametofont
import unittest
from unittest.mock import patch
import xml.etree.ElementTree as ET
from zipfile import ZipFile

from agent_api import FORMAT as AGENT_FORMAT, inspect_project, prepare_suggestions
from app import Editor
from history_ui import find_versions, open_history, timestamp_label
from mcp_inbox import pending_batches, queue_suggestions
from mcp_server import serve
from model import Document, load_plain, versions_of
from paper_menu import DISABLED, HOVER, PAPER, PaperMenu
from recovery import Recovery, backup_path
from word_io import WORD, export_docx, load_docx


class ModelTests(unittest.TestCase):
    def test_trial_sample_overlap_matches_the_guide(self):
        doc = Document.load(Path(__file__).with_name("示例.ireview"))
        self.assertIn("四、试用反馈", doc.text)
        first = next(item for item in doc.reviews if item.note.startswith("缩短进度描述。"))
        second = next(item for item in doc.reviews if item.note.startswith("明确核对对象。"))
        self.assertEqual(doc.apply([first]), (1, 0))
        self.assertTrue(second.needs_review)
        self.assertEqual(doc.text[second.start:second.end], "核对附件")

    def test_mcp_stdio_reads_and_stages_suggestions_without_writing_the_project(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            path = root / "测试文稿.ireview"
            doc = Document("请改好😀这一句。")
            item = doc.add(1, 4)
            item.revise("编辑", "请看用词", "核对", False)
            doc.save(path)
            original = path.read_bytes()
            params = {"path": str(path), "base": inspect_project(doc)["base"], "author": "Codex",
                      "suggestions": [{"start": 1, "end": 4, "original": "改好😀", "proposal": "修订"}]}
            messages = [
                {"id": 1, "method": "initialize", "params": {"protocolVersion": "2025-11-25"}},
                {"method": "notifications/initialized"},
                {"id": 2, "method": "tools/list"},
                {"id": 3, "method": "tools/call", "params": {"name": "read_reviews", "arguments": {"path": str(path)}}},
                {"id": 4, "method": "tools/call", "params": {"name": "submit_suggestions", "arguments": params}},
                {"id": 5, "method": "tools/call", "params": {"name": "submit_suggestions", "arguments": params}},
                {"id": 6, "method": "tools/call", "params": {"name": "submit_suggestions",
                                                           "arguments": {**params, "base": "stale"}}},
            ]
            data = "\n".join(json.dumps({"jsonrpc": "2.0", **request}) for request in messages)
            output = BytesIO()
            serve(BytesIO(data.encode("utf-8")), output, inbox=root / "Inbox")
            responses = {msg["id"]: msg["result"] for msg in map(json.loads, output.getvalue().splitlines())}
            self.assertEqual(responses[1]["protocolVersion"], "2025-11-25")
            self.assertEqual([tool["name"] for tool in responses[2]["tools"]], ["read_reviews", "submit_suggestions"])
            self.assertEqual(json.loads(responses[3]["content"][0]["text"])["reviews"][0]["note"], "请看用词")
            first = json.loads(responses[4]["content"][0]["text"])
            self.assertEqual(first["status"], "pending")
            self.assertEqual(first, json.loads(responses[5]["content"][0]["text"]))
            self.assertTrue(responses[6]["isError"])
            self.assertEqual(len(pending_batches(root / "Inbox", path, set())), 1)
            self.assertEqual(path.read_bytes(), original)

    def test_agent_batch_rejects_stale_or_inexact_targets_without_partial_changes(self):
        doc = Document("夹着😀的文稿。")
        view = inspect_project(doc)
        batch = {"format": AGENT_FORMAT, "base": view["base"], "author": "校对",
                 "suggestions": [{"start": 2, "end": 3, "original": "😀", "note": "检查符号"},
                                 {"start": 3, "end": 4, "original": "错", "proposal": "字"}]}
        with self.assertRaisesRegex(ValueError, "第 2 条建议"):
            prepare_suggestions(doc, batch)
        self.assertEqual(doc.reviews, [])
        doc.replace(0, 1, "改")
        with self.assertRaisesRegex(ValueError, "重新导出快照"):
            prepare_suggestions(doc, batch)
        self.assertEqual(doc.reviews, [])

    def test_review_versions_filter_archive_and_reload(self):
        doc = Document("相同下划线和正文。")
        item = doc.add(0, 5)
        item.revise("林舟", "第一版", "初稿", False, "2026-12-03T10:00:00+08:00")
        item.revise("许宁", "第二版", "修改稿", False, "2026-12-04T14:30:00+08:00")
        item.revise("林舟", "第三版", "终稿", False, "2026-12-05T10:15:00+08:00")
        self.assertEqual(len(doc.reviews), 1)
        self.assertEqual([version.proposal for version in versions_of(item)], ["初稿", "修改稿", "终稿"])
        self.assertFalse(item.revise("许宁", "第三版", "终稿", False))
        matches = find_versions(doc, "许", "2026-12-04T14:00:00+08:00", "2026-12-04T15:00:00+08:00")
        self.assertEqual([(match.number, match.current) for match in matches], [(2, False)])
        self.assertEqual(find_versions(doc, "许宁", "2026-12-04T15:00:00+08:00"), [])
        doc.apply([item])
        restored = Document.deserialize(doc.serialize())
        self.assertEqual([(match.revision.author, match.active, match.number) for match in find_versions(restored)],
                         [("林舟", False, 3)])
        with self.assertRaises(ValueError):
            find_versions(restored, start="2026-12-06", end="2026-12-04")

    def test_old_project_versions_have_unknown_attribution(self):
        doc = Document("旧文件")
        doc.add(0, 1).note = "原批注"
        old = doc.serialize()
        old["version"] = 3
        for key in ("author", "timestamp", "versions"):
            del old["reviews"][0][key]
        restored = Document.deserialize(old)
        self.assertEqual(find_versions(restored)[0].revision.timestamp, "")
        self.assertEqual(find_versions(restored, start="2026-12-01"), [])

    def test_import_word_body_relationship_text_and_table(self):
        package_links = '''<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="rId1" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument"
                        Target="/parts/main%20text.xml"/>
        </Relationships>'''
        word_body = '''<w:document xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main"><w:body>
          <w:p><w:pPr><w:tabs><w:tab w:val="left"/></w:tabs></w:pPr>
            <w:r><w:t xml:space="preserve">标题 </w:t><w:tab/></w:r>
            <w:hyperlink><w:r><w:t>链接</w:t></w:r></w:hyperlink>
            <w:r><w:br/><w:t>次行😀</w:t></w:r>
            <w:del><w:r><w:delText>删除</w:delText></w:r></w:del>
            <w:ins><w:r><w:t>新增</w:t></w:r></w:ins>
          </w:p><w:p/>
          <w:tbl><w:tr><w:tc><w:p><w:r><w:t>左</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>右</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
          <w:sdt><w:sdtContent><w:p><w:r><w:t>末段</w:t></w:r></w:p></w:sdtContent></w:sdt>
        </w:body></w:document>'''
        with TemporaryDirectory() as directory:
            path = Path(directory, "导入.docx")
            with ZipFile(path, "w") as package:
                package.writestr("_rels/.rels", package_links)
                package.writestr("parts/main text.xml", word_body)
            self.assertEqual(load_docx(path).text, "标题 \t链接\n次行😀新增\n\n左\t右\n末段")
            path.write_bytes(b"not a Word package")
            with self.assertRaisesRegex(ValueError, "有效且未加密"):
                load_docx(path)

    def test_export_word_unicode_whitespace_and_atomic_validation(self):
        text = "  中文 & <英文> 😀\t次列\n\n尾行  \n"
        with TemporaryDirectory() as directory:
            path = Path(directory, "导出.docx")
            export_docx(path, text)
            with ZipFile(path) as package:
                self.assertIsNone(package.testzip())
                self.assertIn(b'xml:space="preserve"', package.read("word/document.xml"))
            self.assertEqual(load_docx(path).text, text)
            before = path.read_bytes()
            with self.assertRaisesRegex(ValueError, "Word 格式无法保存"):
                export_docx(path, "非法\x0c字符")
            self.assertEqual(path.read_bytes(), before)

    def test_native_word_comments_keep_overlapping_multiline_anchors(self):
        doc = Document("甲😀乙\t丙\n第二行。")
        first = doc.add(1, 7)
        first.revise("许宁", "核对原句", "拟议文本", False, "2026-12-04T14:30:00+08:00")
        first.draft = Document(first.proposal)
        child = first.draft.add(0, 2)
        child.note = "子批注内容"
        second = doc.add(4, 9)
        second.mark_for_review(doc.text[second.start:second.end])
        second.note = "另一条意见"
        prefix = f"{{{WORD}}}"
        with TemporaryDirectory() as directory:
            path = Path(directory, "带批注.docx")
            export_docx(path, doc.text, doc.reviews)
            imported = load_docx(path)
            self.assertEqual(imported.text, doc.text)
            self.assertEqual([(item.start, item.end) for item in imported.reviews], [(1, 7), (4, 9)])
            self.assertEqual((imported.reviews[0].note, imported.reviews[0].proposal), ("核对原句", "拟议文本"))
            self.assertEqual(imported.reviews[0].draft.reviews[0].note, "子批注内容")
            self.assertTrue(imported.reviews[1].needs_review)
            with ZipFile(path) as package:
                self.assertIn(b'/comments', package.read('word/_rels/document.xml.rels'))
                self.assertIn(b'.comments+xml', package.read('[Content_Types].xml'))
                body = ET.fromstring(package.read('word/document.xml')).find(prefix + 'body')
                comments = ET.fromstring(package.read('word/comments.xml'))
            actual = {}
            offset = 0
            for paragraph in body.findall(prefix + 'p'):
                for node in paragraph.iter():
                    name = node.tag.removeprefix(prefix)
                    if name in ('commentRangeStart', 'commentRangeEnd', 'commentReference'):
                        actual.setdefault(node.get(prefix + 'id'), {})[name] = offset
                    elif name == 't':
                        offset += len(node.text or '')
                    elif name == 'tab':
                        offset += 1
                offset += 1
            for identifier, review in enumerate((first, second)):
                self.assertEqual(actual[str(identifier)], {'commentRangeStart': review.start,
                                  'commentRangeEnd': review.end, 'commentReference': review.end})
            self.assertEqual(comments[0].get(prefix + 'author'), '许宁')
            self.assertEqual(comments[0].get(prefix + 'date'), '2026-12-04T06:30:00Z')
            self.assertIn('子批注内容', ''.join(comments[0].itertext()))
            self.assertIn('待复核', ''.join(comments[1].itertext()))

    def test_word_ordinary_comments_are_flat_even_at_the_same_anchor(self):
        root_relationships = '''<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="main" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
                        Target="/parts/paper.xml"/>
        </Relationships>'''
        word_relationships = '''<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="comments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
                        Target="review/notes.xml"/>
          <Relationship Id="replies" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended"
                        Target="review/threads.xml"/>
        </Relationships>'''
        body = f'''<w:document xmlns:w="{WORD}"><w:body>
          <w:p><w:r><w:t>起始</w:t></w:r><w:commentRangeStart w:id="3"/>
          <w:commentRangeStart w:id="4"/><w:r><w:t>链接😀</w:t></w:r></w:p>
          <w:tbl><w:tr><w:tc><w:p><w:r><w:t>甲</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>乙</w:t></w:r><w:commentRangeEnd w:id="3"/>
          <w:commentRangeEnd w:id="4"/><w:r><w:commentReference w:id="5"/></w:r></w:p></w:tc></w:tr></w:tbl>
        </w:body></w:document>'''
        comments = f'''<w:comments xmlns:w="{WORD}" xmlns:p="http://schemas.microsoft.com/office/word/2010/wordml">
          <w:comment w:id="3" w:author="甲"><w:p p:paraId="00000011"><w:r><w:t>批注：普通措辞</w:t></w:r></w:p>
          <w:p><w:r><w:t>修改建议：只是正文第二段</w:t></w:r></w:p></w:comment>
          <w:comment w:id="4" w:author="乙" w:date="2026-12-06T01:00:00Z"><w:p><w:r><w:t>同一区域</w:t></w:r></w:p></w:comment>
          <w:comment w:id="5"><w:p><w:r><w:t>点批注</w:t></w:r></w:p></w:comment>
          <w:comment w:id="6"><w:p><w:r><w:t>无锚点</w:t></w:r></w:p></w:comment>
          <w:comment w:id="7" w:author="丙"><w:p p:paraId="00000022"><w:r><w:t>回复也单独保留</w:t></w:r></w:p></w:comment>
        </w:comments>'''
        threads = '''<t:commentsEx xmlns:t="http://schemas.microsoft.com/office/word/2012/wordml">
          <t:commentEx t:paraId="00000022" t:paraIdParent="00000011"/>
        </t:commentsEx>'''
        with TemporaryDirectory() as directory:
            path = Path(directory, "普通批注.docx")
            with ZipFile(path, "w") as package:
                for entry, value in {"_rels/.rels": root_relationships, "parts/paper.xml": body,
                                     "parts/_rels/paper.xml.rels": word_relationships,
                                     "parts/review/notes.xml": comments, "parts/review/threads.xml": threads}.items():
                    package.writestr(entry, value)
            doc = load_docx(path)
            self.assertEqual(doc.text, "起始链接😀\n甲\t乙")
            first, second, point, reply = doc.reviews
            self.assertEqual((first.start, first.end), (2, len(doc.text)))
            self.assertEqual((second.start, second.end), (first.start, first.end))
            self.assertEqual((reply.start, reply.end), (first.start, first.end))
            self.assertEqual(first.note, "批注：普通措辞\n修改建议：只是正文第二段")
            self.assertEqual((second.author, second.timestamp), ("乙", "2026-12-06T01:00:00Z"))
            self.assertTrue(point.needs_review)
            self.assertTrue(all(not (item.proposal or item.draft) for item in doc.reviews))
            self.assertEqual(doc.archive[0].note, "无锚点")
            self.assertTrue(doc.archive[0].word_unanchored)
            self.assertEqual(Document.deserialize(doc.serialize()).serialize(), doc.serialize())

    def test_word_reimport_ignores_stale_metadata_after_word_edit(self):
        doc = Document("原文")
        item = doc.add(0, 2)
        item.revise("甲", "保密旧版", "", False)
        item.revise("乙", "可见意见", "修订稿", False)
        item.draft = Document(item.proposal)
        item.draft.add(0, 2).note = "嵌套意见"
        with TemporaryDirectory() as directory:
            path = Path(directory, "原始.docx")
            edited = Path(directory, "已修改.docx")
            export_docx(path, doc.text, doc.reviews)
            self.assertEqual(load_docx(path).reviews[0].versions, [])
            with ZipFile(path) as original, ZipFile(edited, "w") as updated:
                for name in original.namelist():
                    data = original.read(name)
                    if name == "word/comments.xml":
                        data = data.replace("可见意见".encode(), "作者在 Word 已改写".encode())
                    updated.writestr(name, data)
            imported = load_docx(edited).reviews[0]
            self.assertIn("作者在 Word 已改写", imported.note)
            self.assertNotIn("InlineReview/v1", imported.note)
            self.assertEqual((imported.proposal, imported.draft), ("", None))

    def test_word_old_export_rebuilds_only_unambiguous_child_ranges(self):
        doc = Document("编辑原稿")
        first = doc.add(0, 2)
        first.note, first.proposal = "父级", "前缀新词"
        first.draft = Document(first.proposal)
        first.draft.add(2, 4).note = "子级"
        second = doc.add(2, 4)
        second.note, second.proposal = "歧义", "新词新词"
        second.draft = Document(second.proposal)
        second.draft.add(0, 2).note = "无法判断具体位置"
        prefix = f"{{{WORD}}}"
        with TemporaryDirectory() as directory:
            current = Path(directory, "当前.docx")
            legacy = Path(directory, "旧版.docx")
            export_docx(current, doc.text, doc.reviews)
            with ZipFile(current) as original, ZipFile(legacy, "w") as updated:
                for name in original.namelist():
                    data = original.read(name)
                    if name == "word/comments.xml":
                        comments = ET.fromstring(data)
                        for comment in comments:
                            comment.remove(comment.findall(prefix + "p")[-1])
                        data = ET.tostring(comments)
                    updated.writestr(name, data)
            confirmed, ambiguous = load_docx(legacy).reviews
            self.assertEqual(confirmed.draft.reviews[0].start, 2)
            self.assertEqual(confirmed.draft.reviews[0].note, "子级")
            self.assertIsNone(ambiguous.draft)
            self.assertIn("无法判断具体位置", ambiguous.note)

    def test_legacy_tree_and_overlapping_siblings(self):
        doc = Document("0123456789abcdef")
        leaf = doc.add(4, 6)
        outside = doc.add(12, 15)
        outer = doc.add(1, 10)
        middle = doc.add(1, 7)
        middle.legacy_parent = outer.id
        leaf.legacy_parent = middle.id
        crossing = doc.add(3, 11)
        self.assertEqual([(item.id, parent, depth) for item, parent, depth in doc.tree()], [
            (outer.id, None, 0), (middle.id, outer.id, 1), (leaf.id, middle.id, 2),
            (crossing.id, None, 0), (outside.id, None, 0),
        ])
        self.assertIs(doc.add(4, 6), leaf)
        self.assertEqual(Document.deserialize(doc.serialize()).serialize(), doc.serialize())

    def test_rebase_and_archive(self):
        doc = Document("甲乙丙丁\n😀己庚")
        parent = doc.add(1, 7)
        child = doc.add(2, 4)
        child.legacy_parent = parent.id
        separate = doc.add(7, 8)
        doc.replace(1, 1, "前")
        self.assertEqual((parent.start, parent.end, child.start, child.end), (2, 8, 3, 5))
        doc.replace(4, 6, "修")
        self.assertEqual(doc.text, "甲前乙丙修😀己庚")
        self.assertEqual((parent.start, parent.end, separate.start, separate.end), (2, 7, 7, 8))
        self.assertEqual(doc.archive[0].excerpt, "丙丁")
        self.assertEqual(doc.archive[0].parent_id, parent.id)

    def test_batch_keeps_conflicts_and_applies_disjoint(self):
        doc = Document("甲乙丙丁戊己庚辛")
        outside = doc.add(0, 5)
        outside.proposal = "外层"
        inside = doc.add(2, 4)
        inside.proposal = "内层"
        independent = doc.add(6, 8)
        independent.delete_empty = True
        ready, conflicts = doc.batch()
        self.assertEqual(ready, [independent])
        self.assertEqual(conflicts, [outside, inside])
        doc.apply(ready)
        self.assertEqual(doc.text, "甲乙丙丁戊己")
        doc.apply([inside])
        self.assertEqual(doc.text, "甲乙内层戊己")
        self.assertTrue(outside.needs_review)
        self.assertEqual(doc.batch(), ([], []))
        doc.apply([outside])
        self.assertEqual(doc.text, "甲乙内层戊己")
        outside.needs_review = False
        doc.apply([outside])
        self.assertEqual(doc.text, "外层己")

    def test_roundtrip_and_plain_encodings(self):
        doc = Document("中文😀\n# 标题\n")
        outer = doc.add(0, 6)
        outer.note = "批注\n第二行"
        outer.proposal = "另一段"
        inner = doc.add(1, 3)
        inner.legacy_parent = outer.id
        inner.note = "归档的批注"
        doc.apply([outer])
        with TemporaryDirectory() as directory:
            path = Path(directory, "文稿.ireview")
            doc.save(path)
            self.assertEqual(Document.load(path).serialize(), doc.serialize())
            self.assertEqual(doc.archive[-1].id, outer.id)
            self.assertTrue(doc.get(inner.id).needs_review)
            self.assertEqual(doc.text[inner.start:inner.end], "另一段")
            path = Path(directory, "来源.md")
            for encoding in ("utf-8", "utf-8-sig", "utf-16", "utf-32", "gb18030"):
                path.write_bytes("# 标题\r\n正文\r\n".encode(encoding))
                self.assertEqual(load_plain(path)[0].text, "# 标题\n正文\n")

    def test_replacement_clips_left_and_right_keeps_outer_and_archives_covered(self):
        doc = Document("0123456789abcd")
        left, applied, right, outer, covered, independent = (
            doc.add(*span) for span in ((0, 6), (3, 8), (5, 10), (1, 11), (4, 7), (11, 13))
        )
        for item in doc.reviews:
            item.proposal = "原修改稿"
        applied.proposal = "XY"
        doc.apply([applied])
        self.assertEqual(doc.text, "012XY89abcd")
        self.assertEqual([(item.start, item.end, doc.text[item.start:item.end], item.needs_review)
                          for item in (left, right, outer, independent)], [
            (0, 3, "012", True), (5, 7, "89", True), (1, 8, "12XY89a", True), (8, 10, "bc", False),
        ])
        self.assertEqual({item.id: item.reason for item in doc.archive}, {applied.id: "applied", covered.id: "covered"})
        self.assertEqual((left.proposal, right.proposal, outer.proposal), ("原修改稿",) * 3)
        self.assertEqual(doc.batch(), ([independent], []))
        loaded = Document.deserialize(doc.serialize())
        self.assertTrue(loaded.get(right.id).needs_review)


class EditorTests(unittest.TestCase):
    def setUp(self):
        self.root = tk.Tk()
        prefs = TemporaryDirectory()
        self.addCleanup(prefs.cleanup)
        settings = patch("app.VERSION_SETTINGS", Path(prefs.name, "版本设置.json"))
        self.version_settings = settings.start()
        self.addCleanup(settings.stop)
        drafts = patch("app.RECOVERY_DIR", Path(prefs.name, "Recovery"))
        self.recovery_dir = drafts.start()
        self.addCleanup(drafts.stop)
        self.editor = Editor(self.root)
        self.body = self.editor.body
        self.root.geometry("700x560")
        self.root.update()
        self.body.focus_force()

    def tearDown(self):
        self.root.destroy()

    def save_dialog(self, note, proposal, confirm=False, new_version=False):
        dialog = next(w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel))
        boxes = [w for panel in dialog.winfo_children() for w in panel.winfo_children() if isinstance(w, tk.Text)]
        boxes[0].insert("1.0", note)
        boxes[1].insert("1.0", proposal)
        if confirm:
            next(w for panel in dialog.winfo_children() for w in panel.winfo_children()
                 if isinstance(w, tk.Checkbutton) and "已核对" in w.cget("text")).invoke()
        buttons = dialog.winfo_children()[-1].winfo_children()
        label = "保存批注为新版本" if new_version else "保存批注"
        next(w for w in buttons if w.cget("text") == label).invoke()
        self.root.update()

    def click_underline(self, tag, count=2, start=1000):
        self.root.update()
        begin = self.body.tag_ranges(tag)[0]
        x, y, _, _ = self.body.bbox(begin)
        for click in range(count):
            tick = start + click * 90
            self.body.event_generate("<Button-1>", x=x + 1, y=y + 3, time=tick)
            self.body.event_generate("<ButtonRelease-1>", x=x + 1, y=y + 3, time=tick + 30)

    def test_body_underline_double_click_hides_and_restores_lines(self):
        doc = Document("示例正文。")
        item = doc.add(0, 2)
        item.note = "意见"
        self.editor.set_document(doc)
        tag = f"body_target_{item.id}"
        self.click_underline(tag, count=1)
        self.assertTrue(self.body.tag_ranges(f"review_{item.id}"))
        self.click_underline(tag, start=2000)
        self.assertFalse(self.body.slots)
        self.assertTrue(self.body.tag_ranges(tag))
        self.click_underline(tag, start=3000)
        self.assertTrue(self.body.tag_ranges(f"review_{item.id}"))
        self.assertEqual(doc.text, "示例正文。")

    def test_mouse_keyboard_create_apply_undo(self):
        app, body = self.editor, self.body
        app.set_document(Document("甲乙丙丁戊己\n下一段😀。"))
        self.root.update()
        start, end = body.bbox("1.1"), body.bbox("1.4")
        body.event_generate("<Button-1>", x=start[0], y=start[1]+3)
        body.event_generate("<B1-Motion>", x=end[0], y=end[1]+3)
        body.event_generate("<ButtonRelease-1>", x=end[0], y=end[1]+3)
        self.assertEqual(body.selection(), (1, 4))
        body.event_generate("<Control-m>")
        self.root.update()
        self.save_dialog("意见", "修改")
        self.assertEqual(body.get("1.0", "5.0"), "甲乙丙丁戊己\n\t意见\n\t修改\n下一段😀。\n")
        body.focus_force()
        body.event_generate("<Control-Return>")
        self.assertEqual(app.doc.text, "甲乙丙丁戊己\n下一段😀。")
        body.mark_set("insert", body.tag_ranges(f"review_{app.doc.reviews[0].id}")[0])
        body.event_generate("<Control-Return>")
        self.assertEqual(app.doc.text, "甲修改戊己\n下一段😀。")
        body.event_generate("<Control-z>")
        self.assertEqual(app.doc.reviews[0].proposal, "修改")

    def test_wrapped_rows_and_clipboard(self):
        app, body = self.editor, self.body
        text = "甲😀乙" * 80 + "\n普通段落\n"
        doc = Document(text)
        review = doc.add(2, 226)
        review.note = "意见" * 42
        review.proposal = "修改" * 42
        app.set_document(doc)
        self.assertGreater(len(body.slots), 2)
        self.assertEqual(len(body.tag_ranges("note")), 2 * len(body.slots))
        self.assertEqual(len(body.tag_ranges("proposal")), 2 * len(body.slots))
        self.assertTrue(all(body.source(body.display(i)) == i for i in range(len(text)+1)))
        body.select_all()
        body.copy()
        self.assertEqual(body.clipboard_get().replace("\r\n", "\n"), text)
        app.set_document(Document(text))
        self.assertFalse(body.slots)
        self.assertEqual(body.get("1.0", "end-1c"), text)

    def test_nested_proposal_create_expand_apply_and_save(self):
        app, body = self.editor, self.body
        doc = Document("雨后，河岸很湿。")
        parent = doc.add(0, 8)
        parent.proposal = "雨后，步道积了水。"
        app.set_document(doc)
        _, _, _, mark, _ = body.runs[0]
        body.tag_add("sel", f"{mark} +3 chars", f"{mark} +5 chars")
        app.add_review()
        self.save_dialog("换一个用词", "小径")
        child = parent.draft.reviews[0]
        self.assertEqual(doc.text, "雨后，河岸很湿。")
        self.assertTrue(body.tag_ranges(f"target_{child.id}"))
        self.assertFalse(body.tag_ranges(f"review_{child.id}"))
        child.draft = Document(child.proposal)
        grandchild = child.draft.add(0, 1)
        grandchild.note = "更深层的批注"
        app.redraw()
        self.assertFalse(body.tag_ranges(f"target_{grandchild.id}"))
        self.click_underline(f"target_{child.id}", count=1)
        self.assertFalse(body.tag_ranges(f"review_{child.id}"))
        self.click_underline(f"target_{child.id}", start=2000)
        self.assertTrue(body.tag_ranges(f"review_{child.id}"))
        self.assertTrue(body.tag_ranges(f"target_{grandchild.id}"))
        self.assertFalse(body.tag_ranges(f"review_{grandchild.id}"))
        self.click_underline(f"target_{child.id}", start=3000)
        self.assertFalse(body.tag_ranges(f"target_{grandchild.id}"))
        child.draft = None
        app.activate(child.id)
        self.assertTrue(body.tag_ranges(f"target_{child.id}"))
        with TemporaryDirectory() as folder:
            path = Path(folder, "文稿.ireview")
            doc.save(path)
            self.assertEqual(Document.load(path).serialize(), doc.serialize())
        app.apply_current(child.id)
        self.assertEqual(parent.proposal, "雨后，小径积了水。")
        self.assertEqual(parent.versions[0].proposal, "雨后，步道积了水。")
        self.assertEqual(parent.author, app.reviewer)
        self.assertEqual(doc.text, "雨后，河岸很湿。")
        app.activate(parent.id)
        with patch("app.messagebox.askokcancel", return_value=True):
            app.apply_current(parent.id)
        self.assertEqual(doc.text, "雨后，小径积了水。")

    def test_batch_applies_nested_before_parent(self):
        app = self.editor
        doc = Document("旧正文。")
        parent = doc.add(0, 3)
        parent.proposal = "修改稿"
        parent.draft = Document(parent.proposal)
        parent.draft.add(2, 3).proposal = "版"
        app.set_document(doc)
        with patch("app.messagebox.askokcancel", return_value=False):
            app.apply_all()
        self.assertEqual(doc.text, "旧正文。")
        with patch("app.messagebox.askokcancel", return_value=True):
            app.apply_all()
        self.assertEqual(doc.text, "修改版。")
        self.assertEqual(doc.archive[0].draft.archive[0].proposal, "版")

    def test_gutter_numbers_only_manuscript_paragraphs(self):
        app = self.editor
        doc = Document("第一段" * 20 + "\n\n第二段\n" + "\n".join(f"段落 {j}" for j in range(3, 85)))
        review = doc.add(1, 60)
        review.note = "意见" * 20
        review.proposal = "新稿"
        app.set_document(doc)
        self.root.update()

        def visible_numbers():
            return [app.gutter.itemcget(item, "text") for item in app.gutter.find_all()
                    if app.gutter.type(item) == "text"]

        self.assertEqual(visible_numbers()[:2], ["1", "2"])
        self.assertEqual(app.paragraph_starts[1], doc.text.index("第二段"))
        app.body.yview_moveto(0.72)
        self.root.update()
        self.assertTrue(visible_numbers())
        self.assertGreater(int(visible_numbers()[0]), 2)

    def test_overlapping_selection_review_and_explicit_confirmation(self):
        app, body = self.editor, self.body
        doc = Document("甲乙丙丁戊己庚。")
        first = doc.add(0, 4)
        first.proposal = "新句"
        app.set_document(doc)
        body.tag_add("sel", body.display(2), body.display(6, "left"))
        app.add_review()
        self.save_dialog("意见", "另拟")
        other = doc.reviews[1]
        with patch.object(app, "choose_underlined_review") as choose:
            self.click_underline(f"body_target_{other.id}")
        self.assertEqual(set(choose.call_args.args[0]), {first.id, other.id})
        app.activate(first.id)
        app.apply_current(first.id)
        self.assertEqual(doc.text, "新句戊己庚。")
        self.assertTrue(other.needs_review)
        ranges = body.tag_ranges(f"body_target_{other.id}")
        self.assertEqual("".join(body.get(start, end) for start, end in zip(ranges[::2], ranges[1::2])), "戊己")
        self.assertIn("待复核", body.get("1.0", "end"))
        app.apply_all()
        self.assertEqual(doc.text, "新句戊己庚。")
        app.activate(other.id)
        app.apply_current(other.id)
        self.save_dialog("", "", confirm=True)
        self.assertFalse(other.needs_review)
        app.apply_current(other.id)
        self.assertEqual(doc.text, "新句另拟庚。")

    def test_batch_keeps_parent_when_child_needs_review(self):
        app = self.editor
        doc = Document("旧正文，结尾。")
        parent = doc.add(0, 3)
        parent.proposal = "修改稿"
        parent.draft = Document(parent.proposal)
        child = parent.draft.add(0, 1)
        child.proposal = "终"
        child.needs_review = True
        doc.add(4, 6).proposal = "结束"
        app.set_document(doc)
        with patch("app.messagebox.askokcancel", return_value=True):
            app.apply_all()
        self.assertEqual(doc.text, "旧正文，结束。")
        self.assertEqual(parent.draft.text, "修改稿")
        self.assertTrue(child.needs_review)

    def test_right_click_current_promotes_child_without_applying_it(self):
        app, body = self.editor, self.body
        doc = Document("起旧词，结尾。")
        other = doc.add(4, 6)
        other.proposal = "结束"
        parent = doc.add(1, 3)
        parent.note = "父批注"
        parent.proposal = "一段新稿"
        parent.draft = Document(parent.proposal)
        child = parent.draft.add(2, 4)
        child.proposal = "改写"
        child.draft = Document(child.proposal)
        leaf = child.draft.add(0, 1)
        leaf.note = "继续修改"
        app.set_document(doc)
        app.activate(other.id)
        self.root.update()
        note = body.tag_ranges(f"review_{parent.id}")[0]
        body.see(note)
        self.root.update()
        x, y, _, _ = body.bbox(note)
        with patch.object(PaperMenu, "tk_popup", autospec=True) as popup:
            body.event_generate("<Button-3>", x=x + 1, y=y + 3)
            menu = popup.call_args.args[0]
            commands = {menu.entrycget(index, "label"): index for index in range(menu.index("end") + 1)
                        if menu.type(index) == "command"}
            self.assertTrue({"应用当前批注", "应用当前批注及其子批注", "应用所有一级批注",
                             "应用所有一级批注及其子批注"}.issubset(commands))
            menu.invoke(commands["应用当前批注"])
        self.assertEqual(doc.text, "起一段新稿，结尾。")
        self.assertEqual(doc.text[child.start:child.end], "新稿")
        self.assertIs(doc.get(child.id), child)
        self.assertEqual(child.draft.reviews[0].id, leaf.id)
        self.assertIsNotNone(doc.get(other.id))
        self.assertEqual(Document.deserialize(doc.serialize()).serialize(), doc.serialize())
        app.undo_edit()
        self.assertEqual(app.doc.text, "起旧词，结尾。")
        self.assertEqual(app.doc.get(parent.id).draft.get(child.id).id, child.id)

    def test_all_first_level_preserves_suggestions_then_branch_applies_selected_only(self):
        app = self.editor
        doc = Document("旧词，结尾。")
        first = doc.add(0, 2)
        first.proposal = "新稿"
        first.draft = Document(first.proposal)
        child = first.draft.add(1, 2)
        child.proposal = "句"
        child.draft = Document(child.proposal)
        child.draft.add(0, 1).proposal = "段"
        doc.add(3, 5).proposal = "结束"
        app.set_document(doc)
        with patch("app.messagebox.askokcancel", return_value=True):
            app.apply_all(include_children=False)
            self.assertEqual(doc.text, "新稿，结束。")
            self.assertIs(doc.get(child.id), child)
            unrelated = doc.add(3, 5)
            unrelated.proposal = "此处不应改变"
            app.apply_branch(child.id)
        self.assertEqual(doc.text, "新段，结束。")
        self.assertIs(doc.get(unrelated.id), unrelated)

    def test_context_open_location_and_recursive_delete(self):
        app, body = self.editor, self.body
        doc = Document("第一处，第二处。")
        parent = doc.add(0, 3)
        parent.note = "父批注"
        parent.proposal = "改写"
        parent.draft = Document(parent.proposal)
        child = parent.draft.add(0, 1)
        child.proposal = "修订"
        child.draft = Document(child.proposal)
        child.draft.add(1, 2).note = "孙批注"
        legacy = doc.add(1, 2)
        legacy.legacy_parent = parent.id
        other = doc.add(4, 7)
        other.note = "另一个批注"
        app.set_document(doc)
        app.activate(parent.id)
        self.root.update()

        def menu_at(x, y):
            with patch.object(PaperMenu, "tk_popup", autospec=True) as popup:
                body.event_generate("<Button-3>", x=x, y=y)
            menu = popup.call_args.args[0]
            entries = {menu.entrycget(i, "label"): i for i in range(menu.index("end") + 1)
                       if menu.type(i) == "command"}
            return menu, entries

        x, y, _, _ = body.bbox(body.display(parent.start))
        blank, commands = menu_at(body.winfo_width() - 8, y + 3)
        self.assertEqual(blank.entrycget(commands["打开此处批注"], "state"), "disabled")
        underlined, commands = menu_at(x + 1, y + 3)
        for label in ("打开此处批注", "应用当前批注", "应用当前批注及其子批注", "删除当前批注"):
            self.assertEqual(underlined.entrycget(commands[label], "state"), "disabled")
        anchor = body.tag_ranges(f"target_{child.id}")[0]
        body.see(anchor)
        self.root.update()
        cx, cy, _, _ = body.bbox(anchor)
        underlined, commands = menu_at(cx + 1, cy + 3)
        self.assertEqual(underlined.entrycget(commands["删除当前批注"], "state"), "disabled")
        note = body.tag_ranges(f"review_{parent.id}")[0]
        body.see(note)
        self.root.update()
        nx, ny, _, _ = body.bbox(note)
        menu, commands = menu_at(nx + 1, ny + 3)
        self.assertEqual(menu.entrycget(commands["打开此处批注"], "state"), "normal")
        menu.invoke(commands["删除当前批注"])
        self.assertEqual(doc.text, "第一处，第二处。")
        self.assertEqual([item.id for item, *_ in app.review_rows()], [other.id])
        self.assertFalse(doc.archive)
        app.undo_edit()
        self.assertEqual(sum(1 for _ in app.review_rows()), 5)
        self.root.update()
        menu, commands = menu_at(x + 1, y + 3)
        with patch("app.messagebox.askokcancel", return_value=False):
            menu.invoke(commands["删除所有批注"])
        self.assertEqual(sum(1 for _ in app.review_rows()), 5)
        with patch("app.messagebox.askokcancel", return_value=True):
            menu.invoke(commands["删除所有批注"])
        self.assertFalse(app.doc.reviews)
        self.assertEqual(app.doc.text, "第一处，第二处。")
        app.undo_edit()
        self.assertEqual(sum(1 for _ in app.review_rows()), 5)

    def test_global_visibility_menus_preserve_document_and_anchors(self):
        app, body = self.editor, self.body
        doc = Document("正文标题，正文结束。")
        parent = doc.add(0, 4)
        parent.proposal = "修改后的标题"
        parent.draft = Document(parent.proposal)
        child = parent.draft.add(0, 2)
        child.proposal = "修正"
        child.draft = Document(child.proposal)
        grandchild = child.draft.add(0, 1)
        grandchild.note = "三级意见"
        legacy = doc.add(1, 2)
        legacy.note = "旧版锚点"
        legacy.legacy_parent = parent.id
        app.set_document(doc)
        before = doc.serialize()
        self.root.update()
        view = app.toolbar_menus["视图"]
        self.assertEqual(app.reviews_menu.entrycget("删除当前批注", "state"), "disabled")
        app.activate(parent.id)
        self.assertEqual(app.reviews_menu.entrycget("删除当前批注", "state"), "disabled")
        body.mark_set("insert", body.tag_ranges(f"review_{parent.id}")[0])
        # The first characters of this proposal are underlined for its child.
        self.assertEqual(app.reviews_menu.entrycget("删除当前批注", "state"), "disabled")
        body.mark_set("insert", f"{body.tag_ranges(f'review_{parent.id}')[0]} +2 chars")
        self.assertEqual(app.reviews_menu.entrycget("删除当前批注", "state"), "normal")

        view.invoke("显示所有批注")
        for item in (parent, child, grandchild, legacy):
            self.assertTrue(body.tag_ranges(f"review_{item.id}"))
        view.invoke("折叠所有批注")
        self.assertFalse(body.slots)
        self.assertTrue(body.tag_ranges(f"body_target_{parent.id}"))
        self.assertIn("正文标题", body.get("1.0", "end-1c"))

        self.root.update()
        x, y, _, _ = body.bbox(body.display(parent.start))
        with patch.object(PaperMenu, "tk_popup", autospec=True) as popup:
            body.event_generate("<Button-3>", x=x + 1, y=y + 3)
        menu = popup.call_args.args[0]
        menu.invoke("显示一级批注")
        self.assertTrue(body.tag_ranges(f"review_{parent.id}"))
        self.assertTrue(body.tag_ranges(f"target_{child.id}"))
        self.assertFalse(body.tag_ranges(f"review_{child.id}"))
        self.assertFalse(body.tag_ranges(f"target_{grandchild.id}"))
        self.assertEqual(doc.serialize(), before)
        self.assertFalse(app.undo)

    def test_font_picker_and_mixed_script_roundtrip(self):
        app, body = self.editor, self.body
        text = "汉字繁體 𠀀 Café e\u0301 ñ Ελληνικά Кириллица かな 한글 ∑ 😀 尾"
        doc = Document(text)
        review = doc.add(0, 2)
        review.note = "Notes: Café かな"
        review.proposal = "修改 English 😀"
        app.set_document(doc)
        self.assertIn("latin_body", body.tag_names(body.display(text.index("Café"))))
        self.assertNotIn("latin_body", body.tag_names(body.display(text.index("Ε"))))
        self.assertTrue(body.tag_ranges("latin_annotation"))
        self.assertTrue(all(body.source(body.display(i)) == i for i in range(len(text) + 1)))
        body.select_all()
        body.copy()
        self.assertEqual(body.clipboard_get(), text)

        with TemporaryDirectory() as folder:
            prefs = Path(folder, "fonts.json")
            with patch("app.FONT_SETTINGS", prefs):
                app.choose_fonts()
                dialog = next(w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel))
                pane = dialog.winfo_children()[0]
                pickers = [w for w in pane.winfo_children() if isinstance(w, ttk.Combobox)]
                selected = tuple(picker.cget("values")[i] for i, picker in enumerate(pickers))
                for picker, value in zip(pickers, selected):
                    picker.set(value)
                spinboxes = [w for w in pane.winfo_children() if isinstance(w, ttk.Spinbox)]
                for spinbox, value in zip(spinboxes, (20, 12, 8)):
                    spinbox.set(value)
                frame = next(w for w in pane.winfo_children() if any(isinstance(child, tk.Text)
                                                                      for child in w.winfo_children()))
                preview = next(w for w in frame.winfo_children() if isinstance(w, tk.Text))
                self.assertEqual(nametofont(preview.cget("font"), root=self.root).cget("size"), 20)
                self.assertEqual(nametofont(preview.tag_cget("note", "font"), root=self.root).cget("size"), 12)
                self.assertEqual(int(preview.cget("spacing2")), 10)
                self.assertEqual(app.writing_fonts[15][0].cget("size"), 15)
                actions = pane.winfo_children()[-1]
                next(w for w in actions.winfo_children() if w.cget("text") == "保存设置").invoke()
                self.assertEqual(app.selected_fonts, selected)
                self.assertTrue(prefs.exists())
                self.assertEqual(tuple(font.cget("family") for font in app.writing_fonts[15]), selected)
                reopened = Editor(self.root)
                self.assertEqual(reopened.selected_fonts, selected)
                self.assertEqual(reopened.type_layout, {"body_size": 20, "annotation_size": 12, "line_spacing": 8})
                self.assertEqual(reopened.writing_fonts[15][0].cget("size"), 20)
                self.assertEqual(reopened.writing_fonts[11][0].cget("size"), 12)
                self.assertEqual(int(reopened.body.cget("spacing2")), 10)
            path = Path(folder, "文稿.ireview")
            doc.save(path)
            self.assertEqual(Document.load(path).serialize(), doc.serialize())

    def test_body_spacing_matches_across_wraps_and_font_runs(self):
        app, body = self.editor, self.body
        self.root.geometry("700x740")
        self.root.update()
        text = ("纯中文一行会折行。" * 7 + "\n" +
                "English letters wrap across this line. " * 3 + "\n" +
                "中英混排 Mixed writing\n末行")
        doc = Document(text)
        item = doc.add(text.index("中英"), text.index("中英") + 2)
        item.note = "行间批注保持紧凑"
        wrapped = doc.add(6, 42)
        wrapped.note = "横跨折行的下划线"
        app.set_document(doc)
        self.root.update()

        def rows():
            indexes = []
            index = body.index("1.0")
            while body.compare(index, "<", "end-1c"):
                if not any(tag.startswith("preview_row_") for tag in body.tag_names(index)):
                    indexes.append(body.dlineinfo(index)[3])
                next_index = body.index(f"{index} +1 display lines display linestart")
                if body.compare(next_index, "<=", index):
                    break
                index = next_index
            return indexes

        open_rows = rows()
        self.assertGreater(len(open_rows), text.count("\n") + 1)
        app.set_review_visibility("collapsed")
        self.root.update()
        self.assertEqual(rows(), open_rows)
        self.assertEqual(len(set(open_rows)), 1)
        body.insert("1.0", "Latin text ")
        self.root.update()
        self.assertEqual(len(set(rows())), 1)

    def test_toolbar_targets_caret_in_review_text_only(self):
        app, body = self.editor, self.body
        doc = Document("旧文字，另一个标记。")
        parent = doc.add(0, 3)
        parent.note = "父级意见"
        parent.proposal = "改写正文"
        parent.draft = Document(parent.proposal)
        child = parent.draft.add(0, 2)
        child.note = "子级意见"
        child.proposal = "修改"
        other = doc.add(4, 8)
        other.proposal = "另改"
        app.set_document(doc)
        app.activate(other.id)

        def check_caret(index, expected):
            body.mark_set("insert", index)
            self.assertEqual(body.caret_review_id(), expected)
            state = "normal" if expected else "disabled"
            self.assertEqual(app.caret_apply.cget("state"), state)
            self.assertEqual(app.caret_delete.cget("state"), state)

        check_caret(body.display(0), None)
        self.root.update()
        child_anchor = body.tag_ranges(f"target_{child.id}")[0]
        body.see(child_anchor)
        self.root.update()
        x, y, _, _ = body.bbox(child_anchor)
        body.event_generate("<Button-1>", x=x + 1, y=y + 3)
        body.event_generate("<ButtonRelease-1>", x=x + 1, y=y + 3)
        self.assertEqual(app.caret_apply.cget("state"), "disabled")
        check_caret(child_anchor, None)
        parent_note = body.tag_ranges(f"review_{parent.id}")[0]
        body.see(parent_note)
        self.root.update()
        x, y, _, _ = body.bbox(parent_note)
        body.event_generate("<Button-1>", x=x + 1, y=y + 3)
        body.event_generate("<ButtonRelease-1>", x=x + 1, y=y + 3)
        self.assertEqual(app.caret_delete.cget("state"), "normal")
        parent_proposal = next(mark for item, _, _, mark, _ in body.runs if item is parent)
        check_caret(f"{parent_proposal} + 2 chars", parent.id)
        with patch.object(app, "apply_current") as apply:
            app.caret_apply.invoke()
        apply.assert_called_once_with(parent.id)

        app.activate(child.id)
        child_note = body.tag_ranges(f"review_{child.id}")[0]
        check_caret(child_note, child.id)
        app.caret_delete.invoke()
        self.assertIsNone(parent.draft.get(child.id))
        self.assertIs(doc.get(parent.id), parent)
        self.assertIs(doc.get(other.id), other)

    def test_previews_align_and_clip_at_neighbor_and_page_edge(self):
        app, body = self.editor, self.body
        doc = Document("一" * 100)
        app.set_document(doc)
        self.root.update()
        row_end = body.source(body.index("1.0 +1 display lines display linestart"))
        first = doc.add(4, 7)
        first.note = "很长的前一条批注" * 10
        first.proposal = "前一条修改" * 10
        second = doc.add(14, 18)
        second.note = "后一条"
        second.proposal = "后改"
        edge = doc.add(row_end - 2, row_end)
        edge.note = "靠右的长批注" * 20
        edge.proposal = "靠右的长修改" * 20
        app.redraw()
        self.root.update()

        def note_range(item):
            return body.tag_ranges(f"review_{item.id}")[:2]

        a, b = note_range(first)
        c, d = note_range(second)
        e, f = note_range(edge)
        self.assertTrue(body.compare(a, "==", f"{c} linestart + 1 chars"))
        self.assertEqual(body.bbox(a)[0], body.bbox(body.display(first.start))[0])
        self.assertLessEqual(abs(body.bbox(c)[0] - body.bbox(body.display(second.start))[0]), 2)
        self.assertEqual(body.bbox(a)[1], body.bbox(c)[1])
        self.assertTrue(body.get(a, b).endswith("…"))
        self.assertEqual(body.get(c, d), "后一条")
        self.assertTrue(body.get(e, f).endswith("…"))
        end_box = body.bbox(f"{f} -1 chars")
        self.assertLess(end_box[0] + end_box[2], body.winfo_width() - int(body.cget("padx")))
        self.assertEqual(len(body.slots), 1)

    def test_wrapped_anchor_previews_only_continue_when_content_remains(self):
        app, body = self.editor, self.body
        doc = Document("一" * 100 + "\n后续段落")
        app.set_document(doc)
        self.root.update()
        row_end = body.source(body.index("1.0 +1 display lines display linestart"))
        review = doc.add(15, row_end + 8)
        review.note, review.proposal = "短注", "短改"
        app.redraw()
        self.root.update()
        self.assertEqual(len(body.slots), 1)
        self.assertEqual(len(body.tag_ranges("note")), 2)
        self.assertEqual(len(body.tag_ranges("proposal")), 2)
        original = "很长的修改稿" * 25
        review.proposal = original
        app.redraw()
        self.root.update()
        self.assertEqual(len(body.slots), 2)
        self.assertEqual(len(body.tag_ranges("note")), 2)
        self.assertEqual(len(body.tag_ranges("proposal")), 4)
        self.assertEqual(review.proposal, original)
        spans = sorted((start, end) for item, start, end, _, _ in body.runs if item is review)
        self.assertEqual(spans[0][1], spans[1][0])

    def test_sample_ellipsis_hover_shows_full_text_without_reflow(self):
        app, body = self.editor, self.body
        self.assertFalse(self.root.cget("menu"))
        self.assertEqual(list(app.toolbar_menus), ["文件", "编辑", "批注", "视图"])
        for menu in app.toolbar_menus.values():
            self.assertEqual(menu.master.winfo_parent(), str(app.toolbar_menus_frame))
            self.assertTrue(menu.master.cget("command"))
        app.toolbar_menus["文件"].invoke("打开示例")
        self.root.update()
        self.assertIn("同一排工具栏", app.doc.text)
        self.assertIn("四个菜单靠左", app.doc.text)
        self.assertIn("Word 正文往返", app.doc.text)
        self.assertIn("多人版本实例", app.doc.text)
        self.assertIn("保存批注为新版本", app.doc.text)
        self.assertIn("保存按钮固定在底部", app.doc.text)
        self.assertIn("导出 Word（含批注）", app.doc.text)
        pending = next(item for item in app.doc.reviews if app.doc.text[item.start:item.end] == "核对附件")
        self.assertTrue(pending.needs_review)
        self.assertEqual(pending.review_context, "核对附件与汇总表")
        example_matches = find_versions(app.doc, "许宁", "2026-12-04T00:00:00+08:00", "2026-12-05T23:59:59+08:00")
        self.assertEqual([(match.excerpt, match.number) for match in example_matches], [("多人版本实例", 2)])
        self.assertTrue(app.doc.text.startswith("行间批注　示例与使用说明"))
        self.assertEqual(body.source("@0,0"), 0)
        sections = ("一、操作说明", "二、下划线示例", "三、真实文稿示例", "新闻稿", "文学作品", "会议纪要")
        positions = [app.doc.text.index(section) for section in sections]
        self.assertEqual(positions, sorted(positions))
        for start, stop in zip(positions[3:], (*positions[4:], len(app.doc.text))):
            self.assertTrue(any(start <= item.start < item.end <= stop for item in app.doc.reviews))
            self.assertIn("https://", app.doc.text[start:stop])
        self.assertTrue(app.doc.reviews[0].draft.reviews[0].draft.reviews)
        review = next(item for item in app.doc.reviews if app.doc.text[item.start:item.end] == "悬停长文示例")
        markers = {kind: tag for tag, (kind, target) in body.ellipses.items() if target is review}
        self.assertEqual(set(markers), {"note", "proposal"})
        layout = body.get("1.0", "end-1c")
        slots = list(body.slots)
        body.focus_force()

        def current_menu_state(index):
            body.see(index)
            self.root.update()
            x, y, _, _ = body.bbox(index)
            with patch.object(PaperMenu, "tk_popup", autospec=True) as popup:
                body.event_generate("<Button-3>", x=x + 1, y=y + 3)
            menu = popup.call_args.args[0]
            return {menu.entrycget(label, "state") for label in
                    ("打开此处批注", "应用当前批注", "删除当前批注")}

        self.assertEqual(current_menu_state(body.tag_ranges(f"body_target_{review.id}")[0]), {"disabled"})
        self.assertEqual(current_menu_state(body.tag_ranges(markers["note"])[0]), {"normal"})

        for kind, value in (("note", review.note), ("proposal", review.proposal)):
            marker = body.tag_ranges(markers[kind])[0]
            body.see(marker)
            self.root.update()
            x, y, _, _ = body.bbox(marker)
            body.event_generate("<Motion>", x=x + 1, y=y + 3)
            ready = tk.BooleanVar(self.root, False)
            self.root.after(290, lambda: ready.set(True))
            self.root.wait_variable(ready)
            self.assertIsNotNone(body.hover_popup)
            self.assertEqual(body.hover_text.get("1.0", "end-1c"), value)
            self.assertEqual(body.get("1.0", "end-1c"), layout)
            self.assertEqual(body.slots, slots)
            body.event_generate("<Motion>", x=1, y=y + 3)
            self.assertIsNone(body.hover_popup)

        marker = body.tag_ranges(markers["proposal"])[0]
        x, y, _, _ = body.bbox(marker)
        for moment in (1000, 1090):
            body.event_generate("<Button-1>", x=x + 1, y=y + 3, time=moment)
            body.event_generate("<ButtonRelease-1>", x=x + 1, y=y + 3, time=moment + 25)
        dialog = next(w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel))
        boxes = [w for panel in dialog.winfo_children() for w in panel.winfo_children() if isinstance(w, tk.Text)]
        self.assertEqual(boxes[1].get("1.0", "end-1c"), review.proposal)

    def test_toolbar_groups_share_height_and_align_to_edges(self):
        app = self.editor
        menus = [menu.master for menu in app.toolbar_menus.values()]
        actions = app.caret_apply.master.winfo_children()
        for width in (690, 1100):
            self.root.geometry(f"{width}x560")
            self.root.update()
            self.assertEqual(len({control.winfo_height() for control in (*menus, *actions)}), 1)
            self.assertEqual(len({control.winfo_rooty() for control in (*menus, *actions)}), 1)
            self.assertLess(menus[-1].winfo_rootx() + menus[-1].winfo_width(), actions[0].winfo_rootx())
            left = menus[0].winfo_rootx() - self.root.winfo_rootx()
            right = self.root.winfo_rootx() + self.root.winfo_width() - actions[-1].winfo_rootx() - actions[-1].winfo_width()
            self.assertEqual(left, right)
            self.assertTrue(all(control.winfo_width() == control.winfo_reqwidth() for control in (*menus, *actions)))

    def test_popup_palette_hover_and_disabled_state(self):
        app, body = self.editor, self.body
        app.toolbar_menus["文件"].invoke("打开示例")
        self.root.update()
        self.assertIn("米黄色菜单里的浅棕色高亮", app.doc.text)
        self.assertIn("保存项目」生成 .ireview", app.doc.text)

        def labels(menu):
            panel = menu.popup.winfo_children()[0]
            self.assertEqual(panel.cget("bg"), PAPER)
            return {child.winfo_children()[0].cget("text"): child.winfo_children()[0]
                    for child in panel.winfo_children() if child.winfo_children()}

        menu = app.toolbar_menus["视图"]
        menu.master.invoke()
        self.root.update()
        self.assertTrue(menu.popup.winfo_ismapped())
        item = labels(menu)["折叠所有批注"]
        item.event_generate("<Enter>")
        self.assertEqual(item.cget("bg"), HOVER)
        item.event_generate("<ButtonRelease-1>")
        self.assertIsNone(menu.popup)
        self.assertFalse(body.slots)

        body.event_generate("<Button-3>", x=2, y=2)
        self.root.update()
        context = self.root.paper_popup
        disabled = labels(context)["打开此处批注"]
        self.assertEqual(disabled.cget("fg"), DISABLED)
        disabled.event_generate("<Enter>")
        disabled.event_generate("<ButtonRelease-1>")
        self.assertEqual(disabled.cget("bg"), PAPER)
        self.assertIsNotNone(context.popup)
        context.popup.event_generate("<Escape>")
        self.assertIsNone(self.root.paper_popup)

    def test_plain_and_markdown_import_save_project_and_export_body(self):
        app = self.editor
        with TemporaryDirectory() as folder:
            for suffix in ("txt", "md"):
                content = "# 示例\n正文 ABC\n"
                original = Path(folder, f"原稿.{suffix}")
                original.write_text(content, encoding="utf-8", newline="\n")
                app.load_path(original)
                review = app.doc.add(0, 4)
                review.note = "这条批注只写进项目"
                project = Path(folder, f"保存-{suffix}.ireview")
                with patch("app.filedialog.asksaveasfilename", return_value=str(project)) as dialog:
                    self.assertTrue(app.save())
                    self.assertEqual(dialog.call_args.kwargs["defaultextension"], ".ireview")
                saved = Document.load(project)
                self.assertEqual(saved.text, content)
                self.assertEqual(saved.reviews[0].note, review.note)
                exported = Path(folder, f"导出.{suffix}")
                with patch("app.filedialog.asksaveasfilename", return_value=str(exported)):
                    app.export()
                self.assertEqual(exported.read_text(encoding="utf-8"), content)
                self.assertEqual(original.read_text(encoding="utf-8"), content)

    def test_word_import_save_project_and_export_from_file_menu(self):
        app = self.editor
        with TemporaryDirectory() as folder:
            original = Path(folder, "Word 原稿.docx")
            export_docx(original, "原始正文。\n\n下一段。")
            original_bytes = original.read_bytes()
            files = app.toolbar_menus["文件"]
            with patch("app.filedialog.askopenfilename", return_value=str(original)) as dialog:
                files.invoke("打开项目或文本…")
                self.assertIn(("Word 文档", "*.docx"), dialog.call_args.kwargs["filetypes"])
            self.assertEqual(app.doc.text, "原始正文。\n\n下一段。")
            item = app.doc.add(0, 2)
            item.note, item.proposal = "待处理的批注", "未应用的修改"
            project = Path(folder, "项目.ireview")
            with patch("app.filedialog.asksaveasfilename", return_value=str(project)):
                files.invoke("保存项目")
            self.assertEqual(Document.load(project).reviews[0].note, item.note)
            destination = Path(folder, "结果.docx")
            with patch("app.filedialog.asksaveasfilename", return_value=str(destination)) as dialog:
                files.invoke("导出正文为 Word (.docx)…")
                self.assertEqual(dialog.call_args.kwargs["defaultextension"], ".docx")
            self.assertEqual(load_docx(destination).text, app.doc.text)
            self.assertEqual(original.read_bytes(), original_bytes)
            annotated = Path(folder, "批注.docx")
            with patch("app.filedialog.asksaveasfilename", return_value=str(annotated)):
                files.invoke("导出 Word（含批注）…")
            with ZipFile(annotated) as package:
                self.assertIn("word/comments.xml", package.namelist())
            with ZipFile(destination) as package:
                self.assertNotIn("word/comments.xml", package.namelist())

    def test_updated_example_round_trips_word_and_explains_recovery(self):
        app = self.editor
        app.open_sample()
        self.assertIn("打开应用前快照…", app.doc.text)
        self.assertIn("使用所选版本", app.doc.text)
        self.assertIn("练习导入 Word 批注", app.doc.text)
        source = next(item for item in app.doc.reviews if app.doc.text[item.start:item.end] == "多人版本实例")
        with TemporaryDirectory() as folder:
            path = Path(folder, "示例往返.docx")
            with patch("app.filedialog.asksaveasfilename", return_value=str(path)):
                app.toolbar_menus["文件"].invoke("导出 Word（含批注）…")
            with patch("app.filedialog.askopenfilename", return_value=str(path)):
                app.toolbar_menus["文件"].invoke("打开项目或文本…")
        imported = next(item for item in app.doc.reviews if app.doc.text[item.start:item.end] == "多人版本实例")
        self.assertEqual((imported.note, imported.proposal, imported.author), (source.note, source.proposal, source.author))
        self.assertEqual(imported.draft.serialize(), source.draft.serialize())
        self.assertFalse(imported.versions)

    def test_recovery_and_previous_save_backup_keep_versions(self):
        app = self.editor
        original = Document("原稿")
        item = original.add(0, 2)
        item.revise("甲", "保留旧稿", "第一稿", False)
        item.revise("乙", "再拟一版", "第二稿", False)
        path = self.recovery_dir.parent / "稿件.ireview"
        original.save(path)
        saved_before = path.read_bytes()
        app.set_document(original, path)
        self.body.insert("end-1c", "尚未保存")
        self.assertIsNotNone(app.recovery_job)
        app.cancel_recovery_timer()
        app.flush_recovery()
        draft = app.recovery.path
        self.assertEqual(Recovery.load(draft)[0].serialize(), app.doc.serialize())
        self.assertEqual(path.read_bytes(), saved_before)
        self.assertTrue(app.save())
        self.assertEqual(backup_path(path).read_bytes(), saved_before)
        self.assertFalse(draft.exists())
        self.assertTrue(app.save())
        self.assertEqual(backup_path(path).read_bytes(), saved_before)
        with patch("app.filedialog.askopenfilename", return_value=str(backup_path(path))):
            app.open_backup()
        self.assertIsNone(app.path)
        self.assertEqual(app.doc.text, "原稿")

        crashed = Recovery(self.recovery_dir)
        original.text += "来自另一次会话"
        crashed.write(path.name, original.serialize())
        with patch("app.filedialog.askopenfilename", return_value=str(crashed.path)), \
                patch("app.messagebox.askyesnocancel", return_value=False):
            app.open_recovery()
        self.assertIsNone(app.path)
        self.assertEqual(versions_of(app.doc.reviews[0]), versions_of(item))
        self.assertTrue(app.doc.text.endswith("来自另一次会话"))
        app.cancel_recovery_timer()
        app.flush_recovery()
        self.assertNotIn(crashed.path, app.recovery.drafts())
        original.text += "另一窗口后来又修改"
        crashed.write(path.name, original.serialize())
        self.assertIn(crashed.path, app.recovery.drafts())

    def test_local_edit_preserves_other_paragraphs_and_matches_full_projection(self):
        app, body = self.editor, self.body
        paragraph = "甲乙丙丁 Emoji😀 戊己庚辛。" * 10
        doc = Document(paragraph + "\n" + paragraph + "\n" + paragraph)
        for number in range(3):
            start = number * (len(paragraph) + 1) + 9
            review = doc.add(start, start + 35)
            review.note = "注意原文 " * 15
            review.proposal = "中文 revised text " * 14
        app.set_document(doc)
        self.root.update()
        unaffected = {before for offset, before, _ in body.slots if offset > len(paragraph)}
        body.insert("1.0", "新 A😀")
        self.assertTrue(unaffected.issubset(body.mark_names()))
        body.delete(body.display(48), body.display(52))
        body.insert(body.display(len(paragraph) + 5), "附")
        rendered = body.get("1.0", "end-1c")
        underlines = tuple(map(str, body.tag_ranges("review")))
        self.assertTrue(all(body.source(body.display(index)) == index for index in (0, 60, 160, 200, len(doc.text))))
        app.redraw()
        self.assertEqual(body.get("1.0", "end-1c"), rendered)
        self.assertEqual(tuple(map(str, body.tag_ranges("review"))), underlines)

    def test_split_merge_and_undo_keep_unaffected_projection(self):
        app, body = self.editor, self.body
        doc = Document("首段需要拆分。\n第二段。\n第三段。")
        for excerpt in ("需要", "第二", "第三"):
            start = doc.text.index(excerpt)
            review = doc.add(start, start + len(excerpt))
            review.note, review.proposal = "可见意见", "建议文字"
        app.set_document(doc)
        self.root.update()
        last = body.slots[-1][1]
        body.insert(body.display(2), "\n")
        self.assertIn(last, body.mark_names())
        self.assertEqual(app.doc.text, "首段\n需要拆分。\n第二段。\n第三段。")
        split = body.get("1.0", "end-1c")
        app.undo_edit()
        self.assertIn(last, body.mark_names())
        self.assertEqual(app.doc.text, "首段需要拆分。\n第二段。\n第三段。")
        app.redo_edit()
        self.assertIn(last, body.mark_names())
        self.assertEqual(body.get("1.0", "end-1c"), split)
        newline = app.doc.text.index("\n")
        body.delete(body.display(newline), body.display(newline + 1))
        self.assertIn(last, body.mark_names())
        rendered = body.get("1.0", "end-1c")
        app.redraw()
        self.assertEqual(body.get("1.0", "end-1c"), rendered)

    def test_reanchor_keeps_original_context_until_user_confirms(self):
        app, body = self.editor, self.body
        doc = Document("甲乙丙丁戊己庚辛。")
        applied = doc.add(0, 4)
        applied.proposal = "新句"
        other = doc.add(2, 6)
        other.note = "旧意见"
        other.proposal = "原建议"
        app.set_document(doc)
        app.apply_current(applied.id)
        self.assertEqual(other.review_context, "丙丁戊己")
        self.assertEqual(Document.deserialize(doc.serialize()).get(other.id).review_context, "丙丁戊己")
        app.activate(other.id, focus_note=True)
        window = next(w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel))
        sheet = next(w for w in window.winfo_children() if any(isinstance(child, tk.Text) for child in w.winfo_children()))
        panes = next(w for w in sheet.winfo_children() if len(w.winfo_children()) == 2
                     and all(any(isinstance(grandchild, tk.Text) for grandchild in child.winfo_children())
                             for child in w.winfo_children()))
        values = [box.get("1.0", "end-1c") for child in panes.winfo_children() for box in child.winfo_children()
                  if isinstance(box, tk.Text)]
        self.assertEqual(values, ["丙丁戊己", "戊己"])
        actions = window.winfo_children()[-1]
        reanchor = next(w for w in actions.winfo_children() if w.cget("text") == "保存并重新选区…")
        version = next(w for w in actions.winfo_children() if w.cget("text") == "保存批注为新版本")
        self.assertIsInstance(reanchor, tk.Button)
        for option in ("bg", "fg", "relief", "activebackground"):
            self.assertEqual(reanchor.cget(option), version.cget(option))
        editor_note = next(w for w in sheet.winfo_children() if isinstance(w, tk.Text))
        editor_note.insert("end-1c", "补记")
        reanchor.invoke()
        self.assertEqual(app.reanchor_target, other.id)
        self.assertEqual(other.note, "旧意见补记")
        body.tag_add("sel", body.display(2), body.display(5, "left"))
        body.focus_force()
        body.event_generate("<Return>")
        self.assertEqual(doc.text[other.start:other.end], "戊己庚")
        self.assertTrue(other.needs_review)
        self.assertEqual(other.review_context, "丙丁戊己")
        self.assertEqual(other.proposal, "原建议")
        self.save_dialog("", "", confirm=True)
        self.assertFalse(other.needs_review)
        self.assertIsNone(other.review_context)

    def test_edit_dialog_can_save_current_or_keep_an_explicit_version(self):
        app, body = self.editor, self.body
        doc = Document("同一处原文。")
        app.set_document(doc)
        body.tag_add("sel", "1.0", "1.3")
        app.add_review()
        dialog = next(w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel))
        checkpoint = next(w for w in dialog.winfo_children()[-1].winfo_children()
                          if w.cget("text") == "保存批注为新版本")
        self.assertEqual(checkpoint.cget("state"), "disabled")
        self.save_dialog("批注", "初稿")
        item = doc.reviews[0]

        app.activate(item.id, focus_note=True)
        self.save_dialog("", "润色后的")
        self.assertEqual([(version.author, version.proposal) for version in versions_of(item)],
                         [(app.reviewer, "润色后的初稿")])

        app.activate(item.id, focus_note=True)
        self.save_dialog("", "下一版：", new_version=True)
        self.assertEqual([version.proposal for version in versions_of(item)], ["润色后的初稿", "下一版：润色后的初稿"])
        self.assertEqual(len(doc.reviews), 1)

        app.activate(item.id, focus_note=True)
        self.save_dialog("", "", new_version=True)
        self.assertEqual(len(versions_of(item)), 3)
        self.assertEqual(Document.deserialize(doc.serialize()).get(item.id).versions, item.versions)

    def test_example_agent_suggestions_preserve_existing_versions_until_reviewed(self):
        app = self.editor
        app.open_sample()
        self.assertIn("与本地 Agent 交换建议", app.doc.text)
        before = app.doc.serialize()
        source = next(item for item in app.doc.reviews if app.doc.text[item.start:item.end] == "多人版本实例")
        with TemporaryDirectory() as folder:
            snapshot_path = Path(folder, "审阅快照.json")
            with patch("app.filedialog.asksaveasfilename", return_value=str(snapshot_path)):
                app.reviews_menu.invoke("导出 Agent 审阅快照…")
            snapshot = json.loads(snapshot_path.read_text(encoding="utf-8"))
            self.assertEqual(snapshot["format"], AGENT_FORMAT)
            self.assertEqual(snapshot["text"], app.doc.text)
            current = next(row for row in snapshot["reviews"] if row["id"] == source.id)
            note_path = Path(folder, "建议.json")
            note_path.write_text(json.dumps({
                "format": AGENT_FORMAT, "base": snapshot["base"], "author": "本地校对",
                "suggestions": [
                    {"review_id": current["id"], "start": current["start"], "end": current["end"],
                     "original": current["original"], "note": "可以用动词开头。", "proposal": "先查看修改说明。"},
                    {"parent": current["id"], "start": 0, "end": 2,
                     "original": current["proposal"][:2], "note": "确认语气。"}
                ],
            }, ensure_ascii=False), encoding="utf-8")
            with patch("app.filedialog.askopenfilename", return_value=str(note_path)):
                app.reviews_menu.invoke("导入 Agent 建议…")
            item = app.doc.get(source.id)
            self.assertEqual(app.doc.text, before["text"])
            self.assertEqual((item.author, item.proposal), (source.author, source.proposal))
            self.assertEqual(versions_of(item)[-1].author, "Agent · 本地校对")
            child = next(child for child in item.draft.reviews if (child.start, child.end) == (0, 2))
            self.assertEqual(child.note, "确认语气。")
            self.assertEqual(child.author, "Agent · 本地校对")
            with patch("app.filedialog.askopenfilename", return_value=str(note_path)), \
                    patch("app.messagebox.showerror") as error:
                app.reviews_menu.invoke("导入 Agent 建议…")
            error.assert_called_once()
            self.assertEqual(len(versions_of(item)), 4)
            app.undo_edit()
            self.assertEqual(app.doc.serialize(), before)

    def test_example_mcp_inbox_import_requires_manual_application_and_persists_receipt(self):
        app = self.editor
        app.open_sample()
        self.assertIn("试用本地 MCP", app.doc.text)
        with TemporaryDirectory() as folder:
            root = Path(folder)
            project = root / "示例练习.ireview"
            app.doc.save(project)
            app.set_document(Document.load(project), project)
            original = project.read_bytes()
            text = app.doc.text
            quote = "一、操作说明"
            start = text.index(quote)
            result = queue_suggestions(root / "Inbox", project, inspect_project(app.doc)["base"], "Codex",
                                       [{"original": quote, "start": start, "end": start + len(quote),
                                         "note": "标题可以再短一点。", "proposal": "一、使用指南"}])
            with patch("app.INBOX_DIR", root / "Inbox"):
                app.reviews_menu.invoke("MCP 待审建议…")
            dialog = next(w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel))
            frame = dialog.winfo_children()[0]
            table = next(w for container in frame.winfo_children() for w in container.winfo_children()
                         if isinstance(w, ttk.Treeview))
            self.assertEqual(table.selection(), (result["batch_id"],))
            accept = next(w for container in frame.winfo_children() for w in container.winfo_children()
                          if isinstance(w, tk.Button) and w.cget("text") == "导入选中批次")
            accept.invoke()
            self.assertEqual(app.doc.text, text)
            self.assertEqual(project.read_bytes(), original)
            item = next(item for item in app.doc.reviews if item.author == "Agent · Codex")
            self.assertEqual(item.proposal, "一、使用指南")
            self.assertTrue(app.save())
            reloaded = Document.load(project)
            self.assertEqual(reloaded.mcp_imports, {result["batch_id"]})
            self.assertEqual(pending_batches(root / "Inbox", project, reloaded.mcp_imports), [])
            app.apply_current(item.id)
            self.assertEqual(app.doc.text[start:start + len(item.proposal)], item.proposal)

    def test_example_versions_preview_and_save_in_edit_dialog(self):
        app = self.editor
        app.open_sample()
        self.assertIn("当前署名旁的下拉框", app.doc.text)
        item = next(review for review in app.doc.reviews
                    if app.doc.text[review.start:review.end] == "多人版本实例")
        original = versions_of(item)
        second = original[1]

        def open_dialog():
            app.activate(item.id, focus_note=True)
            self.root.update()
            window = next(w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel))
            sheet = window.winfo_children()[1]
            ribbon = sheet.winfo_children()[0]
            row = ribbon.winfo_children()[1]
            picker = next(w for w in row.winfo_children() if isinstance(w, tk.Button))
            boxes = [w for w in sheet.winfo_children() if isinstance(w, tk.Text)]
            return window, picker, boxes

        def select(picker, index):
            picker.invoke()
            self.root.update()
            dialog = picker.winfo_toplevel()
            popup = dialog.paper_popup
            rows = popup.popup.winfo_children()[0].winfo_children()
            self.assertEqual(rows[index].cget("bg"), HOVER if popup.entrycget(index, "label") in picker.cget("text") else PAPER)
            label = rows[index].winfo_children()[0]
            label.event_generate("<Enter>")
            self.assertEqual(label.cget("bg"), HOVER)
            label.event_generate("<ButtonRelease-1>")
            self.root.update()
            self.assertIs(dialog.grab_current(), dialog)

        window, picker, boxes = open_dialog()
        self.assertIn("第 3 版", picker.cget("text"))
        menu = next(w for w in picker.winfo_children() if isinstance(w, PaperMenu))
        self.assertEqual(menu.index("end"), 2)
        self.assertIn(second.author, menu.entrycget(1, "label"))
        self.assertIn(timestamp_label(second.timestamp), menu.entrycget(1, "label"))
        select(picker, 1)
        self.assertEqual([box.get("1.0", "end-1c") for box in boxes], [second.note, second.proposal])
        self.assertEqual(item.author, original[2].author)
        boxes[0].insert("end", "临时文字")
        with patch("app.messagebox.askokcancel", return_value=False) as confirm:
            select(picker, 0)
        confirm.assert_called_once()
        self.assertIn("第 2 版", picker.cget("text"))
        self.assertTrue(boxes[0].get("1.0", "end-1c").endswith("临时文字"))
        next(w for w in window.winfo_children()[-1].winfo_children() if w.cget("text") == "取消").invoke()
        self.assertEqual(versions_of(item), original)
        self.assertEqual(item.proposal, original[2].proposal)

        window, picker, _ = open_dialog()
        select(picker, 1)
        actions = window.winfo_children()[1].winfo_children()[0].winfo_children()[2]
        next(w for w in actions.winfo_children() if w.cget("text") == "使用所选版本").invoke()
        self.assertEqual((item.author, item.timestamp, item.proposal), (second.author, second.timestamp, second.proposal))
        self.assertIs(item.draft, second.draft)
        self.assertEqual(versions_of(item), original)

        window, picker, _ = open_dialog()
        self.assertIn("第 2 版", picker.cget("text"))
        actions = window.winfo_children()[1].winfo_children()[0].winfo_children()[2]
        next(w for w in actions.winfo_children() if w.cget("text") == "使用最新版本").invoke()
        self.assertEqual(item.proposal, original[2].proposal)

        app.switch_review_version(item.id, 2)
        _, picker, _ = open_dialog()
        select(picker, 2)
        self.save_dialog("补充意见。", "")
        self.assertEqual(versions_of(item)[:3], original)
        self.assertEqual((item.author, item.note), (app.reviewer, "补充意见。" + original[2].note))
        self.assertEqual(item.draft, original[2].draft)
        self.assertIsNot(item.draft, original[2].draft)

    def test_global_version_choices_from_context_menu(self):
        app, body = self.editor, self.body
        app.open_sample()
        doc = app.doc
        item = next(review for review in doc.reviews if doc.text[review.start:review.end] == "多人版本实例")
        self.assertIn("全局自动使用最新版本", doc.text)
        app.switch_review_version(item.id, 2)
        app.set_review_visibility("collapsed")
        hidden = set(app.hidden_roots)

        def context():
            with patch.object(PaperMenu, "tk_popup", autospec=True) as popup:
                body.event_generate("<Button-3>", x=10, y=10)
            return popup.call_args.args[0]

        menu = context()
        self.assertEqual(menu.entrycget("沿用显示版本", "state"), "disabled")
        self.assertEqual(menu.entrycget("使用最新版本", "state"), "disabled")
        menu.invoke("全局使用最新版本")
        self.assertEqual(item.author, "林舟")
        self.assertEqual(set(app.hidden_roots), hidden)
        self.assertFalse(app.auto_latest.get())
        app.undo_edit()
        self.assertEqual(app.doc.get(item.id).author, "许宁")

        menu = context()
        menu.invoke("全局自动使用最新版本")
        self.assertTrue(app.auto_latest.get())
        self.assertEqual(self.version_settings.read_text(encoding="utf-8").strip(), "true")
        self.assertEqual(app.doc.get(item.id).author, "林舟")
        app.switch_review_version(item.id, 2)
        self.assertEqual(app.doc.get(item.id).author, "林舟")
        incoming = Document.deserialize(doc.serialize())
        incoming.get(item.id).select_version(2)
        app.set_document(incoming)
        self.assertEqual(incoming.get(item.id).author, "林舟")
        context().invoke("全局自动使用最新版本")
        self.assertFalse(app.auto_latest.get())
        self.assertEqual(self.version_settings.read_text(encoding="utf-8").strip(), "false")
        app.switch_review_version(item.id, 2)
        self.assertEqual(app.doc.get(item.id).author, "许宁")

    def test_edit_dialog_keeps_its_footer_visible_at_minimum_size(self):
        app = self.editor
        app.open_sample()
        long_review = next(item for item in app.doc.reviews if app.doc.text[item.start:item.end] == "悬停长文示例")
        pending = next(item for item in app.doc.reviews if item.needs_review)
        for item, preferred_height in ((long_review, 610), (pending, 715)):
            app.activate(item.id, focus_note=True)
            self.root.update()
            window = next(w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel))
            actions = window.winfo_children()[-1]
            self.assertGreaterEqual(window.winfo_height(), min(preferred_height, window.winfo_screenheight() - 90))
            for width, height in ((window.winfo_width(), window.winfo_height()), window.minsize()):
                window.geometry(f"{width}x{height}")
                self.root.update()
                for control in actions.winfo_children():
                    self.assertTrue(control.winfo_ismapped())
                    self.assertEqual(control.winfo_height(), control.winfo_reqheight())
                    bottom = control.winfo_rooty() - window.winfo_rooty() + control.winfo_height()
                    self.assertLessEqual(bottom, window.winfo_height())
            window.destroy()

    def test_nested_reanchor_accepts_only_its_own_parent_proposal(self):
        app, body = self.editor, self.body
        doc = Document("整段正文。")
        parent = doc.add(0, 4)
        parent.proposal = "甲乙丙丁"
        parent.draft = Document(parent.proposal)
        child = parent.draft.add(0, 1)
        child.note = "复核原稿"
        child.mark_for_review("原范围")
        app.set_document(doc)
        app.begin_reanchor(child.id)
        body.tag_add("sel", body.display(0), body.display(2, "left"))
        app.confirm_reanchor()
        self.assertEqual(app.reanchor_target, child.id)
        self.assertEqual((child.start, child.end), (0, 1))
        body.tag_remove("sel", "1.0", "end")
        mark = next(mark for item, _, _, mark, _ in body.runs if item is parent)
        body.tag_add("sel", f"{mark} +2 chars", f"{mark} +4 chars")
        app.confirm_reanchor()
        self.assertEqual((child.start, child.end), (2, 4))
        self.assertEqual(parent.draft.text[child.start:child.end], "丙丁")
        self.assertTrue(child.needs_review)

    def test_two_local_users_edit_one_node_and_find_versions(self):
        app, body = self.editor, self.body
        doc = Document("这条下划线。")
        app.set_document(doc)
        with TemporaryDirectory() as folder:
            profile = Path(folder, "用户设置.json")
            with patch("app.AUTHOR_SETTINGS", profile), patch("app.simpledialog.askstring", return_value="甲作者"):
                app.reviews_menu.invoke("设置用户名…")
            body.tag_add("sel", body.display(0), body.display(2))
            app.add_review()
            self.save_dialog("第一版批注", "甲的改法")
            item = doc.reviews[0]
            self.assertEqual(item.author, "甲作者")
            self.assertTrue(item.timestamp)
            with patch("app.AUTHOR_SETTINGS", profile), patch("app.simpledialog.askstring", return_value="乙作者"):
                app.reviews_menu.invoke("设置用户名…")
            self.assertIn("乙作者", profile.read_text(encoding="utf-8"))
            app.activate(item.id, focus_note=True)
            dialog = next(w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel))
            for panel in dialog.winfo_children():
                for box in panel.winfo_children():
                    if isinstance(box, tk.Text):
                        box.delete("1.0", "end")
            self.save_dialog("第二版批注", "乙的改法")
            self.assertEqual([(version.author, version.proposal) for version in versions_of(item)],
                             [("甲作者", "甲的改法"), ("乙作者", "乙的改法")])
            self.assertEqual(len(doc.reviews), 1)
            app.reviews_menu.invoke("查找批注与版本…")
            finder = next(w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel))
            content = finder.winfo_children()[0]
            filters = content.winfo_children()[0]
            first = next(w for w in filters.winfo_children() if isinstance(w, ttk.Entry))
            first.insert(0, "甲作者")
            next(w for w in filters.winfo_children() if isinstance(w, ttk.Button) and w.cget("text") == "查找").invoke()
            result = next(w for w in content.winfo_children() if isinstance(w, ttk.Treeview))
            self.assertEqual(len(result.get_children()), 1)
            self.assertEqual(result.item("0", "values")[0], "甲作者")
            commands = next(w for w in content.winfo_children() if isinstance(w, ttk.Frame)
                            and any(isinstance(child, ttk.Button) and child.cget("text") == "基于此版编辑"
                                    for child in w.winfo_children()))
            next(w for w in commands.winfo_children() if isinstance(w, ttk.Button)
                 and w.cget("text") == "基于此版编辑").invoke()
            dialog = next(w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel))
            boxes = [box for panel in dialog.winfo_children() for box in panel.winfo_children() if isinstance(box, tk.Text)]
            self.assertEqual(boxes[1].get("1.0", "end-1c"), "甲的改法")
            self.save_dialog("", "")
            self.assertEqual([(version.author, version.proposal) for version in versions_of(item)],
                             [("甲作者", "甲的改法"), ("乙作者", "乙的改法"), ("乙作者", "甲的改法")])

    def test_example_switch_apply_save_and_undo(self):
        app = self.editor
        app.toolbar_menus["文件"].invoke("打开示例")
        doc = app.doc
        item = next(review for review in doc.reviews if doc.text[review.start:review.end] == "多人版本实例")
        original = doc.serialize()
        chosen = versions_of(item)[1]
        selected_child = chosen.draft.reviews[0].id
        discarded_child = item.draft.reviews[0].id
        historical = find_versions(doc, "示例校对员")[0]
        self.assertFalse(historical.active)
        self.assertIn("第 2 版", historical.branch)
        open_history(app, item.id)
        finder = next(w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel))
        content = finder.winfo_children()[0]
        table = next(w for w in content.winfo_children() if isinstance(w, ttk.Treeview))
        target = next(row for row in table.get_children() if table.item(row, "values")[0] == "许宁")
        table.selection_set(target)
        self.root.update()
        switch = next(button for panel in content.winfo_children() for button in panel.winfo_children()
                      if isinstance(button, ttk.Button) and button.cget("text") == "切换到此版本")
        switch.invoke()
        self.assertFalse(finder.winfo_exists())
        self.assertEqual((item.author, item.timestamp, item.proposal), (chosen.author, chosen.timestamp, chosen.proposal))
        self.assertEqual(len(versions_of(item)), 3)
        self.assertIsNotNone(app.locate(selected_child))
        self.assertIsNone(app.locate(discarded_child))
        with TemporaryDirectory() as folder:
            path = Path(folder, "交换稿.ireview")
            doc.save(path)
            reopened = Document.load(path)
            self.assertEqual(reopened.serialize(), doc.serialize())
            self.assertTrue(find_versions(reopened, "许宁")[0].current)
            with patch("app.messagebox.askokcancel", return_value=True):
                app.apply_current(item.id)
            self.assertTrue(doc.text.startswith(chosen.proposal, item.start))
            self.assertIsNotNone(doc.get(selected_child))
            checkpoint = Document.load(next(app.recovery.checkpoints.glob("*.ireview")))
            self.assertEqual(len(versions_of(checkpoint.get(item.id))), 3)
            self.assertEqual(checkpoint.get(item.id).draft.reviews[0].id, selected_child)
            doc.save(path)
            reopened = Document.load(path)
            used = find_versions(reopened, "许宁")[0]
            self.assertEqual((used.number, used.active), (2, False))
            self.assertEqual(used.item.versions, [])
            self.assertFalse(find_versions(reopened, "示例责任编辑"))
        app.undo_edit()
        self.assertEqual(app.doc.get(item.id).draft.reviews[0].id, selected_child)
        app.undo_edit()
        self.assertEqual(app.doc.serialize(), original)

    def test_applying_child_version_prunes_alternatives_from_new_parent_history(self):
        app = self.editor
        doc = Document("正文")
        parent = doc.add(0, 2)
        parent.revise("甲", "父批注", "父稿", False)
        parent.draft = Document(parent.proposal)
        child = parent.draft.add(1, 2)
        child.revise("甲", "采用", "旧稿", False)
        child.revise("乙", "弃用", "新稿", False)
        child.draft = Document(child.proposal)
        child.draft.add(0, 1).revise("丙", "弃用的子批注", "另", False)
        child.select_version(1)
        app.set_document(doc)
        with patch("app.messagebox.askokcancel", return_value=True):
            app.apply_current(child.id)
        restored = Document.deserialize(doc.serialize())
        self.assertEqual(parent.proposal, "父旧稿")
        self.assertEqual(len(parent.versions), 1)
        self.assertEqual(parent.versions[0].draft.get(child.id).versions, [])
        self.assertEqual(find_versions(restored, "乙"), [])
        self.assertEqual(find_versions(restored, "丙"), [])

    def test_apply_example_branch_retains_selected_author_and_version(self):
        app = self.editor
        app.toolbar_menus["文件"].invoke("打开示例")
        item = next(review for review in app.doc.reviews
                    if app.doc.text[review.start:review.end] == "多人版本实例")
        app.switch_review_version(item.id, 2)
        with patch("app.messagebox.askokcancel", return_value=True):
            app.apply_branch(item.id)
        reopened = Document.deserialize(app.doc.serialize())
        self.assertTrue(reopened.text.startswith("先读调整依据，再对照旧稿。", item.start))
        applied = find_versions(reopened, "许宁")[0]
        self.assertEqual((applied.number, applied.item.reason), (2, "applied"))
        self.assertEqual(len(applied.item.draft.archive), 1)
        self.assertFalse(find_versions(reopened, "示例责任编辑"))


if __name__ == "__main__":
    unittest.main()
