"""只用临时合成样本验证分卷、字距、图片匹配和 Word 标题编号。"""
import io
from pathlib import Path
import tempfile
import unittest
from zipfile import ZipFile

from PIL import Image, ImageDraw
import pymupdf as pdf
import pikepdf as pk

import enhance
from engine import Piece, Session, W, filehash, numbering, parse, validate_word


class Regression(unittest.TestCase):
    def setUp(self):
        base = tempfile.TemporaryDirectory()
        self.addCleanup(base.cleanup)
        self.root = Path(base.name)

    def split(self, path):
        before = filehash(path)
        with Session(path) as job:
            folder, count, issues = job.split([Piece(2, 3)], self.root)
        self.assertEqual(before, filehash(path))
        self.assertEqual(count, 1, Path(folder, "核对记录.txt").read_text("utf-8-sig"))
        return next(Path(folder).glob("*.pdf"))

    def test_native_destinations_and_labels(self):
        for i, dest in enumerate(("/XYZ 20 685 0", "/FitR 90 140 186 400",
                                  "/XYZ null 145 1.75", "/FitH 600")):
            with self.subTest(dest=dest):
                path = self.root / f"case{i}.pdf"
                with pdf.open() as d:
                    for height in (800, 800, 900):
                        d.new_page(width=520, height=height)
                    if i:
                        d[2].set_cropbox(pdf.Rect(18, 40, 480, 710))
                        d[2].set_rotation(90)
                    d.set_toc([[1, "起点", 2], [2, "终点", 3]])
                    d[1].insert_link(dict(kind=1, page=2, to=pdf.Point(20, 215),
                                          **{"from": pdf.Rect(20, 60, 140, 81)}))
                    d.xref_set_key(d.pdf_catalog(), "PageLabels",
                                   "<</Nums[0<</P <FEFF4E2D6587002D> /S /D /St 10>>]>>")
                    d.xref_set_key(d.pdf_catalog(), "Dests", f"<</target [{d[2].xref} 0 R {dest}]>>")
                    for item in [d[1].get_links()[0], d.get_toc(False)[-1][3]]:
                        d.xref_set_key(item['xref'], "A", "<</S/GoTo/D /target>>")
                    d.save(path)
                with pk.open(self.split(path)) as cut:
                    self.assertEqual(str(cut.Root.PageLabels.Nums[1].P), "中文-")
                    self.assertEqual(cut.Root.PageLabels.Nums[1].St, 11)
                    for arr in (cut.pages[0].Annots[0].Dest, cut.Root.Outlines.First.First.Dest):
                        self.assertEqual(arr[0].objgen, cut.pages[1].objgen)
                        tokens = ["null" if v is None else str(v) for v in list(arr)[1:]]
                        self.assertEqual(tokens, dest.split())

    def test_layers_and_attachment(self):
        path = self.root / "layer.pdf"
        with pdf.open() as d:
            for _ in range(3):
                d.new_page()
            oc = d.add_ocg("Layer", on=False)
            d[1].insert_text((50, 120), "Hidden", oc=oc)
            d[1].add_file_annot((100, 230), b"payload", "sample.txt")
            d.embfile_add("other.txt", b"global")
            d.save(path)
        with pdf.open(self.split(path)) as cut:
            self.assertEqual(cut.embfile_count(), 0)
            self.assertFalse(next(iter(cut.get_ocgs().values()))["on"])
            page = cut[0]
            self.assertEqual(next(page.annots()).get_file(), b"payload")

    def test_reject_bad_input(self):
        for mode in ("broken", "signature", "encrypted"):
            with self.subTest(mode=mode):
                path = self.root / (mode + ".pdf")
                with pdf.open() as d:
                    d.new_page()
                    if mode == "signature":
                        d.xref_set_key(d.pdf_catalog(), "AcroForm", "<</Fields[]/SigFlags 3>>")
                    if mode == "encrypted":
                        d.save(path, encryption=pdf.PDF_ENCRYPT_AES_256, user_pw="test")
                    else:
                        d.save(path)
                if mode == "broken":
                    path.write_bytes(path.read_bytes()[:-18])
                job = Session(path)
                with self.assertRaises(ValueError), job:
                    self.fail("不得打开受限或破损 PDF")
                self.assertFalse(job.tmp.exists())

    def test_unchanged_source_required(self):
        path = self.root / "source.pdf"
        with pdf.open() as d:
            d.new_page()
            d.save(path)
        with Session(path) as job:
            path.write_bytes(path.read_bytes() + b"\n")
            with self.assertRaisesRegex(ValueError, "变动"):
                job.process([Piece(1, 1)], self.root, "pdf")

    def test_macro_guard(self):
        path = self.root / "sample.docx"
        with ZipFile(path, "w") as z:
            z.writestr("word/document.xml", b"<doc/>")
            z.writestr("word/vbaProject.bin", b"placeholder")
        with self.assertRaisesRegex(ValueError, "宏"):
            validate_word(path)

    def test_numbering_after_table(self):
        def xml(body):
            return f'<w:root xmlns:w="{W[1:-1]}">{body}</w:root>'.encode()
        doc = parse(xml('<w:body><w:tbl/><w:p><w:pPr><w:pStyle w:val="H3"/></w:pPr>'
                        '<w:r><w:t>Sample heading</w:t></w:r></w:p></w:body>'))
        parts = {
            "word/styles.xml": xml('<w:style w:styleId="H3"><w:pPr><w:numPr>'
                                   '<w:numId w:val="4"/></w:numPr></w:pPr></w:style>'),
            "word/numbering.xml": xml('<w:abstractNum w:abstractNumId="8"/>'
                                      '<w:num w:numId="4"><w:abstractNumId w:val="8"/></w:num>'),
        }
        with pdf.open() as d:
            d.new_page().insert_text((50, 72), "2.3.3 Sample heading")
            numbering(parts, doc, None, d, Piece(1, 1))
        nums = parse(parts["word/numbering.xml"])
        self.assertEqual([n.get(W+"val") for n in nums.iter(W+"startOverride")], ["2", "3", "3"])

    def test_formula_and_non_formula(self):
        for math in (True, False):
            with self.subTest(math=math):
                source = self.root / f"meta-{math}.pdf"
                out = self.root / f"fixed-{math}.pdf"
                with pdf.open() as d:
                    page = d.new_page()
                    ordinary = page.insert_font(fontname="helv")
                    symbol = page.insert_font(fontname="symb")
                    obj = d.get_new_xref()
                    d.update_object(obj, f"<</Type/XObject/Subtype/Form/BBox[0 0 300 90]"
                                        f"/Resources<</Font<</F1 {ordinary} 0 R/F2 {symbol} 0 R>>>>>>")
                    stream = (b"BT /F2 15 Tf 20 40 Td (ab) Tj ET" if math else
                              b"BT /F1 15 Tf 20 40 Td (MAP LABEL) Tj ET")
                    d.update_stream(obj, stream)
                    res = int(d.xref_get_key(page.xref, "Resources")[1].split()[0])
                    d.xref_set_key(res, "XObject", f"<</Meta27 {obj} 0 R>>")
                    content = d.get_new_xref()
                    d.update_object(content, "<<>>")
                    d.update_stream(content, b"q BT 4 Tc ET /Meta27 Do Q")
                    d.xref_set_key(page.xref, "Contents", f"{content} 0 R")
                    d.set_metadata({"producer": "Microsoft Word TEST CASE"})
                    d.save(source)
                result = enhance.improve(source, out, None, lambda *_: None)
                self.assertEqual(result.objects, int(math))
                with pdf.open(out) as checked:
                    self.assertEqual(checked.xref_stream(obj), (enhance.PREFIX if math else b"") + stream)
                self.assertEqual(enhance.affected(out), {})

    def test_pairing_confirmation_ignores_save_order(self):
        import os
        from unittest.mock import Mock, patch
        from splitter import App

        app = Mock(busy=False, word=False, quality="hd", whole=True, fmt="pdf",
                   pieces=[Piece(1, 1)], target=self.root)
        app.file = self.root / "example.pdf"
        app.paired = self.root / "example.docx"
        app.file.touch()
        app.paired.touch()
        when = 1700000000
        os.utime(app.file, (when, when))
        prompts = []
        for delta in (-3600, 0, 3600):
            os.utime(app.paired, (when + delta, when + delta))
            with patch("splitter.messagebox.askyesno", return_value=False) as ask:
                App.execute(app)
                ask.assert_called_once()
                prompts.append(ask.call_args.args[1])
                self.assertEqual(ask.call_args.kwargs["default"], "no")
        app.worker.send.assert_not_called()
        self.assertEqual(len(set(prompts)), 1)
        self.assertNotIn("修改时间", prompts[0])
        self.assertIn(str(app.file), prompts[0])
        self.assertIn(str(app.paired), prompts[0])
        with patch("splitter.messagebox.askyesno", return_value=True):
            App.execute(app)
        app.worker.send.assert_called_once_with(
            "split", app.pieces, self.root, "pdf", True, "hd", app.paired
        )

    def test_local_digit_change(self):
        def chart(label):
            image = Image.new("RGB", (1000, 400), "white")
            draw = ImageDraw.Draw(image)
            draw.rectangle((60, 45, 940, 315), fill="steelblue")
            draw.text((10, 10), label, fill="black")
            return image
        self.assertTrue(enhance.local_check(chart("9.87"), chart("9.87")))
        self.assertFalse(enhance.local_check(chart("9.87"), chart("3.87")))

    def test_incompatible_reused_image(self):
        buf = io.BytesIO()
        Image.new("RGB", (200, 100), "steelblue").save(buf, "PNG")
        with pdf.open() as d:
            ref = d.new_page().insert_image(pdf.Rect(10, 10, 210, 110), stream=buf.getvalue())
            d.xref_set_key(ref, "ColorSpace", "/DeviceRGB")
            d.new_page().insert_image(pdf.Rect(10, 10, 110, 210), xref=ref, rotate=90)
            target, = enhance.read_pdf(d, lambda *_: None)
            self.assertIsNone(target.vec)
            self.assertIn("变换不同", target.state)


if __name__ == "__main__":
    unittest.main()
