import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

import pymupdf
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from build_pptx import HERE, build, build_rendered
from tno_beamer import ExportError


def all_text(slide):
    return "\n".join(shape.text for shape in slide.shapes if shape.has_text_frame)


class PowerPointExportTest(unittest.TestCase):
    @unittest.skipUnless(shutil.which("lualatex"), "LuaLaTeX is required for the rendered export")
    def test_default_cli_transfers_the_full_tno_deck(self):
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "editable.pptx"
            template = output.with_suffix(".potx")
            subprocess.run([sys.executable, str(HERE / "build_pptx.py"), str(HERE / "main.tex"),
                            "-o", str(output), "--template", str(template)], check=True, cwd=directory)
            deck = Presentation(output)
            with pymupdf.open(HERE / "main.pdf") as pdf:
                self.assertEqual(len(deck.slides), len(pdf))
                self.assertEqual(len(deck.slides), 12)
                scale = deck.slide_width.pt / pdf[0].rect.width
                for page, slide in zip(pdf, deck.slides):
                    with self.subTest(page=page.number + 1):
                        groups = [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.GROUP]
                        logo, = [g for g in groups if len(g.shapes) == 3]
                        self.assertTrue(all(s.element.xpath(".//a:cubicBezTo") for s in logo.shapes))
                        self.assertTrue(any(len(g.shapes) == 1 for g in groups))
                        self.assertTrue(all_text(slide).strip())
                        pictures = [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
                        # MuPDF includes PGF gradient shadings in get_image_info().
                        paint = [op for op, _ in page.get_bboxlog()]
                        self.assertEqual(len(pictures), paint.count("fill-image"))
                        self.assertEqual(len(slide.element.xpath(".//p:spPr/a:gradFill")),
                                         paint.count("fill-shade"))
                        paths = [child for s in slide.shapes
                                 for child in (s.shapes if s.shape_type == MSO_SHAPE_TYPE.GROUP else [s])
                                 if child.shape_type in (MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.FREEFORM)
                                 and not child.element.xpath(".//a:gradFill")]
                        drawings = page.get_drawings()
                        self.assertEqual(len(paths), len(drawings))
                        for shape, drawing in zip(paths, drawings):
                            rect = drawing["rect"]
                            for actual, expected in zip((shape.left, shape.top, shape.width, shape.height),
                                                        (rect.x0, rect.y0, rect.width, rect.height)):
                                self.assertAlmostEqual(actual.pt, expected * scale, delta=0.02)
            self.assertIn("Backup slides", all_text(deck.slides[9]))
            self.assertIn("Thank you", all_text(deck.slides[11]))
            definition = next(s for s in deck.slides[3].shapes
                              if s.has_text_frame and s.text.startswith("A situation"))
            self.assertTrue(definition.text_frame.paragraphs[0].runs[0].font.italic)
            self.assertIn("Extra cost (M\u20ac/yr)", all_text(deck.slides[7]))
            self.assertTrue(deck.slides[0].element.xpath(".//a:alpha[@val='18000']"))
            with ZipFile(template) as package:
                layouts = [name for name in package.namelist() if name.startswith("ppt/slideLayouts/slideLayout")]
                self.assertEqual(len(layouts), 4)
                for name in layouts:
                    self.assertIn(b"tno-logo2023-", package.read(name))
                    self.assertIn(b"tnobracket_", package.read(name))
                    self.assertNotIn(b"<p:pic>", package.read(name))

    def test_example_uses_native_text_tables_and_separate_pictures(self):
        deck = build(HERE / "main.tex")
        self.assertEqual(len(deck.slides), 12)
        intro = next(slide for slide in deck.slides if "Why this study?" in all_text(slide))
        self.assertIn("Grid expansion takes 7\u201310 years", all_text(intro))
        self.assertTrue(any(r.text == "where" and r.font.bold for shape in intro.shapes
                            if shape.has_text_frame for p in shape.text_frame.paragraphs for r in p.runs))
        table, = [s.table for slide in deck.slides for s in slide.shapes if s.has_table]
        self.assertEqual((len(table.rows), len(table.columns), table.cell(2, 2).text), (4, 3, "45"))
        figure_slide = next(s for s in deck.slides if "Demand versus grid capacity" in all_text(s))
        plot, = [s for s in figure_slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
        self.assertLess(plot.width, deck.slide_width)
        self.assertEqual(figure_slide.slide_layout.name, "TNO Content")

    def test_refresh_reads_edited_tex_and_writes_usable_template(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            shutil.copyfile(HERE / "main.tex", root / "changed.tex")
            shutil.copytree(HERE / "slides", root / "slides")
            shutil.copytree(HERE / "Figs", root / "Figs")
            path = root / "slides" / "02_results.tex"
            original = path.read_text(encoding="utf-8")
            path.write_text(original.replace("Scenario comparison", "Updated comparison")
                            .replace("& 45", "& 123"), encoding="utf-8")
            template = root / "TNO.potx"
            output = root / "changed.pptx"
            build(root / "changed.tex", template).save(output)
            updated = next(s for s in Presentation(output).slides if "Updated comparison" in all_text(s))
            table, = [s.table for s in updated.shapes if s.has_table]
            self.assertEqual(table.cell(2, 2).text, "123")
            with ZipFile(template) as package:
                self.assertIn(b"presentationml.template.main+xml", package.read("[Content_Types].xml"))
                self.assertNotIn("ppt/slides/slide1.xml", package.namelist())
                title_layout = package.read("ppt/slideLayouts/slideLayout1.xml")
                self.assertIn(b"tno-logo2023-white", title_layout)
                self.assertIn(b"<a:cubicBezTo>", title_layout)
                self.assertNotIn(b"<p:pic>", title_layout)

    def test_powerpoint_edits_survive_save_and_reopen(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "example.pptx"
            build(HERE / "main.tex").save(path)
            deck = Presentation(path)
            slide = next(s for s in deck.slides if "Scenario comparison" in all_text(s))
            title = next(s for s in slide.shapes if s.has_text_frame and s.text == "Scenario comparison")
            title.text = "Edited comparison"
            table, = [s.table for s in slide.shapes if s.has_table]
            table.cell(2, 2).text = "123"
            deck.save(path)

            reopened = Presentation(path)
            slide = next(s for s in reopened.slides if "Edited comparison" in all_text(s))
            table, = [s.table for s in slide.shapes if s.has_table]
            self.assertEqual(table.cell(2, 2).text, "123")

    def test_unsupported_content_is_not_silently_discarded(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "unsupported.tex"
            path.write_text(r"\begin{document}\begin{frame}{Equation}$x^2$\end{frame}\end{document}",
                            encoding="utf-8")
            with self.assertRaisesRegex(ExportError, r"Frame 'Equation'.*Unsupported LaTeX"):
                build(path)

    @unittest.skipUnless(shutil.which("lualatex"), "LuaLaTeX is required for the rendered export")
    def test_rendered_export_preserves_vectors_math_and_title_image_crop(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            shutil.copyfile(HERE / "beamerthemeTNO.sty", root / "beamerthemeTNO.sty")
            for folder in ("fonts", "logos", "Figs"):
                shutil.copytree(HERE / folder, root / folder)
            path = root / "example.tex"
            path.write_text(r"""
\documentclass[aspectratio=169]{beamer}
\usetheme{TNO}
\title{Vector test}
\titleimage{Figs/example-plot.png}
\begin{document}
\tnotitleframe
\begin{frame}{TikZ and equation}
\begin{tikzpicture}
  \draw[blue, very thick, dashed] (0,0) .. controls (1,2) and (2,2) .. (3,0);
  \fill[orange] (2,.5) circle (4mm);
\end{tikzpicture}
\[x^2 + y^2 = z^2\]
\end{frame}
\end{document}
""", encoding="utf-8")
            deck = build_rendered(path)
            title, content = deck.slides
            picture, = [s for s in title.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
            self.assertAlmostEqual(picture.width / deck.slide_width, 0.4, places=3)
            self.assertGreater(picture.crop_left, 0)
            self.assertGreater(picture.crop_right, 0)
            self.assertTrue(any(len(s.shapes) == 3 for s in title.shapes
                                if s.shape_type == MSO_SHAPE_TYPE.GROUP))
            self.assertIn("TikZ and equation", all_text(content))
            dashed, = [s for s in content.shapes if s.element.xpath(".//a:custDash")]
            self.assertTrue(dashed.element.xpath(".//a:cubicBezTo"))
            x = next(s for s in content.shapes if s.has_text_frame and s.text == "x")
            superscripts = [s for s in content.shapes if s.has_text_frame and s.text == "2"]
            self.assertEqual(len(superscripts), 3)
            self.assertLess(superscripts[0].top, x.top)


if __name__ == "__main__":
    unittest.main()
