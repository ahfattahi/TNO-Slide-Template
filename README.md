# TNO Beamer slide template

A reusable 16:9 LaTeX slide deck using the TNO Beamer theme.

## Compile

Compile `main.tex` with **LuaLaTeX** or XeLaTeX so the supplied TNO fonts are
used. The included VS Code setup uses LuaLaTeX; it runs directly without Perl.
The theme can also fall back to standard sans-serif fonts with pdfLaTeX.

In VS Code, install the **LaTeX Workshop** extension and open this folder as
your workspace. The included `.vscode/settings.json` automatically saves files
after 1.5 seconds of inactivity and builds with LuaLaTeX twice on save. Open
the PDF preview with **LaTeX Workshop: View LaTeX PDF**; it refreshes after
the build finishes. This avoids `latexmk` and does not require Perl. You can
also build manually with `lualatex main.tex` in the terminal.

## Customize

- In `main.tex`, replace the title, subtitle, presenter, and department details.
- Replace the example content in `slides/01_content_examples.tex`, or use it
  as a reference when creating new slides.
- Use `\section{Section title}` to add a section divider.
- Use `\titleimage{Figs/image.jpg}` for an optional image on the title slide;
  add your own images in a `Figs` folder.
- The theme provides TNO colors, fonts, title and closing slides, content
  boxes, table helpers, and `\placeholder{...}` markers.

Keep the `beamerthemeTNO.sty`, `fonts`, and `logos` files together with the
presentation when moving or uploading the project.

## Editable PowerPoint export

With Python 3.10+ and LuaLaTeX installed, run:

```powershell
python -m pip install -r requirements-pptx.txt
python build_pptx.py main.tex -o main-editable.pptx --template TNO.potx
```

The exporter compiles the source in a temporary directory, then transfers
the rendered positions and artwork to PowerPoint. You can also pass a
compiled Beamer PDF instead of a `.tex` file; this does not require LuaLaTeX.
PowerPoint is not needed to export. Install the supplied FS Me Pro and PP
Object Sans fonts on computers where you'll open the slides.

- **Text** is editable in positioned text boxes, usually one per rendered
  line. Equations are positioned glyphs, not PowerPoint equation objects.
- **TNO logos and chevrons, PDF vector figures, and TikZ artwork** are made
  of native PowerPoint shapes. Ungroup the vector artwork to edit its paths.
- **Raster figures** stay as separately replaceable and croppable pictures.
  The exporter cannot recover the chart data or shapes inside a PNG or JPEG.
- **Beamer overlays** produce one slide per rendered PDF page. Tables in
  this mode are editable text and shapes, not PowerPoint table objects.

The export follows the rendered Beamer layout, but Office can render fonts,
complex clipping, and compositing differently. The optional `TNO.potx` has
four reusable layouts (title, section, content, and closing) with vector logos
and chevrons. To edit those shared graphics, use PowerPoint's Slide Master
view. If you need native PowerPoint tables and lists instead of the rendered
layout, use `--source-layout`; it only supports the source constructs used in
the examples and does not require LuaLaTeX.

Omitting `-o` writes a `.pptx` next to the input with the same stem, replacing
any previous export. This is a one-way export; save PowerPoint edits under a
different name if you plan to export again. Run `python -m unittest -v` to
check the exporter.
