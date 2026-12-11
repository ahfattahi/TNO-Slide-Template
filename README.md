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

## PowerPoint version

`build_pptx.py` creates an editable `main.pptx` with the same slides, using
native PowerPoint text boxes, shapes and tables in the TNO style. It needs
Python with `python-pptx` and `pymupdf`, plus the TNO fonts installed in
Windows. Run `python build_pptx.py`. The slide content is defined in the
`build()` function, so change it there if you edit the LaTeX slides.
