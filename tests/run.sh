#!/bin/sh
# Builds and runs the tests. They need no screen, and also run on Linux.
# Set FPC to the compiler, and ARTI_STUDIO to the source of Arti Studio.
set -e
cd "$(dirname "$0")/.."
. scripts/studio.sh
. scripts/packages.sh
HERE=$(pwd -P)
OUT=$HERE/build/tests
# Free Pascal can crash when some of the old units no longer fit.
rm -rf "$OUT"
mkdir -p "$OUT/units"
cd "$STUDIO"
. scripts/fpc.sh
for test in OfficeTests MarkdownTests MarkdownEditTests MarkdownViewTests DrawioTests DrawingTests \
  DiagramViewTests SheetTests SheetViewTests WordTests WordViewTests OdtTests SlideTests \
  SlideViewTests HwpTests HwpViewTests EpubTests EpubViewTests PdfTests PdfViewTests ViewTests \
  BoardTests BoardViewTests ImageTests ImageViewTests HtmlTests HtmlViewTests \
  AiTests AiSkillTests AiJobTests UiTests EditorTests PaletteTests; do
  compile -dVCL_HEADLESS -gl -Cr -Co "-Fu$HERE/src" "-Fu$HERE/editors" -Fusrc/ide \
    "-Fu$CEF4DELPHI/src" "-Fi$CEF4DELPHI/src" \
    "-FU$OUT/units" "-FE$OUT" "$HERE/tests/$test.dpr"
done
"$OUT/OfficeTests" "$HERE/tests/golden.jsonl"
"$OUT/MarkdownTests" "$HERE/tests/golden-markdown.jsonl"
"$OUT/MarkdownEditTests"
"$OUT/DrawioTests" "$HERE/tests/golden-drawio.jsonl"
"$OUT/DrawingTests" "$HERE/tests/golden-drawing.jsonl"
"$OUT/DiagramViewTests"
"$OUT/SheetTests" "$HERE/tests/golden-sheet-format.jsonl" "$HERE/tests/golden-sheet.jsonl" \
  "$HERE/tests/golden-sheet-formula.jsonl"
"$OUT/SheetViewTests"
"$OUT/WordTests" "$HERE/tests/golden-word.jsonl"
"$OUT/WordViewTests" "$HERE/tests"
"$OUT/OdtTests" "$HERE/tests/golden-odt.jsonl" "$HERE/tests/golden-word.jsonl"
"$OUT/SlideTests" "$HERE/tests/golden-slide.jsonl"
"$OUT/SlideViewTests"
"$OUT/HwpTests" "$HERE/tests/golden-hwp.jsonl" "$HERE/tests"
"$OUT/HwpViewTests" "$HERE/tests"
"$OUT/EpubTests" "$HERE/tests/golden-epub.jsonl"
"$OUT/EpubViewTests"
"$OUT/PdfTests" "$HERE/tests/golden-pdf.jsonl" "$HERE/tests"
"$OUT/PdfViewTests"
"$OUT/BoardTests" "$HERE/tests/golden-board.jsonl"
"$OUT/BoardViewTests"
"$OUT/ImageTests" "$HERE/tests/golden-image.jsonl" "$HERE/tests"
"$OUT/ImageViewTests" "$HERE/tests/golden-image-notes.jsonl"
"$OUT/HtmlTests" "$HERE/tests/golden-html.jsonl"
"$OUT/HtmlViewTests"
"$OUT/MarkdownViewTests"
"$OUT/AiTests" "$HERE/tests"
"$OUT/AiSkillTests"
"$OUT/AiJobTests"
"$OUT/ViewTests"
"$OUT/UiTests"
"$OUT/EditorTests"
"$OUT/PaletteTests" "$HERE"
