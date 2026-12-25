// Draws the icons of the components for the palette of Arti Studio, and writes them to
// src/Office.MindMapReg.dcr and editors/Office.EditorsReg.dcr. Change the drawings here, never the
// .dcr files, and run it again:
//   node scripts/icons.mjs [--preview <file.png>]
// It needs Playwright with a Chromium.
//
// The colors and pictograms are those of the file icons of Arti Office
// (tools/gen-file-association-icons.mjs in arti-office), so a format looks the same in both.
// A component that only shows a document is a page, and an editor with menus and panels is a
// filled tile. No drawing is a logo or the letter of another company.

import { writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createRequire } from 'node:module'

const { chromium } = createRequire(import.meta.url)('playwright')
const root = join(dirname(fileURLToPath(import.meta.url)), '..')

// The palette draws them with 24 points, which are 48 pixels on a Retina display.
const PIXELS = 48

const INDIGO = '#4338CA'
const WORD = '#4B53D1'
const SHEET = '#139B68'
const SLIDES = '#E2701C'
const PDF = '#D93B3B'
const HWP = '#0A8FC4'
const MARKDOWN = '#3E4B5E'
const HTML = '#8A4BD6'
const MIND_MAP = '#D23F86'
const EPUB = '#9A5B2E'
const DIAGRAM = '#7A9A12'
const BOARD = '#12A39A'
const IMAGE = '#5A9E2C'
const TEXT = '#7B8494'

// Class name: shape, color, pictogram
const FILES = {
  'src/Office.MindMapReg.dcr': {
    TMindMapView: [page, MIND_MAP, nodes],
    TOfficeMarkdownView: [page, MARKDOWN, hash],
    TOfficeDiagramView: [page, DIAGRAM, flow],
    TSheetView: [page, SHEET, cells],
    TWordView: [page, WORD, paragraphs],
    TSlideView: [page, SLIDES, slide],
    TSlideStrip: [strip, SLIDES, wideThumbs],
    THwpView: [page, HWP, syllable],
    TPdfView: [page, PDF, stamp],
    TPdfThumbs: [strip, PDF, tallThumbs],
    TEpubView: [page, EPUB, book],
    TBoardView: [page, BOARD, board],
    TImageView: [page, IMAGE, picture],
    THtmlView: [page, HTML, tag],
  },
  'editors/Office.EditorsReg.dcr': {
    TOfficeWord: [tile, WORD, paragraphs],
    TOfficeSheet: [tile, SHEET, cells],
    TOfficeSlides: [tile, SLIDES, slide],
    TOfficeHwp: [tile, HWP, syllable],
    TOfficePdf: [tile, PDF, stamp],
    TOfficeEpub: [tile, EPUB, book],
    TOfficeMindMap: [tile, MIND_MAP, nodes],
    TOfficeMarkdown: [tile, MARKDOWN, hash],
    TOfficeDiagram: [tile, DIAGRAM, flow],
    TOfficeBoard: [tile, BOARD, board],
    TOfficeHtml: [tile, HTML, tag],
    TOfficeImage: [tile, IMAGE, picture],
    TOfficeText: [tile, TEXT, lines],
    TOfficeDesk: [tile, INDIGO, documents],
    TOfficeTabs: [tile, INDIGO, tabs],
    TOfficeHome: [tile, INDIGO, home],
    TOfficeAssistant: [tile, INDIGO, talk],
  },
}

// ── shapes, on a canvas of 256 units ────────────────────────────────────────

const EDGE = 'stroke="#0F172A" stroke-opacity="0.28" stroke-width="8"'

// A white page whose lower part has the color
function page(color, pictogram) {
  return (
    '<rect x="28" y="8" width="200" height="240" rx="38" fill="#fff"/>' +
    `<path d="M28 86H228V210A38 38 0 0 1 190 248H66A38 38 0 0 1 28 210Z" fill="${color}"/>` +
    `<path d="M70 48H160" stroke="${color}" stroke-opacity="0.6" stroke-width="16"/>` +
    `<rect x="32" y="12" width="192" height="232" rx="34" ${EDGE}/>` +
    pictogram({ x: 72, y: 119, w: 112, h: 96, stroke: 20 }, color)
  )
}

// A filled square
function tile(color, pictogram) {
  return (
    `<rect x="12" y="12" width="232" height="232" rx="54" fill="${color}"/>` +
    pictogram({ x: 60, y: 66, w: 136, h: 124, stroke: 22 }, color)
  )
}

// The narrow white panel with small pictures beside a document
function strip(color, pictogram) {
  return (
    '<rect x="44" y="8" width="168" height="240" rx="34" fill="#fff"/>' +
    `<rect x="48" y="12" width="160" height="232" rx="30" ${EDGE}/>` +
    pictogram({ x: 44, y: 8, w: 168, h: 240, stroke: 14 }, color)
  )
}

// ── pictograms, white on the color of the shape ─────────────────────────────

const at = (b) => [(u) => +(b.x + b.w * u).toFixed(2), (v) => +(b.y + b.h * v).toFixed(2)]

function stroke(d, width, color = '#fff') {
  return `<path d="${d}" stroke="${color}" stroke-width="${width}" stroke-linecap="round" stroke-linejoin="round"/>`
}

function rect(b, x, y, w, h, radius, fill = '#fff') {
  const [X, Y] = at(b)
  return `<rect x="${X(x)}" y="${Y(y)}" width="${b.w * w}" height="${b.h * h}" rx="${radius}" fill="${fill}"/>`
}

function circle(b, x, y, radius, fill = '#fff') {
  const [X, Y] = at(b)
  return `<circle cx="${X(x)}" cy="${Y(y)}" r="${b.w * radius}" fill="${fill}"/>`
}

function paragraphs(b) {
  const [X, Y] = at(b)
  return (
    stroke(`M${X(0.06)} ${Y(0.14)}H${X(0.62)}`, b.stroke * 1.25) +
    stroke(`M${X(0.06)} ${Y(0.5)}H${X(0.94)}M${X(0.06)} ${Y(0.86)}H${X(0.76)}`, b.stroke)
  )
}

function lines(b) {
  const [X, Y] = at(b)
  return stroke(
    `M${X(0.06)} ${Y(0.14)}H${X(0.94)}M${X(0.06)} ${Y(0.5)}H${X(0.94)}M${X(0.06)} ${Y(0.86)}H${X(0.58)}`,
    b.stroke * 0.85,
  )
}

function cells(b) {
  return [0, 0.55]
    .flatMap((x) => [0, 0.55].map((y) => rect(b, x, y, 0.45, 0.45, b.stroke * 0.4)))
    .join('')
}

function slide(b, color) {
  const [X, Y] = at(b)
  return (
    rect(b, 0, 0.06, 1, 0.88, b.stroke * 0.9) +
    stroke(
      `M${X(0.22)} ${Y(0.68)}L${X(0.42)} ${Y(0.44)}L${X(0.58)} ${Y(0.56)}L${X(0.78)} ${Y(0.3)}`,
      b.stroke * 0.75,
      color,
    )
  )
}

function stamp(b) {
  const [X, Y] = at(b)
  return (
    stroke(
      `M${X(0.06)} ${Y(0.12)}H${X(0.94)}M${X(0.06)} ${Y(0.48)}H${X(0.6)}M${X(0.06)} ${Y(0.84)}H${X(0.36)}`,
      b.stroke * 0.95,
    ) + circle(b, 0.8, 0.74, 0.2)
  )
}

// A Hangul syllable, Korean text and nothing more
function syllable(b) {
  const [X, Y] = at(b)
  return stroke(
    `M${X(0.08)} ${Y(0.14)}H${X(0.5)}Q${X(0.5)} ${Y(0.68)} ${X(0.08)} ${Y(0.92)}` +
      `M${X(0.76)} ${Y(0.02)}V${Y(0.98)}M${X(0.76)} ${Y(0.48)}H${X(0.97)}`,
    b.stroke * 0.95,
  )
}

function hash(b) {
  const [X, Y] = at(b)
  return stroke(
    `M${X(0.4)} ${Y(0.02)}L${X(0.3)} ${Y(0.98)}M${X(0.74)} ${Y(0.02)}L${X(0.64)} ${Y(0.98)}` +
      `M${X(0.1)} ${Y(0.32)}H${X(0.95)}M${X(0.05)} ${Y(0.68)}H${X(0.9)}`,
    b.stroke * 0.85,
  )
}

function tag(b) {
  const [X, Y] = at(b)
  return stroke(
    `M${X(0.27)} ${Y(0.18)}L${X(0.02)} ${Y(0.5)}L${X(0.27)} ${Y(0.82)}` +
      `M${X(0.73)} ${Y(0.18)}L${X(0.98)} ${Y(0.5)}L${X(0.73)} ${Y(0.82)}M${X(0.59)} ${Y(0.06)}L${X(0.41)} ${Y(0.94)}`,
    b.stroke * 0.9,
  )
}

function nodes(b) {
  const [X, Y] = at(b)
  return (
    stroke(
      [0.14, 0.86]
        .map((y) => `M${X(0.2)} ${Y(0.5)}C${X(0.5)} ${Y(0.5)} ${X(0.5)} ${Y(y)} ${X(0.82)} ${Y(y)}`)
        .join(''),
      b.stroke * 0.8,
    ) +
    circle(b, 0.18, 0.5, 0.19) +
    circle(b, 0.84, 0.14, 0.15) +
    circle(b, 0.84, 0.86, 0.15)
  )
}

function book(b, color) {
  const [X, Y] = at(b)
  const side = (x) =>
    `<path d="M${X(x(0))} ${Y(0.12)}Q${X(x(0.25))} ${Y(-0.02)} ${X(x(0.46))} ${Y(0.12)}` +
    `V${Y(0.98)}Q${X(x(0.25))} ${Y(0.84)} ${X(x(0))} ${Y(0.96)}Z" fill="#fff"/>` +
    stroke(
      [0.38, 0.62].map((y) => `M${X(x(0.13))} ${Y(y)}L${X(x(0.33))} ${Y(y - 0.02)}`).join(''),
      b.stroke * 0.5,
      color,
    )
  return side((u) => u) + side((u) => 1 - u)
}

function flow(b) {
  const [X, Y] = at(b)
  const radius = b.stroke * 0.4
  return (
    rect(b, 0.27, 0, 0.46, 0.34, radius) +
    rect(b, 0, 0.66, 0.42, 0.34, radius) +
    rect(b, 0.58, 0.66, 0.42, 0.34, radius) +
    stroke(
      `M${X(0.5)} ${Y(0.34)}V${Y(0.5)}M${X(0.21)} ${Y(0.68)}V${Y(0.5)}H${X(0.79)}V${Y(0.68)}`,
      b.stroke * 0.6,
    )
  )
}

function board(b) {
  const [X, Y] = at(b)
  const radius = b.stroke * 0.4
  return (
    rect(b, 0.02, 0, 0.44, 0.46, radius) +
    rect(b, 0.58, 0.08, 0.4, 0.32, radius) +
    stroke(
      `M${X(0.06)} ${Y(0.86)}C${X(0.32)} ${Y(0.54)} ${X(0.62)} ${Y(1.02)} ${X(0.94)} ${Y(0.68)}`,
      b.stroke * 0.85,
    )
  )
}

function picture(b, color) {
  const [X, Y] = at(b)
  return (
    rect(b, 0, 0.04, 1, 0.92, b.stroke * 0.9) +
    `<path d="M${X(0.1)} ${Y(0.82)}L${X(0.4)} ${Y(0.42)}L${X(0.6)} ${Y(0.66)}L${X(0.72)} ${Y(0.54)}L${X(0.9)} ${Y(0.82)}Z" fill="${color}"/>` +
    circle(b, 0.73, 0.28, 0.09, color)
  )
}

function wideThumbs(b, color) {
  return [0.1, 0.39, 0.68]
    .map((y, i) => `<g opacity="${i ? 0.5 : 1}">${rect(b, 0.17, y, 0.66, 0.22, 10, color)}</g>`)
    .join('')
}

function tallThumbs(b, color) {
  const [X, Y] = at(b)
  const text = (y) =>
    stroke(`M${X(0.38)} ${Y(y + 0.12)}H${X(0.62)}M${X(0.38)} ${Y(y + 0.22)}H${X(0.54)}`, b.stroke * 0.9)
  return [0.09, 0.53]
    .map((y, i) => `<g opacity="${i ? 0.5 : 1}">${rect(b, 0.22, y, 0.56, 0.38, 10, color)}${text(y)}</g>`)
    .join('')
}

// Two documents on top of each other: any format
function documents(b, color) {
  const [X, Y] = at(b)
  return (
    `<g opacity="0.6">${rect(b, 0.36, -0.06, 0.6, 0.84, b.stroke * 0.6)}</g>` +
    `<rect x="${X(0.04) - 9}" y="${Y(0.2) - 9}" width="${b.w * 0.6 + 18}" height="${b.h * 0.86 + 18}" rx="${b.stroke}" fill="${color}"/>` +
    rect(b, 0.04, 0.2, 0.6, 0.86, b.stroke * 0.6) +
    stroke(`M${X(0.2)} ${Y(0.48)}H${X(0.48)}M${X(0.2)} ${Y(0.76)}H${X(0.38)}`, b.stroke * 0.65, color)
  )
}

function tabs(b) {
  return (
    rect(b, 0, 0, 0.36, 0.5, b.stroke * 0.5) +
    `<g opacity="0.55">${rect(b, 0.43, 0, 0.25, 0.25, 8)}${rect(b, 0.75, 0, 0.25, 0.25, 8)}</g>` +
    rect(b, 0, 0.34, 1, 0.66, b.stroke * 0.5)
  )
}

function home(b, color) {
  const [X, Y] = at(b)
  return (
    `<path d="M${X(0.5)} ${Y(0)}L${X(0.96)} ${Y(0.44)}H${X(0.84)}V${Y(0.96)}H${X(0.16)}V${Y(0.44)}H${X(0.04)}Z" ` +
    `fill="#fff" stroke="#fff" stroke-width="${b.stroke * 0.6}" stroke-linejoin="round"/>` +
    rect(b, 0.4, 0.58, 0.2, 0.46, b.stroke * 0.2, color)
  )
}

// What somebody says, with three dots
function talk(b, color) {
  const [X, Y] = at(b)
  return (
    rect(b, 0, 0, 1, 0.78, b.stroke) +
    `<path d="M${X(0.18)} ${Y(0.7)}V${Y(1.04)}L${X(0.54)} ${Y(0.7)}Z" fill="#fff" stroke="#fff" stroke-width="8" stroke-linejoin="round"/>` +
    [0.24, 0.5, 0.76].map((x) => circle(b, x, 0.39, 0.075, color)).join('')
  )
}

function svg([shape, color, pictogram]) {
  return `<svg width="100%" height="100%" viewBox="0 0 256 256" fill="none" xmlns="http://www.w3.org/2000/svg">${shape(color, pictogram)}</svg>`
}

// ── the resource file ───────────────────────────────────────────────────────

const RT_RCDATA = 10

// One entry: sizes, type, name in capital letters, attributes, data. All parts begin at a
// multiple of four bytes.
function resource(type, name, data) {
  const id = Buffer.from([0xff, 0xff, type, 0])
  const text = name ? Buffer.from(name.toUpperCase() + '\0', 'utf16le') : Buffer.from([0xff, 0xff, 0, 0])
  const names = Buffer.concat([id, text, Buffer.alloc((4 - (text.length % 4)) % 4)])
  const sizes = Buffer.alloc(8)
  sizes.writeUInt32LE(data.length, 0)
  sizes.writeUInt32LE(8 + names.length + 16, 4)
  const attributes = Buffer.alloc(16)
  if (name) attributes.writeUInt16LE(0x1030, 4)
  return Buffer.concat([sizes, names, attributes, data, Buffer.alloc((4 - (data.length % 4)) % 4)])
}

// ── main ────────────────────────────────────────────────────────────────────

const browser = await chromium.launch()
try {
  const tab = await browser.newPage({ viewport: { width: PIXELS, height: PIXELS } })
  for (const [file, icons] of Object.entries(FILES)) {
    const entries = [resource(0, '', Buffer.alloc(0))]
    for (const [name, icon] of Object.entries(icons)) {
      await tab.setContent(`<body style="margin:0;height:100vh">${svg(icon)}</body>`)
      entries.push(resource(RT_RCDATA, name, await tab.screenshot({ omitBackground: true })))
    }
    writeFileSync(join(root, file), Buffer.concat(entries))
    console.log(file)
  }

  const flag = process.argv.indexOf('--preview')
  if (flag > 0) {
    const row = (size) =>
      Object.values(FILES)
        .map((icons) =>
          Object.entries(icons)
            .map(
              ([name, icon]) =>
                `<div class="i"><div style="width:${size}px;height:${size}px">${svg(icon)}</div>${size > 30 ? name : ''}</div>`,
            )
            .join(''),
        )
        .map((html) => `<div class="r">${html}</div>`)
        .join('')
    const sheet = await browser.newPage({ viewport: { width: 1500, height: 100 }, deviceScaleFactor: 2 })
    await sheet.setContent(
      '<style>body{margin:0;font:10px sans-serif}.r{display:flex;padding:8px}.i{width:84px;text-align:center;overflow-wrap:anywhere}.i div{margin:auto}</style>' +
        ['#f3f3f3;color:#1f1f1f', '#2b2b2b;color:#e8e8e8']
          .map((look) => `<div style="background:${look}">${row(24)}${row(64)}</div>`)
          .join(''),
    )
    await sheet.screenshot({ path: process.argv[flag + 1], fullPage: true })
  }
} finally {
  await browser.close()
}
