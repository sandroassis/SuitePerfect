/**
 * Generates all SuitePerfect app icons, OS file-association icons (.icns/.ico),
 * Linux hicolor PNGs, and native menu icons (16x16 + 32x32 @2x) from the flat
 * vector SVG sources in apps/shell/src/renderer/src/assets/.
 *
 * Usage:
 *   node tools/gen-suiteperfect-icons.mjs
 */

import { execFileSync } from 'node:child_process'
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { chromium } from 'playwright'

const root = join(dirname(fileURLToPath(import.meta.url)), '..')
const assetsDir = join(root, 'apps/shell/src/renderer/src/assets')
const buildDir = join(root, 'apps/shell/build')
const hicolorDir = join(buildDir, 'icons')
const menuDir = join(root, 'apps/shell/src/main/assets')

const FILE_TYPES = {
  docx: 'file-docx.svg',
  xlsx: 'file-xlsx.svg',
  pptx: 'file-pptx.svg',
  pdf: 'file-pdf.svg',
  md: 'file-md.svg',
  html: 'file-html.svg',
  txt: 'file-txt.svg',
  json: 'file-json.svg',
  whiteboard: 'file-whiteboard.svg',
}

const MENU_ICONS = {
  'menu-home': 'app-icon.svg',
  'menu-docx': 'file-docx.svg',
  'menu-xlsx': 'file-xlsx.svg',
  'menu-pptx': 'file-pptx.svg',
  'menu-pdf': 'file-pdf.svg',
  'menu-md': 'file-md.svg',
  'menu-html': 'file-html.svg',
  'menu-whiteboard': 'file-whiteboard.svg',
}

const MAC_CONTENT_RATIO = 824 / 1024
const MAC_CANVAS_SIZES = [16, 32, 64, 128, 256, 512, 1024]
const ICONSET_ENTRIES = [
  ['icon_16x16.png', 16],
  ['icon_16x16@2x.png', 32],
  ['icon_32x32.png', 32],
  ['icon_32x32@2x.png', 64],
  ['icon_128x128.png', 128],
  ['icon_128x128@2x.png', 256],
  ['icon_256x256.png', 256],
  ['icon_256x256@2x.png', 512],
  ['icon_512x512.png', 512],
  ['icon_512x512@2x.png', 1024],
]
const WIN_SIZES = [16, 24, 32, 48, 64, 128, 256]
const HICOLOR_SIZES = [16, 32, 48, 64, 128, 256, 512, 1024]

function buildIco(entries) {
  const header = Buffer.alloc(6)
  header.writeUInt16LE(0, 0)
  header.writeUInt16LE(1, 2)
  header.writeUInt16LE(entries.length, 4)
  const dir = Buffer.alloc(16 * entries.length)
  let offset = header.length + dir.length
  entries.forEach(({ size, png }, i) => {
    const o = i * 16
    dir.writeUInt8(size >= 256 ? 0 : size, o)
    dir.writeUInt8(size >= 256 ? 0 : size, o + 1)
    dir.writeUInt8(0, o + 2)
    dir.writeUInt8(0, o + 3)
    dir.writeUInt16LE(1, o + 4)
    dir.writeUInt16LE(32, o + 6)
    dir.writeUInt32LE(png.length, o + 8)
    dir.writeUInt32LE(offset, o + 12)
    offset += png.length
  })
  return Buffer.concat([header, dir, ...entries.map((e) => e.png)])
}

function svgToDataUrl(svgFile) {
  return `data:image/svg+xml;base64,${readFileSync(join(assetsDir, svgFile)).toString('base64')}`
}

async function renderPng(browser, dataUrl, canvasSize, contentSize) {
  const page = await browser.newPage({
    deviceScaleFactor: 1,
    viewport: { width: canvasSize, height: canvasSize },
  })
  await page.setContent(
    `<body style="margin:0;background:transparent"><div style="width:${canvasSize}px;height:${canvasSize}px;display:flex;align-items:center;justify-content:center">` +
      `<img src="${dataUrl}" style="width:${contentSize}px;height:${contentSize}px;display:block">` +
      `</div></body>`,
  )
  try {
    return await page.screenshot({ omitBackground: true })
  } finally {
    await page.close()
  }
}

async function writeIcnsAndIco(browser, tmp, baseName, svgFile) {
  const dataUrl = svgToDataUrl(svgFile)
  const macPngs = new Map()
  for (const size of MAC_CANVAS_SIZES) {
    macPngs.set(
      size,
      await renderPng(browser, dataUrl, size, Math.round(size * MAC_CONTENT_RATIO)),
    )
  }
  const iconset = join(tmp, `${baseName}.iconset`)
  mkdirSync(iconset, { recursive: true })
  for (const [name, size] of ICONSET_ENTRIES) {
    writeFileSync(join(iconset, name), macPngs.get(size))
  }
  execFileSync('iconutil', ['-c', 'icns', iconset, '-o', join(buildDir, `${baseName}.icns`)])

  const winEntries = []
  for (const size of WIN_SIZES) {
    winEntries.push({ size, png: await renderPng(browser, dataUrl, size, size) })
  }
  writeFileSync(join(buildDir, `${baseName}.ico`), buildIco(winEntries))
  return macPngs
}

const browser = await chromium.launch({ channel: 'chrome', headless: true })
const tmp = mkdtempSync(join(tmpdir(), 'suiteperfect-icons-'))

try {
  // 1. Main app icon
  const appDataUrl = svgToDataUrl('app-icon.svg')
  const appMacPngs = await writeIcnsAndIco(browser, tmp, 'icon', 'app-icon.svg')
  writeFileSync(join(buildDir, 'icon-mac.png'), appMacPngs.get(1024))
  const fullAppPng = await renderPng(browser, appDataUrl, 1024, 1024)
  writeFileSync(join(buildDir, 'icon.png'), fullAppPng)
  writeFileSync(join(assetsDir, 'app-icon.png'), fullAppPng)
  mkdirSync(hicolorDir, { recursive: true })
  for (const size of HICOLOR_SIZES) {
    const png = size === 1024 ? fullAppPng : await renderPng(browser, appDataUrl, size, size)
    writeFileSync(join(hicolorDir, `${size}x${size}.png`), png)
  }
  console.log('generated flat main app icon')

  // 2. Per-file-type association icons (.icns + .ico)
  for (const [type, svgFile] of Object.entries(FILE_TYPES)) {
    await writeIcnsAndIco(browser, tmp, type, svgFile)
    console.log(`generated ${type}.icns + ${type}.ico`)
  }

  // 3. Native menu icons (16x16 @1x + 32x32 @2x)
  for (const [menuName, svgFile] of Object.entries(MENU_ICONS)) {
    const dataUrl = svgToDataUrl(svgFile)
    writeFileSync(join(menuDir, `${menuName}.png`), await renderPng(browser, dataUrl, 16, 16))
    writeFileSync(join(menuDir, `${menuName}@2x.png`), await renderPng(browser, dataUrl, 32, 32))
    console.log(`generated ${menuName}.png + @2x.png`)
  }
} finally {
  rmSync(tmp, { recursive: true, force: true })
  await browser.close()
}
