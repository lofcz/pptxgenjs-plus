/**
 * Unit and package-contract tests for slide, package, media, and object backports:
 * - PR #1553 / chenxiaokeng666-prog: table `lang` inheritance, cell/run cloning, hyperlink run `lang`
 * - PR #1541 residual: defensive shallow-copy of caller `opt.border` array
 * - PR #1151: `placeholder` on `addTable()` with caller override precedence
 * - PR #1533 / Steve0x2a: unique `p:cNvPr/@id` for media synced with timing/animation `spTgt`
 * - Diffit-Inc: fixed 7.5×10in portrait `<p:notesSz>`
 * - ExponentGmbH: minimal `<a:noFill/>` table none borders + `round2SameRect` two-handle `adj1`/`adj2`
 * - SCV-Soft: table `valign: 'mid'` normalization
 * - NeomaVerwaltung: `positiveExtent`, `rectRadius` clamping, `barGapWidthPct`/`barGapDepthPct` cap 500
 * - pitch-io: theme XML-escaping, `ea`/`cs` fallback, `name`/`fontSchemeName`/partial `colors`, explicit `extn`
 * - zzzmj: cross-slide/layout content-hash image deduplication
 */
import { test } from 'node:test'
import assert from 'node:assert/strict'
import * as fs from 'node:fs'
import * as os from 'node:os'
import * as path from 'node:path'
import { JSZip } from '@node-projects/jszip'
import pptxgen from '../src/pptxgen'
import type { TableCell, BorderProps, ShapeLineProps, TextBaseProps, IChartOpts, ImageProps, BackgroundProps, ThemeProps } from '../src/core-interfaces'
import { assertPptxPackageContracts } from './pptx-contracts'

const PNG_4x2 = 'image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAADklEQVR4nGP4jwQYkDkANvEX6SAXxcIAAAAASUVORK5CYII='
const PNG_1x1 = 'image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVR42mNkAAIAAAoAAv/lxKUAAAAASUVORK5CYII='
const DUMMY_MP4 = 'video/mp4;base64,AAAAIGZ0eXBpc29tAAACAGlzb21pc28y'
const DUMMY_MP3 = 'audio/mpeg;base64,SUQzBAAAAAAAI1RTU0UAAAAPAAADTGF2ZjU4Ljc2LjEwMAAAAAAAAAAAAAAA'
const DUMMY_WAV = 'audio/wav;base64,UklGRiQAAABXQVZFZm10IBAAAAABAAEARKwAAIhYAQACABAAZGF0YQAAAAA='

async function writeZip (pptx: pptxgen): Promise<JSZip> {
	const buf = await pptx.write({ outputType: 'nodebuffer' }) as Buffer
	return await JSZip.loadAsync(buf)
}

async function readPart (zip: JSZip, partPath: string): Promise<string> {
	const file = zip.file(partPath)
	assert.ok(file, `missing package part: ${partPath}`)
	return await file.async('string')
}

test('shared types compile cleanly with all new optional properties', () => {
	const line: ShapeLineProps = { color: '112233', width: 2, align: 'in' }
	const textObj: TextBaseProps = { highlight: { color: 'FFFF00', transparency: 40 }, bullet: { hangingIndentRatio: 0.75 } }
	const textHex: TextBaseProps = { highlight: '00FF00' }
	const chartOpts: IChartOpts = {
		legendLayout: { x: 0.6, y: 0.1, w: 0.3, h: 0.4 },
		chartPieExplosion: 15,
		catAxisOrientation: 'maxMin',
		valAxisOrientation: 'maxMin',
	}
	const img: ImageProps = { path: 'https://cdn.example.com/img', extn: 'jpg' }
	const bg: BackgroundProps = { path: 'https://cdn.example.com/bg', extn: 'png' }
	const theme: ThemeProps = { name: 'Acme', fontSchemeName: 'Acme Fonts', colors: { accent1: 'FF5A00' } }

	assert.equal(line.align, 'in')
	assert.equal(typeof textObj.highlight, 'object')
	assert.equal(textHex.highlight, '00FF00')
	assert.equal(chartOpts.chartPieExplosion, 15)
	assert.equal(img.extn, 'jpg')
	assert.equal(bg.extn, 'png')
	assert.equal(theme.name, 'Acme')
})

test('PR #1553: table lang propagates to cells and runs without mutating caller objects or overwriting explicit lang', async () => {
	const sharedCellOpts = { bold: true }
	const sharedRunOpts = { italic: true }
	const explicitRunOpts = { lang: 'de-DE' }
	const rows: TableCell[][] = [
		[
			{ text: 'plain-in-obj', options: sharedCellOpts },
			{ text: 'cell-override', options: { lang: 'fr-FR' } },
			{
				text: [
					{ text: 'inherit-run', options: sharedRunOpts },
					{ text: 'explicit-run', options: explicitRunOpts },
					{ text: 'bare-run' },
				],
			},
			{
				text: [{ text: 'linked-run', options: { lang: 'ko-KR' } }],
				options: { lang: 'fr-FR', hyperlink: { url: 'https://example.com' } },
			},
		],
	]

	const pptx = new pptxgen()
	pptx.addSlide().addTable(rows, { x: 0.5, y: 0.5, w: 8, lang: 'ja-JP' })
	pptx.addSlide().addTable(rows, { x: 0.5, y: 0.5, w: 8, lang: 'zh-CN' })

	// Caller objects must remain untouched
	assert.equal('lang' in sharedCellOpts, false, 'caller cell options mutated')
	assert.equal('lang' in sharedRunOpts, false, 'caller run options mutated')
	assert.equal(explicitRunOpts.lang, 'de-DE')

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const s1 = await readPart(zip, 'ppt/slides/slide1.xml')
	const s2 = await readPart(zip, 'ppt/slides/slide2.xml')

	// Slide 1: ja-JP inherited, fr-FR & de-DE & ko-KR preserved
	assert.match(s1, /<a:rPr[^>]*lang="ja-JP"[^>]*>[\s\S]*?<a:t>plain-in-obj<\/a:t>/)
	assert.match(s1, /<a:rPr[^>]*lang="fr-FR"[^>]*>[\s\S]*?<a:t>cell-override<\/a:t>/)
	assert.match(s1, /<a:rPr[^>]*lang="ja-JP"[^>]*>[\s\S]*?<a:t>inherit-run<\/a:t>/)
	assert.match(s1, /<a:rPr[^>]*lang="de-DE"[^>]*>[\s\S]*?<a:t>explicit-run<\/a:t>/)
	assert.match(s1, /<a:rPr[^>]*lang="ja-JP"[^>]*>[\s\S]*?<a:t>bare-run<\/a:t>/)
	assert.match(s1, /<a:rPr[^>]*lang="ko-KR"[^>]*>[\s\S]*?<a:hlinkClick[^>]*\/>[\s\S]*?<a:t>linked-run<\/a:t>/)

	// Slide 2: zh-CN inherited independently (proving no cross-table mutation from slide 1)
	assert.match(s2, /<a:rPr[^>]*lang="zh-CN"[^>]*>[\s\S]*?<a:t>plain-in-obj<\/a:t>/)
	assert.match(s2, /<a:rPr[^>]*lang="zh-CN"[^>]*>[\s\S]*?<a:t>inherit-run<\/a:t>/)
	assert.match(s2, /<a:rPr[^>]*lang="de-DE"[^>]*>[\s\S]*?<a:t>explicit-run<\/a:t>/)
})

test('PR #1541 residual: caller-provided table and cell border arrays are never mutated in place', async () => {
	const tableBorder = [{ type: 'solid', color: 'FF0000', pt: 2 }, null, { type: 'dash', color: '00FF00' }, undefined] as unknown as [BorderProps, BorderProps, BorderProps, BorderProps]
	const cellBorder = [undefined, { type: 'solid', color: '0000FF', pt: 1 }, null, null] as unknown as [BorderProps, BorderProps, BorderProps, BorderProps]
	const tableBorderSnapshot = JSON.stringify(tableBorder)
	const cellBorderSnapshot = JSON.stringify(cellBorder)

	const pptx = new pptxgen()
	pptx.addSlide().addTable(
		[[{ text: 'A', options: { border: cellBorder } }, { text: 'B' }]],
		{ x: 1, y: 1, w: 6, border: tableBorder },
	)

	await writeZip(pptx)
	assert.equal(JSON.stringify(tableBorder), tableBorderSnapshot, 'table border array was mutated')
	assert.equal(JSON.stringify(cellBorder), cellBorderSnapshot, 'cell border array was mutated')
})

test('PR #1151: addTable resolves layout placeholder defaults and lets caller options override them', async () => {
	const pptx = new pptxgen()
	pptx.defineSlideMaster({
		title: 'TBL_MASTER',
		background: { color: 'FFFFFF' },
		objects: [
			{
				placeholder: {
					options: {
						name: 'dataTbl',
						type: 'tbl',
						x: 1,
						y: 1.5,
						w: 8,
						h: 3.5,
						fontFace: 'Georgia',
						fontSize: 11,
					},
				},
			},
		],
	})

	// Slide 1: inherit everything from placeholder
	const s1 = pptx.addSlide({ masterName: 'TBL_MASTER' })
	s1.addTable([['Col1', 'Col2'], ['V1', 'V2']], { placeholder: 'dataTbl' })

	// Slide 2: override x, w, and fontSize while keeping y, h, fontFace from placeholder
	const s2 = pptx.addSlide({ masterName: 'TBL_MASTER' })
	s2.addTable([['Col1', 'Col2'], ['V1', 'V2']], { placeholder: 'dataTbl', x: 0.5, w: 6, fontSize: 16 })

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const xml1 = await readPart(zip, 'ppt/slides/slide1.xml')
	const xml2 = await readPart(zip, 'ppt/slides/slide2.xml')

	// Slide 1: <p:ph type="tbl"/> inside nvGraphicFramePr/nvPr, inherited geometry (1, 1.5, 8, 3.5 in) and gridCol (4 in each)
	assert.match(xml1, /<p:nvGraphicFramePr>[\s\S]*?<p:nvPr[^>]*><p:ph[^>]*type="tbl"[^>]*\/>[\s\S]*?<\/p:nvGraphicFramePr>/)
	assert.match(xml1, /<p:xfrm><a:off x="914400" y="1371600"\/><a:ext cx="7315200" cy="3200400"\/><\/p:xfrm>/)
	assert.match(xml1, /<a:gridCol w="3657600"\/>/)
	assert.ok(xml1.includes('typeface="Georgia"'), 'inherited placeholder fontFace')
	assert.ok(xml1.includes('sz="1100"'), 'inherited placeholder fontSize')

	// Slide 2: caller x=0.5in (457200), w=6in (5486400 -> 2743200 per col), fontSize=16 (1600), inherited y=1.5in (1371600), h=3.5in (3200400), Georgia
	assert.match(xml2, /<p:nvGraphicFramePr>[\s\S]*?<p:nvPr[^>]*><p:ph[^>]*type="tbl"[^>]*\/>[\s\S]*?<\/p:nvGraphicFramePr>/)
	assert.match(xml2, /<p:xfrm><a:off x="457200" y="1371600"\/><a:ext cx="5486400" cy="3200400"\/><\/p:xfrm>/)
	assert.match(xml2, /<a:gridCol w="2743200"\/>/)
	assert.ok(xml2.includes('typeface="Georgia"'), 'inherited placeholder fontFace on override slide')
	assert.ok(xml2.includes('sz="1600"'), 'caller fontSize override must win over placeholder')
})

test('PR #1533 / Steve0x2a: media objects allocate unique p:cNvPr/@id synced with timing playback & animation spTgt', async () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()
	slide.slideNumber = { x: 9, y: 5 }
	slide.addNotes('speaker note before shapes must not shift cNvPr ids')
	slide.addText('Title', { x: 0.5, y: 0.2, w: 4, h: 0.5 })
	slide.addShape(pptx.ShapeType.rect, { x: 5, y: 0.2, w: 2, h: 0.5, fill: { color: '4472C4' } })
	slide.addTable([['A', 'B']], { x: 0.5, y: 1, w: 3 })
	slide.addMedia({ type: 'video', data: DUMMY_MP4, x: 0.5, y: 2, w: 2, h: 1.5, autoplay: true, loop: true, animation: 'fadein', objectName: 'ClipVid' })
	slide.addMedia({ type: 'audio', data: DUMMY_MP3, x: 3, y: 2, w: 1, h: 1, mute: true, objectName: 'ClipAud' })
	slide.addMedia({ type: 'online', link: 'https://www.youtube.com/embed/Dph6ynRVyUc', x: 4.5, y: 2, w: 2, h: 1.5, objectName: 'ClipOnline' })
	slide.addMedia({ type: 'wav', data: DUMMY_WAV, x: 7, y: 2, w: 1, h: 1, objectName: 'ClipWav' })
	slide.addMedia({ type: 'audioCd', audioCd: { start: { track: 1 }, end: { track: 2 } }, x: 8.2, y: 2, w: 1, h: 1, objectName: 'ClipCd' })

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const xml = await readPart(zip, 'ppt/slides/slide1.xml')

	// Every p:cNvPr/@id on the slide must be unique
	const allIds = [...xml.matchAll(/<p:cNvPr\b[^>]*\bid="(\d+)"/g)].map(m => Number(m[1]))
	assert.equal(new Set(allIds).size, allIds.length, `duplicate p:cNvPr/@id found: ${allIds.join(', ')}`)

	// Verify both playback timing and entrance animation target the exact allocated shapeId of ClipVid and ClipAud
	const vidId = /<p:cNvPr\b[^>]*\bid="(\d+)"[^>]*name="ClipVid"/.exec(xml)?.[1]
	const audId = /<p:cNvPr\b[^>]*\bid="(\d+)"[^>]*name="ClipAud"/.exec(xml)?.[1]
	assert.ok(vidId && audId, 'missing ClipVid or ClipAud cNvPr')
	assert.ok(xml.includes('<p:video><p:cMediaNode'), 'missing video playback node')
	assert.ok(xml.includes('<p:audio><p:cMediaNode'), 'missing audio playback node')
	assert.match(xml, new RegExp(`<p:video>[\\s\\S]*?<p:spTgt spid="${vidId}"\\/>[\\s\\S]*?<\\/p:video>`), 'video timing spid must match ClipVid cNvPr id')
	assert.match(xml, new RegExp(`<p:audio>[\\s\\S]*?<p:spTgt spid="${audId}"\\/>[\\s\\S]*?<\\/p:audio>`), 'audio timing spid must match ClipAud cNvPr id')
	assert.ok(xml.includes(`<p:bldP spid="${vidId}"`), 'ClipVid entrance animation bldP must match allocated cNvPr id')
})

test('Diffit-Inc: presentation.xml emits fixed 7.5x10in portrait notesSz regardless of slide layout', async () => {
	for (const layout of ['LAYOUT_16x9', 'LAYOUT_WIDE', 'LAYOUT_4x3']) {
		const pptx = new pptxgen()
		pptx.layout = layout
		pptx.addSlide().addText('hi', { x: 1, y: 1, w: 2, h: 1 })

		const zip = await writeZip(pptx)
		await assertPptxPackageContracts(zip)
		const pres = await readPart(zip, 'ppt/presentation.xml')
		assert.ok(pres.includes('<p:notesSz cx="6858000" cy="9144000"/>'), `${layout}: expected fixed 7.5x10in portrait notesSz`)
	}
})

test('ExponentGmbH: table none borders emit minimal a:noFill and round2SameRect emits adj1 + adj2', async () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()
	slide.addTable([['no border']], { x: 0.5, y: 0.5, w: 3, border: { type: 'none' } })
	slide.addShape(pptx.ShapeType.round2SameRect, { x: 0.5, y: 2, w: 4, h: 2, rectRadius: 0.25, fill: { color: '4472C4' } })
	slide.addShape(pptx.ShapeType.roundRect, { x: 5, y: 2, w: 4, h: 2, rectRadius: 0.25, fill: { color: 'ED7D31' } })

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const xml = await readPart(zip, 'ppt/slides/slide1.xml')

	for (const edge of ['lnL', 'lnR', 'lnT', 'lnB']) {
		assert.ok(xml.includes(`<a:${edge}><a:noFill/></a:${edge}>`), `expected minimal <a:${edge}><a:noFill/></a:${edge}>`)
		assert.doesNotMatch(xml, new RegExp(`<a:${edge} w="0"[^>]*><a:noFill\\/>`), `verbose w="0" none border must not be emitted on ${edge}`)
	}

	assert.match(xml, /prst="round2SameRect"><a:avLst><a:gd name="adj1" fmla="val 12500"\/><a:gd name="adj2" fmla="val 0"\/><\/a:avLst>/)
	assert.match(xml, /prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 12500"\/><\/a:avLst>/)
})

test('SCV-Soft: table valign mid/middle/m/c/center/top/btm/bottom normalize to valid OOXML anchor values', async () => {
	const pptx = new pptxgen()
	pptx.addSlide().addTable(
		[[
			{ text: 'mid', options: { valign: 'mid' as never } },
			{ text: 'MID', options: { valign: 'MID' as never } },
			{ text: 'middle', options: { valign: 'middle' } },
			{ text: 'top', options: { valign: 'top' } },
			{ text: 'btm', options: { valign: 'btm' as never } },
			{ text: 'bottom', options: { valign: 'bottom' } },
		]],
		{ x: 0.5, y: 0.5, w: 8 },
	)

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const xml = await readPart(zip, 'ppt/slides/slide1.xml')

	assert.doesNotMatch(xml, /anchor="mid"/i, 'anchor="mid" is invalid OOXML')
	const anchors = [...xml.matchAll(/<a:tcPr[^>]*\banchor="([^"]+)"/g)].map(m => m[1])
	assert.deepEqual(anchors, ['ctr', 'ctr', 'ctr', 't', 'b', 'b'])
})

test('NeomaVerwaltung: positiveExtent, rectRadius clamp, slideNumber sz clamp, and barGapWidthPct/barGapDepthPct cap 500', async () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()
	slide.slideNumber = { x: 9, y: 5, w: -1, h: Number.NaN, fontSize: -10 }
	slide.addText('neg height', { x: -1, y: -0.5, w: 4, h: -0.2 })
	slide.addShape(pptx.ShapeType.rect, { x: 1, y: 1, w: -2, h: Number.NaN, fill: { color: '00BFD9' } })
	slide.addShape(pptx.ShapeType.line, { x: 4, y: 3, w: -2, h: -1, line: { color: '000000', width: 1 } })
	slide.addShape(pptx.ShapeType.roundRect, { x: 1, y: 2, w: 3, h: 1, rectRadius: -0.4, fill: { color: '00BFD9' } })
	slide.addShape(pptx.ShapeType.roundRect, { x: 1, y: 3, w: 3, h: 1, rectRadius: 9, fill: { color: '00BFD9' } })
	slide.addShape(pptx.ShapeType.round2SameRect, { x: 1, y: 4, w: 3, h: -1, rectRadius: 0.2, fill: { color: '00BFD9' } })
	slide.addImage({ data: PNG_4x2, x: 5, y: 1, w: -3, h: -1, rectRadius: 5 })
	slide.addChart(pptx.ChartType.bar3d, [{ name: 'S', labels: ['A', 'B'], values: [1, 2] }], {
		x: 5, y: 2, w: 4, h: 3, barGapWidthPct: 800, barGapDepthPct: 900,
	})

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const xml = await readPart(zip, 'ppt/slides/slide1.xml')
	const chart = await readPart(zip, 'ppt/charts/chart1.xml')

	// No negative or non-finite cx/cy anywhere on the slide
	assert.doesNotMatch(xml, /NaN|Infinity/, 'slide XML must never contain NaN or Infinity')
	for (const attr of ['cx', 'cy']) {
		for (const m of xml.matchAll(new RegExp(`\\b${attr}="(-?[\\d.]+)"`, 'g'))) {
			const val = Number(m[1])
			assert.ok(Number.isFinite(val) && val >= 0, `${attr}="${val}" violates ST_PositiveCoordinate`)
		}
	}
	// Negative off x/y preserved, and negative-delta line flipped into positive extents
	assert.ok(xml.includes('<a:off x="-914400" y="-457200"/>'), 'negative off x/y should be preserved')
	assert.ok(xml.includes('flipH="1" flipV="1"'), 'negative-delta line must flip before positiveExtent')

	// All rectRadius adj/adj1 values stay in 0..50000
	for (const m of xml.matchAll(/<a:gd name="adj1?" fmla="val (-?[\d.]+)"\/>/g)) {
		const val = Number(m[1])
		assert.ok(val >= 0 && val <= 50000, `rectRadius adj=${val} out of 0..50000 range`)
	}

	// Slide number sz clamped to >= 100
	assert.ok(xml.includes('<a:defRPr sz="100">'), 'negative slideNumber fontSize must clamp to 100')

	// barGapWidthPct / barGapDepthPct capped at 500
	assert.ok(chart.includes('<c:gapWidth val="500"/>'), 'barGapWidthPct > 500 must cap at 500')
	assert.ok(chart.includes('<c:gapDepth val="500"/>'), 'barGapDepthPct > 500 must cap at 500')
})

test('pitch-io: theme XML escaping, ea/cs fallback, custom name/fontSchemeName, and partial named colors', async () => {
	const pptx = new pptxgen()
	pptx.theme = {
		name: 'Brand & <Co>',
		fontSchemeName: 'Brand "Sans"',
		headFontFace: 'A & B Heading',
		bodyFontFace: 'C <D> Body',
		colors: {
			dk1: '#1a1a1a',
			accent1: 'ff5a00',
			hlink: '#0066cc',
		},
	}
	pptx.addSlide().addText('themed', { x: 1, y: 1, w: 3, h: 1 })

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const theme = await readPart(zip, 'ppt/theme/theme1.xml')

	assert.ok(theme.includes('<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Brand &amp; &lt;Co&gt;">'))
	assert.ok(theme.includes('<a:clrScheme name="Brand &amp; &lt;Co&gt;">'))
	assert.ok(theme.includes('<a:fontScheme name="Brand &quot;Sans&quot;">'))
	assert.ok(theme.includes('<a:majorFont><a:latin typeface="A &amp; B Heading"/><a:ea typeface="A &amp; B Heading"/><a:cs typeface="A &amp; B Heading"/>'))
	assert.ok(theme.includes('<a:minorFont><a:latin typeface="C &lt;D&gt; Body"/><a:ea typeface="C &lt;D&gt; Body"/><a:cs typeface="C &lt;D&gt; Body"/>'))
	assert.ok(theme.includes('<a:dk1><a:sysClr val="windowText" lastClr="1A1A1A"/></a:dk1>'))
	assert.ok(theme.includes('<a:accent1><a:srgbClr val="FF5A00"/></a:accent1>'))
	assert.ok(theme.includes('<a:hlink><a:srgbClr val="0066CC"/></a:hlink>'))
	// Untouched slots keep Office defaults
	assert.ok(theme.includes('<a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'))
})

test('pitch-io: explicit extn on ImageProps and BackgroundProps handles extensionless CDN URLs cleanly', () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()
	slide.background = { path: 'https://images.unsplash.com/photo-1618336753974-aae8e04506aa', extn: '.jpg' }
	slide.addImage({ path: 'https://cdn.example.com/signed/asset-999?sig=abc', extn: 'jpg', x: 1, y: 1, w: 2, h: 2 })
	slide.addImage({ path: 'https://cdn.example.com/signed/no-ext-fallback?sig=xyz', x: 4, y: 1, w: 2, h: 2 })

	const mediaRels = slide._relsMedia
	assert.equal(mediaRels.length, 3)

	// Background: .jpg normalized to jpeg
	assert.equal(mediaRels[0].extn, 'jpeg')
	assert.ok(mediaRels[0].Target.endsWith('.jpeg'), `expected .jpeg target, got ${mediaRels[0].Target}`)

	// Image with explicit extn: 'jpg'
	assert.equal(mediaRels[1].extn, 'jpg')
	assert.equal(mediaRels[1].type, 'image/jpeg')
	assert.ok(mediaRels[1].Target.endsWith('.jpg'), `expected .jpg target, got ${mediaRels[1].Target}`)

	// Extensionless URL without extn falls back cleanly to 'png' (not URL path slug)
	assert.equal(mediaRels[2].extn, 'png')
	assert.equal(mediaRels[2].type, 'image/png')
	assert.ok(mediaRels[2].Target.endsWith('.png'), `expected .png fallback target, got ${mediaRels[2].Target}`)
})

test('zzzmj: cross-slide and layout content-hash image deduplication reuses one OPC media part deck-wide', async () => {
	const pptx = new pptxgen()
	pptx.defineSlideMaster({
		title: 'IMG_MASTER',
		objects: [{ image: { data: PNG_4x2, x: 0.2, y: 0.2, w: 1, h: 0.5 } }],
	})

	// Same PNG across layout, 3 slides (including data: prefix variant, background, and table cell fill), plus 1 distinct PNG
	const s1 = pptx.addSlide({ masterName: 'IMG_MASTER' })
	s1.addImage({ data: PNG_4x2, x: 1, y: 1, w: 2, h: 1 })
	s1.addImage({ data: PNG_1x1, x: 4, y: 1, w: 1, h: 1 })

	const s2 = pptx.addSlide({ masterName: 'IMG_MASTER' })
	s2.background = { data: `data:${PNG_4x2}` }
	s2.addImage({ data: `data:${PNG_4x2}`, x: 1, y: 1, w: 2, h: 1, sizing: { type: 'contain', w: 2, h: 2 } })

	const s3 = pptx.addSlide()
	s3.addTable([[{ text: 'cell', options: { fill: { type: 'image', image: { data: PNG_4x2 } } } }]], { x: 1, y: 1, w: 3 })

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)

	const mediaFiles = Object.keys(zip.files).filter(k => /^ppt\/media\/.+/.test(k))
	assert.equal(mediaFiles.length, 2, `expected exactly 2 unique media files (PNG_4x2 + PNG_1x1), got ${mediaFiles.length}: ${mediaFiles.join(', ')}`)

	// Every slide keeps its own valid per-slide relationship pointing to the shared layout media target
	const layoutRels = await readPart(zip, 'ppt/slideLayouts/_rels/slideLayout2.xml.rels')
	const s1Rels = await readPart(zip, 'ppt/slides/_rels/slide1.xml.rels')
	const s2Rels = await readPart(zip, 'ppt/slides/_rels/slide2.xml.rels')
	const s3Rels = await readPart(zip, 'ppt/slides/_rels/slide3.xml.rels')
	const sharedTarget = /Target="(\.\.\/media\/layout-image-[^"]+)"/.exec(layoutRels)?.[1]
	assert.ok(sharedTarget, `layout rels missing layout-image target: ${layoutRels}`)
	assert.ok(s1Rels.includes(`Target="${sharedTarget}"`), 'slide1 should reuse layout media part')
	assert.ok(s2Rels.includes(`Target="${sharedTarget}"`), 'slide2 should reuse layout media part')
	assert.ok(s3Rels.includes(`Target="${sharedTarget}"`), 'slide3 should reuse layout media part')

	// contain sizing on slide 2 must still have access to real pixel dims on the duplicate rel
	const s2Xml = await readPart(zip, 'ppt/slides/slide2.xml')
	assert.match(s2Xml, /<a:srcRect l="0" r="0" t="-50000" b="-50000"\/>/, 'contain sizing lost real pixel dims on deduped image')
})

test('zzzmj: cross-slide deduplication also deduplicates identical local file paths and isolates separate presentations', async () => {
	const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-dedupe-'))
	const fileA = path.join(tmpDir, 'copy-a.png')
	const fileB = path.join(tmpDir, 'copy-b.png')
	const rawBytes = Buffer.from(PNG_4x2.split(',')[1], 'base64')
	fs.writeFileSync(fileA, rawBytes)
	fs.writeFileSync(fileB, rawBytes)

	try {
		const pptx1 = new pptxgen()
		pptx1.addSlide().addImage({ path: fileA, x: 1, y: 1 })
		pptx1.addSlide().addImage({ path: fileB, x: 1, y: 1 })

		const zip1 = await writeZip(pptx1)
		await assertPptxPackageContracts(zip1)
		const media1 = Object.keys(zip1.files).filter(k => /^ppt\/media\/.+/.test(k))
		assert.equal(media1.length, 1, `identical file bytes across slides must embed once, got ${media1.join(', ')}`)

		// Natural sizing (4x2 px @ 96 DPI) must still apply on slide 2
		const s2Xml = await readPart(zip1, 'ppt/slides/slide2.xml')
		assert.ok(s2Xml.includes('cx="38100" cy="19050"'), 'natural image sizing must still apply on deduped slide 2')

		// Separate presentation must NOT share targets with pptx1
		const pptx2 = new pptxgen()
		pptx2.addSlide().addImage({ data: PNG_4x2, x: 1, y: 1, w: 1, h: 1 })
		const zip2 = await writeZip(pptx2)
		await assertPptxPackageContracts(zip2)
		const media2 = Object.keys(zip2.files).filter(k => /^ppt\/media\/.+/.test(k))
		assert.equal(media2.length, 1)
	} finally {
		fs.rmSync(tmpDir, { recursive: true, force: true })
	}
})
