/**
 * Unit and slide-XML tests for core OOXML clamps, line align/noFill,
 * explicit bold/italic false, text highlight transparency, and bullet.hangingIndentRatio.
 */
import { test } from 'node:test'
import assert from 'node:assert/strict'
import { JSZip } from '@node-projects/jszip'
import pptxgen from '../src/pptxgen'
import {
	clampAlphaPct,
	clampInt,
	clampLineWidth,
	createGlowElement,
	fontSizeToSz,
	genXmlColorSelection,
	positiveExtent,
	resolveGlowOptions,
	valToLineWidth,
} from '../src/gen-utils'
import { genXmlLine } from '../src/xml/line'

async function readSlideXml (pptx: pptxgen, slideNum = 1): Promise<string> {
	const buf = await pptx.write({ outputType: 'arraybuffer' }) as ArrayBuffer
	const zip = await JSZip.loadAsync(buf)
	const file = zip.file(`ppt/slides/slide${slideNum}.xml`)
	assert.ok(file, `missing ppt/slides/slide${slideNum}.xml`)
	return await file.async('string')
}

test('clampInt clamps and rounds integers safely including NaN and Infinity', () => {
	assert.equal(clampInt(50, 0, 100), 50)
	assert.equal(clampInt(12.6, 0, 100), 13)
	assert.equal(clampInt(-5, 0, 100), 0)
	assert.equal(clampInt(500, 0, 100), 100)
	assert.equal(clampInt(-200, -100, 100), -100)
	assert.equal(clampInt(200, -100, 100), 100)
	assert.equal(clampInt(Number.NaN, 100, 400000), 100)
	assert.equal(clampInt(Number.POSITIVE_INFINITY, 0, 500), 0)
	assert.equal(clampInt(Number.NEGATIVE_INFINITY, -100, 100), -100)
	assert.equal(Object.is(clampInt(-0, 0, 100), 0), true)
})

test('positiveExtent enforces finite non-negative integer EMU (ST_PositiveCoordinate)', () => {
	assert.equal(positiveExtent(914400), 914400)
	assert.equal(positiveExtent(123.6), 124)
	assert.equal(positiveExtent(0), 0)
	assert.equal(Object.is(positiveExtent(-0), 0), true)
	assert.equal(positiveExtent(-100), 0)
	assert.equal(positiveExtent(Number.NaN), 0)
	assert.equal(positiveExtent(Number.POSITIVE_INFINITY), 0)
	assert.equal(positiveExtent(Number.NEGATIVE_INFINITY), 0)
})

test('fontSizeToSz clamps to ST_TextFontSize (100..400000)', () => {
	assert.equal(fontSizeToSz(12), 1200)
	assert.equal(fontSizeToSz(7.5), 750)
	assert.equal(fontSizeToSz(1), 100)
	assert.equal(fontSizeToSz(4000), 400000)
	assert.equal(fontSizeToSz(0), 100)
	assert.equal(fontSizeToSz(-12), 100)
	assert.equal(fontSizeToSz(99999), 400000)
	assert.equal(fontSizeToSz(Number.NaN), 100)
	assert.equal(fontSizeToSz(Number.POSITIVE_INFINITY), 100)
})

test('clampLineWidth and valToLineWidth clamp to ST_LineWidth (0..20116800)', () => {
	assert.equal(clampLineWidth(12700), 12700)
	assert.equal(clampLineWidth(0), 0)
	assert.equal(clampLineWidth(-500), 0)
	assert.equal(clampLineWidth(20116800), 20116800)
	assert.equal(clampLineWidth(99999999), 20116800)
	assert.equal(clampLineWidth(Number.NaN), 0)
	assert.equal(clampLineWidth(Number.POSITIVE_INFINITY), 0)

	assert.equal(valToLineWidth(1), 12700)
	assert.equal(valToLineWidth(1.5), 19050)
	assert.equal(valToLineWidth(1584), 20116800)
	assert.equal(valToLineWidth(-3), 0)
	assert.equal(valToLineWidth(99999), 20116800)
	assert.equal(valToLineWidth(Number.NaN), 0)
	assert.equal(valToLineWidth(undefined), 0)
})

test('clampAlphaPct clamps transparency to a:alpha val (0..100000)', () => {
	assert.equal(clampAlphaPct(0), 100000)
	assert.equal(clampAlphaPct(25), 75000)
	assert.equal(clampAlphaPct(50), 50000)
	assert.equal(clampAlphaPct(100), 0)
	assert.equal(clampAlphaPct(150), 0)
	assert.equal(clampAlphaPct(-50), 100000)
	assert.equal(clampAlphaPct(Number.NaN), 100000)
	assert.equal(clampAlphaPct(Number.POSITIVE_INFINITY), 100000)
	assert.equal(clampAlphaPct(Number.NEGATIVE_INFINITY), 100000)
})

test('genXmlColorSelection and createGlowElement clamp out-of-range alpha and radius', () => {
	assert.equal(
		genXmlColorSelection({ color: 'FF0000', transparency: 150 }),
		'<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="0"/></a:srgbClr></a:solidFill>',
	)
	assert.equal(
		genXmlColorSelection({ color: 'FF0000', transparency: -50 }),
		'<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="100000"/></a:srgbClr></a:solidFill>',
	)
	assert.equal(
		genXmlColorSelection({ color: 'FF0000', alpha: 200 }),
		'<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="0"/></a:srgbClr></a:solidFill>',
	)
	const glow = resolveGlowOptions({ size: -5, color: '00FF00', opacity: 2 })
	assert.ok(glow)
	assert.equal(
		createGlowElement(glow),
		'<a:glow rad="0"><a:srgbClr val="00FF00"><a:alpha val="100000"/></a:srgbClr></a:glow>',
	)
})

test('genXmlLine clamps width and alpha, supports opt-in align, and emits noFill for type:none', () => {
	// Width and transparency clamping
	assert.equal(
		genXmlLine({ width: -3, color: 'FF0000', transparency: 150 }),
		'<a:ln w="0"><a:solidFill><a:srgbClr val="FF0000"><a:alpha val="0"/></a:srgbClr></a:solidFill></a:ln>',
	)
	assert.equal(
		genXmlLine({ width: 99999, color: 'FF0000', transparency: -20 }),
		'<a:ln w="20116800"><a:solidFill><a:srgbClr val="FF0000"><a:alpha val="100000"/></a:srgbClr></a:solidFill></a:ln>',
	)

	// Opt-in align: omitted produces NO algn attribute
	const omitted = genXmlLine({ width: 2, color: '000000' })
	assert.doesNotMatch(omitted, /algn=/)
	assert.equal(genXmlLine({ width: 2, color: '000000', align: 'in' }), '<a:ln w="25400" algn="in"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>')
	assert.equal(genXmlLine({ width: 2, color: '000000', align: 'ctr' }), '<a:ln w="25400" algn="ctr"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>')
	assert.equal(genXmlLine({ width: 2, color: '000000', align: 'out' }), '<a:ln w="25400" algn="out"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>')

	// Invalid align warns and is ignored
	const warnings: string[] = []
	const origWarn = console.warn
	console.warn = (...args: unknown[]) => { warnings.push(args.map(String).join(' ')) }
	let badAlign: string
	try {
		badAlign = genXmlLine({ color: '000000', align: 'middle' as 'in' })
	} finally {
		console.warn = origWarn
	}
	assert.equal(badAlign, '<a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>')
	assert.equal(warnings.length, 1)

	// type: 'none' emits <a:noFill/> instead of bare <a:ln>
	assert.equal(genXmlLine({ type: 'none' }), '<a:ln><a:noFill/></a:ln>')
	assert.equal(genXmlLine({ type: 'none', width: 2, color: 'FF0000' }), '<a:ln><a:noFill/></a:ln>')
	assert.equal(genXmlLine({ type: 'none' }, 'a:uLn'), '<a:uLn><a:noFill/></a:uLn>')
})

test('slide shape with line type:none and align emits expected a:ln XML', async () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()
	slide.addShape('rect', { x: 1, y: 1, w: 2, h: 1, fill: { color: '00BFD9' }, line: { type: 'none' } })
	slide.addShape('rect', { x: 4, y: 1, w: 2, h: 1, fill: { color: '00BFD9' }, line: { color: '112233', width: 2, align: 'in' } })

	const xml = await readSlideXml(pptx)
	assert.ok(xml.includes('<a:ln><a:noFill/></a:ln>'))
	assert.ok(xml.includes('<a:ln w="25400" algn="in"><a:solidFill><a:srgbClr val="112233"/></a:solidFill><a:prstDash val="solid"/></a:ln>'))
})

test('text XML clamps sz, lnSpc, spcBef, spcAft, startAt, buSzPts, outline, and alpha', async () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()
	slide.addText('negative props', {
		x: 1, y: 1, w: 4, h: 1,
		fontSize: -12,
		lineSpacing: -10,
		color: 'FF0000',
		transparency: 150,
		outline: { size: -2, color: '000000', transparency: -30 },
	})
	slide.addText('oversized props', {
		x: 1, y: 2, w: 4, h: 1,
		fontSize: 99999,
		lineSpacingMultiple: 9999,
		paraSpaceBefore: 99999,
		paraSpaceAfter: 99999,
		outline: { size: 99999, color: '000000' },
	})
	slide.addText([
		{ text: 'num-low', options: { bullet: { type: 'number', numberStartAt: -5, sizePts: 0.1 } } },
		{ text: 'num-high', options: { bullet: { type: 'number', numberStartAt: 99999, sizePts: 99999 } } },
	], { x: 1, y: 3, w: 4, h: 1 })
	slide.addText([{ text: '', options: { breakLine: true, fontSize: -8 } }, { text: 'after' }], { x: 1, y: 4, w: 4, h: 1 })
	slide.addTable([[{ text: 'cell', options: { fontSize: -5 } }]], { x: 1, y: 5, w: 3 })

	const xml = await readSlideXml(pptx)
	const checkRange = (label: string, re: RegExp, min: number, max: number): void => {
		const matches = [...xml.matchAll(re)]
		assert.ok(matches.length > 0, `expected at least one match for ${label}`)
		for (const m of matches) {
			const val = Number(m[1])
			assert.ok(val >= min && val <= max, `${label} = ${val} outside ${min}..${max}`)
		}
	}

	checkRange('sz', /sz="(-?[\d.]+)"/g, 100, 400000)
	checkRange('a:buSzPts@val', /<a:buSzPts val="(-?[\d.]+)"/g, 100, 400000)
	checkRange('a:spcPts@val', /<a:spcPts val="(-?[\d.]+)"/g, 0, 158400)
	checkRange('a:spcPct@val', /<a:spcPct val="(-?[\d.]+)"/g, 0, 13200000)
	checkRange('a:buAutoNum@startAt', /<a:buAutoNum [^>]*startAt="(-?[\d.]+)"/g, 1, 32767)
	checkRange('a:ln@w', /<a:ln w="(-?[\d.]+)"/g, 0, 20116800)
	checkRange('a:alpha@val', /<a:alpha val="(-?[\d.]+)"/g, 0, 100000)

	// Verify exact clamped boundary values appeared
	assert.ok(xml.includes('sz="100"'))
	assert.ok(xml.includes('sz="400000"'))
	assert.ok(xml.includes('<a:lnSpc><a:spcPts val="0"/></a:lnSpc>'))
	assert.ok(xml.includes('<a:lnSpc><a:spcPct val="13200000"/></a:lnSpc>'))
	assert.ok(xml.includes('<a:spcBef><a:spcPts val="158400"/></a:spcBef>'))
	assert.ok(xml.includes('<a:spcAft><a:spcPts val="158400"/></a:spcAft>'))
	assert.ok(xml.includes('startAt="1"'))
	assert.ok(xml.includes('startAt="32767"'))
	assert.ok(xml.includes('<a:buSzPts val="100"/>'))
	assert.ok(xml.includes('<a:buSzPts val="400000"/>'))
	assert.ok(xml.includes('<a:ln w="0">'))
	assert.ok(xml.includes('<a:ln w="20116800">'))
})

test('explicit bold:false and italic:false emit b="0"/i="0" without emitting when undefined', async () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()

	// Omitted bold/italic -> neither b nor i attribute
	slide.addText('plain', { x: 1, y: 1, w: 4, h: 0.5 })
	// Explicit false at shape level
	slide.addText('not-styled', { x: 1, y: 2, w: 4, h: 0.5, bold: false, italic: false })
	// Per-run explicit false overriding parent bold:true / italic:true
	slide.addText([
		{ text: 'inherited-styled' },
		{ text: 'override-false', options: { bold: false, italic: false } },
	], { x: 1, y: 3, w: 4, h: 0.5, bold: true, italic: true })

	const xml = await readSlideXml(pptx)

	const runFor = (label: string): string => {
		const m = new RegExp(`<a:r>(<a:rPr[^>]*>)(?:(?!<a:r>)[\\s\\S])*?<a:t>${label}</a:t></a:r>`).exec(xml)
		assert.ok(m, `missing run for "${label}"`)
		return m[1]
	}

	const plainRPr = runFor('plain')
	assert.doesNotMatch(plainRPr, /\bb="/)
	assert.doesNotMatch(plainRPr, /\bi="/)

	const notStyledRPr = runFor('not-styled')
	assert.match(notStyledRPr, /\bb="0"/)
	assert.match(notStyledRPr, /\bi="0"/)

	const inheritedRPr = runFor('inherited-styled')
	assert.match(inheritedRPr, /\bb="1"/)
	assert.match(inheritedRPr, /\bi="1"/)

	const overrideRPr = runFor('override-false')
	assert.match(overrideRPr, /\bb="0"/)
	assert.match(overrideRPr, /\bi="0"/)
})

test('text highlight supports hex string and { color, transparency } with clamped alpha', async () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()
	slide.addText([
		{ text: 'hl-str', options: { highlight: 'FFFF00' } },
		{ text: 'hl-obj-opaque', options: { highlight: { color: '00FF00' } } },
		{ text: 'hl-obj-zero', options: { highlight: { color: '0000FF', transparency: 0 } } },
		{ text: 'hl-obj-half', options: { highlight: { color: 'FFFF00', transparency: 50 } } },
		{ text: 'hl-obj-over', options: { highlight: { color: 'FF00FF', transparency: 150 } } },
		{ text: 'hl-obj-neg', options: { highlight: { color: '00FFFF', transparency: -25 } } },
	], { x: 1, y: 1, w: 6, h: 1 })

	const xml = await readSlideXml(pptx)
	const runFor = (label: string): string => {
		const m = new RegExp(`<a:r>(<a:rPr(?:(?!<a:r>)[\\s\\S])*?</a:rPr>)<a:t>${label}</a:t></a:r>`).exec(xml)
		assert.ok(m, `missing run for "${label}"`)
		return m[1]
	}

	assert.ok(runFor('hl-str').includes('<a:highlight><a:srgbClr val="FFFF00"/></a:highlight>'))
	assert.ok(runFor('hl-obj-opaque').includes('<a:highlight><a:srgbClr val="00FF00"/></a:highlight>'))
	assert.ok(runFor('hl-obj-zero').includes('<a:highlight><a:srgbClr val="0000FF"/></a:highlight>'))
	assert.ok(runFor('hl-obj-half').includes('<a:highlight><a:srgbClr val="FFFF00"><a:alpha val="50000"/></a:srgbClr></a:highlight>'))
	assert.ok(runFor('hl-obj-over').includes('<a:highlight><a:srgbClr val="FF00FF"><a:alpha val="0"/></a:srgbClr></a:highlight>'))
	assert.ok(runFor('hl-obj-neg').includes('<a:highlight><a:srgbClr val="00FFFF"><a:alpha val="100000"/></a:srgbClr></a:highlight>'))
})

test('bullet.hangingIndentRatio computes hanging indent from base margin while preserving default behavior', async () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()
	slide.addText([
		{ text: 'default-l0', options: { bullet: { indent: 20 } } },
		{ text: 'default-l1', options: { bullet: { indent: 20 }, indentLevel: 1 } },
		{ text: 'ratio-l0', options: { bullet: { indent: 28, hangingIndentRatio: 5 / 7 } } },
		{ text: 'ratio-l2', options: { bullet: { indent: 20, hangingIndentRatio: 0.5 }, indentLevel: 2 } },
		{ text: 'ratio-def-indent', options: { bullet: { hangingIndentRatio: 0.5 } } },
		{ text: 'ratio-num', options: { bullet: { type: 'number', indent: 20, hangingIndentRatio: 0.5 } } },
	], { x: 1, y: 1, w: 6, h: 4 })

	const xml = await readSlideXml(pptx)
	const pPrFor = (label: string): string => {
		const m = new RegExp(`<a:p>(<a:pPr[^>]*>)(?:(?!<a:p>)[\\s\\S])*?<a:t>${label}</a:t>`).exec(xml)
		assert.ok(m, `missing paragraph for "${label}"`)
		return m[1]
	}

	// Default (no hangingIndentRatio): marL = (1 + lvl) * indent, indent = -indent
	assert.match(pPrFor('default-l0'), /marL="254000" indent="-254000"/)
	assert.match(pPrFor('default-l1'), /marL="508000" indent="-254000"/)

	// hangingIndentRatio: marL = indent * (lvl || 1), indent = -round(indent * ratio)
	// 28pt = 355600 EMU, 5/7 * 355600 = 254000 EMU
	assert.match(pPrFor('ratio-l0'), /marL="355600" indent="-254000"/)
	// 20pt = 254000 EMU, lvl=2 -> marL=508000, hanging=127000
	assert.match(pPrFor('ratio-l2'), /marL="508000" indent="-127000"/)
	// Default indent (27pt = 342900 EMU) with ratio 0.5 -> hanging=171450
	assert.match(pPrFor('ratio-def-indent'), /marL="342900" indent="-171450"/)
	// Numbered bullet with hangingIndentRatio
	assert.match(pPrFor('ratio-num'), /marL="254000" indent="-127000"/)
})
