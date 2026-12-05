/**
 * Cross-viewer OOXML compatibility tests (PowerPoint + LibreOffice Impress + Open XML SDK):
 * 1. Spec-valid MCE `<mc:AlternateContent>` + `<m:oMathPara>` for inline `omml` + `ommlFallback` (shapes & table cells)
 * 2. Slide-level `<mc:AlternateContent>` for standalone display math (`fallbackImage` on `TextPropsOptions`)
 * 3. Theme `dk1`/`lt1` `<a:srgbClr>` for custom colors (preventing `<a:sysClr>` OS white/black washout)
 * 4. Image `<a:stretch><a:fillRect/></a:stretch>` + percent `crop` (`<a:srcRect>`) preserving exact `<a:ext>`
 * 5. Explicit `fontScale` / `lnSpcReduction` on `<a:normAutofit>` when `fit: 'shrink'`
 */
import { test } from 'node:test'
import assert from 'node:assert/strict'
import { JSZip } from '@node-projects/jszip'
import { XMLValidator } from 'fast-xml-parser'
import pptxgen from '../src/pptxgen'
import type { ImageProps, TextProps, TextPropsOptions } from '../src/core-interfaces'
import { assertPptxPackageContracts } from './pptx-contracts'

const PNG_1x1 = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVR42mNkAAIAAAoAAv/lxKUAAAAASUVORK5CYII='
const PNG_4x2 = 'image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAADklEQVR4nGP4jwQYkDkANvEX6SAXxcIAAAAASUVORK5CYII='
const SVG_MATH = 'data:image/svg+xml;base64,' + Buffer.from(
	'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 80"><text x="10" y="50" fill="#9E4821">cotg x = cos x / sin x</text></svg>',
	'utf8',
).toString('base64')

async function writeZip (pptx: pptxgen): Promise<JSZip> {
	const buf = await pptx.write({ outputType: 'nodebuffer' }) as Buffer
	return await JSZip.loadAsync(buf)
}

async function readPart (zip: JSZip, partPath: string): Promise<string> {
	const file = zip.file(partPath)
	assert.ok(file, `missing package part: ${partPath}`)
	return await file.async('string')
}

test('public types expose ommlFallback, fallbackImage, ImageProps.crop, and TextPropsOptions fontScale/lnSpcReduction', () => {
	const fbRuns: TextProps[] = [
		{ text: 'cos ', options: { italic: false } },
		{ text: 'x', options: { italic: true } },
		{ text: '2', options: { superscript: true } },
	]
	const fallbackImage: ImageProps = {
		data: SVG_MATH,
		svgPngData: PNG_1x1,
		x: 1,
		y: 1,
		w: 3,
		h: 1.2,
		crop: { l: 10, t: 5, r: 10, b: 5 },
	}
	const opts: TextPropsOptions = {
		omml: '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>',
		ommlFallback: fbRuns,
		fallbackImage,
		fit: 'shrink',
		fontScale: 85,
		lnSpcReduction: 15,
	}
	assert.equal(Array.isArray(opts.ommlFallback), true)
	assert.equal(opts.fallbackImage?.crop?.l, 10)
	assert.equal(opts.fontScale, 85)
	assert.equal(opts.lnSpcReduction, 15)
})

test('inline OMML emits spec-valid MCE AlternateContent + m:oMathPara and styled ommlFallback runs', async () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()
	const ommlWithW = '<m:oMath><m:r><w:rPr><w:b/></w:rPr><m:t>x²</m:t></m:r></m:oMath>'

	slide.addText(
		[
			{ text: 'Formula: ' },
			{
				text: '',
				options: {
					omml: ommlWithW,
					lang: 'cs-CZ',
					color: '9E4821',
					fontSize: 18,
					fontFace: 'Lato',
					bold: true,
					ommlFallback: [
						{ text: 'cos ', options: { italic: false } },
						{ text: 'x', options: { italic: true, fontFace: 'Cambria Math' } },
						{ text: '2', options: { superscript: true, bold: false } },
						{ text: '0', options: { subscript: true } },
					],
				},
			},
			{
				text: '',
				options: {
					omml: '<m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f>',
					color: '112233',
					fontSize: 16,
					italic: true,
					ommlFallback: 'a/b < c & d',
				},
			},
			{
				text: 'fallback-from-text',
				options: {
					omml: '<a14:m><m:oMath><m:r><m:t>y</m:t></m:r></m:oMath></a14:m>',
					color: '445566',
					fontSize: 14,
				},
			},
			{
				text: '',
				options: {
					omml: '<m:oMathPara><m:oMath><m:r><m:t>z</m:t></m:r></m:oMath></m:oMathPara>',
				},
			},
		],
		{ x: 0.5, y: 0.5, w: 8, h: 1.5, ommlFallback: 'DO-NOT-LEAK' },
	)

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const xml = await readPart(zip, 'ppt/slides/slide1.xml')
	assert.equal(XMLValidator.validate(xml), true, 'slide XML must be well-formed')

	// Single xmlns:mc and xmlns:a14 on <p:sld>
	const sldOpen = /<p:sld[^>]*>/.exec(xml)?.[0] ?? ''
	assert.equal((sldOpen.match(/xmlns:mc=/g) || []).length, 1, 'p:sld must declare xmlns:mc exactly once')
	assert.equal((sldOpen.match(/xmlns:a14=/g) || []).length, 1, 'p:sld must declare xmlns:a14 exactly once')

	// Every <a14:m> must be wrapped in <mc:AlternateContent><mc:Choice Requires="a14"> and contain <m:oMathPara>
	const acBlocks = xml.match(/<mc:AlternateContent>[\s\S]*?<\/mc:AlternateContent>/g) || []
	assert.equal(acBlocks.length, 4, `expected 4 inline AlternateContent blocks, got ${acBlocks.length}`)

	for (const block of acBlocks) {
		assert.match(
			block,
			/^<mc:AlternateContent><mc:Choice Requires="a14"><a14:m><m:oMathPara[\s>][\s\S]*?<m:oMath[\s>][\s\S]*?<\/m:oMath><\/m:oMathPara><\/a14:m><\/mc:Choice><mc:Fallback>[\s\S]+<\/mc:Fallback><\/mc:AlternateContent>$/,
			`unexpected MCE OMML block: ${block}`,
		)
	}

	// 1st block: w: namespace declared on m:oMathPara; styled fallback runs inherit base props & respect overrides
	assert.ok(
		acBlocks[0].includes('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'),
		'm:oMathPara must declare xmlns:w when w: elements appear',
	)
	const fb0 = /<mc:Fallback>([\s\S]*?)<\/mc:Fallback>/.exec(acBlocks[0])?.[1] ?? ''
	assert.ok(fb0.includes('lang="cs-CZ"') && fb0.includes('sz="1800"') && fb0.includes('val="9E4821"'), 'fallback runs inherit lang/fontSize/color')
	assert.ok(fb0.includes('typeface="Lato"') && fb0.includes('typeface="Cambria Math"'), 'fallback runs inherit Lato and allow Cambria Math override')
	assert.ok(fb0.includes('i="0"') && fb0.includes('i="1"'), 'fallback runs preserve explicit italic overrides')
	assert.ok(fb0.includes('baseline="30000"') && fb0.includes('b="0"'), 'superscript and bold:false override emitted')
	assert.ok(fb0.includes('baseline="-40000"'), 'subscript baseline emitted')
	assert.ok(fb0.includes('<a:t>cos </a:t>') && fb0.includes('<a:t>x</a:t>') && fb0.includes('<a:t>2</a:t>') && fb0.includes('<a:t>0</a:t>'))

	// 2nd block: string ommlFallback XML-escaped and styled
	const fb1 = /<mc:Fallback>([\s\S]*?)<\/mc:Fallback>/.exec(acBlocks[1])?.[1] ?? ''
	assert.ok(fb1.includes('<a:t>a/b &lt; c &amp; d</a:t>'), `expected XML-escaped string fallback: ${fb1}`)
	assert.ok(fb1.includes('val="112233"') && fb1.includes('sz="1600"') && fb1.includes('i="1"'))

	// 3rd block: pre-wrapped <a14:m><m:oMath> normalized to include <m:oMathPara>, fallback from textObj.text
	const fb2 = /<mc:Fallback>([\s\S]*?)<\/mc:Fallback>/.exec(acBlocks[2])?.[1] ?? ''
	assert.ok(fb2.includes('<a:t>fallback-from-text</a:t>') && fb2.includes('val="445566"') && fb2.includes('sz="1400"'))

	// 4th block: empty text + no ommlFallback emits valid empty run
	const fb3 = /<mc:Fallback>([\s\S]*?)<\/mc:Fallback>/.exec(acBlocks[3])?.[1] ?? ''
	assert.equal(fb3, '<a:r><a:rPr dirty="0"/><a:t/></a:r>')

	// Shape-level ommlFallback must not leak onto sibling plain-text runs
	assert.ok(!xml.includes('DO-NOT-LEAK'), 'shape-level ommlFallback leaked onto sibling run')
})

test('inline OMML inside table cells (<a:tc>) emits valid MCE AlternateContent + m:oMathPara', async () => {
	const pptx = new pptxgen()
	pptx.addSlide().addTable(
		[
			[
				{ text: 'Expression' },
				{
					text: [
						{ text: 'Domain: ' },
						{
							text: '',
							options: {
								omml: '<m:oMath><m:r><m:t>x≠kπ</m:t></m:r></m:oMath>',
								ommlFallback: [
									{ text: 'x', options: { italic: true } },
									{ text: ' ≠ ', options: { italic: false } },
									{ text: 'kπ', options: { italic: true } },
								],
							},
						},
					],
				},
			],
		],
		{ x: 0.5, y: 0.5, w: 8, h: 1, fontSize: 14, color: '222222' },
	)

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const xml = await readPart(zip, 'ppt/slides/slide1.xml')
	assert.equal(XMLValidator.validate(xml), true)
	assert.match(
		xml,
		/<a:tc>[\s\S]*?<mc:AlternateContent><mc:Choice Requires="a14"><a14:m><m:oMathPara[\s\S]*?<m:t>x≠kπ<\/m:t>[\s\S]*?<\/m:oMathPara><\/a14:m><\/mc:Choice><mc:Fallback>[\s\S]*?<a:t> ≠ <\/a:t>[\s\S]*?<\/mc:Fallback><\/mc:AlternateContent>[\s\S]*?<\/a:tc>/,
	)
})

test('standalone display math with fallbackImage wraps p:sp and SVG+PNG p:pic in slide-level MCE AlternateContent with unique cNvPr ids', async () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()

	slide.addText(
		[{ text: '', options: { omml: '<m:oMath><m:f><m:num><m:r><m:t>cos x</m:t></m:r></m:num><m:den><m:r><m:t>sin x</m:t></m:r></m:den></m:f></m:oMath>' } }],
		{
			x: 1,
			y: 1,
			w: 5,
			h: 1.5,
			rotate: 5,
			objectName: 'Equation & 1',
			fallbackImage: {
				data: SVG_MATH,
				svgPngData: PNG_1x1,
				x: 1.5,
				y: 1.1,
				w: 4,
				h: 1.3,
				altText: 'cotg x = cos x / sin x',
			},
		},
	)
	// Second shape after the AlternateContent equation to ensure cNvPr/@id allocation stays strictly unique
	slide.addText('Caption below', { x: 1, y: 3, w: 5, h: 0.5 })
	// Fallback image inheriting geometry when x/y/w/h are omitted
	slide.addText(
		[{ text: '', options: { omml: '<m:oMath><m:r><m:t>E=mc²</m:t></m:r></m:oMath>' } }],
		{
			x: 1,
			y: 4,
			w: 3,
			h: 1,
			fallbackImage: { data: PNG_1x1 },
		},
	)

	// Fallback images must not be pushed as separate top-level slide objects
	assert.equal(slide._slideObjects.length, 3, 'fallbackImage must not add extra top-level slide objects')

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const xml = await readPart(zip, 'ppt/slides/slide1.xml')
	assert.equal(XMLValidator.validate(xml), true)

	// Slide-level AlternateContent wraps <p:sp> in Choice and <p:pic> in Fallback
	const slideLevelAc = /<mc:AlternateContent><mc:Choice Requires="a14"><p:sp>[\s\S]*?<\/p:sp><\/mc:Choice><mc:Fallback><p:pic>[\s\S]*?<\/p:pic><\/mc:Fallback><\/mc:AlternateContent>/g
	const matches = xml.match(slideLevelAc) || []
	assert.equal(matches.length, 2, `expected 2 slide-level AlternateContent blocks, got ${matches.length}`)

	// First fallback <p:pic> embeds PNG preview + vector asvg:svgBlip, uses explicit fallback geometry, and avoids double-encoding objectName
	const firstBlock = matches[0]
	assert.ok(firstBlock.includes('<asvg:svgBlip'), 'SVG fallback image must emit asvg:svgBlip')
	assert.ok(firstBlock.includes('name="Equation &amp; 1 Fallback"'), 'default fallback objectName must not double-encode XML entities')
	assert.ok(firstBlock.includes('descr="cotg x = cos x / sin x"'), 'fallbackImage altText preserved')
	// Explicit fallbackImage geometry (x=1.5in=1371600, w=4in=3657600) preserved inside <mc:Fallback>
	const firstPic = /<mc:Fallback>(<p:pic>[\s\S]*?<\/p:pic>)<\/mc:Fallback>/.exec(firstBlock)?.[1] ?? ''
	assert.ok(firstPic.includes('x="1371600"') && firstPic.includes('cx="3657600"'), 'fallbackImage explicit box preserved')
	assert.ok(firstPic.includes('rot="300000"'), 'fallbackImage inherits parent rotate (5 deg = 300000)')

	// Second fallback <p:pic> inherits parent x=1in (914400), y=4in (3657600), w=3in (2743200), h=1in (914400)
	const secondPic = /<mc:Fallback>(<p:pic>[\s\S]*?<\/p:pic>)<\/mc:Fallback>/.exec(matches[1])?.[1] ?? ''
	assert.ok(
		secondPic.includes('<a:off x="914400" y="3657600"/>') && secondPic.includes('<a:ext cx="2743200" cy="914400"/>'),
		`fallbackImage should inherit parent geometry when omitted: ${secondPic}`,
	)

	// No standalone <p:pic> outside <mc:Fallback>
	const totalPics = (xml.match(/<p:pic>/g) || []).length
	assert.equal(totalPics, 2, 'only the two fallback <p:pic> elements should exist')

	// Every p:cNvPr/@id on the slide (including Choice <p:sp> vs Fallback <p:pic>) must be strictly unique
	const ids = [...xml.matchAll(/<p:cNvPr\b[^>]*\bid="(\d+)"/g)].map(m => Number(m[1]))
	assert.equal(ids.length, new Set(ids).size, `duplicate p:cNvPr/@id found: ${JSON.stringify(ids)}`)
	const choiceId = /<mc:Choice Requires="a14"><p:sp>[\s\S]*?<p:cNvPr\b[^>]*\bid="(\d+)"/.exec(firstBlock)?.[1]
	const fallbackId = /<mc:Fallback><p:pic>[\s\S]*?<p:cNvPr\b[^>]*\bid="(\d+)"/.exec(firstBlock)?.[1]
	assert.ok(choiceId && fallbackId && choiceId !== fallbackId, `Choice (${choiceId}) and Fallback (${fallbackId}) must have distinct ids`)
})

test('theme dk1/lt1 emit srgbClr for custom colors and keep sysClr only for default pure black/white', async () => {
	// 1. Default Office theme keeps sysClr for 000000 / FFFFFF
	const defPptx = new pptxgen()
	defPptx.addSlide().addText('default', { x: 1, y: 1, w: 3, h: 1 })
	const defTheme = await readPart(await writeZip(defPptx), 'ppt/theme/theme1.xml')
	assert.ok(defTheme.includes('<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'))
	assert.ok(defTheme.includes('<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'))

	// 2. Custom dark theme uses srgbClr for both custom dk1 and lt1
	const darkPptx = new pptxgen()
	darkPptx.theme = {
		colors: {
			dk1: '#18343a',
			lt1: '151F2B',
		},
	}
	darkPptx.addSlide().addText('dark', { x: 1, y: 1, w: 3, h: 1 })
	const darkZip = await writeZip(darkPptx)
	await assertPptxPackageContracts(darkZip)
	const darkTheme = await readPart(darkZip, 'ppt/theme/theme1.xml')
	assert.ok(darkTheme.includes('<a:dk1><a:srgbClr val="18343A"/></a:dk1>'), `expected srgbClr dk1: ${darkTheme}`)
	assert.ok(darkTheme.includes('<a:lt1><a:srgbClr val="151F2B"/></a:lt1>'), `expected srgbClr lt1: ${darkTheme}`)
	assert.ok(!darkTheme.includes('a:sysClr'), 'custom dk1/lt1 must not emit a:sysClr')

	// 3. Mixed: pure black dk1 keeps sysClr, tinted parchment lt1 uses srgbClr
	const parchmentPptx = new pptxgen()
	parchmentPptx.theme = {
		colors: {
			dk1: '000000',
			lt1: 'E3DDC7',
		},
	}
	parchmentPptx.addSlide().addText('parchment', { x: 1, y: 1, w: 3, h: 1 })
	const parchmentTheme = await readPart(await writeZip(parchmentPptx), 'ppt/theme/theme1.xml')
	assert.ok(parchmentTheme.includes('<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'))
	assert.ok(parchmentTheme.includes('<a:lt1><a:srgbClr val="E3DDC7"/></a:lt1>'))
})

test('image sizing emits <a:stretch><a:fillRect/></a:stretch> and percent crop emits <a:srcRect> without distorting <a:ext>', async () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()

	// Legacy sizing modes must emit <a:stretch><a:fillRect/></a:stretch> (never bare <a:stretch/>)
	slide.addImage({ data: PNG_4x2, x: 0.5, y: 0.5, w: 2, h: 2, sizing: { type: 'cover', w: 2, h: 2 } })
	slide.addImage({ data: PNG_4x2, x: 3.0, y: 0.5, w: 2, h: 2, sizing: { type: 'contain', w: 2, h: 2 } })
	slide.addImage({ data: PNG_4x2, x: 5.5, y: 0.5, w: 2, h: 1, sizing: { type: 'crop', x: 0.2, y: 0.1, w: 1.5, h: 0.8 } })

	// Clean percent crop: exact 4in x 4in box with center-crop insets
	slide.addImage({
		data: PNG_4x2,
		x: 0.5,
		y: 3.0,
		w: 4,
		h: 4,
		crop: { l: 21.88, r: 21.87 },
	})
	// Four-sided percent crop with out-of-range clamping
	slide.addImage({
		data: PNG_4x2,
		x: 5.0,
		y: 3.0,
		w: 3,
		h: 2,
		crop: { l: -5, t: 10.5, r: 15, b: 120 },
	})

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const xml = await readPart(zip, 'ppt/slides/slide1.xml')
	assert.equal(XMLValidator.validate(xml), true)

	assert.ok(!xml.includes('<a:stretch/>'), 'bare <a:stretch/> must not be emitted')
	const fillRects = xml.match(/<a:stretch><a:fillRect\/><\/a:stretch>/g) || []
	assert.equal(fillRects.length, 5, 'all 5 images must emit <a:stretch><a:fillRect/></a:stretch>')

	const pics = xml.match(/<p:pic>[\s\S]*?<\/p:pic>/g) || []
	assert.equal(pics.length, 5)

	// 4th image: exact box 4in x 4in (3657600 x 3657600 EMU) + srcRect l/r
	assert.ok(pics[3].includes('<a:srcRect l="21880" r="21870"/><a:stretch><a:fillRect/></a:stretch>'), `unexpected crop srcRect: ${pics[3]}`)
	assert.ok(pics[3].includes('<a:ext cx="3657600" cy="3657600"/>'), `crop must preserve exact box ext: ${pics[3]}`)

	// 5th image: clamped l=0, t=10500, r=15000, b=100000 + exact 3in x 2in ext
	assert.ok(pics[4].includes('<a:srcRect l="0" t="10500" r="15000" b="100000"/><a:stretch><a:fillRect/></a:stretch>'), `unexpected clamped crop: ${pics[4]}`)
	assert.ok(pics[4].includes('<a:ext cx="2743200" cy="1828800"/>'), `clamped crop must preserve exact box ext: ${pics[4]}`)
})

test('explicit fontScale and lnSpcReduction on TextPropsOptions emit clamped <a:normAutofit> attrs when fit is shrink', async () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()

	slide.addText('Normal shrink', { x: 0.5, y: 0.5, w: 3, h: 1, fit: 'shrink' })
	slide.addText('Scaled shrink', { x: 0.5, y: 1.8, w: 3, h: 1, fit: 'shrink', fontScale: 82.5, lnSpcReduction: 15 })
	slide.addText('Font scale only', { x: 0.5, y: 3.1, w: 3, h: 1, fit: 'shrink', fontScale: 75 })
	slide.addText('Clamped low', { x: 4.0, y: 0.5, w: 3, h: 1, fit: 'shrink', fontScale: 0, lnSpcReduction: -10 })
	slide.addText('Clamped high', { x: 4.0, y: 1.8, w: 3, h: 1, fit: 'shrink', fontScale: 150, lnSpcReduction: 150 })
	slide.addText('Object form', { x: 4.0, y: 3.1, w: 3, h: 1, fit: { type: 'shrink', fontScale: 90, lnSpcReduction: 10 } })

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const xml = await readPart(zip, 'ppt/slides/slide1.xml')
	assert.equal(XMLValidator.validate(xml), true)

	const autofits = xml.match(/<a:normAutofit[^>]*\/>/g) || []
	assert.deepEqual(autofits, [
		'<a:normAutofit/>',
		'<a:normAutofit fontScale="82500" lnSpcReduction="15000"/>',
		'<a:normAutofit fontScale="75000"/>',
		'<a:normAutofit fontScale="1000" lnSpcReduction="0"/>',
		'<a:normAutofit fontScale="100000" lnSpcReduction="100000"/>',
		'<a:normAutofit fontScale="90000" lnSpcReduction="10000"/>',
	])
})
