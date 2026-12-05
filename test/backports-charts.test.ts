/**
 * Regression tests for backported chart fixes & OOXML numeric clamps.
 *
 * Covers:
 * - NeomaVerwaltung/PptxGenJS f7cafd46: OOXML chart numeric clamps (gapWidth/gapDepth 0..500,
 *   overlap -100..100, fontSizeToSz 100..400000, lineWidth 0..20116800, alpha 0..100000,
 *   marker size 2..72, firstSliceAng 0..360, holeSize 1..90)
 * - PR #1341: `<c:grouping>` on LINE charts (`standard` | `stacked` | `percentStacked`)
 * - PR #1342: per-subchart `showLegend: false` in combo charts (`<c:legendEntry>` in CT_Legend order)
 * - PR #1021: manual chart legend layout (`legendLayout` in CT_Legend order, preserving `legendPos` & `0` coords)
 * - pitch-io/PptxGenJS 86f443c5: pie/doughnut `chartPieExplosion` (`<c:explosion>` in CT_PieSer order)
 * - PR #1269: `catAxisOrientation: 'maxMin'` and `valAxisOrientation: 'maxMin'`
 *
 * Run with: `bun test test/backports-charts.test.ts`
 */
import { test } from 'node:test'
import assert from 'node:assert/strict'
import { JSZip } from '@node-projects/jszip'
import { parseXml } from '@rgrove/parse-xml'
import pptxgen from '../src/pptxgen'
import { CHART_TYPE } from '../src/core-enums'
import { makeXmlCharts } from '../src/charts/xml'
import { createShadowElement, resolveShadowOptions } from '../src/charts/utils'
import { assertPptxPackageContracts } from './pptx-contracts'

async function writeZip (pptx: pptxgen): Promise<JSZip> {
	return await JSZip.loadAsync((await pptx.write({ outputType: 'nodebuffer' })) as Buffer)
}

async function readChart (zip: JSZip): Promise<string> {
	const file = zip.file(/ppt\/charts\/chart\d+\.xml$/)[0]
	assert.ok(file, 'missing chart part')
	return await file.async('string')
}

async function readChartEx (zip: JSZip): Promise<string> {
	const file = zip.file(/ppt\/charts\/chartEx\d+\.xml$/)[0]
	assert.ok(file, 'missing chartEx part')
	return await file.async('string')
}

/* ------------------------------------------------------------------------- */
/* 1. NeomaVerwaltung f7cafd46 — OOXML Chart Numeric Clamps                  */
/* ------------------------------------------------------------------------- */

test('chart clamps: barGapWidthPct and barGapDepthPct are capped to 0..500 (ST_GapAmount)', async () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()
	// Boundary values accepted through addChart
	slide.addChart(pptx.ChartType.bar, [{ name: 'A', labels: ['Q1'], values: [10] }], {
		x: 0.5, y: 0.5, w: 4, h: 3, barGapWidthPct: 500,
	})
	slide.addChart(pptx.ChartType.bar, [{ name: 'B', labels: ['Q1'], values: [10] }], {
		x: 5, y: 0.5, w: 4, h: 3, barGapWidthPct: 0,
	})
	// Out-of-range > 500 must not emit > 500
	slide.addChart(pptx.ChartType.bar, [{ name: 'C', labels: ['Q1'], values: [10] }], {
		x: 0.5, y: 3.5, w: 4, h: 3, barGapWidthPct: 800,
	})
	slide.addChart(pptx.ChartType.bar3d, [{ name: 'D', labels: ['Q1'], values: [10] }], {
		x: 5, y: 3.5, w: 4, h: 3, barGapWidthPct: 900, barGapDepthPct: 750,
	})

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const files = zip.file(/ppt\/charts\/chart\d+\.xml$/).sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }))
	const xmls = await Promise.all(files.map(f => f.async('string')))

	assert.ok(xmls[0].includes('<c:gapWidth val="500"/>'), '500 is max valid ST_GapAmount')
	assert.ok(xmls[1].includes('<c:gapWidth val="0"/>'), '0 is min valid ST_GapAmount')
	const gapMatch2 = xmls[2].match(/<c:gapWidth val="(\d+)"\/>/)
	assert.ok(gapMatch2 && Number(gapMatch2[1]) <= 500, `gapWidth must be <= 500, got ${gapMatch2?.[1]}`)
	const gapMatch3 = xmls[3].match(/<c:gapWidth val="(\d+)"\/>/)
	const depthMatch3 = xmls[3].match(/<c:gapDepth val="(\d+)"\/>/)
	assert.ok(gapMatch3 && Number(gapMatch3[1]) <= 500, `bar3D gapWidth must be <= 500, got ${gapMatch3?.[1]}`)
	assert.ok(depthMatch3 && Number(depthMatch3[1]) <= 500, `bar3D gapDepth must be <= 500, got ${depthMatch3?.[1]}`)

	// Direct emitter clamp check (even bypassing addChartDefinition validation)
	const directBar = makeXmlCharts({
		rId: 1,
		data: [{ name: 'S', labels: [['Q1']], values: [1], _dataIndex: 0 }],
		opts: { _type: CHART_TYPE.BAR, barDir: 'col', barGapWidthPct: 999, barOverlapPct: 250 },
	})
	assert.ok(directBar.includes('<c:gapWidth val="500"/>'), 'direct bar gapWidth > 500 clamps to 500')
	assert.ok(directBar.includes('<c:overlap val="100"/>'), 'direct bar overlap > 100 clamps to 100')

	const directBarNeg = makeXmlCharts({
		rId: 1,
		data: [{ name: 'S', labels: [['Q1']], values: [1], _dataIndex: 0 }],
		opts: { _type: CHART_TYPE.BAR3D, barDir: 'col', barGapWidthPct: -50, barGapDepthPct: 800, bar3DShape: 'box' },
	})
	assert.ok(directBarNeg.includes('<c:gapWidth val="0"/>'), 'negative gapWidth clamps to 0')
	assert.ok(directBarNeg.includes('<c:gapDepth val="500"/>'), 'bar3D gapDepth > 500 clamps to 500')
})

test('chart clamps: axis, title, dataTable, legend, dataLabel, and chartEx font sizes clamp to 100..400000', async () => {
	const pptx = new pptxgen()
	pptx.addSlide().addChart(pptx.ChartType.bar3d, [{ name: 'S', labels: ['Q1', 'Q2'], values: [10, 20], dataLabels: ['Custom'] }], {
		x: 0.5, y: 0.5, w: 6, h: 4,
		showTitle: true, title: 'Big', titleFontSize: 9999,
		showCatAxisTitle: true, catAxisTitle: 'Cat', catAxisTitleFontSize: 0.1,
		showValAxisTitle: true, valAxisTitle: 'Val', valAxisTitleFontSize: 5000,
		catAxisLabelFontSize: 0.2,
		valAxisLabelFontSize: 8000,
		serAxisLabelFontSize: 6000,
		showDataTable: true, dataTableFontSize: 0.5,
		showLegend: true, legendFontSize: 7000,
		showValue: true, dataLabelFontSize: 9000,
	})

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const xml = await readChart(zip)
	parseXml(xml)

	const szVals = [...xml.matchAll(/\bsz="(-?\d+)"/g)].map(m => Number(m[1]))
	assert.ok(szVals.length > 0, 'expected sz attributes')
	for (const sz of szVals) {
		assert.ok(sz >= 100 && sz <= 400000, `sz=${sz} outside ST_TextFontSize 100..400000`)
	}
	assert.ok(szVals.includes(400000), 'oversized font sizes should clamp to 400000')
	assert.ok(szVals.includes(100), 'undersized font sizes should clamp to 100')

	// ChartEx title + data label font size clamping
	const pptxEx = new pptxgen()
	pptxEx.addSlide().addChart(pptxEx.ChartType.waterfall, [{ name: 'Flow', labels: ['A', 'B'], values: [10, 20] }], {
		x: 0.5, y: 0.5, w: 6, h: 4,
		showTitle: true, title: 'Ex', titleFontSize: 9999,
		showValue: true, dataLabelFontSize: 0.1,
	})
	const exXml = await readChartEx(await writeZip(pptxEx))
	parseXml(exXml)
	assert.ok(exXml.includes('sz="400000"'), 'chartex titleFontSize > 4000 clamps to 400000')
	assert.ok(exXml.includes('sz="100"'), 'chartex dataLabelFontSize < 1 clamps to 100')
})

test('chart clamps: line widths, marker sizes, alpha, firstSliceAng, and holeSize stay in OOXML range', async () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()
	// Line chart with extreme widths, marker size, and opacity
	slide.addChart(pptx.ChartType.line, [{ name: 'L', labels: ['A', 'B'], values: [1, 2] }], {
		x: 0.5, y: 0.5, w: 4, h: 3,
		lineSize: 9999,
		lineDataSymbolSize: 200,
		lineDataSymbolLineSize: 9999,
		chartColorsOpacity: 250,
		catAxisLineSize: 9999,
		valAxisLineSize: -5,
		catGridLine: { style: 'solid', size: 9999, color: 'CCCCCC' },
		valGridLine: { style: 'solid', size: -3, color: 'CCCCCC' },
		plotArea: { border: { pt: 9999, color: '000000' } },
		chartArea: { border: { pt: -10, color: '000000' } },
	})
	// Scatter chart with extreme opacity, lineSize, marker size
	slide.addChart(pptx.ChartType.scatter, [
		{ name: 'X', values: [1, 2] },
		{ name: 'Y', values: [3, 4] },
	], {
		x: 5, y: 0.5, w: 4, h: 3,
		lineSize: 5000,
		lineDataSymbolSize: 1,
		lineDataSymbolLineSize: 5000,
		chartColorsOpacity: -20,
		dataLabelFontSize: 5000,
	})
	// Bubble chart with extreme opacity, dataBorder, dataLabelFontSize
	slide.addChart(pptx.ChartType.bubble, [
		{ name: 'X', values: [1, 2] },
		{ name: 'Y', values: [3, 4], sizes: [5, 10] },
	], {
		x: 0.5, y: 3.5, w: 4, h: 3,
		chartColorsOpacity: 180,
		dataBorder: { pt: 5000, color: '000000' },
		dataLabelFontSize: 0.1,
	})
	// Doughnut with out-of-range firstSliceAng and holeSize
	slide.addChart(pptx.ChartType.doughnut, [{ name: 'D', labels: ['A', 'B'], values: [40, 60] }], {
		x: 5, y: 3.5, w: 4, h: 3,
		firstSliceAng: 720,
		holeSize: 99,
		dataBorder: { pt: 9999, color: 'FFFFFF' },
		dataLabelFontSize: 9999,
	})

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const files = zip.file(/ppt\/charts\/chart\d+\.xml$/).sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }))
	const xmls = await Promise.all(files.map(f => f.async('string')))

	for (const xml of xmls) {
		parseXml(xml)
		for (const m of xml.matchAll(/<a:ln\b[^>]*\bw="(-?\d+)"/g)) {
			const w = Number(m[1])
			assert.ok(w >= 0 && w <= 20116800, `line width w=${w} outside ST_LineWidth 0..20116800`)
		}
		for (const m of xml.matchAll(/<a:alpha\s+val="(-?\d+)"/g)) {
			const alpha = Number(m[1])
			assert.ok(alpha >= 0 && alpha <= 100000, `alpha=${alpha} outside 0..100000`)
		}
		for (const m of xml.matchAll(/<c:size\s+val="(-?\d+)"/g)) {
			const size = Number(m[1])
			assert.ok(size >= 2 && size <= 72, `marker size=${size} outside ST_MarkerSize 2..72`)
		}
	}

	assert.ok(xmls[0].includes('<c:size val="72"/>'), 'line marker size > 72 clamps to 72')
	assert.ok(xmls[0].includes('w="20116800"'), 'oversized line width clamps to 20116800')
	assert.ok(xmls[0].includes('<a:alpha val="100000"/>'), 'chartColorsOpacity > 100 clamps alpha to 100000')
	assert.ok(xmls[1].includes('<c:size val="2"/>'), 'scatter marker size < 2 clamps to 2')
	assert.ok(xmls[1].includes('<a:alpha val="0"/>'), 'negative chartColorsOpacity clamps alpha to 0')
	assert.ok(xmls[2].includes('<a:alpha val="100000"/>'), 'bubble chartColorsOpacity > 100 clamps alpha to 100000')
	assert.ok(xmls[3].includes('<c:firstSliceAng val="360"/>'), 'firstSliceAng > 360 clamps to 360')
	assert.ok(xmls[3].includes('<c:holeSize val="90"/>'), 'doughnut holeSize > 90 clamps to 90')

	// Shadow opacity clamp in charts/utils.ts
	const shdwOver = createShadowElement(resolveShadowOptions({ type: 'outer', opacity: 2.5, blur: -4, offset: -2 }))
	assert.ok(shdwOver.includes('<a:alpha val="100000"/>'), 'shadow opacity > 1 clamps alpha to 100000')
	assert.ok(shdwOver.includes('blurRad="0"'), 'negative shadow blur clamps to 0')
	assert.ok(shdwOver.includes('dist="0"'), 'negative shadow offset clamps to 0')

	const shdwUnder = createShadowElement(resolveShadowOptions({ type: 'outer', opacity: -0.5 }))
	assert.ok(shdwUnder.includes('<a:alpha val="0"/>'), 'negative shadow opacity clamps alpha to 0')
})

/* ------------------------------------------------------------------------- */
/* 2. PR #1341 — `<c:grouping>` on LINE charts                               */
/* ------------------------------------------------------------------------- */

test('PR #1341: LINE charts emit required <c:grouping> with standard/stacked/percentStacked', async () => {
	const cases: Array<{ barGrouping?: 'standard' | 'stacked' | 'percentStacked' | 'clustered'; expected: string }> = [
		{ barGrouping: undefined, expected: 'standard' },
		{ barGrouping: 'standard', expected: 'standard' },
		{ barGrouping: 'stacked', expected: 'stacked' },
		{ barGrouping: 'percentStacked', expected: 'percentStacked' },
		{ barGrouping: 'clustered', expected: 'standard' },
	]

	for (const { barGrouping, expected } of cases) {
		const pptx = new pptxgen()
		pptx.addSlide().addChart(pptx.ChartType.line, [
			{ name: 'S1', labels: ['Q1', 'Q2'], values: [10, 20] },
			{ name: 'S2', labels: ['Q1', 'Q2'], values: [5, 15] },
		], { x: 1, y: 1, w: 5, h: 3, barGrouping })

		const zip = await writeZip(pptx)
		await assertPptxPackageContracts(zip)
		const xml = await readChart(zip)
		const lineChart = xml.match(/<c:lineChart>[\s\S]*?<\/c:lineChart>/)?.[0] ?? ''
		assert.ok(
			lineChart.startsWith(`<c:lineChart><c:grouping val="${expected}"/><c:varyColors`),
			`expected <c:grouping val="${expected}"/> immediately inside <c:lineChart> for barGrouping=${String(barGrouping)}`,
		)
	}
})

test('PR #1341: combo BAR+LINE chart with clustered barGrouping emits valid standard grouping on LINE subchart', async () => {
	const pptx = new pptxgen()
	pptx.addSlide().addChart([
		{ type: pptx.ChartType.bar, data: [{ name: 'Bars', labels: ['Q1', 'Q2'], values: [10, 20] }], options: {} },
		{ type: pptx.ChartType.line, data: [{ name: 'Trend', labels: ['Q1', 'Q2'], values: [12, 18] }], options: {} },
	], { x: 1, y: 1, w: 6, h: 4, barGrouping: 'clustered' })

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const xml = await readChart(zip)
	const barChart = xml.match(/<c:barChart>[\s\S]*?<\/c:barChart>/)?.[0] ?? ''
	const lineChart = xml.match(/<c:lineChart>[\s\S]*?<\/c:lineChart>/)?.[0] ?? ''
	assert.ok(barChart.includes('<c:grouping val="clustered"/>'), 'bar subchart keeps clustered')
	assert.ok(lineChart.includes('<c:grouping val="standard"/>'), 'line subchart remaps clustered to standard')
	assert.ok(!lineChart.includes('val="clustered"'), 'line subchart must never emit clustered')
})

/* ------------------------------------------------------------------------- */
/* 3. PR #1342 — Per-subchart `showLegend: false` in combo charts            */
/* ------------------------------------------------------------------------- */

test('PR #1342: combo chart emits <c:legendEntry> delete only for subcharts with explicit showLegend: false', async () => {
	const pptx = new pptxgen()
	pptx.addSlide().addChart([
		{
			type: pptx.ChartType.bar,
			data: [
				{ name: 'Bar A', labels: ['Q1', 'Q2'], values: [10, 20] },
				{ name: 'Bar B', labels: ['Q1', 'Q2'], values: [15, 25] },
			],
			// omitted showLegend must NOT hide legend entries
			options: {},
		},
		{
			type: pptx.ChartType.line,
			data: [
				{ name: 'Hidden Line 1', labels: ['Q1', 'Q2'], values: [12, 22] },
				{ name: 'Hidden Line 2', labels: ['Q1', 'Q2'], values: [8, 18] },
			],
			options: { showLegend: false },
		},
		{
			type: pptx.ChartType.line,
			data: [{ name: 'Visible Line', labels: ['Q1', 'Q2'], values: [14, 24] }],
			options: { showLegend: true },
		},
	], { x: 1, y: 1, w: 6, h: 4, showLegend: true, legendPos: 'b', legendFontSize: 11 })

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const xml = await readChart(zip)
	parseXml(xml)

	const legend = xml.match(/<c:legend>[\s\S]*?<\/c:legend>/)?.[0] ?? ''
	assert.ok(legend, 'missing <c:legend>')
	assert.ok(
		legend.includes('<c:legendPos val="b"/><c:legendEntry><c:idx val="2"/><c:delete val="1"/></c:legendEntry><c:legendEntry><c:idx val="3"/><c:delete val="1"/></c:legendEntry><c:overlay val="0"/>'),
		`unexpected legend structure: ${legend}`,
	)
	assert.ok(!legend.includes('<c:idx val="0"/>'), 'omitted showLegend series 0 must not be hidden')
	assert.ok(!legend.includes('<c:idx val="1"/>'), 'omitted showLegend series 1 must not be hidden')
	assert.ok(!legend.includes('<c:idx val="4"/>'), 'showLegend: true series 4 must not be hidden')
})

/* ------------------------------------------------------------------------- */
/* 4. PR #1021 — Manual chart legend layout (`legendLayout`)                 */
/* ------------------------------------------------------------------------- */

test('PR #1021: legendLayout emits <c:layout><c:manualLayout> in CT_Legend order and preserves legendPos and 0 coords', async () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()
	// Full manual layout with explicit 0 coordinates + combo legendEntry + txPr to verify exact CT_Legend XSD order
	slide.addChart([
		{ type: pptx.ChartType.bar, data: [{ name: 'Bars', labels: ['Q1'], values: [10] }], options: {} },
		{ type: pptx.ChartType.line, data: [{ name: 'Ref', labels: ['Q1'], values: [12] }], options: { showLegend: false } },
	], {
		x: 0.5, y: 0.5, w: 5, h: 3,
		showLegend: true,
		legendPos: 'r',
		legendFontSize: 10,
		legendLayout: { x: 0, y: 0, w: 0, h: 0 },
	})

	// Partial manual layout (x & y only)
	slide.addChart(pptx.ChartType.bar, [{ name: 'Sales', labels: ['Q1'], values: [10] }], {
		x: 5.5, y: 0.5, w: 4, h: 3,
		showLegend: true,
		legendPos: 't',
		legendLayout: { x: 0.25, y: 0.05 },
	})

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const files = zip.file(/ppt\/charts\/chart\d+\.xml$/).sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }))
	const xml0 = await files[0].async('string')
	const xml1 = await files[1].async('string')
	parseXml(xml0)
	parseXml(xml1)

	const legend0 = xml0.match(/<c:legend>[\s\S]*?<\/c:legend>/)?.[0] ?? ''
	assert.ok(legend0.includes('<c:legendPos val="r"/>'), 'legendPos must be preserved when legendLayout is set')
	assert.ok(
		legend0.includes('<c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0"/><c:y val="0"/><c:w val="0"/><c:h val="0"/></c:manualLayout></c:layout>'),
		`zero coordinates must be emitted as 0: ${legend0}`,
	)

	// Verify exact ECMA-376 CT_Legend element sequence: legendPos < legendEntry < layout < overlay < txPr
	const iPos = legend0.indexOf('<c:legendPos')
	const iEntry = legend0.indexOf('<c:legendEntry')
	const iLayout = legend0.indexOf('<c:layout>')
	const iOverlay = legend0.indexOf('<c:overlay')
	const iTxPr = legend0.indexOf('<c:txPr>')
	assert.ok(iPos >= 0 && iPos < iEntry && iEntry < iLayout && iLayout < iOverlay && iOverlay < iTxPr, 'CT_Legend child order violated')

	const legend1 = xml1.match(/<c:legend>[\s\S]*?<\/c:legend>/)?.[0] ?? ''
	assert.ok(legend1.includes('<c:legendPos val="t"/>'), 'legendPos preserved on partial layout')
	assert.ok(legend1.includes('<c:x val="0.25"/><c:y val="0.05"/>'), 'partial x/y emitted')
	assert.ok(!legend1.includes('<c:w '), 'omitted w must not be forced')
	assert.ok(!legend1.includes('<c:h '), 'omitted h must not be forced')
})

/* ------------------------------------------------------------------------- */
/* 5. pitch-io 86f443c5 — Pie/doughnut slice explosion (`chartPieExplosion`) */
/* ------------------------------------------------------------------------- */

test('pitch-io 86f443c5: chartPieExplosion emits <c:explosion> in valid CT_PieSer order and clamps 0..1000', async () => {
	const pptx = new pptxgen()
	const slide = pptx.addSlide()
	// Pie with positive explosion
	slide.addChart(pptx.ChartType.pie, [{ name: 'Share', labels: ['A', 'B'], values: [40, 60] }], {
		x: 0.5, y: 0.5, w: 4, h: 3, chartPieExplosion: 25,
	})
	// Doughnut with oversized explosion (clamped to 1000)
	slide.addChart(pptx.ChartType.doughnut, [{ name: 'Share', labels: ['A', 'B'], values: [40, 60] }], {
		x: 5, y: 0.5, w: 4, h: 3, chartPieExplosion: 2500,
	})
	// Pie with 0 and negative explosion (omitted)
	slide.addChart(pptx.ChartType.pie, [{ name: 'Zero', labels: ['A', 'B'], values: [40, 60] }], {
		x: 0.5, y: 3.5, w: 4, h: 3, chartPieExplosion: 0,
	})
	slide.addChart(pptx.ChartType.pie, [{ name: 'Neg', labels: ['A', 'B'], values: [40, 60] }], {
		x: 5, y: 3.5, w: 4, h: 3, chartPieExplosion: -10,
	})

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const files = zip.file(/ppt\/charts\/chart\d+\.xml$/).sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }))
	const xmls = await Promise.all(files.map(f => f.async('string')))

	const pieSer = xmls[0].match(/<c:ser>[\s\S]*?<\/c:ser>/)?.[0] ?? ''
	assert.ok(pieSer.includes('<c:explosion val="25"/>'), 'pie chartPieExplosion=25 missing')
	// ECMA-376 CT_PieSer order: idx -> order -> tx -> spPr -> explosion -> dPt -> dLbls -> cat -> val
	const iSpPrEnd = pieSer.indexOf('</c:spPr>')
	const iExplosion = pieSer.indexOf('<c:explosion val="25"/>')
	const iDPt = pieSer.indexOf('<c:dPt>')
	assert.ok(iSpPrEnd >= 0 && iSpPrEnd < iExplosion && iExplosion < iDPt, 'CT_PieSer <c:explosion> must sit after </c:spPr> and before <c:dPt>')

	assert.ok(xmls[1].includes('<c:explosion val="1000"/>'), 'doughnut chartPieExplosion > 1000 clamps to 1000')
	assert.ok(!xmls[2].includes('<c:explosion'), 'chartPieExplosion=0 must not emit <c:explosion>')
	assert.ok(!xmls[3].includes('<c:explosion'), 'negative chartPieExplosion must not emit <c:explosion>')
})

/* ------------------------------------------------------------------------- */
/* 6. PR #1269 — catAxisOrientation / valAxisOrientation `'maxMin'`          */
/* ------------------------------------------------------------------------- */

test('PR #1269: catAxisOrientation and valAxisOrientation accept maxMin and emit <c:orientation val="maxMin"/>', async () => {
	const pptx = new pptxgen()
	pptx.addSlide().addChart(pptx.ChartType.bar, [{ name: 'Sales', labels: ['Q1', 'Q2'], values: [10, 20] }], {
		x: 1, y: 1, w: 5, h: 3,
		catAxisOrientation: 'maxMin',
		valAxisOrientation: 'maxMin',
	})

	const zip = await writeZip(pptx)
	await assertPptxPackageContracts(zip)
	const xml = await readChart(zip)
	parseXml(xml)

	const catAx = xml.match(/<c:catAx>[\s\S]*?<\/c:catAx>/)?.[0] ?? ''
	const valAx = xml.match(/<c:valAx>[\s\S]*?<\/c:valAx>/)?.[0] ?? ''
	assert.ok(catAx.includes('<c:orientation val="maxMin"/>'), 'catAx must emit maxMin orientation')
	assert.ok(valAx.includes('<c:orientation val="maxMin"/>'), 'valAx must emit maxMin orientation')
})
