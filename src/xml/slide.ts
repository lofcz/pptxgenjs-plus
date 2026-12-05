/**
 * Slide, layout, and master shape-tree rendering.
 */

import {
	ANCHOR,
	DEF_CELL_BORDER,
	DEF_CELL_MARGIN_IN,
	DEF_PRES_LAYOUT_NAME,
	DEF_TEXT_SHADOW,
	EMU,
	OOXML_CHARTEX,
	SHAPE_TYPE,
	SLDNUMFLDID,
	SLIDE_OBJECT_TYPES,
	chartExRequiresNs,
	isChartexType,
} from '../core-enums'
import {
	AudioCdTimeProps,
	BlurProps,
	BorderProps,
	Coord,
	EffectDagProps,
	FillOverlayProps,
	IChartOptsLib,
	ImageAlphaEffectProps,
	ImageRecolorProps,
	ISlideObject,
	ObjectOptions,
	PresLayout,
	PresSlide,
	ReflectionProps,
	SectionProps,
	ShadowProps,
	ShapeLineProps,
	ShapeStyleProps,
	SlideLayout,
	SoftEdgeProps,
	TableCell,
	TableCellProps,
	TableProps,
	TextGlowProps,
} from '../core-interfaces'
import {
	clampAlphaPct,
	clampInt,
	convertRotationDegrees,
	createColorElement,
	createGlowElement,
	encodeXmlEntities,
	fontSizeToSz,
	genXmlColorSelection,
	getSmartParseNumber,
	getUuid,
	inch2Emu,
	positiveExtent,
	resolveGlowOptions,
	valToLineWidth,
	valToPts,
} from '../gen-utils'
import { getImagePixelSize } from '../gen-media'
import { genXmlCreationIdExt, genXmlModIdExt, TABLE_MOD_ID_BASE } from '../gen-revision'
import { genXmlContentPartAlternate, genXmlOfficeAppAlternate } from './content-parts'
import { genXmlHyperlink } from './hyperlink'
import { genXmlLine } from './line'
import { genXmlCNvPr, genXmlCNvSpPr, genXmlLocks } from './non-visual'
import { MC_NS, genXmlNvPrExtLst, genXmlPlaceholder, genXmlTextBody, textRunsHaveOmml } from './text'

function nvPrModIdExt (modId?: number): string {
	return genXmlModIdExt(modId).replace(/^<p:extLst>|<\/p:extLst>$/g, '')
}

function genXmlNvPr (options?: ObjectOptions, phXml = '', extraExts: string[] = []): string {
	const attrs = (options?.isPhoto === true ? ' isPhoto="1"' : '') + (options?.userDrawn === true ? ' userDrawn="1"' : '')
	return `<p:nvPr${attrs}>${phXml}${genXmlNvPrExtLst(options, extraExts)}</p:nvPr>`
}

/**
 * Fallback shape for a chartex graphic frame (`mc:Fallback`).
 *
 * PowerPoint writes a rendered preview picture here, which this library cannot produce without a
 * rasterizer. A locked, non-editable text shape occupying the same box is the closest honest
 * substitute: a consumer that rejects the `mc:Choice` still sees where the chart is and why it is
 * not drawn, and cannot silently edit it into something that no longer matches the chart part.
 */
function genXmlChartExFallback (shapeId: number, slideItemObj: ISlideObject, box: { x: number, y: number, cx: number, cy: number }): string {
	const options = slideItemObj.options ?? {}
	const name = options.objectName ?? 'Chart'
	const message = 'This chart is not available in your version of PowerPoint. Editing this shape or saving this file in a different format will permanently break the chart.'
	// A chart's `title` is the chart title, not the alt-text title `p:cNvPr@title` carries.
	// `noTextEdit` is not optional: an edited fallback would no longer match the chart part.

	return (
		'<p:sp>' +
		'<p:nvSpPr>' +
		`<p:cNvPr id="${shapeId}" name="${encodeXmlEntities(name)}" descr="${encodeXmlEntities(options.altText ?? message)}"/>` +
		'<p:cNvSpPr><a:spLocks noTextEdit="1"/></p:cNvSpPr>' +
		'<p:nvPr/>' +
		'</p:nvSpPr>' +
		`<p:spPr><a:xfrm><a:off x="${box.x}" y="${box.y}"/><a:ext cx="${box.cx}" cy="${box.cy}"/></a:xfrm>` +
		'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
		'<a:solidFill><a:prstClr val="white"/></a:solidFill>' +
		'<a:ln><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr>' +
		'<p:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square"><a:normAutofit/></a:bodyPr><a:lstStyle/>' +
		`<a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>${encodeXmlEntities(message)}</a:t></a:r></a:p>` +
		'</p:txBody>' +
		'</p:sp>'
	)
}

function genXmlCNvPrLinks (click?: { _rId?: number }, hover?: { _rId?: number }): string {
	return (click?._rId ? genXmlHyperlink(click, 'click', 'shape') : '') +
		(hover?._rId ? genXmlHyperlink(hover, 'hover', 'shape') : '')
}

const ImageSizingXml = {
	cover: function (imgSize: { w: number, h: number }, boxDim: { w: number, h: number, x: number, y: number }) {
		const imgRatio = imgSize.h / imgSize.w
		const boxRatio = boxDim.h / boxDim.w
		const isBoxBased = boxRatio > imgRatio
		const width = isBoxBased ? boxDim.h / imgRatio : boxDim.w
		const height = isBoxBased ? boxDim.h : boxDim.w * imgRatio
		const hzPerc = Math.round(1e5 * 0.5 * (1 - boxDim.w / width))
		const vzPerc = Math.round(1e5 * 0.5 * (1 - boxDim.h / height))
		return `<a:srcRect l="${hzPerc}" r="${hzPerc}" t="${vzPerc}" b="${vzPerc}"/><a:stretch><a:fillRect/></a:stretch>`
	},
	contain: function (imgSize: { w: number, h: number }, boxDim: { w: number, h: number, x: number, y: number }) {
		const imgRatio = imgSize.h / imgSize.w
		const boxRatio = boxDim.h / boxDim.w
		const widthBased = boxRatio > imgRatio
		const width = widthBased ? boxDim.w : boxDim.h / imgRatio
		const height = widthBased ? boxDim.w * imgRatio : boxDim.h
		const hzPerc = Math.round(1e5 * 0.5 * (1 - boxDim.w / width))
		const vzPerc = Math.round(1e5 * 0.5 * (1 - boxDim.h / height))
		return `<a:srcRect l="${hzPerc}" r="${hzPerc}" t="${vzPerc}" b="${vzPerc}"/><a:stretch><a:fillRect/></a:stretch>`
	},
	crop: function (imgSize: { w: number, h: number }, boxDim: { w: number, h: number, x: number, y: number }) {
		const l = boxDim.x
		const r = imgSize.w - (boxDim.x + boxDim.w)
		const t = boxDim.y
		const b = imgSize.h - (boxDim.y + boxDim.h)
		const lPerc = Math.round(1e5 * (l / imgSize.w))
		const rPerc = Math.round(1e5 * (r / imgSize.w))
		const tPerc = Math.round(1e5 * (t / imgSize.h))
		const bPerc = Math.round(1e5 * (b / imgSize.h))
		return `<a:srcRect l="${lPerc}" r="${rPerc}" t="${tPerc}" b="${bPerc}"/><a:stretch><a:fillRect/></a:stretch>`
	},
}

/**
 * Create the `a:tblPr` table-style block (banded rows/cols, first/last row/col emphasis, style id)
 * @param {TableProps} opts - table options
 * @return {string} XML
 */
function genXmlTblPr (opts: TableProps): string {
	// ISSUE#1299: PowerPoint accessibility treats `firstRow="1"` as the semantic table header.
	// When headers are repeated via autoPage, mark the first row unless the caller overrides.
	const firstRow = opts.firstRow ?? (opts.autoPageRepeatHeader ? true : undefined)
	const flags: Array<[string, boolean | undefined]> = [
		['firstRow', firstRow],
		['lastRow', opts.lastRow],
		['firstCol', opts.firstCol],
		['lastCol', opts.lastCol],
		['bandRow', opts.bandRow],
		['bandCol', opts.bandCol],
		// ECMA-376 §5.1.6.13: `rtl` on <a:tblPr> lays the table out right-to-left (issue #1291)
		['rtl', opts.rtlMode],
	]
	const attrs = flags
		.filter(([, val]) => typeof val === 'boolean')
		.map(([name, val]) => ` ${name}="${val ? 1 : 0}"`)
		.join('')

	if (!attrs && !opts.tableStyleId) return '<a:tblPr/>'
	// NOTE: `a:tableStyleId` must be the last child of `a:tblPr` per the schema
	return opts.tableStyleId ? `<a:tblPr${attrs}><a:tableStyleId>${encodeXmlEntities(opts.tableStyleId)}</a:tableStyleId></a:tblPr>` : `<a:tblPr${attrs}/>`
}

/**
 * Builds `<p14:trim>` / `<p14:fade>` / `<p14:bmkLst>` children of `<p14:media>` (MS-PPTX §2.3.3.14).
 * Times are ST_UniversalTimeOffset (ms).
 */
function genXmlMediaExtras (opts: ObjectOptions): string {
	let xml = ''
	if (opts.trim && (typeof opts.trim.st === 'number' || typeof opts.trim.end === 'number'))
		xml += `<p14:trim${typeof opts.trim.st === 'number' ? ` st="${Math.round(opts.trim.st)}"` : ''}${typeof opts.trim.end === 'number' ? ` end="${Math.round(opts.trim.end)}"` : ''}/>`
	if (opts.fade && (typeof opts.fade.in === 'number' || typeof opts.fade.out === 'number'))
		xml += `<p14:fade${typeof opts.fade.in === 'number' ? ` in="${Math.round(opts.fade.in)}"` : ''}${typeof opts.fade.out === 'number' ? ` out="${Math.round(opts.fade.out)}"` : ''}/>`
	if (opts.bookmarks && opts.bookmarks.length > 0)
		xml += `<p14:bmkLst>${opts.bookmarks.map(b => `<p14:bmk name="${encodeXmlEntities(b.name)}" time="${Math.round(b.time)}"/>`).join('')}</p14:bmkLst>`
	return xml
}

/**
 * One `a:tcPr` border line (`a:lnL`, `a:lnTlToBr`, ...)
 * - the four edges and the two diagonals share CT_LineProperties, so they share this emitter
 * @param {string} name - element name without the `a:` prefix
 * @param {BorderProps} border - border definition
 * @returns {string} XML
 */
function genXmlCellBorder (name: string, border: BorderProps): string {
	if (border.type === 'none') return `<a:${name}><a:noFill/></a:${name}>`

	const width = border.width ?? border.pt ?? DEF_CELL_BORDER.pt
	const borderTransparency = border.transparency
	const borderAlpha = typeof borderTransparency === 'number'
		? `<a:alpha val="${clampAlphaPct(borderTransparency)}"/>`
		: ''
	return (
		`<a:${name} w="${valToLineWidth(width)}" cap="flat" cmpd="sng" algn="ctr">` +
		`<a:solidFill>${createColorElement(border.color ?? DEF_CELL_BORDER.color, borderAlpha)}</a:solidFill>` +
		`<a:prstDash val="${border.type === 'dash' ? 'sysDash' : 'solid'}"/><a:round/>` +
		'<a:headEnd type="none" w="med" len="med"/><a:tailEnd type="none" w="med" len="med"/>' +
		`</a:${name}>`
	)
}

/**
 * One `a:audioCd` endpoint (`a:st` or `a:end`).
 * - `@track` is required and is an `xsd:unsignedByte`, so it is clamped; `@time` defaults to 0
 */
function genXmlAudioCdTime (tag: string, point?: AudioCdTimeProps): string {
	const track = Math.min(255, Math.max(0, Math.round(point?.track ?? 0)))
	const time = typeof point?.time === 'number' && isFinite(point.time) && point.time > 0 ? ` time="${Math.round(point.time)}"` : ''
	return `<${tag} track="${track}"${time}/>`
}

/**
 * Create a single `a:outerShdw` / `a:innerShdw` element (no `effectLst` wrapper).
 * @note pure - unit conversion must NOT mutate the caller's options (issue #20)
 */
function genXmlShadowElement (shadow: ShadowProps): string {
	const offset = valToPts(shadow.offset ?? 4)
	const angle = Math.round((shadow.angle ?? 270) * 60000)
	const opacity = Math.round((shadow.opacity ?? 0.75) * 100000)
	const color = shadow.color || DEF_TEXT_SHADOW.color
	const colorXml = `<a:srgbClr val="${color}"><a:alpha val="${opacity}"/></a:srgbClr>`

	if (shadow.type === 'preset') {
		if (!shadow.preset) return ''
		return `<a:prstShdw prst="${shadow.preset}" dist="${offset}" dir="${angle}">${colorXml}</a:prstShdw>`
	}

	const type = shadow.type === 'inner' ? 'inner' : 'outer'
	const blur = valToPts(shadow.blur ?? 8)
	const attrs = type === 'outer' ? 'sx="100000" sy="100000" kx="0" ky="0" algn="bl" rotWithShape="0"' : ''

	return `<a:${type}Shdw ${attrs} blurRad="${blur}" dist="${offset}" dir="${angle}">${colorXml}</a:${type}Shdw>`
}

/**
 * Create `a:softEdge` element
 * @note pure - does not mutate caller options
 */
function genXmlSoftEdgeElement (softEdge: SoftEdgeProps): string {
	return `<a:softEdge rad="${valToPts(softEdge.radius)}"/>`
}

/**
 * Create `a:reflection` element (Mona/PPTist subset)
 * @note pure - does not mutate caller options
 */
function genXmlReflectionElement (reflection: ReflectionProps): string {
	const blur = valToPts(reflection.blur ?? 0)
	const dist = valToPts(reflection.distance ?? 0)
	const dir = Math.round((reflection.direction ?? 0) * 60000)
	const stA = Math.round((reflection.opacity ?? 0.5) * 100000)
	const sy = Math.round((reflection.scaleY ?? -1) * 100000)
	return `<a:reflection blurRad="${blur}" stA="${stA}" endA="0" dist="${dist}" dir="${dir}" sy="${sy}" algn="bl" rotWithShape="0"/>`
}

export type ShapeEffectLstOptions = {
	shadow?: ShadowProps
	glow?: TextGlowProps
	softEdge?: SoftEdgeProps
	reflection?: ReflectionProps
	blur?: BlurProps
	fillOverlay?: FillOverlayProps
	effectDag?: EffectDagProps
}

/**
 * Create `a:blur` (ECMA-376 `CT_BlurEffect`). `rad` is EMUs; `grow` omitted unless set.
 */
function genXmlBlurElement (blur: BlurProps): string {
	const rad = valToPts(blur.radius)
	const grow = blur.grow === false ? ' grow="0"' : blur.grow === true ? ' grow="1"' : ''
	return `<a:blur rad="${rad}"${grow}/>`
}

/**
 * Create `a:fillOverlay` (CT_FillOverlayEffect). `@blend` and a fill are both required.
 */
function genXmlFillOverlayElement (overlay: FillOverlayProps): string {
	if (!overlay.blend || !overlay.fill) return ''
	const fill = genXmlColorSelection(overlay.fill)
	return fill ? `<a:fillOverlay blend="${overlay.blend}">${fill}</a:fillOverlay>` : ''
}

/**
 * Create the shape/image effect block (blur + fillOverlay + glow + shadow + reflection + softEdge).
 * Child order follows ECMA-376 `CT_EffectList`: blur, fillOverlay, glow, innerShdw, outerShdw,
 * prstShdw, reflection, softEdge. `effectDag` replaces `effectLst` (EG_EffectProperties choice).
 * @note pure - unit conversion must NOT be written back to the caller's options object (issue #20)
 */
function genXmlEffectLst (opts: ShapeEffectLstOptions): string {
	const parts: string[] = []

	if (opts.blur && typeof opts.blur.radius === 'number') parts.push(genXmlBlurElement(opts.blur))
	if (opts.fillOverlay) {
		const overlay = genXmlFillOverlayElement(opts.fillOverlay)
		if (overlay) parts.push(overlay)
	}

	const resolvedGlow = resolveGlowOptions(opts.glow)
	if (resolvedGlow) parts.push(createGlowElement(resolvedGlow))

	const shadow = opts.shadow
	if (shadow && shadow.type !== 'none') {
		const shadowXml = genXmlShadowElement(shadow)
		if (shadowXml) parts.push(shadowXml)
	}

	if (opts.reflection) parts.push(genXmlReflectionElement(opts.reflection))
	if (opts.softEdge) parts.push(genXmlSoftEdgeElement(opts.softEdge))

	if (!parts.length) return ''
	const xml = parts.join('')
	if (opts.effectDag) return `<a:effectDag type="${opts.effectDag.type === 'tree' ? 'tree' : 'sib'}">${xml}</a:effectDag>`
	return `<a:effectLst>${xml}</a:effectLst>`
}

/**
 * Theme style references for a shape (`p:style`).
 * CT_ShapeStyle requires all four children; an unset property references nothing (`idx="0"` / `none`).
 */
function genXmlShapeStyle (style?: ShapeStyleProps): string {
	if (!style) return ''

	let color = style.color ?? 'accent1'
	if (color === 'phClr') {
		console.warn('[pptxgenjs] `styleRef.color` cannot be `phClr` - it is the placeholder a theme reference resolves, not a color. Using `accent1`.')
		color = 'accent1'
	}
	let fontColor = style.fontColor
	if (fontColor === 'phClr') {
		console.warn('[pptxgenjs] `styleRef.fontColor` cannot be `phClr` - using `lt1`.')
		fontColor = undefined
	}

	const idx = (value?: number): number => (typeof value === 'number' && isFinite(value) && value > 0 ? Math.round(value) : 0)
	const matrixColor = createColorElement(color)
	const fontColorXml = fontColor ? createColorElement(fontColor) : '<a:schemeClr val="lt1"/>'

	return (
		'<p:style>' +
		`<a:lnRef idx="${idx(style.line)}">${matrixColor}</a:lnRef>` +
		`<a:fillRef idx="${idx(style.fill)}">${matrixColor}</a:fillRef>` +
		`<a:effectRef idx="${idx(style.effect)}">${matrixColor}</a:effectRef>` +
		`<a:fontRef idx="${style.font === 'major' || style.font === 'minor' ? style.font : 'none'}">${fontColorXml}</a:fontRef>` +
		'</p:style>'
	)
}

/**
 * Recolor and correction effects for an image's `a:blip`.
 */
function genXmlBlipRecolor (recolor?: ImageRecolorProps): string {
	if (!recolor) return ''
	let xml = ''

	if (Array.isArray(recolor.duotone)) {
		if (recolor.duotone.length === 2) xml += `<a:duotone>${recolor.duotone.map(color => createColorElement(color)).join('')}</a:duotone>`
		else console.warn(`[pptxgenjs] image \`recolor.duotone\` needs exactly two colors - ${recolor.duotone.length} given, effect omitted`)
	}
	if (recolor.grayscale === true) xml += '<a:grayscl/>'

	const bright = typeof recolor.brightness === 'number' && isFinite(recolor.brightness) ? Math.round(Math.min(100, Math.max(-100, recolor.brightness)) * 1000) : undefined
	const contrast = typeof recolor.contrast === 'number' && isFinite(recolor.contrast) ? Math.round(Math.min(100, Math.max(-100, recolor.contrast)) * 1000) : undefined
	if (bright !== undefined || contrast !== undefined) {
		xml += `<a:lum${bright !== undefined ? ` bright="${bright}"` : ''}${contrast !== undefined ? ` contrast="${contrast}"` : ''}/>`
	}

	if (typeof recolor.blackWhiteThreshold === 'number' && isFinite(recolor.blackWhiteThreshold)) {
		xml += `<a:biLevel thresh="${Math.round(Math.min(100, Math.max(0, recolor.blackWhiteThreshold)) * 1000)}"/>`
	}

	if (recolor.colorChange) {
		if (recolor.colorChange.from && recolor.colorChange.to) {
			const useA = recolor.colorChange.useAlpha === false ? ' useA="0"' : ''
			xml += `<a:clrChange${useA}><a:clrFrom>${createColorElement(recolor.colorChange.from)}</a:clrFrom><a:clrTo>${createColorElement(recolor.colorChange.to)}</a:clrTo></a:clrChange>`
		} else {
			console.warn('[pptxgenjs] image `recolor.colorChange` needs both `from` and `to` - effect omitted')
		}
	}

	return xml
}

/**
 * Alpha + recolor effects for an image's `a:blip`.
 */
function genXmlBlipEffects (transparency?: number, alpha?: ImageAlphaEffectProps, recolor?: ImageRecolorProps): string {
	let xml = transparency ? `<a:alphaModFix amt="${clampAlphaPct(transparency)}"/>` : ''
	xml += genXmlBlipRecolor(recolor)
	if (!alpha) return xml
	if (typeof alpha.replace === 'number' && isFinite(alpha.replace)) xml += `<a:alphaRepl a="${Math.round(Math.min(100, Math.max(0, alpha.replace)) * 1000)}"/>`
	if (alpha.invert === true) xml += '<a:alphaInv/>'
	if (alpha.floor === true) xml += '<a:alphaFloor/>'
	if (alpha.ceiling === true) xml += '<a:alphaCeiling/>'
	return xml
}

/** Shape id → layout box used to auto-size connectors (ZentoSoft) */
type ShapeIdCoord = { id: number, objectName?: string, position: { x?: Coord, y?: Coord, w?: Coord, h?: Coord } }

function findShapeCoord (list: ShapeIdCoord[], id: number | undefined): ShapeIdCoord | undefined {
	if (id == null) return undefined
	return list.find(el => el.id === id)
}

/** Anchor point on a box in inches (numeric positions only) */
function anchorPointInches (
	box: { x?: Coord, y?: Coord, w?: Coord, h?: Coord },
	anchorPos: number | undefined
): { x: number, y: number } | undefined {
	const bx = Number(box.x)
	const by = Number(box.y)
	const bw = Number(box.w)
	const bh = Number(box.h)
	if ([bx, by, bw, bh].some(n => Number.isNaN(n))) return undefined

	switch (anchorPos) {
		case ANCHOR.TOP:
			return { x: bx + bw / 2, y: by }
		case ANCHOR.BOTTOM:
			return { x: bx + bw / 2, y: by + bh }
		case ANCHOR.LEFT:
			return { x: bx, y: by + bh / 2 }
		case ANCHOR.RIGHT:
			return { x: bx + bw, y: by + bh / 2 }
		default:
			return undefined
	}
}

/**
 * When a connector references shapes with numeric inch positions + rect anchors,
 * compute the line's x/y/w/h and flip flags (ZentoSoft auto-layout).
 */
function resolveConnectorObjectNames (line: ShapeLineProps, coordinates: ShapeIdCoord[]): void {
	if (line._sourceName) {
		const found = coordinates.find(item => item.objectName === line._sourceName)
		if (found) line.sourceId = found.id
		else console.warn(`[pptxgenjs] connector start shape "${line._sourceName}" not found - attachment omitted`)
	}
	if (line._targetName) {
		const found = coordinates.find(item => item.objectName === line._targetName)
		if (found) line.targetId = found.id
		else console.warn(`[pptxgenjs] connector end shape "${line._targetName}" not found - attachment omitted`)
	}
}

function applyConnectorAutoLayout (
	line: ShapeLineProps,
	coordinates: ShapeIdCoord[],
	presLayout: PresLayout
): { x: number, y: number, cx: number, cy: number, flipH: boolean, flipV: boolean } | undefined {
	const source = findShapeCoord(coordinates, line.sourceId)
	const target = findShapeCoord(coordinates, line.targetId)
	if (!source || !target) return undefined

	const start = anchorPointInches(source.position, line.sourceAnchorPos)
	const end = anchorPointInches(target.position, line.targetAnchorPos)
	if (!start || !end) return undefined

	let x = start.x
	let y = start.y
	let cx: number
	let cy: number
	let flipH = false
	let flipV = false

	if (end.x >= x) {
		cx = end.x - x
	} else {
		flipH = true
		cx = x - end.x
		x = end.x
	}
	if (end.y >= y) {
		cy = end.y - y
	} else {
		flipV = true
		cy = y - end.y
		y = end.y
	}

	return {
		x: getSmartParseNumber(x, 'X', presLayout),
		y: getSmartParseNumber(y, 'Y', presLayout),
		cx: getSmartParseNumber(cx, 'X', presLayout),
		cy: getSmartParseNumber(cy, 'Y', presLayout),
		flipH,
		flipV,
	}
}

/**
 * DrawingML `a:ext` uses ST_PositiveCoordinate, so extents cannot be negative.
 * Lines treat w/h as endpoint deltas: fold a negative axis into the offset and
 * flip that axis so the same endpoints (and therefore head/tail arrows) remain.
 */
function normalizeLineExtents (
	x: number,
	y: number,
	cx: number,
	cy: number,
	flipH: boolean,
	flipV: boolean
): { x: number, y: number, cx: number, cy: number, flipH: boolean, flipV: boolean } {
	if (cx < 0) {
		x += cx
		cx = -cx
		flipH = !flipH
	}
	if (cy < 0) {
		y += cy
		cy = -cy
		flipV = !flipV
	}
	return { x, y, cx, cy, flipH, flipV }
}

function resolveShapeId (options: ObjectOptions | undefined, idx: number, usedIds: Set<number>): number {
	const requested = options?.sId
	let shapeId = requested != null ? requested : idx + 2
	if (requested != null) {
		if (usedIds.has(shapeId)) {
			throw new Error(`sId ${shapeId} is already in use on this slide — object/shape ids must be unique`)
		}
	} else {
		while (usedIds.has(shapeId)) shapeId++
	}
	usedIds.add(shapeId)
	return shapeId
}

/** Next unused `p:cNvPr@id` (ECMA-376 §5.1.2.1.9 `CT_NonVisualDrawingProps`). Slide-number used to hardcode 25 (SCV-Soft 9f66206). */
function nextUnusedShapeId (usedIds: Set<number>, start = 2): number {
	let shapeId = start
	while (usedIds.has(shapeId)) shapeId++
	usedIds.add(shapeId)
	return shapeId
}

/**
 * DrawingML `a:custGeom` (ECMA-376 §5.1.11.5).
 * `pathW`/`pathH` mean coordinates are already in the path EMU space (SVG-derived paths).
 */
function genCustGeomXml (slideItemObj: ISlideObject, cx: number, cy: number, slide: PresSlide | SlideLayout): string {
	const opts = slideItemObj.options
	const pathArrays = opts?.paths?.length ? opts.paths : (opts?.points ? [opts.points] : [])
	const pathW = opts?.pathW ?? cx
	const pathH = opts?.pathH ?? cy
	const rawEmu = typeof opts?.pathW === 'number'
	const emuX = (v: Coord | undefined): number => rawEmu ? Math.round(Number(v) || 0) : getSmartParseNumber(v ?? 0, 'X', slide._presLayout)
	const emuY = (v: Coord | undefined): number => rawEmu ? Math.round(Number(v) || 0) : getSmartParseNumber(v ?? 0, 'Y', slide._presLayout)

	let xml = '<a:custGeom><a:avLst /><a:gdLst></a:gdLst><a:ahLst /><a:cxnLst></a:cxnLst>'
	xml += '<a:rect l="l" t="t" r="r" b="b" />'
	xml += '<a:pathLst>'
	for (const points of pathArrays) {
		xml += `<a:path w="${positiveExtent(pathW)}" h="${positiveExtent(pathH)}">`
		points?.forEach((point, i) => {
			if ('curve' in point) {
				switch (point.curve.type) {
					case 'arc':
						xml += `<a:arcTo hR="${emuY(point.curve.hR)}" wR="${emuX(point.curve.wR)}" stAng="${convertRotationDegrees(point.curve.stAng)}" swAng="${convertRotationDegrees(point.curve.swAng)}" />`
						break
					case 'cubic':
						xml += `<a:cubicBezTo><a:pt x="${emuX(point.curve.x1)}" y="${emuY(point.curve.y1)}" /><a:pt x="${emuX(point.curve.x2)}" y="${emuY(point.curve.y2)}" /><a:pt x="${emuX(point.x)}" y="${emuY(point.y)}" /></a:cubicBezTo>`
						break
					case 'quadratic':
						xml += `<a:quadBezTo><a:pt x="${emuX(point.curve.x1)}" y="${emuY(point.curve.y1)}" /><a:pt x="${emuX(point.x)}" y="${emuY(point.y)}" /></a:quadBezTo>`
						break
					default:
						break
				}
			} else if ('close' in point) {
				xml += '<a:close />'
			} else if (point.moveTo || i === 0) {
				xml += `<a:moveTo><a:pt x="${emuX(point.x)}" y="${emuY(point.y)}" /></a:moveTo>`
			} else {
				xml += `<a:lnTo><a:pt x="${emuX(point.x)}" y="${emuY(point.y)}" /></a:lnTo>`
			}
		})
		xml += '</a:path>'
	}
	xml += '</a:pathLst></a:custGeom>'
	return xml
}

/**
 * Transforms a slide or slideLayout to resulting XML string - Creates `ppt/slide*.xml`
 * @param {PresSlide|SlideLayout} slideObject - slide object created within createSlideObject
 * @return {string} XML string with <p:cSld> as the root
 */
/**
 * Resolve section/summary zoom `zoomSectionTitle` to the section's stable GUID (`zoomSectionId`).
 * Throws if the named section doesn't exist, since a dangling anchor produces a repair prompt.
 */
export function resolveZoomSections (slide: PresSlide, sections?: SectionProps[]): void {
	const resolveTitle = (title: string): string => {
		const sect = (sections ?? []).find(s => s.title === title)
		if (!sect) throw new Error(`addZoom() error: no section named "${title}" — call addSection({ title }) first`)
		if (!sect._id) sect._id = getUuid('xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx')
		return `{${sect._id}}`
	}
	;(slide._slideObjects ?? []).forEach(obj => {
		if (obj._type !== SLIDE_OBJECT_TYPES.zoom || obj.zoomKind === 'slide') return
		if (obj.zoomSectionTitle) obj.zoomSectionId = resolveTitle(obj.zoomSectionTitle)
		if (obj.zoomSectionTitles && obj.zoomSectionTitles.length > 0) {
			obj.zoomSectionIds = obj.zoomSectionTitles.map(resolveTitle)
		}
	})
}

export function slideObjectToXml (slide: PresSlide | SlideLayout): string {
	let strSlideXml: string = slide._name ? `<p:cSld name="${encodeXmlEntities(slide._name)}">` : '<p:cSld>'

	// STEP 1: Add background color/image (ensure only a single `<p:bg>` tag is created, ex: when master-baskground has both `color` and `path`)
	if (slide._bkgdImgRid) {
		const bkgdEffects = genXmlBlipRecolor(slide.background?.recolor)
		strSlideXml += `<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId${slide._bkgdImgRid}">${bkgdEffects || '<a:lum/>'}</a:blip><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>`
	} else if (
		slide.background?.color ||
		(slide.background?.type === 'gradient' && slide.background.gradient) ||
		(slide.background?.type === 'linearGradient' && (slide.background.stops?.length ?? 0) >= 2)
	) {
		// NOTE: `<a:effectLst/>` is required by PowerPoint (matches image-bg path above); omitting it triggers the repair dialog
		strSlideXml += `<p:bg><p:bgPr>${genXmlColorSelection(slide.background)}<a:effectLst/></p:bgPr></p:bg>`
	} else if (!slide.bkgd && slide._name && slide._name === DEF_PRES_LAYOUT_NAME) {
		// NOTE: Default [white] background is needed on slideMaster1.xml to avoid gray background in Keynote (and Finder previews)
		strSlideXml += '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
	}

	// STEP 2: Continue slide by starting spTree node
	strSlideXml += '<p:spTree>'
	strSlideXml += '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
	strSlideXml += '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
	strSlideXml += '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'

	// STEP 3: Loop over all Slide.data objects and add them to this slide
	const usedShapeIds = new Set<number>()
	const shapeCoordinates: ShapeIdCoord[] = []
	const renderObject = (slideItemObj: ISlideObject, idx: number): string => {
		let strSlideXml = ''
		let x = 0
		let y = 0
		let cx = getSmartParseNumber('75%', 'X', slide._presLayout)
		let cy = 0
		let placeholderObj: ISlideObject | undefined
		let locationAttr = ''
		let arrTabRows: TableCell[][] = []
		let objTabOpts: ObjectOptions = {}
		slideItemObj.options = slideItemObj.options || {}
		const shapeId = resolveShapeId(slideItemObj.options, idx, usedShapeIds)
		// Keep resolved id on options so animations / later passes can target the same cNvPr id
		slideItemObj.options.sId = shapeId
		shapeCoordinates.push({
			id: shapeId,
			objectName: slideItemObj.options.objectName,
			position: {
				x: slideItemObj.options.x,
				y: slideItemObj.options.y,
				w: slideItemObj.options.w,
				h: slideItemObj.options.h,
			},
		})
		let intColCnt = 0
		let cellOpts: TableCellProps | undefined
		let strXml = ''
		const sizing: ObjectOptions['sizing'] = slideItemObj.options?.sizing
		const rounding = slideItemObj.options?.rounding

		if (
			'_slideLayout' in slide &&
			slide._slideLayout?._slideObjects !== undefined &&
			slideItemObj.options &&
			slideItemObj.options.placeholder
		) {
			placeholderObj = slide._slideLayout._slideObjects.filter(
				(object: ISlideObject) => object.options?.placeholder === slideItemObj.options?.placeholder
			)[0]
		}

		// A: Geometry — connectors may auto-size from source/target shape boxes (ZentoSoft)
		if (slideItemObj.options.line?.isConnector) {
			resolveConnectorObjectNames(slideItemObj.options.line, shapeCoordinates)
		}
		const connectorLayout =
			slideItemObj.options.line?.isConnector
				? applyConnectorAutoLayout(slideItemObj.options.line, shapeCoordinates, slide._presLayout)
				: undefined

		if (connectorLayout) {
			x = connectorLayout.x
			y = connectorLayout.y
			cx = connectorLayout.cx
			cy = connectorLayout.cy
			slideItemObj.options.flipH = connectorLayout.flipH
			slideItemObj.options.flipV = connectorLayout.flipV
		} else {
			if (typeof slideItemObj.options.x !== 'undefined') x = getSmartParseNumber(slideItemObj.options.x, 'X', slide._presLayout)
			if (typeof slideItemObj.options.y !== 'undefined') y = getSmartParseNumber(slideItemObj.options.y, 'Y', slide._presLayout)
			if (typeof slideItemObj.options.w !== 'undefined') cx = getSmartParseNumber(slideItemObj.options.w, 'X', slide._presLayout)
			if (typeof slideItemObj.options.h !== 'undefined') cy = getSmartParseNumber(slideItemObj.options.h, 'Y', slide._presLayout)
		}

		// Set w/h now that smart parse is done.
		// `getSmartParseNumber` guesses units per-value (<100=inches, >=100=EMU), so `w:2899, h:97` mixes EMU
		// and inches. The sizing fns only use imgSize for a *ratio*, so normalize to a common unit before they
		// corrupt `srcRect` with a garbage aspect (issue #1286). Frame `cx`/`cy` below keep their own values.
		let imgWidth = cx
		let imgHeight = cy
		if (slideItemObj.options?.sizing?.type) {
			// `getSmartParseNumber` guesses units per-value (<100=inches, >=100=EMU), so `w:2899, h:97` mixes
			// EMU and inches and corrupts the sizing aspect/`srcRect` (issue #1286). boxDim is always EMU, so
			// coerce both image dims to EMU: whichever raw value was taken as inches (<100) is re-read as EMU.
			const rawW = slideItemObj.options.w
			const rawH = slideItemObj.options.h
			if (typeof rawW === 'number' && rawW < 100 && typeof rawH === 'number' && rawH >= 100) imgWidth = rawW
			else if (typeof rawH === 'number' && rawH < 100 && typeof rawW === 'number' && rawW >= 100) imgHeight = rawH
		}

		// Inherit placeholder geometry only for axes the caller did not set (fujita-h d7e3e93).
		// addImage always writes x/y/w/h defaults, so `_explicit*` distinguishes unset vs explicit.
		if (placeholderObj) {
			if (!slideItemObj.options._explicitX && (placeholderObj.options?.x || placeholderObj.options?.x === 0)) x = getSmartParseNumber(placeholderObj.options?.x, 'X', slide._presLayout)
			if (!slideItemObj.options._explicitY && (placeholderObj.options?.y || placeholderObj.options?.y === 0)) y = getSmartParseNumber(placeholderObj.options?.y, 'Y', slide._presLayout)
			if (!slideItemObj.options._explicitW && (placeholderObj.options?.w || placeholderObj.options?.w === 0)) cx = getSmartParseNumber(placeholderObj.options?.w, 'X', slide._presLayout)
			if (!slideItemObj.options._explicitH && (placeholderObj.options?.h || placeholderObj.options?.h === 0)) cy = getSmartParseNumber(placeholderObj.options?.h, 'Y', slide._presLayout)
			// Re-sync the image frame: imgWidth/imgHeight were snapshotted from cx/cy before this block, so a
			// placeholder's w/h would otherwise be lost and the frame stay at the 1x1 default (issue #996).
			imgWidth = cx
			imgHeight = cy
		}
		let flipH = !!slideItemObj.options.flipH
		let flipV = !!slideItemObj.options.flipV
		if (slideItemObj.shape === SHAPE_TYPE.LINE) {
			const line = normalizeLineExtents(x, y, cx, cy, flipH, flipV)
			x = line.x
			y = line.y
			cx = line.cx
			cy = line.cy
			flipH = line.flipH
			flipV = line.flipV
		}
		// Clamp extents to ST_PositiveCoordinate (>= 0) after line flip so lines keep negative endpoint deltas
		if (cx < 0 || cy < 0) {
			console.warn(`[pptxgenjs] negative size on ${slideItemObj._type}${slideItemObj.options.objectName ? ` "${slideItemObj.options.objectName}"` : ''} - w/h cannot be negative, clamped to 0`)
		}
		cx = positiveExtent(cx)
		cy = positiveExtent(cy)
		imgWidth = positiveExtent(imgWidth)
		imgHeight = positiveExtent(imgHeight)
		if (flipH) locationAttr += ' flipH="1"'
		if (flipV) locationAttr += ' flipV="1"'
		if (slideItemObj.options.rotate) locationAttr += ` rot="${convertRotationDegrees(slideItemObj.options.rotate)}"`

		// B: Add OBJECT to the current Slide
		switch (slideItemObj._type) {
			case SLIDE_OBJECT_TYPES.table: {
				arrTabRows = slideItemObj.arrTabRows ?? []
				objTabOpts = slideItemObj.options
				intColCnt = 0

				// Calc number of columns
				// NOTE: Cells may have a colspan, so merely taking the length of the [0] (or any other) row is not
				// ....: sufficient to determine column count. Therefore, check each cell for a colspan and total cols as reqd
				arrTabRows[0].forEach(cell => {
					cellOpts = cell.options
					intColCnt += cellOpts?.colspan ? Number(cellOpts.colspan) : 1
				})

				// STEP 1: Start Table XML
				// NOTE: Non-numeric cNvPr id values will trigger "presentation needs repair" type warning in MS-PPT-2013
				// Use the shared slide allocator — `intTableNum * slideNum + 1` collided with `idx + 2` (gitbrent/PptxGenJS#1532)
				strXml = '<p:graphicFrame><p:nvGraphicFramePr>' + genXmlCNvPr(shapeId, String(slideItemObj.options.objectName ?? ''), slideItemObj.options)
				// When the table binds to a master/layout placeholder, emit `<p:ph type="tbl"/>` (ECMA-376 §4.4.1.33, issue #856)
				const tblPh = placeholderObj ? genXmlPlaceholder(placeholderObj, slideItemObj.options) : ''
				// MS-PPTX §2.3.1.19: each p14:modId must be unique on the slide (not a constant).
				const tableModId = typeof slideItemObj.options.modId === 'number' ? slideItemObj.options.modId : TABLE_MOD_ID_BASE + idx
				strXml +=
					`<p:cNvGraphicFramePr>${genXmlLocks('a:graphicFrameLocks', slideItemObj.options.lock, ' noGrp="1"')}</p:cNvGraphicFramePr>` +
					`  ${genXmlNvPr(slideItemObj.options, tblPh, [nvPrModIdExt(tableModId)])}` +
					'</p:nvGraphicFramePr>'
				strXml += `<p:xfrm><a:off x="${x || (x === 0 ? 0 : EMU)}" y="${y || (y === 0 ? 0 : EMU)}"/><a:ext cx="${cx || (cx === 0 ? 0 : EMU)}" cy="${cy || EMU
				}"/></p:xfrm>`
				strXml += '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
				// NOTE: banding/emphasis only renders when a table style is applied - either `tableStyleId` here or a theme default
				strXml += `<a:tbl>${genXmlTblPr(objTabOpts as TableProps)}`

				// STEP 2: Set column widths
				// Evenly distribute cols/rows across size provided when applicable (calc them if only overall dimensions were provided)
				// A: Col widths provided?
				// B: Table Width provided without colW? Then distribute cols
				if (Array.isArray(objTabOpts.colW)) {
					strXml += '<a:tblGrid>'
					for (let col = 0; col < intColCnt; col++) {
						let w = inch2Emu(objTabOpts.colW[col])
						if (w == null || isNaN(w)) {
							w = (typeof slideItemObj.options.w === 'number' ? slideItemObj.options.w : 1) / intColCnt
						}
						strXml += `<a:gridCol w="${positiveExtent(w)}"/>`
					}
					strXml += '</a:tblGrid>'
				} else {
					let intColW = objTabOpts.colW ? objTabOpts.colW : EMU
					if (slideItemObj.options.w && !objTabOpts.colW) intColW = Math.round((typeof slideItemObj.options.w === 'number' ? slideItemObj.options.w : 1) / intColCnt)
					strXml += '<a:tblGrid>'
					for (let colw = 0; colw < intColCnt; colw++) {
						strXml += `<a:gridCol w="${positiveExtent(intColW)}"/>`
					}
					strXml += '</a:tblGrid>'
				}

				// STEP 3: Build our row arrays into an actual grid to match the XML we will be building next (ISSUE #36)
				// Note row arrays can arrive "lopsided" as in row1:[1,2,3] row2:[3] when first two cols rowspan!,
				// so a simple loop below in XML building wont suffice to build table correctly.
				// We have to build an actual grid now
				/*
					EX: (A0:rowspan=3, B1:rowspan=2, C1:colspan=2)

					/------|------|------|------\
					|  A0  |  B0  |  C0  |  D0  |
					|      |  B1  |  C1  |      |
					|      |      |  C2  |  D2  |
					\------|------|------|------/
				*/
				// A: add _hmerge cell for colspan. should reserve rowspan
				arrTabRows.forEach(cells => {
					for (let cIdx = 0; cIdx < cells.length;) {
						const cell = cells[cIdx]
						const colspan = cell.options?.colspan
						const rowspan = cell.options?.rowspan
						if (colspan && colspan > 1) {
							const vMergeCells = new Array(colspan - 1).fill(undefined).map(() => {
								return { _type: SLIDE_OBJECT_TYPES.tablecell, options: { rowspan }, _hmerge: true } as const
							})
							cells.splice(cIdx + 1, 0, ...vMergeCells)
							cIdx += colspan
						} else {
							cIdx += 1
						}
					}
				})
				// B: add _vmerge cell for rowspan. should reserve colspan/_hmerge
				arrTabRows.forEach((cells, rIdx) => {
					const nextRow = arrTabRows[rIdx + 1]
					if (!nextRow) return
					cells.forEach((cell, cIdx) => {
						const rowspan = cell._rowContinue || cell.options?.rowspan
						const colspan = cell.options?.colspan
						const _hmerge = cell._hmerge
						if (rowspan && rowspan > 1) {
							const hMergeCell = { _type: SLIDE_OBJECT_TYPES.tablecell, options: { colspan }, _rowContinue: rowspan - 1, _vmerge: true, _hmerge } as const
							nextRow.splice(cIdx, 0, hMergeCell)
						}
					})
				})

				// STEP 4: Build table rows/cells
				arrTabRows.forEach((cells, rIdx) => {
					const itemOpts: ObjectOptions = slideItemObj.options ?? {}
					// A: Table Height provided without rowH? Then distribute rows
					let intRowH = 0 // IMPORTANT: Default must be zero for auto-sizing to work
					// `rowH` is either one value for every row or a per-row array; `inch2Emu` resolves inches, EMU and unit-suffixed strings alike
					const rowHOpt = Array.isArray(objTabOpts.rowH) ? objTabOpts.rowH[rIdx] : objTabOpts.rowH
					const rowHEmu = rowHOpt ? inch2Emu(rowHOpt) : NaN
					if (!isNaN(rowHEmu)) intRowH = rowHEmu
					else if (itemOpts.cy || itemOpts.h) {
						intRowH = Math.round(
							(itemOpts.h ? inch2Emu(itemOpts.h) : typeof itemOpts.cy === 'number' ? itemOpts.cy : 1) /
							arrTabRows.length
						)
					}

					// B: Start row
					strXml += `<a:tr h="${positiveExtent(intRowH)}">`

					// C: Loop over each CELL
					cells.forEach(cellObj => {
						const cell: TableCell = cellObj

						const cellSpanAttrs = {
							rowSpan: (cell.options?.rowspan ?? 0) > 1 ? cell.options?.rowspan : undefined,
							gridSpan: (cell.options?.colspan ?? 0) > 1 ? cell.options?.colspan : undefined,
							vMerge: cell._vmerge ? 1 : undefined,
							hMerge: cell._hmerge ? 1 : undefined,
						}
						let cellSpanAttrStr = Object.keys(cellSpanAttrs)
							.map(k => [k, cellSpanAttrs[k]])
							.filter(([, v]) => !!v)
							.map(([k, v]) => `${String(k)}="${String(v)}"`)
							.join(' ')
						if (cellSpanAttrStr) cellSpanAttrStr = ' ' + cellSpanAttrStr

						// 1: COLSPAN/ROWSPAN: Add dummy cells for any active colspan/rowspan
						if (cell._hmerge || cell._vmerge) {
							strXml += `<a:tc${cellSpanAttrStr}><a:tcPr/></a:tc>`
							return
						}

						// 2: OPTIONS: Build/set cell options
						const cellOpts = cell.options || {}
						cell.options = cellOpts

						// B: Inherit some options from table when cell options dont exist
						// @see: http://officeopenxml.com/drwTableCellProperties-alignment.php
						;['align', 'bold', 'border', 'color', 'fill', 'fontFace', 'fontSize', 'lang', 'margin', 'textDirection', 'vert', 'underline', 'valign'].forEach(name => {
							if (objTabOpts[name] && !cellOpts[name] && cellOpts[name] !== 0) cellOpts[name] = objTabOpts[name]
						})

						const cellValign = cellOpts.valign
							? ` anchor="${cellOpts.valign.replace(/^c$/i, 'ctr').replace(/^m(id(dle)?)?$/i, 'ctr').replace(/^center$/i, 'ctr').replace(/^top$/i, 't').replace(/^b(tm|ottom)$/i, 'b')}"`
							: ''
							// `vert` = Martin-N alias of `textDirection`
						const cellDir = cellOpts.textDirection || cellOpts.vert
						const cellTextDir = (cellDir && cellDir !== 'horz') ? ` vert="${cellDir}"` : ''

						let fillColor =
							cell._optImp?.fill?.color
								? cell._optImp.fill.color
								: cell._optImp?.fill && typeof cell._optImp.fill === 'string'
									? cell._optImp.fill
									: ''
						fillColor = fillColor || cellOpts.fill ? cellOpts.fill : ''
						let cellFill: string
						if (cellOpts._fillRid) {
							const fillRel = (slide._relsMedia || []).find(rel => rel.rId === cellOpts._fillRid)
							if (fillRel?.extn === 'svg') {
								const pngRid = (cellOpts._fillRid ?? 0) - 1
								cellFill = `<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId${pngRid}"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId${cellOpts._fillRid}"/></a:ext></a:extLst></a:blip><a:stretch><a:fillRect/></a:stretch></a:blipFill>`
							} else {
								cellFill = `<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId${cellOpts._fillRid}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`
							}
						} else {
							cellFill = fillColor ? genXmlColorSelection(fillColor) : ''
						}

						let cellMargin = cellOpts.margin === 0 || cellOpts.margin ? cellOpts.margin : DEF_CELL_MARGIN_IN
						if (!Array.isArray(cellMargin) && typeof cellMargin === 'number') cellMargin = [cellMargin, cellMargin, cellMargin, cellMargin]
						// Guard against non-number/non-array margins (e.g. object/string) which otherwise yield marL="NaN" and trigger PowerPoint repair
						if (!Array.isArray(cellMargin)) cellMargin = DEF_CELL_MARGIN_IN as [number, number, number, number]
						cellMargin = (cellMargin as number[]).map(v => (typeof v === 'number' && isFinite(v) ? v : 0)) as [number, number, number, number]
						/** FUTURE: DEPRECATED:
						 * - Backwards-Compat: Oops! Discovered we were still using points for cell margin before v3.8.0 (UGH!)
						 * - We cant introduce a breaking change before v4.0, so...
						 */
						const cellMarginXml = cellMargin[0] >= 1
							? ` marL="${valToPts(cellMargin[3])}" marR="${valToPts(cellMargin[1])}" marT="${valToPts(cellMargin[0])}" marB="${valToPts(
								cellMargin[2]
							)}"`
							: ` marL="${inch2Emu(cellMargin[3])}" marR="${inch2Emu(cellMargin[1])}" marT="${inch2Emu(cellMargin[0])}" marB="${inch2Emu(
								cellMargin[2]
							)}"`

						const cellOverflow = cellOpts.horzOverflow === 'overflow' || cellOpts.horzOverflow === 'clip' ? ` horzOverflow="${cellOpts.horzOverflow}"` : ''
						const cellAnchorCtr = cellOpts.anchorCtr === true ? ' anchorCtr="1"' : ''

						// 4: Set CELL content and properties ==================================
						strXml += `<a:tc${cellSpanAttrStr}>${genXmlTextBody(cell)}<a:tcPr${cellMarginXml}${cellValign}${cellTextDir}${cellAnchorCtr}${cellOverflow}>`
						// strXml += `<a:tc${cellColspan}${cellRowspan}>${genXmlTextBody(cell)}<a:tcPr${cellMarginXml}${cellValign}${cellTextDir}>`
						// FIXME: 20200525: ^^^
						// <a:tcPr marL="38100" marR="38100" marT="38100" marB="38100" vert="vert270">

						// 5: Borders: Add any borders
						if (cellOpts.border && Array.isArray(cellOpts.border)) {
							const border = cellOpts.border
							// NOTE: *** IMPORTANT! *** LRTB order matters! (Reorder a line below to watch the borders go wonky in MS-PPT-2013!!)
							;[
								{ idx: 3, name: 'lnL' },
								{ idx: 1, name: 'lnR' },
								{ idx: 0, name: 'lnT' },
								{ idx: 2, name: 'lnB' },
							].forEach(obj => { strXml += genXmlCellBorder(obj.name, border[obj.idx]) })
						}

						// 5b: Diagonals follow the four edges in the CT_TableCellProperties sequence, and are
						// written only when asked for - unlike the edges, which are always emitted as a set
						if (cellOpts.borderDiagonalDown) strXml += genXmlCellBorder('lnTlToBr', cellOpts.borderDiagonalDown)
						if (cellOpts.borderDiagonalUp) strXml += genXmlCellBorder('lnBlToTr', cellOpts.borderDiagonalUp)

						// 5c: `a:cell3D` follows the diagonals and precedes the fill
						if (cellOpts.cell3D) {
							const cell3D = cellOpts.cell3D
							const bevel = cell3D.bevel ?? {}
							let bevelAttrs = ''
							if (typeof bevel.width === 'number' && isFinite(bevel.width) && bevel.width >= 0) bevelAttrs += ` w="${inch2Emu(bevel.width)}"`
							if (typeof bevel.height === 'number' && isFinite(bevel.height) && bevel.height >= 0) bevelAttrs += ` h="${inch2Emu(bevel.height)}"`
							if (bevel.preset) bevelAttrs += ` prst="${bevel.preset}"`
							// `rig` and `dir` are both required on CT_LightRig, so a partial rig is dropped rather
							// than emitted as an element PowerPoint would refuse to open
							const lightRig = cell3D.lightRig?.rig && cell3D.lightRig.dir ? `<a:lightRig rig="${cell3D.lightRig.rig}" dir="${cell3D.lightRig.dir}"/>` : ''
							// `a:bevel` is required by the schema, so it is always written
							strXml += `<a:cell3D${cell3D.material ? ` prstMaterial="${cell3D.material}"` : ''}><a:bevel${bevelAttrs}/>${lightRig}</a:cell3D>`
						}

						// 6: Close cell Properties & Cell
						strXml += cellFill
						strXml += '  </a:tcPr>'
						strXml += ' </a:tc>'
					})

					// D: Complete row
					strXml += '</a:tr>'
				})

				// STEP 5: Complete table
				strXml += '      </a:tbl>'
				strXml += '    </a:graphicData>'
				strXml += '  </a:graphic>'
				strXml += '</p:graphicFrame>'

				// STEP 6: Set table XML
				strSlideXml += strXml
				break
			}

			case SLIDE_OBJECT_TYPES.text:
			case SLIDE_OBJECT_TYPES.placeholder: {
				const isConnector = !!slideItemObj.options.line?.isConnector
				// Lines can have zero cy, but text should not
				if (!slideItemObj.options.line && cy === 0) cy = EMU * 0.3
				// Text margins are applied in addTextDefinition → `_bodyProp` (TRBL)

				// A: Start SHAPE / CONNECTOR ============================================
				if (isConnector) {
					strSlideXml += '<p:cxnSp>'
					strSlideXml += `<p:nvCxnSpPr>${genXmlCNvPr(shapeId, String(slideItemObj.options.objectName ?? ''), slideItemObj.options)}`
					const cxnLocks = genXmlLocks('a:cxnSpLocks', slideItemObj.options.lock)
					const stId = slideItemObj.options.line?.sourceId
					const endId = slideItemObj.options.line?.targetId
					strSlideXml += `<p:cNvCxnSpPr>${cxnLocks}`
					if (stId != null) strSlideXml += `<a:stCxn id="${stId}" idx="${slideItemObj.options.line?.sourceAnchorPos ?? 0}"/>`
					if (endId != null) strSlideXml += `<a:endCxn id="${endId}" idx="${slideItemObj.options.line?.targetAnchorPos ?? 0}"/>`
					strSlideXml += '</p:cNvCxnSpPr>'
					strSlideXml += `${genXmlNvPr(slideItemObj.options, '', [nvPrModIdExt(slideItemObj.options.modId)])}</p:nvCxnSpPr><p:spPr>`
				} else {
					strSlideXml += '<p:sp>'
					// B: The addition of the "txBox" attribute is the sole determiner of if an object is a shape or textbox
					strSlideXml += '<p:nvSpPr>' + genXmlCNvPr(shapeId, String(slideItemObj.options.objectName ?? ''), slideItemObj.options, '',
						genXmlCNvPrLinks(slideItemObj.options.hyperlink, slideItemObj.options.hyperlinkHover))
					// PowerPoint math zones are authored in text boxes; force txBox when OMML is present
					const useTxBox = Boolean(slideItemObj.options?.isTextBox) || textRunsHaveOmml(slideItemObj.text)
					strSlideXml += genXmlCNvSpPr({ ...slideItemObj.options, isTextBox: useTxBox })
					strSlideXml += genXmlNvPr(
						slideItemObj.options,
						slideItemObj._type === 'placeholder' ? genXmlPlaceholder(slideItemObj, slideItemObj.options) : genXmlPlaceholder(placeholderObj, slideItemObj.options),
						[nvPrModIdExt(slideItemObj.options.modId)]
					)
					strSlideXml += '</p:nvSpPr><p:spPr>'
				}
				strSlideXml += `<a:xfrm${locationAttr}>`
				strSlideXml += `<a:off x="${x}" y="${y}"/>`
				strSlideXml += `<a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`

				if (!isConnector && slideItemObj.shape === 'custGeom') {
					strSlideXml += genCustGeomXml(slideItemObj, cx, cy, slide)
				} else {
					strSlideXml += '<a:prstGeom prst="' + slideItemObj.shape + '"><a:avLst>'
					// `rectRadius` adj is a 0..50000 fraction of the shorter side; clamp out-of-range / zero-extent results.
					// `round2SameRect` uses two handles (`adj1` top corners, `adj2` bottom corners) — single `adj` is ignored.
					if (typeof slideItemObj.options.rectRadius === 'number' && Number.isFinite(slideItemObj.options.rectRadius)) {
						const minDim = Math.min(cx, cy)
						const rawAdj = minDim > 0 ? (slideItemObj.options.rectRadius * EMU * 100000) / minDim : (slideItemObj.options.rectRadius > 0 ? 50000 : 0)
						const adjVal = clampInt(rawAdj, 0, 50000)
						if (slideItemObj.shape === SHAPE_TYPE.ROUND_2_SAME_RECTANGLE) {
							strSlideXml += `<a:gd name="adj1" fmla="val ${adjVal}"/><a:gd name="adj2" fmla="val 0"/>`
						} else {
							strSlideXml += `<a:gd name="adj" fmla="val ${adjVal}"/>`
						}
					} else if (slideItemObj.options.angleRange) {
						for (let i = 0; i < 2; i++) {
							const angle = slideItemObj.options.angleRange[i]
							strSlideXml += `<a:gd name="adj${i + 1}" fmla="val ${convertRotationDegrees(angle)}" />`
						}

						if (slideItemObj.options.arcThicknessRatio) {
							strSlideXml += `<a:gd name="adj3" fmla="val ${Math.round(slideItemObj.options.arcThicknessRatio * 50000)}" />`
						}
					}
					if (isConnector && slideItemObj.options.line?.curveadjust?.length) {
						slideItemObj.options.line.curveadjust.forEach((adj, i) => {
							strSlideXml += `<a:gd name="adj${i + 1}" fmla="val ${Math.round(Number(adj))}"/>`
						})
					}
					strSlideXml += '</a:avLst></a:prstGeom>'
				}

				// Option: FILL
				// With a fillRef and no explicit fill, omit the fill element so the theme inherits
				if (slideItemObj.options.fill) strSlideXml += genXmlColorSelection(slideItemObj.options.fill)
				else if (!slideItemObj.options.styleRef?.fill) strSlideXml += '<a:noFill/>'

				// shape Type: LINE: line color
				if (slideItemObj.options.line) strSlideXml += genXmlLine(slideItemObj.options.line)

				// EFFECTS: shadow / glow / softEdge / reflection / fillOverlay / blur
				// REF: @see http://officeopenxml.com/drwSp-effects.php
				strSlideXml += genXmlEffectLst({
					shadow: slideItemObj.options.shadow,
					glow: slideItemObj.options.glow,
					softEdge: slideItemObj.options.softEdge,
					reflection: slideItemObj.options.reflection,
					blur: slideItemObj.options.blur,
					fillOverlay: slideItemObj.options.fillOverlay,
					effectDag: slideItemObj.options.effectDag,
				})

				// B: Close shape Properties
				strSlideXml += '</p:spPr>'

				// `p:style` follows `p:spPr` in CT_Shape / CT_Connector
				strSlideXml += genXmlShapeStyle(slideItemObj.options.styleRef)

				if (isConnector) {
					// Connectors have no text body
					strSlideXml += '</p:cxnSp>'
				} else {
					// C: Add formatted text (text body "bodyPr")
					strSlideXml += genXmlTextBody(slideItemObj)
					// LAST: Close SHAPE =======================================================
					strSlideXml += '</p:sp>'
					if (slideItemObj._fallbackImage) {
						const fallbackXml = renderObject(slideItemObj._fallbackImage, idx)
						strSlideXml = `<mc:AlternateContent><mc:Choice Requires="a14">${strSlideXml}</mc:Choice><mc:Fallback>${fallbackXml}</mc:Fallback></mc:AlternateContent>`
					}
				}
				break
			}

			case SLIDE_OBJECT_TYPES.image: {
				strSlideXml += '<p:pic>'
				strSlideXml += '  <p:nvPicPr>'
				strSlideXml += genXmlCNvPr(shapeId, String(slideItemObj.options.objectName ?? ''), slideItemObj.options, slideItemObj.options.altText || slideItemObj.image,
					genXmlCNvPrLinks(slideItemObj.hyperlink, slideItemObj.hyperlinkHover))
				// `noChangeAspect` has always been emitted here; caller locks are added to it
				strSlideXml += `    <p:cNvPicPr${slideItemObj.options.lock?.preferRelativeResize === true ? ' preferRelativeResize="1"' : ''}>${genXmlLocks('a:picLocks', slideItemObj.options.lock, ' noChangeAspect="1"')}</p:cNvPicPr>`
				strSlideXml += genXmlNvPr(slideItemObj.options, genXmlPlaceholder(placeholderObj, slideItemObj.options), [nvPrModIdExt(slideItemObj.options.modId)])
				strSlideXml += '  </p:nvPicPr>'
				strSlideXml += '<p:blipFill>'
				// NOTE: This works for both cases: either `path` or `data` contains the SVG
				if (
					(slide._relsMedia || []).filter(rel => rel.rId === slideItemObj.imageRid)[0] &&
					(slide._relsMedia || []).filter(rel => rel.rId === slideItemObj.imageRid)[0].extn === 'svg'
				) {
					strSlideXml += `<a:blip r:embed="rId${(slideItemObj.imageRid ?? 0) - 1}">`
					strSlideXml += genXmlBlipEffects(slideItemObj.options.transparency, slideItemObj.options.alphaEffects, slideItemObj.options.recolor)
					strSlideXml += ' <a:extLst>'
					strSlideXml += '  <a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">'
					strSlideXml += `   <asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId${slideItemObj.imageRid}"/>`
					strSlideXml += '  </a:ext>'
					strSlideXml += ' </a:extLst>'
					strSlideXml += '</a:blip>'
				} else {
					strSlideXml += `<a:blip r:embed="rId${slideItemObj.imageRid}">`
					strSlideXml += genXmlBlipEffects(slideItemObj.options.transparency, slideItemObj.options.alphaEffects, slideItemObj.options.recolor)
					strSlideXml += '</a:blip>'
				}
				const crop = slideItemObj.options.crop
				const hasCrop = crop && (
					(typeof crop.l === 'number' && Number.isFinite(crop.l)) ||
						(typeof crop.t === 'number' && Number.isFinite(crop.t)) ||
						(typeof crop.r === 'number' && Number.isFinite(crop.r)) ||
						(typeof crop.b === 'number' && Number.isFinite(crop.b))
				)
				if (hasCrop) {
					// ECMA-376 §5.1.10.55 CT_RelativeRect: 0..100% -> 0..100000 in 1000ths of a percent; keeps exact box w/h on <a:ext>.
					const lAttr = typeof crop.l === 'number' && Number.isFinite(crop.l) ? ` l="${clampInt(Math.round(crop.l * 1000), 0, 100000)}"` : ''
					const tAttr = typeof crop.t === 'number' && Number.isFinite(crop.t) ? ` t="${clampInt(Math.round(crop.t * 1000), 0, 100000)}"` : ''
					const rAttr = typeof crop.r === 'number' && Number.isFinite(crop.r) ? ` r="${clampInt(Math.round(crop.r * 1000), 0, 100000)}"` : ''
					const bAttr = typeof crop.b === 'number' && Number.isFinite(crop.b) ? ` b="${clampInt(Math.round(crop.b * 1000), 0, 100000)}"` : ''
					strSlideXml += `<a:srcRect${lAttr}${tAttr}${rAttr}${bAttr}/><a:stretch><a:fillRect/></a:stretch>`
				} else if (sizing?.type) {
					const boxW = sizing.w ? getSmartParseNumber(sizing.w, 'X', slide._presLayout) : cx
					const boxH = sizing.h ? getSmartParseNumber(sizing.h, 'Y', slide._presLayout) : cy
					const boxX = getSmartParseNumber(sizing.x || 0, 'X', slide._presLayout)
					const boxY = getSmartParseNumber(sizing.y || 0, 'Y', slide._presLayout)
					let sourceSize = sizing.type !== 'crop' && typeof slideItemObj.options.w === 'number' && typeof slideItemObj.options.h === 'number'
						? { w: slideItemObj.options.w, h: slideItemObj.options.h }
						: { w: imgWidth, h: imgHeight }

					// contain/cover only use imgSize as an aspect ratio. Prefer real pixel dims from the
					// blip so a square placement box does not yield an all-zero `a:srcRect` (no-op crop).
					// Crop offsets stay in placed-image EMU (ECMA-376 §5.1.10.55).
					if (sizing.type === 'contain' || sizing.type === 'cover') {
						const imgRel = (slide._relsMedia || []).find(rel => rel.rId === slideItemObj.imageRid)
						const pixelSize = getImagePixelSize(imgRel?.data)
						if (pixelSize) sourceSize = pixelSize
					}

					if (sourceSize.w > 0 && sourceSize.h > 0) {
						strSlideXml += ImageSizingXml[sizing.type](sourceSize, { w: boxW, h: boxH, x: boxX, y: boxY })
					} else {
						strSlideXml += '  <a:stretch><a:fillRect/></a:stretch>'
					}
					// ECMA-376 §5.1.10.55: `srcRect` crops the source blip; the `<a:ext>` frame is the independent
					// on-slide bounding box. Only `cover`/`contain` resize the frame to the fitted box. For `crop`
					// the frame must keep the user's w/h container - collapsing it to the crop box (or 0) breaks
					// rendering (issue #1399).
					if (sizing.type !== 'crop') {
						imgWidth = positiveExtent(boxW)
						imgHeight = positiveExtent(boxH)
					}
				} else {
					strSlideXml += '  <a:stretch><a:fillRect/></a:stretch>'
				}
				strSlideXml += '</p:blipFill>'
				strSlideXml += '<p:spPr>'
				strSlideXml += ' <a:xfrm' + locationAttr + '>'
				strSlideXml += `  <a:off x="${x}" y="${y}"/>`
				strSlideXml += `  <a:ext cx="${imgWidth}" cy="${imgHeight}"/>`
				strSlideXml += ' </a:xfrm>'
				// Geometry: rectRadius → roundRect; rounding (legacy) → ellipse; else rect
				// Selective port of niranjan-uma-shankar/feature/html-to-pptx (keeps ellipse back-compat)
				if (typeof slideItemObj.options.rectRadius === 'number' && Number.isFinite(slideItemObj.options.rectRadius)) {
					const minDim = Math.min(imgWidth, imgHeight)
					const rawAdj = minDim > 0 ? (slideItemObj.options.rectRadius * EMU * 100000) / minDim : (slideItemObj.options.rectRadius > 0 ? 50000 : 0)
					const adjValue = clampInt(rawAdj, 0, 50000)
					strSlideXml += ` <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${adjValue}"/></a:avLst></a:prstGeom>`
				} else {
					strSlideXml += ` <a:prstGeom prst="${rounding ? 'ellipse' : 'rect'}"><a:avLst/></a:prstGeom>`
				}

				// OUTLINE: picture border/frame (issue #35)
				if (slideItemObj.options.line) strSlideXml += genXmlLine(slideItemObj.options.line)

				// EFFECTS: shadow / glow / softEdge / reflection / fillOverlay / blur
				strSlideXml += genXmlEffectLst({
					shadow: slideItemObj.options.shadow,
					glow: slideItemObj.options.glow,
					softEdge: slideItemObj.options.softEdge,
					reflection: slideItemObj.options.reflection,
					blur: slideItemObj.options.blur,
					fillOverlay: slideItemObj.options.fillOverlay,
					effectDag: slideItemObj.options.effectDag,
				})
				strSlideXml += '</p:spPr>'
				strSlideXml += genXmlShapeStyle(slideItemObj.options.styleRef)
				strSlideXml += '</p:pic>'
				break
			}

			case SLIDE_OBJECT_TYPES.media:
				if (slideItemObj.mtype === 'audioCd' || slideItemObj.mtype === 'wav') {
					// EG_Media is a choice, so these carry exactly one media element and no `p14:media`:
					// `a:audioCd` references the listener's drive and `a:wavAudioFile` is the legacy
					// embedded-WAV element, so neither has an embedded media part to point at
					const coverRid = slideItemObj._coverRid ?? 2
					strSlideXml += '<p:pic>'
					strSlideXml += ' <p:nvPicPr>'
					strSlideXml += `<p:cNvPr id="${shapeId}" name="${slideItemObj.options.objectName}"><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr>`
					strSlideXml += ' <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>'
					if (slideItemObj.mtype === 'audioCd') {
						const cd = slideItemObj.options.audioCd
						strSlideXml += genXmlNvPr(slideItemObj.options, `<a:audioCd>${genXmlAudioCdTime('a:st', cd?.start)}${genXmlAudioCdTime('a:end', cd?.end)}</a:audioCd>`)
					} else {
						strSlideXml += genXmlNvPr(slideItemObj.options, `<a:wavAudioFile r:embed="rId${slideItemObj.mediaRid}"${slideItemObj.options.objectName ? ` name="${slideItemObj.options.objectName}"` : ''}/>`)
					}
					strSlideXml += ' </p:nvPicPr>'
					strSlideXml += ` <p:blipFill><a:blip r:embed="rId${coverRid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>`
					strSlideXml += ' <p:spPr>'
					strSlideXml += `  <a:xfrm${locationAttr}><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`
					strSlideXml += '  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
					strSlideXml += ' </p:spPr>'
					strSlideXml += '</p:pic>'
				} else if (slideItemObj.mtype === 'online') {
					const contentType = slideItemObj.options.contentType ? ` contentType="${encodeXmlEntities(slideItemObj.options.contentType)}"` : ''
					strSlideXml += '<p:pic>'
					strSlideXml += ' <p:nvPicPr>'
					strSlideXml += `<p:cNvPr id="${shapeId}" name="${slideItemObj.options.objectName}"/>`
					strSlideXml += ' <p:cNvPicPr/>'
					strSlideXml += genXmlNvPr(slideItemObj.options, `<a:videoFile r:link="rId${slideItemObj.mediaRid}"${contentType}/>`)
					strSlideXml += ' </p:nvPicPr>'
					// NOTE: `blip` is diferent than videos; also there's no preview "p:extLst" above but exists in videos
					strSlideXml += ` <p:blipFill><a:blip r:embed="rId${(slideItemObj.mediaRid ?? 0) + 1}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` // NOTE: Preview image is required!
					strSlideXml += ' <p:spPr>'
					strSlideXml += `  <a:xfrm${locationAttr}><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`
					strSlideXml += '  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
					strSlideXml += ' </p:spPr>'
					strSlideXml += '</p:pic>'
				} else {
					// ECMA-376: audio uses `<a:audioFile>`, video uses `<a:videoFile>` under nvPr.
					const mediaFileTag = slideItemObj.mtype === 'audio' ? 'a:audioFile' : 'a:videoFile'
					const contentType = slideItemObj.options.contentType ? ` contentType="${encodeXmlEntities(slideItemObj.options.contentType)}"` : ''
					strSlideXml += '<p:pic>'
					strSlideXml += ' <p:nvPicPr>'
					strSlideXml += `<p:cNvPr id="${shapeId}" name="${slideItemObj.options.objectName}"><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr>`
					strSlideXml += ' <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>'
					const mediaExtras = genXmlMediaExtras(slideItemObj.options)
					const mediaExt =
						'<p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}">' +
						(mediaExtras
							? `    <p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="rId${(slideItemObj.mediaRid ?? 0) + 1}">${mediaExtras}    </p14:media>`
							: `    <p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="rId${(slideItemObj.mediaRid ?? 0) + 1}"/>`) +
						'</p:ext>'
					const narrationExt = slideItemObj.options.isNarration
						? '<p:ext uri="{42D2F446-02D8-4167-A562-619A0277C38B}"><p15:isNarration xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main" val="1"/></p:ext>'
						: ''
					strSlideXml += genXmlNvPr(
						slideItemObj.options,
						`<${mediaFileTag} r:link="rId${slideItemObj.mediaRid}"${contentType}/>`,
						narrationExt ? [mediaExt, narrationExt] : [mediaExt]
					)
					strSlideXml += ' </p:nvPicPr>'
					strSlideXml += ` <p:blipFill><a:blip r:embed="rId${(slideItemObj.mediaRid ?? 0) + 2}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` // NOTE: Preview image is required!
					strSlideXml += ' <p:spPr>'
					strSlideXml += `  <a:xfrm${locationAttr}><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`
					strSlideXml += '  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
					strSlideXml += ' </p:spPr>'
					strSlideXml += '</p:pic>'
				}
				break

			case SLIDE_OBJECT_TYPES.zoom: {
				// MS-PPTX §2.2.15: mc:AlternateContent { Choice p16:{sldZm|sectionZm|summaryZm} | Fallback }.
				const zOpts = slideItemObj.options
				const zKind = slideItemObj.zoomKind ?? 'slide'
				const zRid = slideItemObj.zoomRid ?? 0
				const zId = getUuid('{xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx}')
				const zRet = zOpts.returnToParent === false ? '0' : '1'
				const zShowBg = zOpts.showBg === false ? '0' : '1'
				const zDur = typeof zOpts.transitionDur === 'number' ? ` p14:transitionDur="${Math.round(zOpts.transitionDur)}"` : ''
				const zGeom = `<a:xfrm${locationAttr}><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`
				const zFill = `<p:blipFill><a:blip r:embed="rId${zRid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>`
				const zmPr = `<p166:zmPr id="${zId}" returnToParent="${zRet}" showBg="${zShowBg}" imageType="preview"${zDur}>${zFill}<p:spPr>${zGeom}</p:spPr></p166:zmPr>`
				const nsMap = {
					slide: 'http://schemas.microsoft.com/office/powerpoint/2016/slidezoom',
					section: 'http://schemas.microsoft.com/office/powerpoint/2016/sectionzoom',
					summary: 'http://schemas.microsoft.com/office/powerpoint/2016/summaryzoom',
				}
				const zNs = nsMap[zKind]

				strSlideXml += '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
				strSlideXml += `<mc:Choice Requires="p16" xmlns:p16="${zNs}" xmlns:p166="http://schemas.microsoft.com/office/powerpoint/2016/6/main" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">`
				if (zKind === 'slide') {
					const zSldId = 255 + (slideItemObj.zoomSlideNum ?? 1)
					strSlideXml += `<p16:sldZm><p16:sldZmObj sldId="${zSldId}">${zmPr}</p16:sldZmObj></p16:sldZm>`
				} else if (zKind === 'section') {
					strSlideXml += `<p16:sectionZm><p16:sectionZmObj sectionId="${slideItemObj.zoomSectionId}">${zmPr}</p16:sectionZmObj></p16:sectionZm>`
				} else {
					// §2.11 CT_SummaryZoom: summaryZmObj(s) + required layout choice (gridLayout/fixedLayout).
					const szTitle = zOpts.zoomTitle ? ` title="${encodeXmlEntities(zOpts.zoomTitle)}"` : ''
					const szDescr = zOpts.zoomDescr ? ` descr="${encodeXmlEntities(zOpts.zoomDescr)}"` : ''
					const szOff = (typeof zOpts.offsetFactorX === 'number' ? ` offsetFactorX="${Math.round(zOpts.offsetFactorX)}"` : '') + (typeof zOpts.offsetFactorY === 'number' ? ` offsetFactorY="${Math.round(zOpts.offsetFactorY)}"` : '')
					const szScale = (typeof zOpts.scaleFactorX === 'number' ? ` scaleFactorX="${Math.round(zOpts.scaleFactorX)}"` : '') + (typeof zOpts.scaleFactorY === 'number' ? ` scaleFactorY="${Math.round(zOpts.scaleFactorY)}"` : '')
					const extraZm = (slideItemObj.zoomSectionIds ?? []).map(id => `<p16:summaryZmObj sectionId="${id}">${zmPr}</p16:summaryZmObj>`).join('')
					strSlideXml += `<p16:summaryZm><p16:summaryZmObj sectionId="${slideItemObj.zoomSectionId}"${szTitle}${szDescr}${szOff}${szScale}>${zmPr}</p16:summaryZmObj>${extraZm}<p16:gridLayout/></p16:summaryZm>`
				}
				strSlideXml += '</mc:Choice>'
				// Fallback for older readers: pic for slide/section zoom; grpSp for summary zoom (§2.2.15).
				if (zKind === 'summary') {
					strSlideXml += `<mc:Fallback><p:grpSp><p:nvGrpSpPr><p:cNvPr id="${shapeId}" name="${zOpts.objectName}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:grpSp></mc:Fallback>`
				} else {
					strSlideXml += '<mc:Fallback><p:pic><p:nvPicPr>'
					strSlideXml += `<p:cNvPr id="${shapeId}" name="${zOpts.objectName}" descr="${encodeXmlEntities(zOpts.altText || '')}"/>`
					strSlideXml += '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
					strSlideXml += zFill
					strSlideXml += `<p:spPr>${zGeom}</p:spPr></p:pic></mc:Fallback>`
				}
				strSlideXml += '</mc:AlternateContent>'
				break
			}

			case SLIDE_OBJECT_TYPES.contentPart: {
				// MS-PPTX §2.2.3 / §2.2.3.1: mc:AlternateContent { Choice contentPart | Fallback sp|pic }.
				const cpKind = slideItemObj.contentPartKind === 'ink' ? 'ink' : 'content'
				strSlideXml += genXmlContentPartAlternate({
					kind: cpKind,
					rId: slideItemObj.contentPartRid ?? 0,
					shapeId,
					name: slideItemObj.options.objectName || (cpKind === 'ink' ? 'Ink 1' : 'Content Part 1'),
					altText: slideItemObj.options.altText || '',
					x,
					y,
					cx,
					cy,
					locationAttr,
					bwMode: slideItemObj.contentPartBwMode,
					coverRid: slideItemObj.coverRid,
				})
				break
			}

			case SLIDE_OBJECT_TYPES.officeApp: {
				// MS-PPTX §2.2.13: mc:AlternateContent { Choice we:webextensionref | Fallback pic }.
				strSlideXml += genXmlOfficeAppAlternate({
					rId: slideItemObj.contentPartRid ?? 0,
					shapeId,
					name: slideItemObj.options.objectName || 'Office App 1',
					altText: slideItemObj.options.altText || '',
					x,
					y,
					cx,
					cy,
					locationAttr,
					coverRid: slideItemObj.coverRid ?? 0,
				})
				break
			}

			case SLIDE_OBJECT_TYPES.chart: {
				const chartType = (slideItemObj.options as IChartOptsLib | undefined)?._type
				const isChartex = isChartexType(chartType)
				const graphicDataUri = isChartex ? OOXML_CHARTEX.ns : 'http://schemas.openxmlformats.org/drawingml/2006/chart'
				const chartRef = isChartex
					? `<cx:chart xmlns:cx="${OOXML_CHARTEX.ns}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId${slideItemObj.chartRid}"/>`
					: `<c:chart r:id="rId${slideItemObj.chartRid}" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>`
				const chartLocks = genXmlLocks('a:graphicFrameLocks', slideItemObj.options.lock)

				let frameXml = '<p:graphicFrame>'
				frameXml += ' <p:nvGraphicFramePr>'
				frameXml += genXmlCNvPr(shapeId, String(slideItemObj.options.objectName ?? ''), slideItemObj.options, slideItemObj.options.altText || '')
				frameXml += chartLocks ? `   <p:cNvGraphicFramePr>${chartLocks}</p:cNvGraphicFramePr>` : '   <p:cNvGraphicFramePr/>'
				frameXml += genXmlNvPr(slideItemObj.options, genXmlPlaceholder(placeholderObj, slideItemObj.options), [nvPrModIdExt(slideItemObj.options.modId)])
				frameXml += ' </p:nvGraphicFramePr>'
				frameXml += ` <p:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></p:xfrm>`
				frameXml += ' <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
				frameXml += `  <a:graphicData uri="${graphicDataUri}">`
				frameXml += `   ${chartRef}`
				frameXml += '  </a:graphicData>'
				frameXml += ' </a:graphic>'
				frameXml += '</p:graphicFrame>'

				// A chartex frame replaces a standard graphic frame, so MS-PPTX 2.2 requires it be offered
				// through `mc:AlternateContent`. PowerPoint's own fallback is a rendered preview image, which
				// cannot be produced here - a locked text shape carrying the same message is the honest
				// equivalent for a consumer that does not understand the chartex namespace.
				strSlideXml += isChartex
					? `<mc:AlternateContent xmlns:mc="${MC_NS}">` +
							`<mc:Choice xmlns:cx1="${chartExRequiresNs(chartType)}" Requires="cx1">` +
							frameXml +
							'</mc:Choice>' +
							`<mc:Fallback>${genXmlChartExFallback(shapeId, slideItemObj, { x, y, cx, cy })}</mc:Fallback>` +
							'</mc:AlternateContent>'
					: frameXml
				break
			}

			case SLIDE_OBJECT_TYPES.group: {
				// PresentationML `p:grpSp` (ECMA-376 §19.3.1.22): nvGrpSpPr + grpSpPr + children.
				// Child coords are group-relative; chOff is 0,0 and chExt matches the group size.
				strSlideXml += '<p:grpSp>'
				strSlideXml += `<p:nvGrpSpPr>${genXmlCNvPr(shapeId, slideItemObj.options.objectName || `Group ${shapeId}`, slideItemObj.options)}`
				const grpLocks = genXmlLocks('a:grpSpLocks', slideItemObj.options.lock)
				strSlideXml += (grpLocks ? `<p:cNvGrpSpPr>${grpLocks}</p:cNvGrpSpPr>` : '<p:cNvGrpSpPr/>') + `${genXmlNvPr(slideItemObj.options)}</p:nvGrpSpPr>`
				strSlideXml += '<p:grpSpPr>'
				strSlideXml += `<a:xfrm${locationAttr}>`
				strSlideXml += `<a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/>`
				strSlideXml += `<a:chOff x="0" y="0"/><a:chExt cx="${cx}" cy="${cy}"/>`
				strSlideXml += '</a:xfrm>'
				if (slideItemObj.options.fill) strSlideXml += genXmlColorSelection(slideItemObj.options.fill)
				strSlideXml += genXmlEffectLst({
					shadow: slideItemObj.options.shadow,
					glow: slideItemObj.options.glow,
					softEdge: slideItemObj.options.softEdge,
					reflection: slideItemObj.options.reflection,
					blur: slideItemObj.options.blur,
					fillOverlay: slideItemObj.options.fillOverlay,
					effectDag: slideItemObj.options.effectDag,
				})
				strSlideXml += '</p:grpSpPr>'
				strSlideXml += renderObjectList(slideItemObj._objects ?? [])
				strSlideXml += '</p:grpSp>'
				break
			}

			default:
				strSlideXml += ''
				break
		}
		return strSlideXml
	}
	const renderObjectList = (objects: ISlideObject[]): string => objects.map((obj, idx) => renderObject(obj, idx)).join('')
	// Notes live on `_slideObjects` for the notes part, not the slide spTree — skip them so they do not consume cNvPr ids
	strSlideXml += renderObjectList((slide._slideObjects ?? []).filter(obj => obj._type !== SLIDE_OBJECT_TYPES.notes))

	// STEP 4: Add slide numbers (if any) last
	if (slide._slideNumberProps) {
		// Set some defaults (done here b/c SlideNumber canbe added to masters or slides and has numerous entry points)
		if (!slide._slideNumberProps.align) slide._slideNumberProps.align = 'left'

		const slideNumId = nextUnusedShapeId(usedShapeIds)
		strSlideXml += '<p:sp>'
		strSlideXml += ' <p:nvSpPr>'
		strSlideXml += `  <p:cNvPr id="${slideNumId}" name="Slide Number Placeholder 0"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>`
		strSlideXml += '  <p:nvPr><p:ph type="sldNum" sz="quarter" idx="4294967295"/></p:nvPr>'
		strSlideXml += ' </p:nvSpPr>'
		strSlideXml += ' <p:spPr>'
		strSlideXml += '<a:xfrm>' +
			`<a:off x="${getSmartParseNumber(slide._slideNumberProps.x, 'X', slide._presLayout)}" y="${getSmartParseNumber(slide._slideNumberProps.y, 'Y', slide._presLayout)}"/>` +
			`<a:ext cx="${slide._slideNumberProps.w ? positiveExtent(getSmartParseNumber(slide._slideNumberProps.w, 'X', slide._presLayout)) : '800000'}" cy="${slide._slideNumberProps.h ? positiveExtent(getSmartParseNumber(slide._slideNumberProps.h, 'Y', slide._presLayout)) : '300000'}"/>` +
			'</a:xfrm>' +
			' <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
			' <a:extLst><a:ext uri="{C572A759-6A51-4108-AA02-DFA0A04FC94B}"><ma14:wrappingTextBoxFlag val="0" xmlns:ma14="http://schemas.microsoft.com/office/mac/drawingml/2011/main"/></a:ext></a:extLst>' +
			'</p:spPr>'
		strSlideXml += '<p:txBody>'
		strSlideXml += '<a:bodyPr'
		if (slide._slideNumberProps.margin && Array.isArray(slide._slideNumberProps.margin)) {
			strSlideXml += ` lIns="${valToPts(slide._slideNumberProps.margin[3] || 0)}"`
			strSlideXml += ` tIns="${valToPts(slide._slideNumberProps.margin[0] || 0)}"`
			strSlideXml += ` rIns="${valToPts(slide._slideNumberProps.margin[1] || 0)}"`
			strSlideXml += ` bIns="${valToPts(slide._slideNumberProps.margin[2] || 0)}"`
		} else if (typeof slide._slideNumberProps.margin === 'number') {
			strSlideXml += ` lIns="${valToPts(slide._slideNumberProps.margin || 0)}"`
			strSlideXml += ` tIns="${valToPts(slide._slideNumberProps.margin || 0)}"`
			strSlideXml += ` rIns="${valToPts(slide._slideNumberProps.margin || 0)}"`
			strSlideXml += ` bIns="${valToPts(slide._slideNumberProps.margin || 0)}"`
		}
		if (slide._slideNumberProps.valign) {
			strSlideXml += ` anchor="${slide._slideNumberProps.valign.replace('top', 't').replace('middle', 'ctr').replace('bottom', 'b')}"`
		}
		strSlideXml += '/>'
		strSlideXml += '  <a:lstStyle><a:lvl1pPr>'
		if (slide._slideNumberProps.fontFace || slide._slideNumberProps.fontSize || slide._slideNumberProps.color) {
			strSlideXml += `<a:defRPr sz="${fontSizeToSz(slide._slideNumberProps.fontSize || 12)}">`
			if (slide._slideNumberProps.color) strSlideXml += genXmlColorSelection(slide._slideNumberProps.color)
			if (slide._slideNumberProps.fontFace) { strSlideXml += `<a:latin typeface="${slide._slideNumberProps.fontFace}"/><a:ea typeface="${slide._slideNumberProps.fontFace}"/><a:cs typeface="${slide._slideNumberProps.fontFace}"/>` }
			strSlideXml += '</a:defRPr>'
		}
		strSlideXml += '</a:lvl1pPr></a:lstStyle>'
		strSlideXml += '<a:p>'
		if (slide._slideNumberProps.align.startsWith('l')) strSlideXml += '<a:pPr algn="l"/>'
		else if (slide._slideNumberProps.align.startsWith('c')) strSlideXml += '<a:pPr algn="ctr"/>'
		else if (slide._slideNumberProps.align.startsWith('r')) strSlideXml += '<a:pPr algn="r"/>'
		else strSlideXml += '<a:pPr algn="l"/>'
		strSlideXml += `<a:fld id="${SLDNUMFLDID}" type="slidenum"><a:rPr b="${slide._slideNumberProps.bold ? 1 : 0}" lang="en-US"/>`
		strSlideXml += `<a:t>${slide._slideNum}</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p>`
		strSlideXml += '</p:txBody></p:sp>'
	}

	// STEP 5: Close spTree and finalize slide XML
	strSlideXml += '</p:spTree>'
	strSlideXml += genXmlCreationIdExt('creationId' in slide ? slide.creationId : undefined, slide._slideNum ?? undefined)
	strSlideXml += '</p:cSld>'

	// LAST: Return
	return strSlideXml
}
