/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * PptxGenJS Interfaces
 */

import { CHART_NAME, CHARTEX_NAME, PLACEHOLDER_TYPE, SHAPE_NAME, SLIDE_OBJECT_TYPES, TEXT_HALIGN, TEXT_VALIGN, TRANSITION_TYPE, WRITE_OUTPUT_TYPE } from './core-enums'

// Core Types
// ==========

/**
 * Coordinate number - either:
 * - Inches (0-n)
 * - Percentage (0-100)
 * - Unit-suffixed length (`in` / `cm` / `mm` / `pt`)
 *
 * @example 10.25 // coordinate in inches
 * @example '2.5cm' // coordinate with an explicit unit
 * @example '75%' // coordinate as percentage of slide size
 */
export type UnitLength = `${number}in` | `${number}cm` | `${number}mm` | `${number}pt`
export type Coord = number | `${number}%` | UnitLength
export interface PositionProps {
	/**
	 * Horizontal position
	 * - inches or percentage
	 * @example 10.25 // position in inches
	 * @example '75%' // position as percentage of slide size
	 */
	x?: Coord
	/**
	 * Vertical position
	 * - inches or percentage
	 * @example 10.25 // position in inches
	 * @example '75%' // position as percentage of slide size
	 */
	y?: Coord
	/**
	 * Height
	 * - inches or percentage
	 * @example 10.25 // height in inches
	 * @example '75%' // height as percentage of slide size
	 */
	h?: Coord
	/**
	 * Width
	 * - inches or percentage
	 * @example 10.25 // width in inches
	 * @example '75%' // width as percentage of slide size
	 */
	w?: Coord
}

/**
 * Convenience entrance animation: appear on click
 * - Alias for `animation: { type: 'appear', trigger: 'onClick' }`
 * - Ignored when `animation` is also set
 * @see MelleB/feat/appear-on-click (PR #1202)
 */
export interface AppearOnClickProps {
	/**
	 * Appear on click
	 * @default false
	 * @example true // entrance "Appear" triggered by click
	 */
	appearOnClick?: boolean
}

/**
 * Either `data` or `path` is required
 */
export interface DataOrPathProps {
	/**
	 * URL or relative path
	 *
	 * @example 'https://onedrives.com/myimg.png` // retrieve image via URL
	 * @example '/home/gitbrent/images/myimg.png` // retrieve image via local path
	 */
	path?: string
	/**
	 * Explicit file extension (without leading dot)
	 * - Useful when `path` is an extensionless URL (e.g., signed CDN URLs)
	 * @example 'jpg'
	 */
	extn?: string
	/**
	 * base64-encoded string
	 * - Useful for avoiding potential path/server issues
	 *
	 * @example 'image/png;base64,iVtDafDrBF[...]=' // pre-encoded image in base-64
	 */
	data?: string
}
export interface BackgroundProps extends DataOrPathProps, ShapeFillProps {
	/**
	 * Color (hex format)
	 * @deprecated v3.6.0 - use `ShapeFillProps` instead
	 */
	fill?: HexColor

	/**
	 * source URL
	 * @deprecated v3.6.0 - use `DataOrPathProps` instead - remove in v4.0.0
	 */
	src?: string
	/**
	 * Recolor and correction effects applied to a background image (`a:blip` children)
	 * - distinct from SVG `fill` path recolor
	 * @example { grayscale: true, brightness: -20 }
	 */
	recolor?: ImageRecolorProps
}
/**
 * Color in Hex format
 * @example 'FF3399'
 */
export type HexColor = string
export type ThemeColor =
	| 'tx1' | 'tx2' | 'bg1' | 'bg2'
	| 'dk1' | 'lt1' | 'dk2' | 'lt2'
	| 'accent1' | 'accent2' | 'accent3' | 'accent4' | 'accent5' | 'accent6'
	| 'hlink' | 'folHlink' | 'phClr'
/** Every `a:schemeClr@val` slot (ECMA-376 20.1.10.51 ST_SchemeColorVal) */
export type SchemeColorValue = ThemeColor
/**
 * Color value: hex RGB, scheme token, `ModifiedThemeColor`, or a DrawingML color object
 * (`{ hex }`, `{ scheme }`, `{ system }`, `{ preset }`, `{ hsl }`, `{ scrgb }`)
 */
export type Color = HexColor | ThemeColor | ModifiedThemeColor | ColorProps
/**
 * Color transforms on a `ColorProps` object (ECMA-376 20.1.2.3, `EG_ColorTransform`)
 * - `tint`/`shade`/`alpha` are 0-100; `*Off` are -100-100; `*Mod` are unbounded scales
 * - `hueOff` is in degrees
 */
export interface ColorTransformProps {
	/** lighten toward white (percent) */
	tint?: number
	/** darken toward black (percent) */
	shade?: number
	/** opacity (percent); 100 is opaque */
	alpha?: number
	/** shift opacity (percent, -100 to 100) */
	alphaOff?: number
	/** scale opacity (percent) */
	alphaMod?: number
	/** scale luminance (percent) */
	lumMod?: number
	/** shift luminance (percent, -100 to 100) */
	lumOff?: number
	/** scale saturation (percent) */
	satMod?: number
	/** shift saturation (percent, -100 to 100) */
	satOff?: number
	/** scale hue (percent) */
	hueMod?: number
	/** shift hue (degrees, -360 to 360) */
	hueOff?: number
	/** use the complement */
	complement?: boolean
	/** use the inverse */
	inverse?: boolean
	/** convert to grayscale */
	grayscale?: boolean
	/** apply gamma */
	gamma?: boolean
	/** apply inverse gamma */
	inverseGamma?: boolean
}
/**
 * A color given as an object so the non-hex DrawingML color kinds are reachable
 * - exactly one specification field identifies the color; that is what distinguishes a color
 *   object from a fill object at runtime
 * @example { hex: 'FF0000', alpha: 50 }
 * @example { scheme: 'accent1', lumMod: 60, lumOff: 40 }
 * @example { preset: 'cornflowerBlue' }
 * @example { hsl: { hue: 210, sat: 80, lum: 50 }, shade: 25 }
 */
export type ColorProps =
	/** 6-digit hex (`a:srgbClr`) */
	| ({ hex: HexColor } & ColorTransformProps)
	/** theme slot (`a:schemeClr`) */
	| ({ scheme: SchemeColorValue } & ColorTransformProps)
	/** system color such as `windowText`, with an optional last-known value (`a:sysClr`) */
	| ({ system: string, lastColor?: HexColor } & ColorTransformProps)
	/** one of the 140 preset color names (`a:prstClr`) */
	| ({ preset: string } & ColorTransformProps)
	/** hue/saturation/luminance; hue in degrees, the rest percent (`a:hslClr`) */
	| ({ hsl: { hue: number, sat: number, lum: number } } & ColorTransformProps)
	/** linear-gamma RGB percentages (`a:scrgbClr`) */
	| ({ scrgb: { r: number, g: number, b: number } } & ColorTransformProps)
export type Margin = number | [number, number, number, number]
export type HAlign = 'left' | 'center' | 'right' | 'justify'
export type VAlign = 'top' | 'middle' | 'bottom'

/**
 * Theme/hex color with DrawingML color transforms (`a:tint`, `a:shade`, `a:lumMod`, …)
 * - Percent fields are 0-100 (written as OOXML 0-100000)
 * - `hue` / `hueOff` are degrees (written as OOXML fixed-angle = deg × 60000)
 * @example { baseColor: 'accent1', tint: 40 }
 * @example { baseColor: 'FF0000', shade: 50, alpha: 80 }
 */
export interface ModifiedThemeColor {
	baseColor: HexColor | ThemeColor
	/** Opacity percent 0-100 (OOXML `a:alpha`) */
	alpha?: number
	alphaMod?: number
	alphaOff?: number
	blue?: number
	blueMod?: number
	blueOff?: number
	green?: number
	greenMod?: number
	greenOff?: number
	red?: number
	redMod?: number
	redOff?: number
	/** Hue in degrees 0-359 (OOXML `a:hue`) */
	hue?: number
	/** Hue modulation percent 0-100 */
	hueMod?: number
	/** Hue offset in degrees */
	hueOff?: number
	lum?: number
	lumMod?: number
	lumOff?: number
	sat?: number
	satMod?: number
	satOff?: number
	shade?: number
	tint?: number
	comp?: boolean
	gray?: boolean
	inv?: boolean
	gamma?: boolean
}

/**
 * Animation Properties
 * @see https://github.com/BapunHansdah/PptxGenJS/tree/release/pptxgenjs-animations
 */
export type AnimationTrigger = 'onClick' | 'withPrevious' | 'afterPrevious'

export type EntranceAnimation =
	| 'appear' | 'fadein' | 'flyin' | 'floatin' | 'split' | 'wipe'
	| 'shape' | 'wheel' | 'randombars' | 'zoom'
	| 'growandturn' | 'swivel' | 'bounce'

export type EmphasisAnimation =
	| 'pulse' | 'colorpulse' | 'teeter' | 'spin' | 'growshrink'
	| 'desaturate' | 'darken' | 'lighten' | 'transparency'
	| 'objectcolor' | 'complementarycolor' | 'linecolor' | 'fillcolor'

export type ExitAnimation =
	| 'disappear' | 'fadeout' | 'flyout' | 'floatout' | 'splitexit'
	| 'wipeexit' | 'shapeexit' | 'wheelexit' | 'randombarsexit'
	| 'shrinkandturn' | 'zoomexit' | 'swivelexit' | 'bounceexit'

export type PathAnimation =
	| 'pathdown' | 'patharcdown' | 'pathturnright' | 'pathcircle' | 'pathzigzag'

export type AnimationType = EntranceAnimation | EmphasisAnimation | ExitAnimation | PathAnimation

export type FlyDirection =
	| 'top' | 'bottom' | 'left' | 'right'
	| 'topLeft' | 'topRight'
	| 'bottomLeft' | 'bottomRight'

export type SplitDirection = 'horizontalIn' | 'horizontalOut' | 'verticalIn' | 'verticalOut'
/** Matches PowerPoint wipe presetSubtype directions used by gen-animations */
export type WipeDirection = 'bottom' | 'top' | 'left' | 'right'
export type ShapeMaskType = 'circle' | 'box' | 'diamond' | 'plus'
export type ShapeDirection = 'in' | 'out'
export type FloatDirection = 'floatUp' | 'floatDown'
export type ZoomDirection = 'slideCenter' | 'objectCenter'
export type SpinDirection = 'clockwise' | 'counterClockwise'
export type SpinAmount = 'quarterSpin' | 'halfSpin' | 'fullSpin' | 'twoSpins'
export type GrowShrinkDirection = 'horizontal' | 'vertical' | 'both'
export type GrowShrinkAmount = 'tiny' | 'smaller' | 'larger' | 'huge'
export type TransparencyLevel = '25%' | '50%' | '75%' | '100%' | number

export interface BaseAnimationConfig {
	type: AnimationType
	trigger?: AnimationTrigger
	/** Duration in milliseconds */
	duration?: number
	/** Delay in milliseconds */
	delay?: number
	/** Advanced: override animation class */
	class?: 'entr' | 'emph' | 'exit' | 'path'
	/** Advanced: override PowerPoint preset ID */
	presetID?: number
	/** Advanced: override PowerPoint preset subtype */
	presetSubtype?: number
}

export interface FlyAnimationConfig extends BaseAnimationConfig {
	type: 'flyin' | 'flyout'
	direction?: FlyDirection
}

export interface FloatAnimationConfig extends BaseAnimationConfig {
	type: 'floatin' | 'floatout'
	direction?: FloatDirection
}

export interface SplitAnimationConfig extends BaseAnimationConfig {
	type: 'split' | 'splitexit'
	direction?: SplitDirection
}

export interface WipeAnimationConfig extends BaseAnimationConfig {
	type: 'wipe' | 'wipeexit'
	direction?: WipeDirection
}

export interface ShapeAnimationConfig extends BaseAnimationConfig {
	type: 'shape' | 'shapeexit'
	shape?: ShapeMaskType
	direction?: ShapeDirection
}

export interface WheelAnimationConfig extends BaseAnimationConfig {
	type: 'wheel' | 'wheelexit'
	spokes?: 1 | 2 | 3 | 4 | 8
}

export interface RandomBarsAnimationConfig extends BaseAnimationConfig {
	type: 'randombars' | 'randombarsexit'
	direction?: 'horizontal' | 'vertical'
}

export interface ZoomAnimationConfig extends BaseAnimationConfig {
	type: 'zoom' | 'zoomexit'
	direction?: ZoomDirection
}

export interface SpinAnimationConfig extends BaseAnimationConfig {
	type: 'spin'
	direction?: SpinDirection
	amount?: SpinAmount
}

export interface GrowShrinkAnimationConfig extends BaseAnimationConfig {
	type: 'growshrink'
	direction?: GrowShrinkDirection
	amount?: GrowShrinkAmount
}

export interface ColorAnimationConfig extends BaseAnimationConfig {
	type: 'colorpulse' | 'objectcolor' | 'linecolor' | 'fillcolor'
	/** Hex color without '#', e.g. 'FFFF00' */
	color?: string
}

export interface TransparencyAnimationConfig extends BaseAnimationConfig {
	type: 'transparency'
	level?: TransparencyLevel
}

export type AnimationConfig =
	| BaseAnimationConfig
	| FlyAnimationConfig
	| FloatAnimationConfig
	| SplitAnimationConfig
	| WipeAnimationConfig
	| ShapeAnimationConfig
	| WheelAnimationConfig
	| RandomBarsAnimationConfig
	| ZoomAnimationConfig
	| SpinAnimationConfig
	| GrowShrinkAnimationConfig
	| ColorAnimationConfig
	| TransparencyAnimationConfig

/** Internal: object index + resolved animation for slide timing XML */
export interface SlideObjectAnimation {
	objectIndex: number
	/** DrawingML `cNvPr` id (honors explicit `sId` when set) */
	shapeId: number
	animation: AnimationConfig
	/** Charts use `p:bldGraphic`/`p:bldAsOne` (ECMA-376 §19.5.11); other objects use `p:bldP`. */
	buildKind?: 'shape' | 'chart'
}

// used by charts, shape, text
export interface BorderProps {
	/**
	 * Border type
	 * @default solid
	 */
	type?: 'none' | 'dash' | 'solid'
	/**
	 * Border color (hex)
	 * @example 'FF3399'
	 * @default '666666'
	 */
	color?: HexColor
	/**
	 * Border transparency (percent)
	 * - range: 0-100
	 * - DrawingML `a:srgbClr/a:alpha` on the border `a:solidFill`
	 * @default 0
	 */
	transparency?: number

	/**
	 * Border width (points)
	 * - same name and unit as `ShapeLineProps.width`
	 * @default 1
	 */
	width?: number
	/**
	 * Border size (points)
	 * @deprecated v4.1.0 - use `width`
	 * @default 1
	 */
	pt?: number
}
// used by: image, object, text,
export interface HyperlinkSoundProps {
	/**
	 * WAV audio data (base64), with a mime header
	 * - one of `data` or `path` is required
	 * @example 'audio/wav;base64,UklGRi...'
	 */
	data?: string
	/**
	 * WAV file path or URL
	 * - one of `data` or `path` is required
	 */
	path?: string
	/**
	 * Sound name PowerPoint shows in the Action dialog
	 * @default 'sound.wav'
	 */
	name?: string
	/** relationship id resolved when the object is created @internal */
	_sndRId?: number
}
export interface HyperlinkProps {
	/**
	 * Relationship id - set by the library during export
	 * @internal
	 */
	_rId?: number
	/**
	 * Slide number to link to
	 */
	slide?: number
	/**
	 * Url to link to
	 */
	url?: string
	/**
	 * Hyperlink Tooltip
	 */
	tooltip?: string
	/**
	 * Highlight the link when clicked
	 * @default false
	 */
	highlightClick?: boolean
	/**
	 * Stop any playing sounds when the link is clicked
	 * @default false
	 */
	stopSoundsOnClick?: boolean
	/**
	 * Sound played when the link is triggered (`a:snd`)
	 * - must be WAV data; ECMA-376 20.1.2.2.32 allows no other format here
	 */
	sound?: HyperlinkSoundProps
}
/**
 * Soft-edge effect (`a:softEdge`) — blur the shape outline.
 * - radius in points
 */
export interface SoftEdgeProps {
	/**
	 * Soft-edge radius (points)
	 * @example 8
	 */
	radius: number
}

/**
 * Blur effect (`a:blur`) — ECMA-376 `CT_BlurEffect` / `CT_EffectList` first child.
 * - `radius` in points (written as `rad` in EMUs)
 * - `grow` expands the visual bounds (`a:blur@grow`, schema default true)
 */
export interface BlurProps {
	/**
	 * Blur radius (points)
	 * @example 6
	 */
	radius: number
	/**
	 * Whether the effect grows the shape bounds
	 * - OOXML `a:blur@grow` (optional, default true)
	 */
	grow?: boolean
}

/**
 * Fill-overlay effect (`a:fillOverlay`, ECMA-376 Part 1 §20.1.8.29 CT_FillOverlayEffect)
 * - blends a second fill over the shape's own fill
 * - both properties are required by the schema, so a partial value is not emitted
 */
export interface FillOverlayProps {
	/** Blend mode */
	blend: 'over' | 'mult' | 'screen' | 'darken' | 'lighten'
	/** The fill blended over the shape */
	fill: ShapeFillProps
}

/**
 * Composed effect graph (`a:effectDag`, ECMA-376 Part 1 §20.1.8.25 CT_EffectContainer)
 * - `a:effectLst` and `a:effectDag` are alternatives in the schema, so setting this emits the
 *   shape's effects inside `a:effectDag` instead of `a:effectLst`
 */
export interface EffectDagProps {
	/**
	 * Whether the contained effects apply to siblings or to the whole tree
	 * @default sib
	 */
	type?: 'sib' | 'tree'
}

/**
 * Recolor and correction effects applied to an image's `a:blip`
 * - PowerPoint Picture Format > Color / Corrections
 * - named `recolor` so it does not collide with SVG path `fill` recolor
 * - artistic effects are not implemented (MS-ODRAWXML + required pre-rendered `a14:imgLayer`)
 */
export interface ImageRecolorProps {
	/**
	 * Map the image onto two colours (`a:duotone`)
	 * - the schema requires exactly two, so anything else is dropped
	 * @example ['000000', 'FFFFFF']
	 */
	duotone?: [Color, Color]
	/** Convert to greyscale (`a:grayscl`) */
	grayscale?: boolean
	/**
	 * Brightness, percent -100 to 100 (`a:lum@bright`)
	 * @default 0
	 */
	brightness?: number
	/**
	 * Contrast, percent -100 to 100 (`a:lum@contrast`)
	 * @default 0
	 */
	contrast?: number
	/**
	 * Reduce to two tones at this threshold, percent 0 to 100 (`a:biLevel@thresh`)
	 */
	blackWhiteThreshold?: number
	/**
	 * Replace one colour with another (`a:clrChange`)
	 * - both colours are required by the schema
	 */
	colorChange?: {
		from: Color
		to: Color
		/**
		 * Whether the alpha channel takes part in the comparison (`@useA`)
		 * @default true
		 */
		useAlpha?: boolean
	}
}

/**
 * Alpha (transparency) effects applied to an image's `a:blip`
 * - allowed on `a:blip` and inside `a:effectDag`, not in `a:effectLst`
 */
export interface ImageAlphaEffectProps {
	/**
	 * Replace every alpha value with this one (`a:alphaRepl`)
	 * - percent, 0 (fully transparent) to 100 (fully opaque)
	 */
	replace?: number
	/** Invert the alpha channel (`a:alphaInv`) */
	invert?: boolean
	/** Force alpha values below 100% to fully transparent (`a:alphaFloor`) */
	floor?: boolean
	/** Force alpha values above 0% to fully opaque (`a:alphaCeiling`) */
	ceiling?: boolean
}

/**
 * Theme style references for a shape (`p:style`, ECMA-376 Part 1 §20.1.4.1.25 CT_ShapeStyle)
 * - named `styleRef` because `style` is already used by chart gridlines
 * - each index points into the matching list in the theme's `a:fmtScheme`, 1-based
 */
export interface ShapeStyleProps {
	/** Index into the theme's `a:lnStyleLst` (1-based) */
	line?: number
	/** Index into the theme's `a:fillStyleLst` (1-based) */
	fill?: number
	/** Index into the theme's `a:effectStyleLst` (1-based) */
	effect?: number
	/**
	 * Which of the theme's font collections the shape's text follows
	 * @default none
	 */
	font?: 'major' | 'minor' | 'none'
	/**
	 * Colour the referenced line, fill and effect resolve the theme's `phClr` against
	 * @default 'accent1'
	 */
	color?: Color
	/**
	 * Colour the referenced font resolves against
	 * - defaults to `lt1` because a font sharing the fill's colour renders as invisible text
	 * @default 'lt1'
	 */
	fontColor?: Color
}

/**
 * WordArt / preset text warp (`a:prstTxWarp@prst`, ECMA-376 `ST_TextShapeType`)
 * @see standards/ecma/part-22_drawingml-reference-material-drawingml-main.txt §5.1.12.76
 */
export type TextShapeType =
	| 'textNoShape' | 'textPlain' | 'textStop' | 'textTriangle' | 'textTriangleInverted'
	| 'textChevron' | 'textChevronInverted' | 'textRingInside' | 'textRingOutside'
	| 'textArchUp' | 'textArchDown' | 'textCircle' | 'textButton'
	| 'textArchUpPour' | 'textArchDownPour' | 'textCirclePour' | 'textButtonPour'
	| 'textCurveUp' | 'textCurveDown' | 'textCanUp' | 'textCanDown'
	| 'textWave1' | 'textWave2' | 'textDoubleWave1' | 'textWave4'
	| 'textInflate' | 'textDeflate' | 'textInflateBottom' | 'textDeflateBottom'
	| 'textInflateTop' | 'textDeflateTop' | 'textDeflateInflate' | 'textDeflateInflateDeflate'
	| 'textFadeRight' | 'textFadeLeft' | 'textFadeUp' | 'textFadeDown'
	| 'textSlantUp' | 'textSlantDown' | 'textCascadeUp' | 'textCascadeDown'

/**
 * Reflection effect (`a:reflection`) — Mona/PPTist-compatible subset.
 * Units: blur/distance in points; direction in degrees; opacity 0–1; scaleY as ratio (e.g. -1).
 */
export interface ReflectionProps {
	/**
	 * Blur radius (points)
	 * @default 0
	 */
	blur?: number
	/**
	 * Offset distance (points)
	 * @default 0
	 */
	distance?: number
	/**
	 * Direction (degrees)
	 * @default 0
	 */
	direction?: number
	/**
	 * Start opacity (0.0–1.0)
	 * @default 0.5
	 */
	opacity?: number
	/**
	 * Vertical scale ratio (`sy` / 100000). Negative flips the reflection.
	 * @default -1
	 */
	scaleY?: number
}

// used by: chart, text, image
export interface ShadowProps {
	/**
	 * shadow type
	 * @default 'none'
	 */
	type: 'outer' | 'inner' | 'none' | 'preset'
	/**
	 * Preset shadow name, required when `type` is `preset` (`a:prstShdw@prst`)
	 * - PowerPoint's twenty built-in shadow presets
	 */
	preset?: 'shdw1' | 'shdw2' | 'shdw3' | 'shdw4' | 'shdw5' | 'shdw6' | 'shdw7' | 'shdw8' | 'shdw9' | 'shdw10' | 'shdw11' | 'shdw12' | 'shdw13' | 'shdw14' | 'shdw15' | 'shdw16' | 'shdw17' | 'shdw18' | 'shdw19' | 'shdw20'
	/**
	 * opacity (percent)
	 * - range: 0.0-1.0
	 * @example 0.5 // 50% opaque
	 */
	opacity?: number // TODO: "Transparency (0-100%)" in PPT // TODO: deprecate and add `transparency`
	/**
	 * blur (points)
	 * - range: 0-100
	 * @default 0
	 */
	blur?: number
	/**
	 * angle (degrees)
	 * - range: 0-359
	 * @default 0
	 */
	angle?: number
	/**
	 * shadow offset (points)
	 * - range: 0-200
	 * @default 0
	 */
	offset?: number // TODO: "Distance" in PPT
	/**
	 * shadow color (hex format)
	 * @example 'FF3399'
	 */
	color?: HexColor
	/**
	 * whether to rotate shadow with shape
	 * @default false
	 */
	rotateWithShape?: boolean
}
/**
 * OOXML preset pattern values for `a:pattFill`
 * @see ECMA-376 ST_PresetPatternVal
 * @see https://github.com/hakrueger/PptxGenJS/tree/pattern
 */
export type PresetPatternValues =
	| 'cross' | 'dkDnDiag' | 'dkHorz' | 'dkUpDiag' | 'dkVert'
	| 'dashDnDiag' | 'dashHorz' | 'dashUpDiag' | 'dashVert'
	| 'diagBrick' | 'diagCross' | 'divot' | 'dotGrid' | 'dotDmnd'
	| 'dnDiag' | 'horz' | 'horzBrick' | 'lgCheck' | 'lgConfetti' | 'lgGrid'
	| 'ltDnDiag' | 'ltHorz' | 'ltUpDiag' | 'ltVert' | 'narHorz' | 'narVert'
	| 'openDmnd' | 'pct5' | 'pct10' | 'pct20' | 'pct25' | 'pct30' | 'pct40'
	| 'pct50' | 'pct60' | 'pct70' | 'pct75' | 'pct80' | 'pct90'
	| 'plaid' | 'shingle' | 'smCheck' | 'smConfetti' | 'smGrid' | 'solidDmnd'
	| 'sphere' | 'trellis' | 'upDiag' | 'vert' | 'wave' | 'weave'
	| 'wdDnDiag' | 'wdUpDiag' | 'zigZag'

export interface ShapePatternProps {
	/**
	 * Preset pattern
	 * @default 'cross'
	 */
	prst?: PresetPatternValues
	/**
	 * Foreground (pattern) color
	 * - falls back to top-level `ShapeFillProps.color` when omitted
	 * @example '000000'
	 */
	color?: Color
	/**
	 * Background color
	 * @default 'FFFFFF'
	 * @example 'FFFFFF'
	 */
	bgColor?: Color
}

/**
 * Picture fill (`a:blipFill`) for shapes and table cells
 * - stretch (ECMA-376 20.1.8.56) or tile (20.1.8.58)
 */
export interface ShapeImageFillProps {
	/**
	 * Image data (base64), with a mime header
	 * - one of `data` or `path` is required
	 * @example 'image/png;base64,iVBORw0KGgo...'
	 */
	data?: string
	/**
	 * Image path or URL
	 * - one of `data` or `path` is required
	 */
	path?: string
	/**
	 * How the image fills the shape
	 * @default 'stretch'
	 */
	sizing?: 'stretch' | 'tile'
	/**
	 * `tile` only: scale applied to each tile (percent)
	 * @default 100
	 */
	scale?: number
	/**
	 * `tile` only: where tiling starts
	 * @default 'tl'
	 */
	alignment?: 'tl' | 't' | 'tr' | 'l' | 'ctr' | 'r' | 'bl' | 'b' | 'br'
	/**
	 * Whether the fill rotates with the shape
	 * @default true
	 */
	rotateWithShape?: boolean
	/** relationship id resolved when the object is created @internal */
	_rId?: number
}

// used by: shape, table, text
export interface ShapeFillProps {
	/**
	 * Fill color
	 * - `HexColor` or `ThemeColor`
	 * - for `type:'pattern'`, used as the foreground color when `pattern.color` is omitted
	 * @example 'FF0000' // hex color (red)
	 * @example pptx.SchemeColor.text1 // Theme color (Text1)
	 */
	color?: Color
	/**
	 * Transparency (percent)
	 * - MS-PPT > Format Shape > Fill & Line > Fill > Transparency
	 * - range: 0-100
	 * @default 0
	 */
	transparency?: number
	/**
	 * Fill type
	 * @default 'solid'
	 * - `'gradient'` — nested definition via `gradient` (linear + radial)
	 * - `'linearGradient'` — flat sambauers/gradients API (`stops`/`angle`/… on this object)
	 * - `'pattern'` — pattern fill via `pattern`
	 * - `'image'` — picture fill via `image` (`a:blipFill`)
	 * - `'group'` — inherit the parent group's fill (`a:grpFill`)
	 */
	type?: 'none' | 'solid' | 'gradient' | 'linearGradient' | 'pattern' | 'image' | 'group'
	/**
	 * Gradient fill definition
	 * - required when `type` is `'gradient'` (ignored otherwise)
	 * @example { type:'gradient', gradient:{ angle:90, stops:[{pos:0,color:'FF0000'},{pos:100,color:'0000FF'}] } }
	 */
	gradient?: ShapeGradientProps
	/**
	 * Pattern fill definition (from hakrueger/pattern)
	 * - used when `type` is `'pattern'`
	 * @example { type:'pattern', pattern:{ prst:'ltHorz', color:'000000', bgColor:'FFFFFF' } }
	 */
	pattern?: ShapePatternProps
	/**
	 * Picture fill definition
	 * - required when `type` is `'image'`
	 * @example { type:'image', image:{ data:'image/png;base64,iV[...]', sizing:'tile' } }
	 */
	image?: ShapeImageFillProps
	/** relationship id for a picture fill without a nested `image` object @internal */
	_rId?: number

	/**
	 * Flat linear-gradient stops (`type: 'linearGradient'`, sambauers/gradients)
	 * @example { type:'linearGradient', angle:45, stops:[{position:0,color:'000000'},{position:100,color:'333333'}] }
	 */
	stops?: ShapeGradientStopProps[]
	/** Linear gradient angle in degrees (`type: 'linearGradient'`) */
	angle?: number
	/** Whether the gradient angle scales with the fill region (`type: 'linearGradient'`) */
	scaled?: boolean
	/**
	 * Whether the gradient rotates with its shape (`type: 'linearGradient'`)
	 * @default true
	 */
	rotWithShape?: boolean
	/** Gradient flip (`type: 'linearGradient'` / nested `gradient.flip`) */
	flip?: ShapeGradientFlip
	/** Tile rectangle percents 0-100 (`type: 'linearGradient'` / nested `gradient.tileRect`) */
	tileRect?: ShapeGradientTileRect

	/**
	 * Transparency (percent)
	 * @deprecated v3.3.0 - use `transparency`
	 */
	alpha?: number
	/**
	 * Image data URI for a DrawingML `a:blipFill` (table cells and other solid-fill sites).
	 * @example 'image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0...'
	 */
	data?: string
	/**
	 * Image path/URL for a DrawingML `a:blipFill`.
	 * @example '/images/cell-bg.png'
	 */
	path?: string
}
export type ShapeGradientFlip = 'none' | 'x' | 'xy' | 'y'
export interface ShapeGradientTileRect {
	/** Top inset percent 0-100 */
	t?: number
	/** Right inset percent 0-100 */
	r?: number
	/** Bottom inset percent 0-100 */
	b?: number
	/** Left inset percent 0-100 */
	l?: number
}
export interface ShapeGradientStopProps {
	/**
	 * Stop color
	 * - `HexColor`, `ThemeColor`, or `ModifiedThemeColor` (DrawingML color transforms on `EG_ColorChoice`)
	 */
	color: Color
	/**
	 * Stop position along the gradient (percent)
	 * - range: 0-100 (values outside the range are clamped)
	 */
	pos?: number
	/**
	 * Alias of `pos` (sambauers/gradients API)
	 * - range: 0-100
	 */
	position?: number
	/**
	 * Stop transparency (percent)
	 * - range: 0-100
	 * @default 0
	 */
	transparency?: number
}
export interface ShapeGradientProps {
	/**
	 * Gradient geometry
	 * @default 'linear'
	 */
	type?: 'linear' | 'radial'
	/**
	 * Gradient angle (degrees, clockwise)
	 * - 0 = left-to-right, 90 = top-to-bottom
	 * - normalized into the range 0-359
	 * @default 0
	 */
	angle?: number
	/**
	 * Whether the gradient angle scales with the fill region
	 * @default false
	 */
	scaled?: boolean
	/**
	 * Whether the gradient rotates with its shape
	 * @default true
	 */
	rotateWithShape?: boolean
	/**
	 * Alias of `rotateWithShape` (sambauers/gradients API)
	 * @default true
	 */
	rotWithShape?: boolean
	/**
	 * Gradient flip direction (DrawingML `a:gradFill@flip`)
	 * @default 'none'
	 */
	flip?: ShapeGradientFlip
	/**
	 * Tile rectangle insets (percent 0-100) — DrawingML `a:tileRect`
	 */
	tileRect?: ShapeGradientTileRect
	/**
	 * Gradient color stops
	 * - MS-PPT requires **at least 2 stops**; fewer degrades to a solid fill
	 * - stops are sorted by `pos`/`position` before being written
	 */
	stops: ShapeGradientStopProps[]
}
/** ECMA-376 ST_LineEndWidth / ST_LineEndLength */
export type LineArrowSize = 'sm' | 'med' | 'lg'
export interface ShapeLineProps extends ShapeFillProps {
	/**
	 * Line width (pt)
	 * @default 1
	 */
	width?: number
	/**
	 * Dash type
	 * @default 'solid'
	 */
	dashType?: 'solid' | 'dash' | 'dashDot' | 'lgDash' | 'lgDashDot' | 'lgDashDotDot' | 'sysDash' | 'sysDot'
	/**
	 * Line ending cap style. ECMA-376 §5.1.2.1.34 `<a:ln>@cap` / ST_LineCap: `flat` (default), `sq` (square, extends half width), `rnd` (round).
	 * @since v4.1.0 (issue #782)
	 * @default 'flat'
	 */
	cap?: 'flat' | 'sq' | 'rnd'
	/**
	 * Stroke alignment relative to the geometry path (`<a:ln>@algn`, ECMA-376 ST_PenAlignment)
	 * - `'ctr'` (center), `'in'` (inset), `'out'` (outset)
	 */
	align?: 'in' | 'ctr' | 'out'
	/**
	 * Begin arrow type
	 * @since v3.3.0
	 */
	beginArrowType?: 'none' | 'arrow' | 'diamond' | 'oval' | 'stealth' | 'triangle'
	/**
	 * End arrow type
	 * @since v3.3.0
	 */
	endArrowType?: 'none' | 'arrow' | 'diamond' | 'oval' | 'stealth' | 'triangle'
	/**
	 * Emit as a PowerPoint connector (`p:cxnSp`) attached to other shapes
	 * - Auto-set when `sourceId` / `targetId` are provided
	 * @see ZentoSoft/PptxGenJS connectors
	 */
	isConnector?: boolean
	/**
	 * Connected source shape id (`cNvPr` / `sId` of the start shape)
	 */
	sourceId?: number
	/**
	 * Connected target shape id (`cNvPr` / `sId` of the end shape)
	 */
	targetId?: number
	/**
	 * Source connection site index (see `pptx.anchor` for rect helpers)
	 */
	sourceAnchorPos?: number
	/**
	 * Target connection site index (see `pptx.anchor` for rect helpers)
	 */
	targetAnchorPos?: number
	/**
	 * Preset geometry adjustment values for bent/curved connectors
	 * @example [50000] // mid bend for bentConnector3
	 */
	curveadjust?: number[]
	/** `objectName` of the start shape (resolved to `sourceId` at emit) @internal */
	_sourceName?: string
	/** `objectName` of the end shape (resolved to `targetId` at emit) @internal */
	_targetName?: string
	/**
	 * Compound line type (`a:ln@cmpd`)
	 * @default 'sng'
	 */
	compound?: 'sng' | 'dbl' | 'thickThin' | 'thinThick' | 'tri'
	/**
	 * How line segments join at a corner (`a:round` / `a:bevel` / `a:miter`)
	 */
	join?: 'round' | 'bevel' | 'miter'
	/**
	 * `join: 'miter'` only: how far the miter may extend, as a percent of line width (`a:miter@lim`)
	 * @default 800
	 */
	miterLimit?: number
	/**
	 * Custom dash pattern (`a:custDash`), overriding `dashType`
	 * - each stop is a dash length and the gap after it, as a percent of line width
	 * @example [{ dash: 400, space: 300 }, { dash: 100, space: 300 }]
	 */
	custDash?: Array<{ dash: number, space: number }>
	/**
	 * Arrow head size (`a:headEnd@w` / `@len`)
	 * - `beginArrowType` selects the shape; this sizes it
	 * - a string applies to both width and length
	 */
	beginArrowSize?: LineArrowSize | { width?: LineArrowSize, length?: LineArrowSize }
	/**
	 * Arrow tail size (`a:tailEnd@w` / `@len`)
	 */
	endArrowSize?: LineArrowSize | { width?: LineArrowSize, length?: LineArrowSize }

	/**
	 * Dash type
	 * @deprecated v3.3.0 - use `dashType`
	 */
	lineDash?: 'solid' | 'dash' | 'dashDot' | 'lgDash' | 'lgDashDot' | 'lgDashDotDot' | 'sysDash' | 'sysDot'
	/**
	 * @deprecated v3.3.0 - use `beginArrowType`
	 */
	lineHead?: 'none' | 'arrow' | 'diamond' | 'oval' | 'stealth' | 'triangle'
	/**
	 * @deprecated v3.3.0 - use `endArrowType`
	 */
	lineTail?: 'none' | 'arrow' | 'diamond' | 'oval' | 'stealth' | 'triangle'
	/**
	 * Line width (pt)
	 * @deprecated v3.3.0 - use `width`
	 */
	pt?: number
	/**
	 * Line size (pt)
	 * @deprecated v3.3.0 - use `width`
	 */
	size?: number
}
// used by: chart, slide, table, text
export interface TextBaseProps {
	/**
	 * Horizontal alignment
	 * @default 'left'
	 */
	align?: HAlign
	/**
	 * Bold style
	 * @default false
	 */
	bold?: boolean
	/**
	 * Add a line-break
	 * @default false
	 */
	breakLine?: boolean
	/**
	 * Add standard or custom bullet
	 * - use `true` for standard bullet
	 * - pass object options for custom bullet
	 * @default false
	 */
	bullet?:
	| boolean
	| {
		/**
		 * Bullet type
		 * @default bullet
		 */
		type?: 'bullet' | 'number'
		/**
		 * Bullet character code (unicode)
		 * @since v3.3.0
		 * @example '25BA' // 'BLACK RIGHT-POINTING POINTER' (U+25BA)
		 */
		characterCode?: string
		/**
		 * Bullet color (`HexColor`, `ThemeColor`, or `ModifiedThemeColor`)
		 * @example 'FF0000' // red
		 * @example pptx.SchemeColor.accent1
		 */
		color?: Color
		/**
		 * Bullet size as a percent of the text size (`a:buSzPct`)
		 * - range: 25-400
		 * @default 100
		 */
		size?: number
		/**
		 * Bullet size in points (`a:buSzPts`), instead of a percent
		 */
		sizePts?: number
		/**
		 * Typeface for the bullet glyph (`a:buFont`)
		 * - needed for Wingdings-style character bullets
		 */
		fontFace?: string
		/**
		 * Picture bullet (`a:buBlip`) - base64 image data with a mime header
		 * - takes precedence over a character or number bullet
		 */
		image?: string
		/** relationship id of the picture bullet, resolved when the object is created @internal */
		_imageRId?: number
		/**
		 * Indentation (space between bullet and text) (points)
		 * @since v3.3.0
		 * @default 27 // DEF_BULLET_MARGIN
		 * @example 10 // Indents text 10 points from bullet
		 */
		indent?: number
		/**
		 * Ratio applied to the bullet margin to compute hanging indent (`<a:pPr>@indent`)
		 * @example 1 // hanging indent equals bullet margin
		 */
		hangingIndentRatio?: number
		/**
		 * Number type
		 * @since v3.3.0
		 * @example 'romanLcParenR' // roman numerals lower-case with paranthesis right
		 */
		numberType?:
		| 'alphaLcParenBoth'
		| 'alphaLcParenR'
		| 'alphaLcPeriod'
		| 'alphaUcParenBoth'
		| 'alphaUcParenR'
		| 'alphaUcPeriod'
		| 'arabicParenBoth'
		| 'arabicParenR'
		| 'arabicPeriod'
		| 'arabicPlain'
		| 'romanLcParenBoth'
		| 'romanLcParenR'
		| 'romanLcPeriod'
		| 'romanUcParenBoth'
		| 'romanUcParenR'
		| 'romanUcPeriod'
		/**
		 * Number bullets start at
		 * @since v3.3.0
		 * @default 1
		 * @example 10 // numbered bullets start with 10
		 */
		numberStartAt?: number

		// DEPRECATED

		/**
		 * Bullet code (unicode)
		 * @deprecated v3.3.0 - use `characterCode`
		 */
		code?: string
		/**
		 * Margin between bullet and text
		 * @since v3.2.1
		 * @deplrecated v3.3.0 - use `indent`
		 */
		marginPt?: number
		/**
		 * Number to start with (only applies to type:number)
		 * @deprecated v3.3.0 - use `numberStartAt`
		 */
		startAt?: number
		/**
		 * Number type
		 * @deprecated v3.3.0 - use `numberType`
		 */
		style?: string
	}
	/**
	 * Text color
	 * - `HexColor` or `ThemeColor`
	 * - MS-PPT > Format Shape > Text Options > Text Fill & Outline > Text Fill > Color
	 * @example 'FF0000' // hex color (red)
	 * @example pptx.SchemeColor.text1 // Theme color (Text1)
	 */
	color?: Color
	/**
	 * Font face name
	 * @example 'Arial' // Arial font
	 */
	fontFace?: string
	/**
	 * East-Asian typeface (`a:ea`). Falls back to `fontFace` when omitted.
	 * @example 'Microsoft YaHei'
	 */
	fontFaceEa?: string
	/**
	 * Complex-script typeface (`a:cs`). Falls back to `fontFace` when omitted.
	 * @example 'Arial'
	 */
	fontFaceCs?: string
	/**
	 * Symbol typeface (`a:sym`), for Wingdings-style glyphs
	 * @example 'Wingdings'
	 */
	fontFaceSym?: string
	/**
	 * Gradient text fill (`a:gradFill` on `a:rPr`). When set, overrides solid `color`.
	 * @example { type:'linear', angle:45, stops:[{ pos:0, color:'FF0000' }, { pos:100, color:'0000FF' }] }
	 */
	gradient?: ShapeGradientProps
	/**
	 * Font size
	 * @example 12 // Font size 12
	 */
	fontSize?: number
	/**
	 * Text highlight color (hex format, or object with color and optional transparency 0-100)
	 * @example 'FFFF00' // yellow
	 * @example { color: 'FFFF00', transparency: 50 } // 50% transparent yellow
	 */
	highlight?: HexColor | { color: HexColor; transparency?: number }
	/**
	 * italic style
	 * @default false
	 */
	italic?: boolean
	/**
	 * language
	 * - ISO 639-1 standard language code
	 * @default 'en-US' // english US
	 * @example 'fr-CA' // french Canadian
	 */
	lang?: string
	/**
	 * Add a soft line-break (shift+enter) before line text content
	 * @default false
	 * @since v3.5.0
	 */
	softBreakBefore?: boolean
	/**
	 * tab stops
	 * - PowerPoint: Paragraph > Tabs > Tab stop position
	 * @example [{ position:1 }, { position:3 }] // Set first tab stop to 1 inch, set second tab stop to 3 inches
	 */
	tabStops?: Array<{ position: number, alignment?: 'l' | 'r' | 'ctr' | 'dec' }>
	/**
	 * text direction
	 * `horz` = horizontal
	 * `vert` = rotate 90^
	 * `vert270` = rotate 270^
	 * `wordArtVert` = stacked
	 * @default 'horz'
	 */
	textDirection?: 'eaVert' | 'horz' | 'mongolianVert' | 'vert' | 'vert270' | 'wordArtVert' | 'wordArtVertRtl'
	/**
	 * Transparency (percent)
	 * - MS-PPT > Format Shape > Text Options > Text Fill & Outline > Text Fill > Transparency
	 * - range: 0-100
	 * @default 0
	 */
	transparency?: number
	/**
	 * underline properties
	 * - PowerPoint: Font > Color & Underline > Underline Style/Underline Color
	 * @default (none)
	 */
	underline?: {
		style?:
		| 'dash'
		| 'dashHeavy'
		| 'dashLong'
		| 'dashLongHeavy'
		| 'dbl'
		| 'dotDash'
		| 'dotDashHeave'
		| 'dotDotDash'
		| 'dotDotDashHeavy'
		| 'dotted'
		| 'dottedHeavy'
		| 'heavy'
		| 'none'
		| 'sng'
		| 'wavy'
		| 'wavyDbl'
		| 'wavyHeavy'
		color?: Color
	}
	/**
	 * vertical alignment
	 * @default 'top'
	 */
	valign?: VAlign
}

/**
 * MS-PPTX classification outcome (`ST_ClassificationOutcomeType`, §2.15).
 * Compliance metadata — emit only when explicitly set.
 */
export type ClassificationOutcome = 'none' | 'hdr' | 'ftr' | 'watermark'

/** Modern placeholder type extension (`CT_PlaceholderTypeACB`, MS-PPTX §2.22). */
export type PlaceholderTypeExt = 'cameo' | 'unknown'

/** Designer Service name/value tag (`CT_DesignerTag`, MS-PPTX §2.17.3.2). */
export interface DesignerTag {
	name: string
	val: string
}

/** Designer properties on a shape (`CT_DesignerDrawingProps`, MS-PPTX §2.17.1.1). */
export interface DesignerProps {
	/** Whether a design element is editable. @default false */
	edtDesignElem?: boolean
	/** Designer Service tags nested under `designPr`. */
	tags?: DesignerTag[]
}

/**
 * Opt-in MS-PPTX nvPr extensions: designElem (§2.2.17), classification (§2.2.18),
 * designPr (§2.2.19), and phTypeExt (§2.22). Classification is never defaulted.
 */
export interface NvPrExtensionProps {
	/**
	 * Mark the object as a Designer design element. MS-PPTX §2.5.1.1 `designElem`.
	 * Emitted on `p:nvPr` extLst URI `{386F3935-93C4-4BCD-93E2-E3B085C9AB24}`.
	 */
	designElem?: boolean
	/**
	 * Classification / compliance outcome. MS-PPTX §2.15.1.1 `classification`.
	 * Emitted only when set. URI `{1162E1C5-73C7-4A58-AE30-91384D911F3F}`.
	 */
	classification?: ClassificationOutcome
	/**
	 * Designer drawing properties. MS-PPTX §2.17.1.1 `designPr`.
	 * URI `{E7BDC344-281C-4309-B0C6-D0EE65EED2A8}`.
	 */
	designPr?: DesignerProps
	/**
	 * Modern placeholder type (`cameo` / `unknown`). MS-PPTX §2.22.1.1 `phTypeExt`.
	 * Nested under `p:ph` extLst URI `{56F484CC-4922-43CF-B6FB-B326C6A72FC8}`.
	 */
	phTypeExt?: PlaceholderTypeExt
}

export interface PlaceholderProps extends PositionProps, TextBaseProps, NvPrExtensionProps {
	name: string
	type: PLACEHOLDER_TYPE
	/**
	 * margin (points)
	 */
	margin?: Margin
	/**
	 * Placeholder background fill. Kept when a slide inherits layout defaults (caller fill wins).
	 */
	fill?: ShapeFillProps
	/**
	 * Text direction inside the placeholder (`p:ph@orient`)
	 * @default horz
	 */
	orient?: 'horz' | 'vert'
	/**
	 * How much of the layout the placeholder covers (`p:ph@sz`)
	 * @default full
	 */
	sz?: 'full' | 'half' | 'quarter'
	/**
	 * Mark the placeholder as drawn by the author rather than inherited layout furniture
	 * (`p:nvPr@userDrawn`)
	 * @default false
	 */
	userDrawn?: boolean
}
/**
 * Editing locks (ECMA-376 20.1.2.2.34 `a:spLocks` and its siblings)
 * - each is omitted unless set, so the values the library emits today are unchanged
 */
export interface ShapeLockProps {
	/** prevent grouping with other shapes */
	noGroup?: boolean
	/** prevent selection */
	noSelect?: boolean
	/** prevent rotation */
	noRotate?: boolean
	/** prevent changing the aspect ratio */
	noChangeAspect?: boolean
	/** prevent moving */
	noMove?: boolean
	/** prevent resizing */
	noResize?: boolean
	/** prevent editing the geometry points */
	noEditPoints?: boolean
	/** prevent dragging the adjust handles */
	noAdjustHandles?: boolean
	/** prevent changing arrowheads */
	noChangeArrowheads?: boolean
	/** prevent changing the preset geometry */
	noChangeShapeType?: boolean
	/** prevent editing the text */
	noTextEdit?: boolean
	/** pictures only: prevent cropping */
	noCrop?: boolean
	/** pictures only: prefer resizing relative to the original size */
	preferRelativeResize?: boolean
}
/**
 * Non-visual drawing properties beyond the name (ECMA-376 19.3.1.12 `p:cNvPr`)
 */
export interface NonVisualProps {
	/**
	 * Alt-text *title*, distinct from the description
	 * - PowerPoint: right-click > Edit Alt Text
	 */
	title?: string
	/**
	 * Hide the shape
	 * - it stays in the file and can be re-shown from the selection pane
	 * @default false
	 */
	hidden?: boolean
	/**
	 * Editing locks for this shape
	 */
	lock?: ShapeLockProps
}
export interface ObjectNameProps extends NonVisualProps {
	/**
	 * Object name
	 * - used instead of default "Object N" name
	 * - PowerPoint: Home > Arrange > Selection Pane...
	 * @since v3.10.0
	 * @default 'Object 1'
	 * @example 'Antenna Design 9'
	 */
	objectName?: string
	/**
	 * Explicit DrawingML shape id (`p:cNvPr@id`)
	 * - Required when other shapes attach connectors via `line.sourceId` / `line.targetId`
	 * - Must be unique on the slide; defaults to `slideObjectIndex + 2` when omitted
	 * @see ZentoSoft/PptxGenJS connectors
	 * @example 20
	 */
	sId?: number
	/**
	 * Shape modification identifier (MS-PPTX §2.3.1.19 `p14:modId` on `nvPr`).
	 * Updated each time the shape is modified; MUST be unique on the slide.
	 * Opt-in — omitted unless set. @example 1579011935
	 */
	modId?: number
}
export interface ThemeProps {
	/**
	 * Headings font face name
	 * @example 'Arial Narrow'
	 * @default 'Calibri Light'
	 */
	headFontFace?: string
	/**
	 * Body font face name
	 * @example 'Arial'
	 * @default 'Calibri'
	 */
	bodyFontFace?: string
	/**
	 * East-Asian theme typeface (`a:ea` on major/minor `fontScheme`)
	 * @example 'Microsoft YaHei'
	 */
	eaFontFace?: string
	/**
	 * Complex-script theme typeface (`a:cs` on major/minor `fontScheme`)
	 * @example 'Arial'
	 */
	csFontFace?: string
	/**
	 * Custom theme color scheme — exactly 12 hex colors, in order:
	 * dk1, lt1, dk2, lt2, accent1–6, hlink, folHlink
	 * @example ['1B1B1B','FFFFFF','44546A','E7E6E6','0B5FFF','ED7D31','A5A5A5','FFC000','5B9BD5','70AD47','0563C1','954F72']
	 */
	themeColors?: HexColor[]
	/**
	 * Theme name (`a:theme@name` and default `a:clrScheme@name`)
	 * @default 'Office Theme'
	 */
	name?: string
	/**
	 * Font scheme name (`a:fontScheme@name`)
	 * @default 'Office'
	 */
	fontSchemeName?: string
	/**
	 * Partial named color scheme slot overrides (hex with or without `#`).
	 * Supported slots: `dk1`, `lt1`, `dk2`, `lt2`, `accent1`–`accent6`, `hlink`, `folHlink`.
	 * Omitted slots keep the resolved `themeColors` or Office defaults.
	 * @example { dk1: '1A1A1A', lt1: 'FFFFFF', accent1: 'FF5A00' }
	 */
	colors?: Partial<Record<string, HexColor>>
	/**
	 * Hyperlink scheme color (`a:hlink` / `a:srgbClr`) as 6-digit hex, with or without `#`.
	 * Overrides `themeColors[10]` when both are set. Invalid values are ignored.
	 * @example 'FF0000'
	 * @default '0563C1'
	 */
	hlinkColor?: string
}

// image / media ==================================================================================
export type MediaType = 'audio' | 'online' | 'video' | 'audioCd' | 'wav'

/**
 * A point on an audio CD (`a:st`/`a:end`, ECMA-376 Part 1 §20.1.3.4 CT_AudioCDTime)
 */
export interface AudioCdTimeProps {
	/** CD track number (0-255) - required by the schema */
	track: number
	/**
	 * Offset into the track, in seconds
	 * @default 0
	 */
	time?: number
}

/**
 * CD audio source (`a:audioCd`, ECMA-376 Part 1 §20.1.3.3 CT_AudioCD)
 * - references the listener's CD drive, so it embeds nothing and needs no relationship
 */
export interface AudioCdProps {
	start: AudioCdTimeProps
	end: AudioCdTimeProps
}

export interface ImageProps extends PositionProps, DataOrPathProps, ObjectNameProps, AppearOnClickProps, NvPrExtensionProps {
	/**
	 * Pre-rendered PNG data URI for an SVG image's compatibility preview.
	 * Supply this when exporting in a worker or Node, where DOM rasterization is unavailable.
	 * The original SVG remains embedded. The preview must reflect any SVG fill color.
	 */
	svgPngData?: string
	/**
	 * Alt Text value ("How would you describe this object and its contents to someone who is blind?")
	 * - PowerPoint: [right-click on an image] > "Edit Alt Text..."
	 */
	altText?: string
	/**
	 * Flip horizontally?
	 * @default false
	 */
	flipH?: boolean
	/**
	 * Flip vertical?
	 * @default false
	 */
	flipV?: boolean
	hyperlink?: HyperlinkProps
	/**
	 * Mouse-over action, configured like `hyperlink` but triggered on hover
	 * - PowerPoint's Insert > Action > Mouse Over tab
	 * @example { hyperlinkHover: { slide: 3, tooltip: 'Jump to results' } }
	 */
	hyperlinkHover?: HyperlinkProps
	/**
	 * Image outline/border (a picture frame)
	 * @example { color: '696969', width: 2 } // 2pt dim-gray border
	 */
	line?: ShapeLineProps
	/**
	 * Alias of `line` (atomisystems image-border API). Same union as table `border` so `ObjectOptions` stays compatible.
	 * @example { color: 'FF0000', pt: 2 }
	 */
	border?: BorderProps | [BorderProps, BorderProps, BorderProps, BorderProps]
	/**
	 * Placeholder type
	 * - values: 'body' | 'header' | 'footer' | 'title' | et. al.
	 * @example 'body'
	 * @see https://docs.microsoft.com/en-us/office/vba/api/powerpoint.ppplaceholdertype
	 */
	placeholder?: string
	/**
	 * Image rotation (degrees)
	 * - range: -360 to 360
	 * @default 0
	 * @example 180 // rotate image 180 degrees
	 */
	rotate?: number
	/**
	 * Enable elliptical (circle/oval) image cropping
	 * - When `rectRadius` is set, that takes precedence (rounded rectangle)
	 * @default false
	 */
	rounding?: boolean
	/**
	 * Crop image to a rounded rectangle (from niranjan-uma-shankar/feature/html-to-pptx)
	 * - values: 0.0 to 1.0 (0 = sharp corners, 1 = maximum rounding)
	 * - when set, emits `prst="roundRect"` with an adjustment guide
	 * @example 0.2 // 20% corner radius
	 */
	rectRadius?: number
	/**
	 * Shadow Props
	 * - MS-PPT > Format Picture > Shadow
	 * @example
	 * { type: 'outer', color: '000000', opacity: 0.5, blur: 20,  offset: 20, angle: 270 }
	 */
	shadow?: ShadowProps
	/**
	 * Glow effect (`a:glow` in shape `effectLst`)
	 */
	glow?: TextGlowProps
	/**
	 * Soft-edge effect (`a:softEdge`)
	 */
	softEdge?: SoftEdgeProps
	/**
	 * Reflection effect (`a:reflection`)
	 */
	reflection?: ReflectionProps
	/**
	 * Blur effect (`a:blur` in picture `effectLst`)
	 */
	blur?: BlurProps
	/**
	 * Fill blended over the image's own fill (`a:fillOverlay`)
	 * @example { blend: 'mult', fill: { color: 'FF0000', transparency: 50 } }
	 */
	fillOverlay?: FillOverlayProps
	/**
	 * Emit the effects as a composed effect graph (`a:effectDag`) rather than an `a:effectLst`
	 */
	effectDag?: EffectDagProps
	/**
	 * Alpha (transparency) effects applied to the image itself (`a:blip`)
	 * @example { invert: true }
	 */
	alphaEffects?: ImageAlphaEffectProps
	/**
	 * Recolor and correction effects applied to the image itself (`a:blip`)
	 * - distinct from SVG path `fill` recolor
	 * @example { grayscale: true, brightness: 20, contrast: -10 }
	 */
	recolor?: ImageRecolorProps
	/**
	 * Theme style references (`p:style`)
	 * @example { fill: 1, line: 2, effect: 0, font: 'minor' }
	 */
	styleRef?: ShapeStyleProps
	/**
	 * Image sizing options
	 */
	sizing?: {
		/**
		 * Sizing type
		 */
		type: 'contain' | 'cover' | 'crop'
		/**
		 * Image width
		 * - inches or percentage
		 * @example 10.25 // position in inches
		 * @example '75%' // position as percentage of slide size
		 */
		w: Coord
		/**
		 * Image height
		 * - inches or percentage
		 * @example 10.25 // position in inches
		 * @example '75%' // position as percentage of slide size
		 */
		h: Coord
		/**
		 * Offset from left to crop image
		 * - `crop` only
		 * - inches or percentage
		 * @example 10.25 // position in inches
		 * @example '75%' // position as percentage of slide size
		 */
		x?: Coord
		/**
		 * Offset from top to crop image
		 * - `crop` only
		 * - inches or percentage
		 * @example 10.25 // position in inches
		 * @example '75%' // position as percentage of slide size
		 */
		y?: Coord
	}
	/**
	 * Direct percentage crop insets (`<a:srcRect l="..." t="..." r="..." b="..."/>`, ECMA-376 §5.1.10.55).
	 * Each side is a percentage (`0..100`) of the source image to crop away (1% = 1000 in DrawingML
	 * `ST_Percentage` units, where `100000` = 100%). Preserves the exact image box `w`/`h` (`<a:ext>`).
	 * @example { l: 21.88, r: 21.87 }
	 */
	crop?: { l?: number, t?: number, r?: number, b?: number }
	/**
	 * Transparency (percent)
	 * - MS-PPT > Format Picture > Picture > Picture Transparency > Transparency
	 * - range: 0-100
	 * @default 0
	 * @example 25 // 25% transparent
	 */
	transparency?: number
	/**
	 * Recolor SVG paths (Martin-N)
	 * - Hex `color` only; replaces existing `#RRGGBB` fills, or adds `fill` on bare `<path>` elements
	 * @example { color: 'FF0000' }
	 */
	fill?: ShapeFillProps
	/**
	 * Animation configuration
	 * - Can be a simple animation name or full configuration object
	 * @example 'fadein'
	 * @example { type: 'flyin', direction: 'left', duration: 1000 }
	 */
	animation?: string | AnimationConfig
}
/**
 * Add media (audio/video) to slide
 * @requires either `link` or `path`
 */
export interface MediaProps extends PositionProps, DataOrPathProps, ObjectNameProps, AppearOnClickProps, NvPrExtensionProps {
	/**
	 * Media type
	 * - Use 'online' to embed a YouTube video (only supported in recent versions of PowerPoint)
	 */
	type: MediaType
	/**
	 * Cover image
	 * @since 3.9.0
	 * @default "play button" image, gray background
	 */
	cover?: string
	/**
	 * media file extension
	 * - use when the media file path does not already have an extension, ex: "/folder/SomeSong"
	 * @since 3.9.0
	 * @default extension from file provided
	 */
	extn?: string
	/**
	 * Animation configuration
	 * - Can be a simple animation name or full configuration object
	 * @example 'fadein'
	 * @example { type: 'flyin', direction: 'left', duration: 1000 }
	 */
	animation?: string | AnimationConfig
	/**
	 * video embed link
	 * - works with YouTube
	 * - other sites may not show correctly in PowerPoint
	 * @example 'https://www.youtube.com/embed/Dph6ynRVyUc' // embed a youtube video
	 */
	link?: string
	/**
	 * full or local path
	 * @example 'https://freesounds/simpsons/bart.mp3' // embed mp3 audio clip from server
	 * @example '/sounds/simpsons_haha.mp3' // embed mp3 audio clip from local directory
	 */
	path?: string
	/**
	 * Trim playback start/end (milliseconds). MS-PPTX §2.3.3.18 `p14:media/p14:trim`.
	 * @example { st: 1000, end: 500 } // skip first 1s and last 0.5s
	 */
	trim?: { st?: number; end?: number }
	/**
	 * Audio fade in/out durations (milliseconds). MS-PPTX §2.3.3.15 `p14:media/p14:fade`.
	 * @example { in: 500, out: 1000 }
	 */
	fade?: { in?: number; out?: number }
	/**
	 * Media bookmarks (name + ms timestamp). MS-PPTX §2.3.3.11/12 `p14:media/p14:bmkLst`.
	 * @example [{ name: 'chorus', time: 30000 }]
	 */
	bookmarks?: { name: string; time: number }[]
	/**
	 * Mark the shape as a narration recording. MS-PPTX §2.2.14 `isNarration`.
	 * @default false
	 */
	isNarration?: boolean
	/**
	 * Start playing the media automatically when the slide is shown (no click needed).
	 * Implemented via the slide timing tree (`p:timing`) as a `mainSeq` `playFrom(0.0)`
	 * `mediacall` command (ECMA-376 §19.5.24 `CT_TLCommandBehavior`) paired with a
	 * `p:video`/`p:audio` media node (`CT_TLMediaNode` / MS-PPTX §2.3.3).
	 *
	 * Playback options (`autoplay`, `loop`, `fullScreen`, `mute`) are additive. Omitted/`false`
	 * is the default: click-to-play (`delay="indefinite"`), play once, windowed, unmuted.
	 * A timing-tree media node is emitted only when at least one option is `true`.
	 *
	 * Invalid (thrown by `addMedia`): `fullScreen` on `type: 'audio'` (`fullScrn` exists only on
	 * `CT_TLMediaNodeVideo`); any of these four on `type: 'online'` (linked videos have no
	 * embedded timing-tree media node).
	 * @default false (plays on click)
	 */
	autoplay?: boolean
	/**
	 * Loop the media until stopped ("Loop until Stopped" in the PowerPoint Playback tab).
	 * Sets `repeatCount="indefinite"` on the media node's `cTn` (ECMA-376 §19.5.33).
	 * @default false
	 */
	loop?: boolean
	/**
	 * Play the video full-screen (`p:video@fullScrn`, ECMA-376 §19.5.92 `CT_TLMediaNodeVideo`).
	 * Invalid on `type: 'audio'` and `type: 'online'`.
	 * @default false
	 */
	fullScreen?: boolean
	/**
	 * Mute the media's audio (`p:cMediaNode@mute`, ECMA-376 §19.5.30 `CT_TLCommonMediaNodeData`).
	 * Invalid on `type: 'online'`.
	 * @default false
	 */
	mute?: boolean
	/**
	 * MIME type of the referenced media (`a:audioFile@contentType`, `a:videoFile@contentType`)
	 * @example 'video/mp4'
	 */
	contentType?: string
	/**
	 * CD audio track range - required when `type` is `audioCd`
	 * @example { start: { track: 1 }, end: { track: 1, time: 30 } }
	 */
	audioCd?: AudioCdProps
	/**
	 * Mark the media frame as a photo (`p:nvPr@isPhoto`)
	 * @default false
	 */
	isPhoto?: boolean
	/**
	 * Mark the media frame as author-placed rather than layout furniture (`p:nvPr@userDrawn`)
	 * @default false
	 */
	userDrawn?: boolean
}

// groups =========================================================================================

/**
 * Group shape (`p:grpSp` / ECMA-376 PresentationML §19.3.1.22).
 * Child object coordinates are relative to the group origin.
 */
export interface GroupProps extends PositionProps, ObjectNameProps {
	/**
	 * Group rotation in degrees
	 * @default 0
	 */
	rotate?: number
	/**
	 * Group shadow (`a:effectLst` on `p:grpSpPr`)
	 */
	shadow?: ShadowProps
	/**
	 * Group fill (`EG_FillProperties` on `p:grpSpPr`)
	 * - child shapes can inherit this with `fill: { type: 'group' }`
	 */
	fill?: ShapeFillProps
	/** @internal child objects collected by `addGroup` */
	_objects?: ISlideObject[]
}

/**
 * Builder passed to `slide.addGroup(opts, group => { ... })`.
 * Child `x`/`y` are relative to the group origin.
 */
export interface Group {
	addShape(shapeName: SHAPE_NAME, options?: ShapeProps): Group
	addText(text: string | TextProps[], options?: TextPropsOptions): Group
	addImage(options: ImageProps): Group
	addGroup(options: GroupProps, build?: (group: Group) => void): Group
	addConnector(options?: ConnectorProps): Group
}

/**
 * Where a connector attaches to a shape (`a:stCxn`/`a:endCxn`)
 * - maps onto existing `line.sourceId`/`targetId` via `objectName` at emit time
 */
export interface ConnectionProps {
	/** `objectName` of the shape to glue to */
	shape: string
	/**
	 * Which connection site on that shape
	 * - a rectangle has 0 (top), 1 (left), 2 (bottom), 3 (right)
	 * @default 0
	 */
	site?: number
}

/**
 * Additive connector convenience (`slide.addConnector`)
 * - maps onto `addShape` + `line.isConnector` / sourceId / targetId
 */
export interface ConnectorProps extends PositionProps, ObjectNameProps {
	/**
	 * Connector geometry
	 * @default straightConnector1
	 */
	type?: 'line' | 'straightConnector1' | 'bentConnector2' | 'bentConnector3' | 'bentConnector4' | 'bentConnector5' | 'curvedConnector2' | 'curvedConnector3' | 'curvedConnector4' | 'curvedConnector5'
	/** line formatting, including arrow heads */
	line?: ShapeLineProps
	/**
	 * Rotation in degrees
	 * @default 0
	 */
	rotate?: number
	flipH?: boolean
	flipV?: boolean
	/** glue the start of the connector to a shape (`objectName`) */
	start?: ConnectionProps
	/** glue the end of the connector to a shape (`objectName`) */
	end?: ConnectionProps
	/** theme style references (`p:style`) */
	styleRef?: ShapeStyleProps
	shadow?: ShadowProps
	fill?: ShapeFillProps
}

// shapes =========================================================================================

export interface ShapeProps extends PositionProps, ObjectNameProps, AppearOnClickProps, NvPrExtensionProps {
	/**
	 * Horizontal alignment
	 * @default 'left'
	 */
	align?: HAlign
	/**
	 * Radius (only for pptx.shapes.PIE, pptx.shapes.ARC, pptx.shapes.BLOCK_ARC)
	 * - In the case of pptx.shapes.BLOCK_ARC you have to setup the arcThicknessRatio
	 * - values: [0-359, 0-359]
	 * @since v3.4.0
	 * @default [270, 0]
	 */
	angleRange?: [number, number]
	/**
	 * Radius (only for pptx.shapes.BLOCK_ARC)
	 * - You have to setup the angleRange values too
	 * - values: 0.0-1.0
	 * @since v3.4.0
	 * @default 0.5
	 */
	arcThicknessRatio?: number
	/**
	 * Shape fill color properties
	 * @example { color:'FF0000' } // hex color (red)
	 * @example { color:'0088CC', transparency:50 } // hex color, 50% transparent
	 * @example { color:pptx.SchemeColor.accent1 } // Theme color Accent1
	 */
	fill?: ShapeFillProps
	/**
	 * Flip shape horizontally?
	 * @default false
	 */
	flipH?: boolean
	/**
	 * Flip shape vertical?
	 * @default false
	 */
	flipV?: boolean
	/**
	 * Add hyperlink to shape
	 * @example hyperlink: { url: "https://github.com/gitbrent/pptxgenjs", tooltip: "Visit Homepage" },
	 */
	hyperlink?: HyperlinkProps
	/**
	 * Mouse-over action, configured like `hyperlink` but triggered on hover
	 * - PowerPoint's Insert > Action > Mouse Over tab
	 * @example { hyperlinkHover: { slide: 3, tooltip: 'Jump to results' } }
	 */
	hyperlinkHover?: HyperlinkProps
	/**
	 * Line options
	 */
	line?: ShapeLineProps
	/**
	 * Points (only for pptx.shapes.CUSTOM_GEOMETRY)
	 * - type: 'arc'
	 * - `hR` Shape Arc Height Radius
	 * - `wR` Shape Arc Width Radius
	 * - `stAng` Shape Arc Start Angle
	 * - `swAng` Shape Arc Swing Angle
	 * @see http://www.datypic.com/sc/ooxml/e-a_arcTo-1.html
	 * @example [{ x: 0, y: 0 }, { x: 10, y: 10 }] // draw a line between those two points
	 */
	points?: Array<
	| { x: Coord, y: Coord, moveTo?: boolean }
	| { x: Coord, y: Coord, curve: { type: 'arc', hR: Coord, wR: Coord, stAng: number, swAng: number } }
	| { x: Coord, y: Coord, curve: { type: 'cubic', x1: Coord, y1: Coord, x2: Coord, y2: Coord } }
	| { x: Coord, y: Coord, curve: { type: 'quadratic', x1: Coord, y1: Coord } }
	| { close: true }
	>
	/**
	 * Multiple path arrays for `custGeom` (SVG-derived shapes). Each inner array becomes one `a:path`.
	 */
	paths?: Array<NonNullable<ShapeProps['points']>>
	/**
	 * Custom `a:path@w` in EMU. When set, `points`/`paths` coordinates are used as-is (already EMU).
	 */
	pathW?: number
	/**
	 * Custom `a:path@h` in EMU. When set with `pathW`, `points`/`paths` coordinates are used as-is.
	 */
	pathH?: number
	/**
	 * Rounded rectangle radius (only for pptx.shapes.ROUNDED_RECTANGLE)
	 * - values: 0.0 to 1.0
	 * @default 0
	 */
	rectRadius?: number
	/**
	 * Rotation (degrees)
	 * - range: -360 to 360
	 * @default 0
	 * @example 180 // rotate 180 degrees
	 */
	rotate?: number
	/**
	 * Shadow options
	 * TODO: need new demo.js entry for shape shadow
	 */
	shadow?: ShadowProps
	/**
	 * Glow effect (`a:glow` in shape `effectLst`)
	 */
	glow?: TextGlowProps
	/**
	 * Soft-edge effect (`a:softEdge`)
	 */
	softEdge?: SoftEdgeProps
	/**
	 * Reflection effect (`a:reflection`)
	 */
	reflection?: ReflectionProps
	/**
	 * Blur effect (`a:blur` in shape `effectLst`)
	 */
	blur?: BlurProps
	/**
	 * Fill blended over the shape's own fill (`a:fillOverlay`)
	 * @example { blend: 'mult', fill: { color: 'FF0000', transparency: 50 } }
	 */
	fillOverlay?: FillOverlayProps
	/**
	 * Emit the effects as a composed effect graph (`a:effectDag`) rather than an `a:effectLst`
	 */
	effectDag?: EffectDagProps
	/**
	 * Theme style references (`p:style`)
	 * @example { fill: 1, line: 2, effect: 0, font: 'minor' }
	 */
	styleRef?: ShapeStyleProps

	/**
	 * @deprecated v3.3.0
	 */
	lineSize?: number
	/**
	 * @deprecated v3.3.0
	 */
	lineDash?: 'dash' | 'dashDot' | 'lgDash' | 'lgDashDot' | 'lgDashDotDot' | 'solid' | 'sysDash' | 'sysDot'
	/**
	 * @deprecated v3.3.0
	 */
	lineHead?: 'arrow' | 'diamond' | 'none' | 'oval' | 'stealth' | 'triangle'
	/**
	 * @deprecated v3.3.0
	 */
	lineTail?: 'arrow' | 'diamond' | 'none' | 'oval' | 'stealth' | 'triangle'
	/**
	 * Shape name (used instead of default "Shape N" name)
	 * @deprecated v3.10.0 - use `objectName`
	 */
	shapeName?: string
	/**
	 * Animation configuration
	 * - Can be a simple animation name or full configuration object
	 * @example 'fadein'
	 * @example { type: 'flyin', direction: 'left', duration: 1000 }
	 */
	animation?: string | AnimationConfig
}

// tables =========================================================================================

export interface TableToSlidesProps extends TableProps {
	_arrObjTabHeadRows?: TableRow[]
	// _masterSlide?: SlideLayout

	/**
	 * Add an image to slide(s) created during autopaging
	 * - `image` prop requires either `path` or `data`
	 * - see `DataOrPathProps` for details on `image` props
	 * - see `PositionProps` for details on `options` props
	 */
	addImage?: { image: DataOrPathProps, options: PositionProps }
	/**
	 * Add a shape to slide(s) created during autopaging
	 */
	addShape?: { shapeName: SHAPE_NAME, options: ShapeProps }
	/**
	 * Add a table to slide(s) created during autopaging
	 */
	addTable?: { rows: TableRow[], options: TableProps }
	/**
	 * Add a text object to slide(s) created during autopaging
	 */
	addText?: { text: TextProps[], options: TextPropsOptions }
	/**
	 * Whether to enable auto-paging
	 * - auto-paging creates new slides as content overflows a slide
	 * @default true
	 */
	autoPage?: boolean
	/**
	 * Auto-paging character weight
	 * - adjusts how many characters are used before lines wrap
	 * - range: -1.0 to 1.0
	 * @see https://gitbrent.github.io/PptxGenJS/docs/api-tables.html
	 * @default 0.0
	 * @example 0.5 // lines are longer (increases the number of characters that can fit on a given line)
	 */
	autoPageCharWeight?: number
	/**
	 * Auto-paging line weight
	 * - adjusts how many lines are used before slides wrap
	 * - range: -1.0 to 1.0
	 * @see https://gitbrent.github.io/PptxGenJS/docs/api-tables.html
	 * @default 0.0
	 * @example 0.5 // tables are taller (increases the number of lines that can fit on a given slide)
	 */
	autoPageLineWeight?: number
	/**
	 * Whether to repeat head row(s) on new tables created by autopaging
	 * @since v3.3.0
	 * @default false
	 */
	autoPageRepeatHeader?: boolean
	/**
	 * The `y` location to use on subsequent slides created by autopaging
	 * @default (top margin of Slide)
	 */
	autoPageSlideStartY?: number
	/**
	 * Column widths (inches)
	 */
	colW?: number | number[]
	/**
	 * Master slide name
	 * - define a master slide to have your auto-paged slides have corporate design, etc.
	 * @see https://gitbrent.github.io/PptxGenJS/docs/masters.html
	 */
	masterSlideName?: string
	/**
	 * Slide margin
	 * - this margin will be across all slides created by auto-paging
	 */
	slideMargin?: Margin

	/**
	 * @deprecated v3.3.0 - use `autoPageRepeatHeader`
	 */
	addHeaderToEach?: boolean
	/**
	 * @deprecated v3.3.0 - use `autoPageSlideStartY`
	 */
	newSlideStartY?: number
}
/**
 * 3-D bevel applied to a table cell (`a:bevel`, ECMA-376 Part 1 §20.1.5.3 CT_Bevel)
 */
export interface CellBevelProps {
	/**
	 * Bevel shape
	 * @default circle
	 */
	preset?: 'relaxedInset' | 'circle' | 'slope' | 'cross' | 'angle' | 'softRound' | 'convex' | 'coolSlant' | 'divot' | 'riblet' | 'hardEdge' | 'artDeco'
	/**
	 * Bevel width (inches)
	 * @default 0.083
	 */
	width?: number
	/**
	 * Bevel height (inches)
	 * @default 0.083
	 */
	height?: number
}

/**
 * Light rig for a 3-D table cell (`a:lightRig`, ECMA-376 Part 1 §20.1.5.5 CT_LightRig)
 * - both properties are required by the schema, so a partial value is not emitted
 */
export interface CellLightRigProps {
	rig: 'legacyFlat1' | 'legacyFlat2' | 'legacyFlat3' | 'legacyFlat4' | 'legacyNormal1' | 'legacyNormal2' | 'legacyNormal3' | 'legacyNormal4' | 'legacyHarsh1' | 'legacyHarsh2' | 'legacyHarsh3' | 'legacyHarsh4' | 'threePt' | 'balanced' | 'soft' | 'harsh' | 'flood' | 'contrasting' | 'morning' | 'sunrise' | 'sunset' | 'chilly' | 'freezing' | 'flat' | 'twoPt' | 'glow' | 'brightRoom'
	dir: 'tl' | 't' | 'tr' | 'l' | 'r' | 'bl' | 'b' | 'br'
}

/**
 * 3-D properties of a table cell (`a:cell3D`, ECMA-376 Part 1 §21.1.3.1 CT_Cell3D)
 */
export interface Cell3DProps {
	/**
	 * Cell bevel
	 * - `a:bevel` is required by the schema, so an `a:bevel` with schema defaults is written
	 *   whenever `cell3D` is set
	 */
	bevel?: CellBevelProps
	/**
	 * Surface material
	 * @default plastic
	 */
	material?: 'legacyMatte' | 'legacyPlastic' | 'legacyMetal' | 'legacyWireframe' | 'matte' | 'plastic' | 'metal' | 'warmMatte' | 'translucentPowder' | 'powder' | 'dkEdge' | 'softEdge' | 'clear' | 'flat' | 'softmetal'
	/** Light rig - dropped unless both `rig` and `dir` are set */
	lightRig?: CellLightRigProps
}

export interface TableCellProps extends TextBaseProps {
	/**
	 * Auto-paging character weight
	 * - adjusts how many characters are used before lines wrap
	 * - range: -1.0 to 1.0
	 * @see https://gitbrent.github.io/PptxGenJS/docs/api-tables.html
	 * @default 0.0
	 * @example 0.5 // lines are longer (increases the number of characters that can fit on a given line)
	 */
	autoPageCharWeight?: number
	/**
	 * Auto-paging line weight
	 * - adjusts how many lines are used before slides wrap
	 * - range: -1.0 to 1.0
	 * @see https://gitbrent.github.io/PptxGenJS/docs/api-tables.html
	 * @default 0.0
	 * @example 0.5 // tables are taller (increases the number of lines that can fit on a given slide)
	 */
	autoPageLineWeight?: number
	/**
	 * Whether text is centered both horizontally and vertically in the cell
	 * @default false
	 */
	anchorCtr?: boolean
	/**
	 * Cell border
	 */
	border?: BorderProps | [BorderProps, BorderProps, BorderProps, BorderProps]
	/**
	 * Diagonal border running bottom-left to top-right (`a:lnBlToTr`)
	 * - independent of `border`, which only covers the four edges
	 */
	borderDiagonalUp?: BorderProps
	/**
	 * Diagonal border running top-left to bottom-right (`a:lnTlToBr`)
	 * - independent of `border`, which only covers the four edges
	 */
	borderDiagonalDown?: BorderProps
	/**
	 * 3-D bevel and lighting for the cell
	 * @example { bevel: { preset: 'circle', width: 0.05, height: 0.05 }, material: 'metal' }
	 */
	cell3D?: Cell3DProps
	/**
	 * Cell colspan
	 */
	colspan?: number
	/**
	 * Whether text wider than the cell is clipped or allowed to overflow it
	 * @default clip
	 */
	horzOverflow?: 'clip' | 'overflow'
	/**
	 * Fill color
	 * @example { color:'FF0000' } // hex color (red)
	 * @example { color:'0088CC', transparency:50 } // hex color, 50% transparent
	 * @example { color:pptx.SchemeColor.accent1 } // theme color Accent1
	 */
	fill?: ShapeFillProps
	/** @internal rId of a cell `a:blipFill` image (registered at addTable) */
	_fillRid?: number
	hyperlink?: HyperlinkProps
	/**
	 * Mouse-over action, configured like `hyperlink` but triggered on hover
	 * - PowerPoint's Insert > Action > Mouse Over tab
	 * @example { hyperlinkHover: { slide: 3, tooltip: 'Jump to results' } }
	 */
	hyperlinkHover?: HyperlinkProps
	/**
	 * Cell margin (inches)
	 * @default 0
	 */
	margin?: Margin
	/**
	 * Cell rowspan
	 */
	rowspan?: number
	/**
	 * Text direction (Martin-N alias of `textDirection`)
	 * @deprecated use `textDirection`
	 */
	vert?: 'eaVert' | 'horz' | 'mongolianVert' | 'vert' | 'vert270' | 'wordArtVert' | 'wordArtVertRtl'
}
export interface TableProps extends PositionProps, TextBaseProps, ObjectNameProps, AppearOnClickProps, NvPrExtensionProps {
	_arrObjTabHeadRows?: TableRow[]

	/**
	 * Whether to enable auto-paging
	 * - auto-paging creates new slides as content overflows a slide
	 * @default false
	 */
	autoPage?: boolean
	/**
	 * Auto-paging character weight
	 * - adjusts how many characters are used before lines wrap
	 * - range: -1.0 to 1.0
	 * @see https://gitbrent.github.io/PptxGenJS/docs/api-tables.html
	 * @default 0.0
	 * @example 0.5 // lines are longer (increases the number of characters that can fit on a given line)
	 */
	autoPageCharWeight?: number
	/**
	 * Auto-paging line weight
	 * - adjusts how many lines are used before slides wrap
	 * - range: -1.0 to 1.0
	 * @see https://gitbrent.github.io/PptxGenJS/docs/api-tables.html
	 * @default 0.0
	 * @example 0.5 // tables are taller (increases the number of lines that can fit on a given slide)
	 */
	autoPageLineWeight?: number
	/**
	 * Whether table header row(s) should be repeated on each new slide creating by autoPage.
	 * Use `autoPageHeaderRows` to designate how many rows comprise the table header (1+).
	 * @default false
	 * @since v3.3.0
	 */
	autoPageRepeatHeader?: boolean
	/**
	 * Number of rows that comprise table headers
	 * - required when `autoPageRepeatHeader` is set to true.
	 * @example 2 - repeats the first two table rows on each new slide created
	 * @default 1
	 * @since v3.3.0
	 */
	autoPageHeaderRows?: number
	/**
	 * The `y` location to use on subsequent slides created by autopaging
	 * @default (top margin of Slide)
	 */
	autoPageSlideStartY?: number
	/**
	 * Table border
	 * - single value is applied to all 4 sides
	 * - array of values in TRBL order for individual sides
	 */
	border?: BorderProps | [BorderProps, BorderProps, BorderProps, BorderProps]
	/**
	 * Width of table columns (inches)
	 * - single value is applied to every column equally based upon `w`
	 * - array of values in applied to each column in order
	 * @default columns of equal width based upon `w`
	 */
	colW?: number | number[]
	/**
	 * Cell background color
	 * @example { color:'FF0000' } // hex color (red)
	 * @example { color:'0088CC', transparency:50 } // hex color, 50% transparent
	 * @example { color:pptx.SchemeColor.accent1 } // theme color Accent1
	 */
	fill?: ShapeFillProps
	/**
	 * Cell margin (inches)
	 * - affects all table cells, is superceded by cell options
	 */
	margin?: Margin
	/**
	 * Height of table rows (inches)
	 * - single value is applied to every row equally based upon `h`
	 * - array of values in applied to each row in order
	 * @default rows of equal height based upon `h`
	 */
	rowH?: number | number[]
	/**
	 * Apply special formatting to the first row (header emphasis)
	 * - only renders when a table style is in effect (see `tableStyleId`)
	 * @default false
	 */
	firstRow?: boolean
	/**
	 * Apply special formatting to the last row (totals emphasis)
	 * @default false
	 */
	lastRow?: boolean
	/**
	 * Apply special formatting to the first column
	 * @default false
	 */
	firstCol?: boolean
	/**
	 * Apply special formatting to the last column
	 * @default false
	 */
	lastCol?: boolean
	/**
	 * Band (alternate the fill of) the rows
	 * @default false
	 */
	bandRow?: boolean
	/**
	 * Band (alternate the fill of) the columns
	 * @default false
	 */
	bandCol?: boolean
	/**
	 * Lay the table out right-to-left (column order reversed) - ECMA-376 §5.1.6.13 `a:tblPr@rtl`
	 * @default false
	 */
	rtlMode?: boolean
	/**
	 * Table style id (GUID of a built-in PowerPoint table style, or a custom style from `pptx.tableStyles`)
	 * - required for `bandRow`/`firstRow`/etc. to have a visible effect
	 * @example '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}' // "Medium Style 2 - Accent 1"
	 */
	tableStyleId?: string
	/**
	 * Placeholder name to bind this table to (from a slide master/layout `placeholder` object of `type:'tbl'`).
	 * Emits `<p:ph type="tbl"/>` on the graphicFrame and inherits the placeholder geometry (ECMA-376 §4.4.1.33/§4.8.14, issue #856).
	 */
	placeholder?: string
	/**
	 * Animation configuration
	 * - Can be a simple animation name or full configuration object
	 * @example 'fadein'
	 * @example { type: 'flyin', direction: 'left', duration: 1000 }
	 */
	animation?: string | AnimationConfig
	/**
	 * @deprecated v3.3.0 - use `autoPageSlideStartY`
	 */
	newSlideStartY?: number
}

/**
 * Borders of one part of a table style (`a:tcBdr`, ECMA-376 Part 1 §21.1.3.11)
 */
export interface TableStyleBorderProps {
	left?: ShapeLineProps
	right?: ShapeLineProps
	top?: ShapeLineProps
	bottom?: ShapeLineProps
	/** horizontal borders between rows */
	insideH?: ShapeLineProps
	/** vertical borders between columns */
	insideV?: ShapeLineProps
}

/**
 * How one part of a table looks in a table style (`a:wholeTbl`, `a:band1H`, `a:firstRow`, ...)
 * - `a:tcTxStyle` carries the text half, `a:tcStyle` the cell half
 */
export interface TableStylePartProps {
	/** bold text - omitted leaves it to the theme */
	bold?: boolean
	/** italic text - omitted leaves it to the theme */
	italic?: boolean
	/** text colour */
	color?: Color
	/** cell fill */
	fill?: ShapeFillProps
	/** cell borders */
	borders?: TableStyleBorderProps
}

/**
 * A custom table style, written into `ppt/tableStyles.xml` (ECMA-376 Part 1 §14.2.9)
 * - reference it from a table with `tableStyleId: '<the same id>'`
 * - `id` and `name` are both required by the schema
 */
export interface TableStyleProps {
	/** Style GUID, braced and upper-case, e.g. `{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}` */
	id: string
	/** Name shown in PowerPoint's table-style gallery */
	name: string
	/** applies to every cell */
	wholeTable?: TableStylePartProps
	/** first banded row */
	band1H?: TableStylePartProps
	/** second banded row */
	band2H?: TableStylePartProps
	/** first banded column */
	band1V?: TableStylePartProps
	/** second banded column */
	band2V?: TableStylePartProps
	firstRow?: TableStylePartProps
	lastRow?: TableStylePartProps
	firstCol?: TableStylePartProps
	lastCol?: TableStylePartProps
	/** top-left cell */
	nwCell?: TableStylePartProps
	/** top-right cell */
	neCell?: TableStylePartProps
	/** bottom-left cell */
	swCell?: TableStylePartProps
	/** bottom-right cell */
	seCell?: TableStylePartProps
}

export interface TableCell {
	/** @internal assigned by the table builder; consumers pass plain `{ text, options }` objects */
	_type?: SLIDE_OBJECT_TYPES.tablecell
	/** lines in this cell (autoPage) */
	_lines?: TableCell[][]
	/** `text` prop but guaranteed to hold "TableCell[]" */
	_tableCells?: TableCell[]
	/** height in EMU */
	_lineHeight?: number
	_hmerge?: boolean
	_vmerge?: boolean
	_rowContinue?: number
	_optImp?: any

	text?: string | TableCell[] // TODO: FUTURE: 20210815: ONly allow `TableCell[]` dealing with string|TableCell[] *SUCKS*
	options?: TableCellProps
}
export interface TableRowSlide {
	rows: TableRow[]
}
export type TableRow = TableCell[]

// text ===========================================================================================
export interface TextGlowProps {
	/**
	 * Border color (hex format)
	 * @example 'FF3399'
	 */
	color?: HexColor
	/**
	 * opacity (0.0 - 1.0)
	 * @example 0.5
	 * 50% opaque
	 */
	opacity?: number
	/**
	 * size (points)
	 */
	size: number
}

/**
 * Refreshable text-run field type (`a:fld@type`, ECMA-376 21.1.2.2.4)
 */
export type TextFieldType =
	| 'slidenum' | 'datetime' | 'datetimeFigureOut'
	| 'datetime1' | 'datetime2' | 'datetime3' | 'datetime4' | 'datetime5' | 'datetime6' | 'datetime7'
	| 'datetime8' | 'datetime9' | 'datetime10' | 'datetime11' | 'datetime12' | 'datetime13'
	| 'headerfooter' | 'hdr' | 'ftr'

/**
 * Text-body attributes beyond wrap/insets/anchor (`a:bodyPr`, ECMA-376 21.1.2.1.1)
 * - omitted unless set, so default output does not change
 * - overflow uses the existing `vertOverflow` / `horzOverflow` options
 */
export interface TextBodyProps {
	/**
	 * Keep text upright when the shape is rotated (`a:bodyPr@upright`)
	 * @default false
	 */
	upright?: boolean
	/**
	 * Rotate the text body independently of the shape, in degrees (`a:bodyPr@rot`)
	 * - distinct from the shape's own `rotate`
	 */
	textRotate?: number
	/**
	 * Center the anchor point as well as the text (`a:bodyPr@anchorCtr`)
	 * @default false
	 */
	anchorCtr?: boolean
	/**
	 * Respect paragraph spacing before the first and after the last line (`a:bodyPr@spcFirstLastPara`)
	 * @default false
	 */
	spcFirstLastPara?: boolean
	/**
	 * Use legacy line-spacing rules (`a:bodyPr@compatLnSpc`)
	 * @default false
	 */
	compatLnSpc?: boolean
	/**
	 * Force anti-aliasing regardless of size (`a:bodyPr@forceAA`)
	 * @default false
	 */
	forceAA?: boolean
}
/**
 * Paragraph attributes beyond margins/alignment (`a:pPr`, ECMA-376 21.1.2.2.7)
 */
export interface ParagraphProps {
	/**
	 * Right margin in inches (`a:pPr@marR`)
	 */
	marR?: number
	/**
	 * Default tab stop interval in inches (`a:pPr@defTabSz`)
	 */
	defTabSz?: number
	/**
	 * Baseline alignment of glyphs within the line (`a:pPr@fontAlgn`)
	 */
	fontAlgn?: 'auto' | 't' | 'ctr' | 'base' | 'b'
	/**
	 * Apply East Asian line-breaking rules (`a:pPr@eaLnBrk`)
	 * - schema default is true; written only when turned off
	 * @default true
	 */
	eaLnBrk?: boolean
	/**
	 * Allow Latin words to break across lines (`a:pPr@latinLnBrk`)
	 * - schema default is true; written only when turned off
	 * @default true
	 */
	latinLnBrk?: boolean
	/**
	 * Apply hanging punctuation (`a:pPr@hangingPunct`)
	 * - schema default is true; written only when turned off
	 * @default true
	 */
	hangingPunct?: boolean
}
/**
 * Run attributes beyond bold/italic/size (`a:rPr`, ECMA-376 21.1.2.3.9)
 * - `caps` lives on `TextPropsOptions` (already present)
 */
export interface TextRunProps {
	/**
	 * Normalise glyph heights (`a:rPr@normalizeH`)
	 * @default false
	 */
	normalizeH?: boolean
	/**
	 * Exclude the run from spelling and grammar checking (`a:rPr@noProof`)
	 * @default false
	 */
	noProof?: boolean
	/**
	 * Mark the run as needing re-inspection (`a:rPr@dirty`)
	 * - previously hardcoded to `0`
	 * @default false
	 */
	dirty?: boolean
	/**
	 * Underline line properties (`a:uLn`), distinct from the underline colour
	 * - pass `'text'` to follow the run's own line (`a:uLnTx`)
	 */
	underlineLine?: 'text' | ShapeLineProps
}
export interface TextPropsOptions extends PositionProps, DataOrPathProps, TextBaseProps, ObjectNameProps, AppearOnClickProps, NvPrExtensionProps, TextBodyProps, ParagraphProps, TextRunProps {
	_bodyProp?: {
		// Note: Many of these duplicated as user options are transformed to _bodyProp options for XML processing
		autoFit?: boolean
		align?: TEXT_HALIGN
		anchor?: TEXT_VALIGN
		lIns?: number
		rIns?: number
		tIns?: number
		bIns?: number
		numCol?: number
		spcCol?: number
		vert?: 'eaVert' | 'horz' | 'mongolianVert' | 'vert' | 'vert270' | 'wordArtVert' | 'wordArtVertRtl'
		wrap?: boolean
		vertOverflow?: 'overflow' | 'ellipsis' | 'clip'
		horzOverflow?: 'overflow' | 'clip'
	}
	_lineIdx?: number

	baseline?: number
	/**
	 * Number of text columns (>=2 flows text across columns). ECMA-376 §5.1.5.1.4 `@numCol` (issue #1320)
	 * @default undefined (single column)
	 */
	columns?: number
	/**
	 * Gap between text columns in inches. ECMA-376 §5.1.5.1.4 `@spcCol` (issue #1320)
	 * @default 0
	 */
	columnGap?: number
	/**
	 * Text capitalization applied at render time (does not change stored characters).
	 * ECMA-376 §5.1.5.2.1 `CT_TextCharacterProperties@cap` / §5.1.12.64 `ST_TextCapsType`:
	 * - `none` no capitalization, `small` small caps, `all` all caps
	 * @default undefined (no cap attribute)
	 */
	caps?: 'none' | 'small' | 'all'
	/**
	 * Character spacing
	 */
	charSpacing?: number
	/**
	 * Text fit options
	 *
	 * MS-PPT > Format Shape > Shape Options > Text Box > "[unlabeled group]": [3 options below]
	 * - 'none' = Do not Autofit
	 * - 'shrink' = Shrink text on overflow
	 * - 'resize' = Resize shape to fit text
	 *
	 * **Note** 'shrink' and 'resize' only take effect after editing text/resize shape.
	 * Both PowerPoint and Word dynamically calculate a scaling factor and apply it when edit/resize occurs.
	 *
	 * There is no way for this library to trigger that behavior, sorry.
	 *
	 * Pass an object `{ type:'shrink', fontScale?, lnSpcReduction? }` to write explicit
	 * `<a:normAutofit>` scaling attributes (ECMA-376 §5.1.5.1.3): `fontScale` and `lnSpcReduction`
	 * are percentages 0–100 (issue #1199).
	 * @since v3.3.0
	 * @default "none"
	 */
	fit?: 'none' | 'shrink' | 'resize' | { type: 'shrink'; fontScale?: number; lnSpcReduction?: number }
	/**
	 * Explicit font scaling percentage (`1..100`) emitted as `fontScale` on `<a:normAutofit>`
	 * when `fit: 'shrink'` is set (ECMA-376 §5.1.5.1.3; `100` = `100000`).
	 */
	fontScale?: number
	/**
	 * Explicit line spacing reduction percentage (`0..100`) emitted as `lnSpcReduction` on
	 * `<a:normAutofit>` when `fit: 'shrink'` is set (ECMA-376 §5.1.5.1.3; `20` = `20000`).
	 */
	lnSpcReduction?: number
	/**
	 * Shape fill
	 * @example { color:'FF0000' } // hex color (red)
	 * @example { color:'0088CC', transparency:50 } // hex color, 50% transparent
	 * @example { color:pptx.SchemeColor.accent1 } // theme color Accent1
	 */
	fill?: ShapeFillProps
	/**
	 * Flip shape horizontally?
	 * @default false
	 */
	flipH?: boolean
	/**
	 * Flip shape vertical?
	 * @default false
	 */
	flipV?: boolean
	glow?: TextGlowProps
	hyperlink?: HyperlinkProps
	/**
	 * Mouse-over action, configured like `hyperlink` but triggered on hover
	 * - PowerPoint's Insert > Action > Mouse Over tab
	 * @example { hyperlinkHover: { slide: 3, tooltip: 'Jump to results' } }
	 */
	hyperlinkHover?: HyperlinkProps
	indentLevel?: number
	isTextBox?: boolean
	line?: ShapeLineProps
	/**
	 * Line spacing (pt)
	 * - PowerPoint: Paragraph > Indents and Spacing > Line Spacing: > "Exactly"
	 * @example 28 // 28pt
	 */
	lineSpacing?: number
	/**
	 * line spacing multiple (percent)
	 * - range: 0.0-9.99
	 * - PowerPoint: Paragraph > Indents and Spacing > Line Spacing: > "Multiple"
	 * @example 1.5 // 1.5X line spacing
	 * @since v3.5.0
	 */
	lineSpacingMultiple?: number
	/**
	 * Text box margin — array is **TRBL** (top, right, bottom, left), same as table margins.
	 * Maps to DrawingML `a:bodyPr` insets `tIns`/`rIns`/`bIns`/`lIns`
	 * (ECMA-376 Part 1 §5.1.5.1.1 `CT_TextBodyProperties`, `ST_Coordinate32` EMUs).
	 * Schema attribute order is lIns,tIns,rIns,bIns — that is XML order, not the API array.
	 * - values `>= 1` are points; values `< 1` are inches (same dual-unit rule as table cells)
	 * - PowerPoint: Format Shape > Shape Options > Size & Properties > Text Box > margins
	 * @example 0 // no margin
	 * @example 10 // 10pt on all sides
	 * @example 0.1 // 0.1" on all sides
	 * @example [10, 5, 10, 5] // T=10pt R=5pt B=10pt L=5pt
	 * @example [0.05, 0.1, 0.05, 0.1] // inches (PowerPoint "Normal")
	 */
	margin?: Margin
	outline?: { color: Color, size: number, transparency?: number }
	paraSpaceAfter?: number
	paraSpaceBefore?: number
	placeholder?: string
	/**
	 * WordArt text warp preset (`a:prstTxWarp` on `a:bodyPr`)
	 * @example 'textArchUp'
	 */
	presetShape?: TextShapeType
	/**
	 * Rounded rectangle radius (only for pptx.shapes.ROUNDED_RECTANGLE)
	 * - values: 0.0 to 1.0
	 * @default 0
	 */
	rectRadius?: number
	/**
	 * Rotation (degrees)
	 * - range: -360 to 360
	 * @default 0
	 * @example 180 // rotate 180 degrees
	 */
	rotate?: number
	/**
	 * Whether to enable right-to-left mode
	 * @default false
	 */
	rtlMode?: boolean
	/**
	 * Lay columns out right-to-left (`a:bodyPr@rtlCol`)
	 * - defaults to this text box's `rtlMode` when unset
	 */
	rtlColumns?: boolean
	/**
	 * Render this run as a field the consumer refreshes, rather than literal text (`a:fld`)
	 * - the run's `text` becomes the cached value, so consumers that do not refresh still show something
	 * @example { text: '22/08/2026', options: { field: 'datetime1' } }
	 */
	field?: TextFieldType
	/**
	 * Horizontal-in-vertical numerals for East Asian vertical text (`a:rPr@kumimoji`)
	 * @default false
	 */
	kumimoji?: boolean
	shadow?: ShadowProps
	/**
	 * Soft-edge effect (`a:softEdge` on the text shape)
	 */
	softEdge?: SoftEdgeProps
	/**
	 * Reflection effect (`a:reflection` on the text shape)
	 */
	reflection?: ReflectionProps
	/**
	 * Blur effect (`a:blur` on the text shape)
	 */
	blur?: BlurProps
	/**
	 * Fill blended over the text shape's own fill (`a:fillOverlay`)
	 */
	fillOverlay?: FillOverlayProps
	/**
	 * Emit the effects as a composed effect graph (`a:effectDag`) rather than an `a:effectLst`
	 */
	effectDag?: EffectDagProps
	/**
	 * Theme style references (`p:style`)
	 */
	styleRef?: ShapeStyleProps
	shape?: SHAPE_NAME
	/**
	 * Strikethrough style
	 * - `boolean` form is deprecated (v4.1.0): `true` maps to `'sngStrike'` - pass the string value instead
	 */
	strike?: boolean | 'dblStrike' | 'sngStrike'
	subscript?: boolean
	superscript?: boolean
	/**
	 * Vertical alignment
	 * @default middle
	 */
	valign?: VAlign
	vert?: 'eaVert' | 'horz' | 'mongolianVert' | 'vert' | 'vert270' | 'wordArtVert' | 'wordArtVertRtl'
	/**
	 * Text wrap
	 * @since v3.3.0
	 * @default true
	 */
	wrap?: boolean
	/**
	 * Vertical overflow of text that does not fit the shape.
	 * ECMA-376 §5.1.5.1.1 `CT_TextBodyProperties@vertOverflow`.
	 * @default overflow
	 * @since v4.1.17
	 */
	vertOverflow?: 'overflow' | 'ellipsis' | 'clip'
	/**
	 * Horizontal overflow of text that does not fit the shape.
	 * ECMA-376 §5.1.5.1.1 `CT_TextBodyProperties@horzOverflow`.
	 * @default overflow
	 * @since v4.1.17
	 */
	horzOverflow?: 'overflow' | 'clip'
	/**
	 * Prebuilt Office Math (OMML) fragment for this text run.
	 * Emitted as spec-valid MCE `<mc:AlternateContent><mc:Choice Requires="a14"><a14:m><m:oMathPara>…</m:oMathPara></a14:m></mc:Choice><mc:Fallback>…</mc:Fallback></mc:AlternateContent>`
	 * interleaved with surrounding `<a:r>` text runs. Bare `m:oMath` (without `a14:m` + `m:oMathPara`) is
	 * stripped or fails schema validation — the library normalizes and wraps it for you.
	 * Callers convert LaTeX/MathML → OMML themselves (e.g. MathLive + mathml2omml).
	 * Use `text: ''` for math-only runs; surrounding runs can still hold plain text.
	 * @example { text: '', options: { omml: '<m:oMath xmlns:m="…">…</m:oMath>' } }
	 * @since v4.1.0
	 */
	omml?: string
	/**
	 * Optional fallback content emitted inside `<mc:Fallback>` for an inline `omml` run.
	 * Consumers that do not advertise `a14` (such as LibreOffice Impress) render this fallback
	 * inline in place of `<a14:m>`.
	 * - Pass a `string` for a single styled `<a:r>` inheriting this run's styling.
	 * - Pass `TextProps[]` for rich multi-run fallback (e.g. italics, bold, sub/superscripts, Cambria Math).
	 * - When omitted, falls back to the run's `text` (if non-empty) or an empty `<a:r><a:rPr dirty="0"/><a:t/></a:r>`.
	 */
	ommlFallback?: string | TextProps[]
	/**
	 * Optional fallback picture (`<p:pic>`) wrapped alongside this text shape in a slide-level
	 * `<mc:AlternateContent><mc:Choice Requires="a14"><p:sp>…</p:sp></mc:Choice><mc:Fallback><p:pic>…</p:pic></mc:Fallback></mc:AlternateContent>`.
	 * Ideal for standalone display math: PowerPoint renders the native editable OMML `<p:sp>`,
	 * while consumers that do not advertise `a14` (e.g. LibreOffice Impress) render the fallback picture
	 * (including vector `<asvg:svgBlip>` when SVG `data`/`path` + `svgPngData` are supplied).
	 * Omitted `x`/`y`/`w`/`h`/`rotate` inherit from the parent text shape.
	 */
	fallbackImage?: ImageProps

	/**
	 * Whether "Fit to Shape?" is enabled
	 * @deprecated v3.3.0 - use `fit`
	 */
	autoFit?: boolean
	/**
	 * Whather "Shrink Text on Overflow?" is enabled
	 * @deprecated v3.3.0 - use `fit`
	 */
	shrinkText?: boolean
	/**
	 * Inset
	 * @deprecated v3.10.0 - use `margin`
	 */
	inset?: number
	/**
	 * Dash type
	 * @deprecated v3.3.0 - use `line.dashType`
	 */
	lineDash?: 'solid' | 'dash' | 'dashDot' | 'lgDash' | 'lgDashDot' | 'lgDashDotDot' | 'sysDash' | 'sysDot'
	/**
	 * @deprecated v3.3.0 - use `line.beginArrowType`
	 */
	lineHead?: 'none' | 'arrow' | 'diamond' | 'oval' | 'stealth' | 'triangle'
	/**
	 * @deprecated v3.3.0 - use `line.width`
	 */
	lineSize?: number
	/**
	 * @deprecated v3.3.0 - use `line.endArrowType`
	 */
	lineTail?: 'none' | 'arrow' | 'diamond' | 'oval' | 'stealth' | 'triangle'
	/**
	 * Animation configuration
	 * - Can be a simple animation name or full configuration object
	 * @example 'fadein'
	 * @example { type: 'flyin', direction: 'left', duration: 1000 }
	 */
	animation?: string | AnimationConfig
}
export interface TextProps {
	text?: string
	options?: TextPropsOptions
}

// charts =========================================================================================
// FUTURE: BREAKING-CHANGE: (soln: use `OptsDataLabelPosition|string` until 3.5/4.0)
/*
export interface OptsDataLabelPosition {
	pie: 'ctr' | 'inEnd' | 'outEnd' | 'bestFit'
	scatter: 'b' | 'ctr' | 'l' | 'r' | 't'
	// TODO: add all othere chart types
}
*/

export type ChartAxisTickMark = 'none' | 'inside' | 'outside' | 'cross'
export type ChartLineCap = 'flat' | 'round' | 'square'

export interface OptsChartData {
	_dataIndex?: number

	/**
	 * category labels
	 * @example ['Year 2000', 'Year 2010', 'Year 2020'] // single-level category axes labels
	 * @example [['Year 2000', 'Year 2010', 'Year 2020'], ['Decades', '', '']] // multi-level category axes labels
	 * @since `labels` string[][] type added v3.11.0
	 */
	labels?: string[] | string[][]
	/**
	 * series name
	 * @example 'Locations'
	 */
	name?: string
	/**
	 * bubble sizes
	 * @example [5, 1, 5, 1]
	 */
	sizes?: number[]
	/**
	 * category values
	 * @example [2000, 2010, 2020]
	 */
	values?: number[]
	/**
	 * Per-point custom Y error-bar magnitudes (symmetric plus/minus)
	 * - emits DrawingML `<c:errBars>` with `errValType="cust"`
	 * - values are packed into columns after all series in the embedded workbook
	 * @example [0.5, 0.3, 0.8]
	 * @see LanPodder/master
	 */
	errorrate?: number[]
	/**
	 * Series color - overrides the `chartColors` cycle for this series only
	 * - hex color or the string `'transparent'`
	 * - pie/doughnut charts colour each data point rather than each series: use `chartColors` for those
	 * @example 'FF0000' // this series is red, the rest follow `chartColors`
	 */
	color?: string
	/**
	 * Per-point custom data label text (replaces the numeric value label for that index)
	 * - sparse arrays are allowed: only defined string entries emit a custom `<c:dLbl>`
	 * - other points keep series-level `<c:dLbls>` defaults
	 * @example ['Q1', 'Q2', 'Q3', 'Q4']
	 * @example [undefined, 'Peak'] // only the second point is overridden
	 * @since v4.1.2
	 */
	dataLabels?: Array<string | undefined>
	/**
	 * "Value From Cells" data labels (DrawingML `c15:datalabelsRange`)
	 * - PowerPoint: Chart Design > Add Chart Element > Data Labels > More Options > Value From Cells
	 * - distinct from `dataLabels` (rich-text `<c:dLbl>`); use this for the Excel-linked range path
	 * @example ['10 units', '20 units', '30 units']
	 * @see Toukyh/fix-custom-label
	 */
	labelsRange?: string[]
	/**
	 * Per-series line dash for line/scatter/bubble (overrides chart-level `lineDash`)
	 * - DrawingML `a:prstDash` / ST_PresetLineDashVal
	 * @example 'dash'
	 */
	lineDash?: 'solid' | 'dash' | 'dashDot' | 'lgDash' | 'lgDashDot' | 'lgDashDotDot' | 'sysDash' | 'sysDot'
}
// Used internally, probably shouldn't be used by end users
export interface IOptsChartData extends OptsChartData {
	labels?: string[][]
}
export interface OptsChartGridLine {
	/**
	 * MS-PPT > Chart format > Format Major Gridlines > Line > Cap type
	 * - line cap type
	 * @default flat
	 */
	cap?: ChartLineCap
	/**
	 * Gridline color (`HexColor`, `ThemeColor`, or `ModifiedThemeColor`)
	 * - widened to `Color` so `IChartOpts` can extend both this and `IChartPropsTitle`
	 *   (`TextBaseProps.color` is also `Color` after theme-color support)
	 * @example 'FF3399'
	 */
	color?: Color
	/**
	 * Gridline size (points)
	 */
	size?: number
	/**
	 * Gridline style
	 */
	style?: 'solid' | 'dash' | 'dot' | 'none'
}
// TODO: 202008: chart types remain with predicated with "I" in v3.3.0 (ran out of time!)
export interface IChartMulti {
	type: CHART_NAME
	data: IOptsChartData[]
	options: IChartOptsLib
}
export interface IChartPropsFillLine {
	/**
	 * PowerPoint: Format Chart Area/Plot > Border ["Line"]
	 * @example border: {color: 'FF0000', pt: 1} // hex RGB color, 1 pt line
	 */
	border?: BorderProps
	/**
	 * PowerPoint: Format Chart Area/Plot Area > Fill
	 * @example fill: {color: '696969'} // hex RGB color value
	 * @example fill: {color: pptx.SchemeColor.background2} // Theme color value
	 * @example fill: {transparency: 50} // 50% transparency
	 */
	fill?: ShapeFillProps
}
export interface IChartAreaProps extends IChartPropsFillLine {
	/**
	 * Whether the chart area has rounded corners
	 * - only applies when either `fill` or `border` is used
	 * @default true
	 * @since v3.11
	 */
	roundedCorners?: boolean
}
export interface IChartPropsBase {
	/**
	 * Axis position
	 */
	axisPos?: 'b' | 'l' | 'r' | 't'
	/**
	 * Series / marker colors
	 * - use `'transparent'` for no fill on series and line/radar/scatter markers
	 * @example ['4472C4', 'transparent', 'ED7D31']
	 */
	chartColors?: Color[]
	/**
	 * opacity (0 - 100)
	 * @example 50 // 50% opaque
	 */
	chartColorsOpacity?: number
	dataBorder?: BorderProps
	displayBlanksAs?: string
	invertedColors?: Color[]
	lang?: string
	layout?: PositionProps
	shadow?: ShadowProps
	/**
	 * @default false
	 */
	showLabel?: boolean
	showLeaderLines?: boolean
	/**
	 * Show "Value From Cells" data labels (`c15:showDataLabelsRange`)
	 * - auto-enabled when a series has `labelsRange`
	 * @default false
	 * @see Toukyh/fix-custom-label
	 */
	showDataLabelsRange?: boolean
	/**
	 * @default false
	 */
	showLegend?: boolean
	/**
	 * @default false
	 */
	showPercent?: boolean
	/**
	 * @default false
	 */
	showSerName?: boolean
	/**
	 * @default false
	 */
	showTitle?: boolean
	/**
	 * @default false
	 */
	showValue?: boolean
	/**
	 * 3D Perspecitve
	 * - range: 0-120
	 * @default 30
	 */
	v3DPerspective?: number
	/**
	 * Right Angle Axes
	 * - Shows chart from first-person perspective
	 * - Overrides `v3DPerspective` when true
	 * - PowerPoint: Chart Options > 3-D Rotation
	 * @default false
	 */
	v3DRAngAx?: boolean
	/**
	 * X Rotation
	 * - PowerPoint: Chart Options > 3-D Rotation
	 * - range: 0-359.9
	 * @default 30
	 */
	v3DRotX?: number
	/**
	 * Y Rotation
	 * - range: 0-359.9
	 * @default 30
	 */
	v3DRotY?: number

	/**
	 * PowerPoint: Format Chart Area (Fill & Border/Line)
	 * @since v3.11
	 */
	chartArea?: IChartAreaProps
	/**
	 * PowerPoint: Format Plot Area (Fill & Border/Line)
	 * @since v3.11
	 */
	plotArea?: IChartPropsFillLine

	/**
	 * @deprecated v3.11.0 - use `plotArea.border`
	 */
	border?: BorderProps
	/**
	 * @deprecated v3.11.0 - use `plotArea.fill`
	 */
	fill?: HexColor
}
export interface IChartPropsAxisCat {
	/**
	 * Multi-Chart prop: array of cat axes
	 */
	catAxes?: IChartPropsAxisCat[]
	catAxisBaseTimeUnit?: string
	catAxisCrossesAt?: number | 'autoZero'
	catAxisHidden?: boolean
	catAxisLabelColor?: string
	catAxisLabelFontBold?: boolean
	catAxisLabelFontFace?: string
	catAxisLabelFontItalic?: boolean
	catAxisLabelFontSize?: number
	catAxisLabelFrequency?: string
	catAxisLabelPos?: 'none' | 'low' | 'high' | 'nextTo'
	catAxisLabelRotate?: number
	catAxisLineColor?: string
	catAxisLineShow?: boolean
	catAxisLineSize?: number
	catAxisLineStyle?: 'solid' | 'dash' | 'dot'
	catAxisMajorTickMark?: ChartAxisTickMark
	catAxisMajorTimeUnit?: string
	catAxisMajorUnit?: number
	catAxisMaxVal?: number
	catAxisMinorTickMark?: ChartAxisTickMark
	catAxisMinorTimeUnit?: string
	catAxisMinorUnit?: number
	catAxisMinVal?: number
	/** @since v3.11.0 */
	catAxisMultiLevelLabels?: boolean
	catAxisOrientation?: 'minMax' | 'maxMin'
	catAxisTitle?: string
	catAxisTitleColor?: string
	catAxisTitleFontFace?: string
	catAxisTitleFontSize?: number
	catAxisTitleRotate?: number
	catGridLine?: OptsChartGridLine
	catLabelFormatCode?: string
	/**
	 * Whether data should use secondary category axis (instead of primary)
	 * @default false
	 */
	secondaryCatAxis?: boolean
	showCatAxisTitle?: boolean
}
export interface IChartPropsAxisSer {
	serAxisBaseTimeUnit?: string
	serAxisHidden?: boolean
	serAxisLabelColor?: string
	serAxisLabelFontBold?: boolean
	serAxisLabelFontFace?: string
	serAxisLabelFontItalic?: boolean
	serAxisLabelFontSize?: number
	serAxisLabelFrequency?: string
	serAxisLabelPos?: 'none' | 'low' | 'high' | 'nextTo'
	serAxisLineColor?: string
	serAxisLineShow?: boolean
	serAxisMajorTimeUnit?: string
	serAxisMajorUnit?: number
	serAxisMinorTimeUnit?: string
	serAxisMinorUnit?: number
	serAxisOrientation?: string
	serAxisTitle?: string
	serAxisTitleColor?: string
	serAxisTitleFontFace?: string
	serAxisTitleFontSize?: number
	serAxisTitleRotate?: number
	serGridLine?: OptsChartGridLine
	serLabelFormatCode?: string
	showSerAxisTitle?: boolean
}
export interface IChartPropsAxisVal {
	/**
	 * Whether data should use secondary value axis (instead of primary)
	 * @default false
	 */
	secondaryValAxis?: boolean
	showValAxisTitle?: boolean
	/**
	 * Multi-Chart prop: array of val axes
	 */
	valAxes?: IChartPropsAxisVal[]
	valAxisCrossesAt?: number | 'autoZero'
	valAxisDisplayUnit?: 'billions' | 'hundredMillions' | 'hundreds' | 'hundredThousands' | 'millions' | 'tenMillions' | 'tenThousands' | 'thousands' | 'trillions'
	valAxisDisplayUnitLabel?: boolean
	valAxisHidden?: boolean
	valAxisLabelColor?: string
	valAxisLabelFontBold?: boolean
	valAxisLabelFontFace?: string
	valAxisLabelFontItalic?: boolean
	valAxisLabelFontSize?: number
	valAxisLabelFormatCode?: string
	valAxisLabelPos?: 'none' | 'low' | 'high' | 'nextTo'
	valAxisLabelRotate?: number
	valAxisLineColor?: string
	valAxisLineShow?: boolean
	valAxisLineSize?: number
	valAxisLineStyle?: 'solid' | 'dash' | 'dot'
	/**
	 * PowerPoint: Format Axis > Axis Options > Logarithmic scale - Base
	 * - range: 2-99
	 * @since v3.5.0
	 */
	valAxisLogScaleBase?: number
	valAxisMajorTickMark?: ChartAxisTickMark
	valAxisMajorUnit?: number
	valAxisMaxVal?: number
	valAxisMinorTickMark?: ChartAxisTickMark
	valAxisMinVal?: number
	valAxisOrientation?: 'minMax' | 'maxMin'
	valAxisTitle?: string
	valAxisTitleColor?: string
	valAxisTitleFontFace?: string
	valAxisTitleFontSize?: number
	valAxisTitleRotate?: number
	valGridLine?: OptsChartGridLine
	/**
	 * Value label format code
	 * - this also directs Data Table formatting
	 * @since v3.3.0
	 * @example '#%' // round percent
	 * @example '0.00%' // shows values as '0.00%'
	 * @example '$0.00' // shows values as '$0.00'
	 */
	valLabelFormatCode?: string
}
export interface IChartPropsChartBar {
	/**
	 * 3D bar shape
	 * @default 'box'
	 */
	bar3DShape?: 'box' | 'cone' | 'coneToMax' | 'cylinder' | 'pyramid' | 'pyramidToMax'
	/**
	 * Bar direction - horizontal bars or vertical columns
	 * @default 'col'
	 */
	barDir?: 'bar' | 'col'
	barGapDepthPct?: number
	/**
	 * MS-PPT > Format chart > Format Data Point > Series Options >  "Gap Width"
	 * - width (percent)
	 * - range: `0`-`500`
	 * @default 150
	 */
	barGapWidthPct?: number
	/**
	 * Bar grouping
	 * @default 'clustered'
	 */
	barGrouping?: 'clustered' | 'percentStacked' | 'stacked' | 'standard'
	/**
	 * MS-PPT > Format chart > Format Data Point > Series Options >  "Series Overlap"
	 * - overlap (percent)
	 * - range: `-100`-`100`
	 * @since v3.9.0
	 * @default 0
	 */
	barOverlapPct?: number
}
export interface IChartPropsChartDoughnut {
	dataNoEffects?: boolean
	holeSize?: number
}
export interface IChartPropsChartLine {
	/**
	 * MS-PPT > Chart format > Format Data Series > Line > Cap type
	 * - line cap type
	 * @default flat
	 */
	lineCap?: ChartLineCap
	/**
	 * MS-PPT > Chart format > Format Data Series > Marker Options > Built-in > Type
	 * - line dash type
	 * @default solid
	 */
	lineDash?: 'dash' | 'dashDot' | 'lgDash' | 'lgDashDot' | 'lgDashDotDot' | 'solid' | 'sysDash' | 'sysDot'
	/**
	 * MS-PPT > Chart format > Format Data Series > Marker Options > Built-in > Type
	 * - marker type
	 * @default circle
	 */
	lineDataSymbol?: 'circle' | 'dash' | 'diamond' | 'dot' | 'none' | 'square' | 'triangle'
	/**
	 * MS-PPT > Chart format > Format Data Series > [Marker Options] > Border > Color
	 * - border color
	 * @default circle
	 */
	lineDataSymbolLineColor?: string
	/**
	 * MS-PPT > Chart format > Format Data Series > [Marker Options] > Border > Width
	 * - border width (points)
	 * @default 0.75
	 */
	lineDataSymbolLineSize?: number
	/**
	 * MS-PPT > Chart format > Format Data Series > Marker Options > Built-in > Size
	 * - marker size
	 * - range: 2-72
	 * @default 6
	 */
	lineDataSymbolSize?: number
	/**
	 * MS-PPT > Chart format > Format Data Series > Line > Width
	 * - line width (points)
	 * - range: 0-1584
	 * @default 2
	 */
	lineSize?: number
	/**
	 * MS-PPT > Chart format > Format Data Series > Line > Smoothed line
	 * - "Smoothed line"
	 * @default false
	 */
	lineSmooth?: boolean
}
export interface IChartPropsChartPie {
	dataNoEffects?: boolean
	/**
	 * Pie/doughnut slice explosion distance as a percentage (`<c:explosion val="..."/>`)
	 * @example 10
	 */
	chartPieExplosion?: number
	/**
	 * MS-PPT > Format chart > Format Data Series > Series Options >  "Angle of first slice"
	 * - angle (degrees)
	 * - range: 0-359
	 * @since v3.4.0
	 * @default 0
	 */
	firstSliceAng?: number
}
export interface IChartPropsChartRadar {
	/**
	 * MS-PPT > Chart Type > Waterfall
	 * - radar chart type
	 * @default standard
	 */
	radarStyle?: 'standard' | 'marker' | 'filled' // TODO: convert to 'radar'|'markers'|'filled' in 4.0 (verbatim with PPT app UI)
}
/**
 * Options for the PowerPoint 2016+ chartex layouts (waterfall, funnel, treemap, sunburst, histogram,
 * box & whisker). Each is ignored by every other chart type.
 * @see MS-ODRAWXML 2.1
 */
export interface IChartPropsChartEx {
	/**
	 * MS-PPT > Chart Type > Histogram > Format Axis > "Number of bins"
	 * - fixed bin count; ignored when `chartExBinSize` is set
	 * - omit both to let PowerPoint choose the bins
	 * @example 8
	 */
	chartExBinCount?: number
	/**
	 * MS-PPT > Chart Type > Histogram > Format Axis > "Bin width"
	 * - fixed bin width, in value-axis units; takes precedence over `chartExBinCount`
	 * @example 5
	 */
	chartExBinSize?: number
	/**
	 * MS-PPT > Chart Type > Box & Whisker > Format Data Series > "Show mean line"
	 * @default false
	 */
	chartExMeanLine?: boolean
	/**
	 * MS-PPT > Chart Type > Treemap > Format Data Series > "Treemap Label Options"
	 * - how a parent category label is drawn over its children
	 * @default overlapping
	 */
	chartExParentLabels?: 'none' | 'overlapping' | 'banner'
	/**
	 * MS-PPT > Chart Type > Waterfall > "Set as Total"
	 * - zero-based indexes of the data points drawn as absolute totals rather than deltas
	 * @example [0, 4] // first and fifth bars are totals
	 */
	chartExSubtotals?: number[]
}
/**
 * Chart colour style (`cs:colorStyle` in `ppt/charts/colorsN.xml`)
 * - the palette PowerPoint's Change Colors gallery offers for the chart
 */
export interface ChartColorStyleProps {
	/**
	 * How the palette is walked
	 * @default cycle
	 */
	method?: 'cycle' | 'withinLinear' | 'acrossLinear' | 'withinLinearReversed' | 'acrossLinearReversed'
	/**
	 * Which entry of the Change Colors gallery is selected
	 * @default 10
	 */
	id?: number
	/**
	 * The palette itself
	 * @default the theme's six accent colours
	 */
	colors?: Color[]
}
export interface IChartPropsDataLabel {
	dataLabelBkgrdColors?: boolean
	dataLabelColor?: string
	dataLabelFontBold?: boolean
	dataLabelFontFace?: string
	dataLabelFontItalic?: boolean
	dataLabelFontSize?: number
	/**
	 * Data label format code
	 * @example '#%' // round percent
	 * @example '0.00%' // shows values as '0.00%'
	 * @example '$0.00' // shows values as '$0.00'
	 */
	dataLabelFormatCode?: string
	dataLabelFormatScatter?: 'custom' | 'customXY' | 'XY'
	/**
	 * Data label position
	 * - friendly names are translated to their OOXML codes; the codes themselves are still accepted
	 * - valid values differ per chart type: a value the chart type does not support is dropped with a
	 *   console warning rather than producing a file PowerPoint asks to repair
	 * @example 'outsideEnd' // bar/column, pie
	 * @example 'top' // line, scatter, radar
	 */
	dataLabelPosition?:
	| 'bottom' | 'center' | 'left' | 'right' | 'top' | 'insideEnd' | 'insideBase' | 'outsideEnd' | 'bestFit'
	| 'b' | 'ctr' | 'l' | 'r' | 't' | 'inEnd' | 'inBase' | 'outEnd'
}
export interface IChartPropsDataTable {
	dataTableFontSize?: number
	/**
	 * Data table format code
	 * @since v3.3.0
	 * @example '#%' // round percent
	 * @example '0.00%' // shows values as '0.00%'
	 * @example '$0.00' // shows values as '$0.00'
	 */
	dataTableFormatCode?: string
	/**
	 * Whether to show a data table adjacent to the chart
	 * @default false
	 */
	showDataTable?: boolean
	showDataTableHorzBorder?: boolean
	showDataTableKeys?: boolean
	showDataTableOutline?: boolean
	showDataTableVertBorder?: boolean
}
export interface IChartPropsLegend {
	legendColor?: string
	legendFontFace?: string
	legendFontSize?: number
	legendPos?: 'b' | 'l' | 'r' | 't' | 'tr'
	/**
	 * Manual legend placement (`<c:layout><c:manualLayout>`) as fractions of chart area (0–1)
	 * @example { x: 0.7, y: 0.1, w: 0.25, h: 0.5 }
	 */
	legendLayout?: { x?: number; y?: number; w?: number; h?: number }
}
export interface IChartPropsTitle extends TextBaseProps {
	title?: string
	titleAlign?: string
	titleBold?: boolean
	titleColor?: string
	titleFontFace?: string
	titleFontSize?: number
	titleItalic?: boolean
	titlePos?: { x: number, y: number }
	titleRotate?: number
}
export interface IChartOpts
	extends IChartPropsAxisCat,
	IChartPropsAxisSer,
	IChartPropsAxisVal,
	IChartPropsBase,
	IChartPropsChartBar,
	IChartPropsChartDoughnut,
	IChartPropsChartEx,
	IChartPropsChartLine,
	IChartPropsChartPie,
	IChartPropsChartRadar,
	IChartPropsDataLabel,
	IChartPropsDataTable,
	IChartPropsLegend,
	IChartPropsTitle,
	ObjectNameProps,
	OptsChartGridLine,
	PositionProps {
	/**
	 * Alt Text value ("How would you describe this object and its contents to someone who is blind?")
	 * - PowerPoint: [right-click on a chart] > "Edit Alt Text..."
	 */
	altText?: string
	/**
	 * Which entry of PowerPoint's Chart Styles gallery is selected (`cs:chartStyle@id`)
	 * - the style *definitions* written are Office's defaults regardless of this id, so it selects
	 *   the gallery entry rather than changing the formatting
	 * - opt-in for classic `c:chart` parts; ChartEx layouts always emit style/colors parts
	 * @default 201
	 */
	chartStyle?: number
	/**
	 * Chart colour style (`ppt/charts/colorsN.xml`)
	 * - distinct from `chartColors`, which sets the series colours directly on the chart
	 * - opt-in for classic `c:chart` parts; ChartEx layouts always emit style/colors parts
	 */
	chartColorStyle?: ChartColorStyleProps
	/**
	 * Animation configuration
	 * - Can be a simple animation name or full configuration object
	 * @example 'fadein'
	 * @example { type: 'flyin', direction: 'left', duration: 1000 }
	 */
	animation?: string | AnimationConfig
	/** Opt-in MS-PPTX nvPr design/classification extensions. */
	designElem?: boolean
	classification?: ClassificationOutcome
	designPr?: DesignerProps
}
export interface IChartOptsLib extends IChartOpts {
	_type?: CHART_NAME | CHARTEX_NAME | IChartMulti[] // TODO: v3.4.0 - move to `IChartOpts`, remove `IChartOptsLib`
}
export interface ISlideRelChart extends OptsChartData {
	type: CHART_NAME | CHARTEX_NAME | IChartMulti[]
	opts: IChartOptsLib
	data: IOptsChartData[]
	// internal below
	rId: number
	Target: string
	globalId: number
	fileName: string
}

// Core
// ====
// PRIVATE vvv
export interface ISlideRel {
	type: SLIDE_OBJECT_TYPES
	Target: string
	fileName?: string
	data: any[] | string
	opts?: IChartOpts
	path?: string
	extn?: string
	globalId?: number
	rId: number
	/** Override content type for extension parts (content-part / ink / Office App) */
	contentType?: string
}
export interface ISlideRelMedia {
	type: string
	opts?: MediaProps
	path?: string
	extn?: string
	data?: string | ArrayBuffer
	/** used to indicate that a media file has already been read/enocded (PERF) */
	isDuplicate?: boolean
	/**
	 * Media referenced rather than embedded: the relationship is written `TargetMode="External"`
	 * and no part is added to the package
	 * @internal
	 */
	isLinked?: boolean
	isSvgPng?: boolean
	/** SVG path recolor (Martin-N) — applied when encoding SVG media */
	fill?: ShapeFillProps
	svgSize?: { w: number, h: number }
	rId: number
	Target: string
}
export interface ISlideObject {
	_type: SLIDE_OBJECT_TYPES
	options?: ObjectOptions
	// text
	text?: TextProps[]
	// table
	arrTabRows?: TableCell[][]
	// chart
	chartRid?: number
	// image:
	image?: string
	imageRid?: number
	hyperlink?: HyperlinkProps
	/**
	 * Mouse-over action, configured like `hyperlink` but triggered on hover
	 * - PowerPoint's Insert > Action > Mouse Over tab
	 */
	hyperlinkHover?: HyperlinkProps
	// media
	media?: string
	mtype?: MediaType
	mediaRid?: number
	/**
	 * rId of the media frame's preview image - the media source kinds push different numbers of
	 * relationships, so the cover cannot be derived from `mediaRid`
	 * @internal
	 */
	_coverRid?: number
	shape?: SHAPE_NAME
	/** @internal group children (`p:grpSp`) */
	_objects?: ISlideObject[]
	/** @internal slide-level `<mc:Fallback><p:pic>…</p:pic></mc:Fallback>` image for text shapes with `options.fallbackImage` */
	_fallbackImage?: ISlideObject
	// zoom (MS-PPTX §2.9-§2.11)
	/** zoom kind: slide | section | summary @internal */
	zoomKind?: 'slide' | 'section' | 'summary'
	/** 1-based target slide number (slide zoom) @internal */
	zoomSlideNum?: number
	/** target section title (section/summary zoom) @internal */
	zoomSectionTitle?: string
	/** extra summary-zoom section titles (`sectionTitles`) @internal */
	zoomSectionTitles?: string[]
	/** resolved target section GUID (braced `{…}`), set at build @internal */
	zoomSectionId?: string
	/** resolved extra summary-zoom section GUIDs @internal */
	zoomSectionIds?: string[]
	/** cover/thumbnail image rId @internal */
	zoomRid?: number
	/** content-part / ink / Office App relationship id @internal */
	contentPartRid?: number
	/** content-part kind: generic (`sp` fallback) or ink (`pic` fallback) @internal */
	contentPartKind?: 'content' | 'ink'
	/** cover/thumbnail image rId for ink / Office App pic fallback @internal */
	coverRid?: number
	/** MS-PPTX §2.3.2.2 bwMode on contentPart @internal */
	contentPartBwMode?: string
}
// PRIVATE ^^^

/**
 * Zip compression applied to the exported file
 * - 'none': store uncompressed (fastest)
 * - 'fast': DEFLATE level 1 (quick, decent savings)
 * - 'best': DEFLATE level 9 (smallest file, slowest)
 */
export type CompressionLevel = 'none' | 'fast' | 'best'

/**
 * Failed media/image load policy.
 * `'placeholder'` isolates one asset; it does not swallow invalid API usage.
 */
export type MediaOnError = 'throw' | 'placeholder'

/** Font file formats supported by embedded TrueType fonts (`addFont`) */
export type EmbedFontType = 'ttf' | 'otf' | 'woff' | 'eot'

/**
 * Options for `pptx.addFont()` — opt-in embed of a caller-supplied font.
 * The library ships no fonts. Callers must have a license that permits
 * embedding the supplied `fontFile` into a PPTX.
 */
export interface AddFontOptions {
	/** Font family name referenced by `fontFace` on text/shapes */
	fontFace: string
	/** Raw font file bytes (caller-supplied; not bundled with this library) */
	fontFile: ArrayBuffer
	/** Source font format */
	fontType: EmbedFontType
}

export interface WriteBaseProps {
	/**
	 * Whether to compress export (can save substantial space, but takes a bit longer to export)
	 * @default false
	 * @since v3.5.0
	 * @deprecated v4.1.0 - set `compression` on the presentation instead (`pptx.compression = 'best'`) - a
	 * boolean per-write flag cannot express a level and compression is document config, not a per-call concern
	 */
	compression?: boolean
}
export interface WriteProps extends WriteBaseProps {
	/**
	 * Output type
	 * - values: 'arraybuffer' | 'base64' | 'binarystring' | 'blob' | 'nodebuffer' | 'uint8array' | 'STREAM'
	 * @default 'blob'
	 */
	outputType?: WRITE_OUTPUT_TYPE
}
export interface WriteFileProps extends WriteBaseProps {
	/**
	 * Export file name
	 * @default 'Presentation.pptx'
	 */
	fileName?: string
}
export interface SectionProps {
	/** @internal managed by the library; consumers only pass `{ title, order? }` */
	_type?: 'user' | 'default'
	/** @internal slides in this section, populated at build time */
	_slides?: PresSlide[]
	/** Stable GUID for section-zoom anchors (MS-PPTX §2.9). Auto-assigned at build if unset. @internal */
	_id?: string

	/**
	 * Section title
	 */
	title: string
	/**
	 * Section order - uses to add section at any index
	 * - values: 1-n
	 */
	order?: number
	/**
	 * Optional stable GUID written to `p14:section/@id` (MS-PPTX §2.3.3.21).
	 * Accepts with or without braces. Auto-generated at build if omitted.
	 */
	id?: string
}
export interface PresLayout {
	_sizeW?: number
	_sizeH?: number

	/**
	 * Layout Name
	 * @example 'LAYOUT_WIDE'
	 */
	name: string
	width: number
	height: number
}
/**
 * Argument to `defineLayout()` - dimensions may be given as `width`/`height` or as `w`/`h`
 */
export interface DefineLayoutProps {
	/**
	 * Layout name
	 * @example 'A3'
	 */
	name: string
	/** Layout width (inches) - or use `w` */
	width?: number
	/** Layout height (inches) - or use `h` */
	height?: number
	/** Layout width (inches) - alias of `width` */
	w?: number
	/** Layout height (inches) - alias of `height` */
	h?: number
}
export interface SlideNumberProps extends PositionProps, TextBaseProps {
	/**
	 * margin (points)
	 */
	margin?: Margin // TODO: convert to inches in 4.0 (valid values are 0-22)
}
/**
 * ECMA-376 20.1.10.14 ST_ColorSchemeIndex - a slot in the theme's colour scheme
 */
export type ColorSchemeIndex = 'dk1' | 'lt1' | 'dk2' | 'lt2' | 'accent1' | 'accent2' | 'accent3' | 'accent4' | 'accent5' | 'accent6' | 'hlink' | 'folHlink'

/**
 * Per-layout colour map override (`p:clrMapOvr` > `a:overrideClrMapping`)
 * - remaps the presentation's colour slots for one layout
 * - all twelve attributes are required by the schema, so anything left unset is filled from the
 *   identity map (which is what inheriting the master's mapping means)
 */
export interface ColorMapOverrideProps {
	bg1?: ColorSchemeIndex
	tx1?: ColorSchemeIndex
	bg2?: ColorSchemeIndex
	tx2?: ColorSchemeIndex
	accent1?: ColorSchemeIndex
	accent2?: ColorSchemeIndex
	accent3?: ColorSchemeIndex
	accent4?: ColorSchemeIndex
	accent5?: ColorSchemeIndex
	accent6?: ColorSchemeIndex
	hlink?: ColorSchemeIndex
	folHlink?: ColorSchemeIndex
}

/**
 * ECMA-376 19.7.15 ST_SlideLayoutType - the placeholder arrangement a layout describes
 * - PowerPoint's layout gallery and its Reset Layout command read this
 */
export type SlideLayoutType = 'title' | 'tx' | 'twoColTx' | 'tbl' | 'txAndChart' | 'chartAndTx' | 'dgm' | 'chart' | 'txAndClipArt' | 'clipArtAndTx' | 'titleOnly' | 'blank' | 'txAndObj' | 'objAndTx' | 'objOnly' | 'obj' | 'txAndMedia' | 'mediaAndTx' | 'objOverTx' | 'txOverObj' | 'txAndTwoObj' | 'twoObjAndTx' | 'twoObjOverTx' | 'fourObj' | 'vertTx' | 'clipArtAndVertTx' | 'vertTitleAndTx' | 'vertTitleAndTxOverChart' | 'twoObj' | 'objAndTwoObj' | 'twoObjAndObj' | 'cust' | 'secHead' | 'twoTxTwoObj' | 'objTx' | 'picTx'

export interface SlideMasterProps {
	/**
	 * Unique name for this master
	 */
	title: string
	/**
	 * Which placeholder arrangement this layout describes (`p:sldLayout@type`)
	 * - PowerPoint's New Slide gallery groups layouts by this, and Reset Layout trusts it
	 * @default cust
	 */
	layoutType?: SlideLayoutType
	/**
	 * Name shown for the layout in PowerPoint's gallery (`@matchingName`)
	 * - unset writes nothing; PowerPoint then falls back to the layout name from `title`
	 */
	matchingName?: string
	/**
	 * Keep the layout in the deck even when no slide uses it (`@preserve`)
	 * @default true
	 */
	preserve?: boolean
	/**
	 * Draw the master's shapes behind slides using this layout (`@showMasterSp`)
	 * @default true
	 */
	showMasterShapes?: boolean
	/**
	 * Play the master's placeholder animations on slides using this layout (`@showMasterPhAnim`)
	 * @default true
	 */
	showMasterPlaceholderAnimation?: boolean
	/**
	 * Mark the layout as drawn by the author rather than generated (`@userDrawn`)
	 * @default false
	 */
	userDrawn?: boolean
	/**
	 * Remap the theme's colour slots for this layout only (`p:clrMapOvr`)
	 * - with none set the layout inherits the master's mapping, which is today's behaviour
	 */
	colorMapOverride?: ColorMapOverrideProps
	/**
	 * Transition applied to slides using this layout (`p:transition`)
	 */
	transition?: SlideTransitionProps
	background?: BackgroundProps
	margin?: Margin
	slideNumber?: SlideNumberProps
	objects?: Array< | { chart: IChartOpts }
	| { image: ImageProps }
	| { line: ShapeProps }
	| { rect: ShapeProps }
	| { roundRect: ShapeProps }
	| { text: { text?: string | TextProps[], options?: TextPropsOptions } }
	/** any of the 180+ shape types (`line`/`rect` above are shorthands) */
	| { shape: { type: SHAPE_NAME, options?: ShapeProps } }
	| { table: { rows: TableRow[], options?: TableProps } }
	| { media: MediaProps }
	| {
		placeholder: {
			options: PlaceholderProps
			/**
			 * Text to be shown in placeholder (shown until user focuses textbox or adds text)
			 * - Leave blank to have powerpoint show default phrase (ex: "Click to add title")
			 * - `TextProps[]` for mixed runs (bold/color/etc.)
			 */
			text?: string | TextProps[]
		}
	}>

	/**
	 * @deprecated v3.3.0 - use `background`
	 */
	bkgd?: string | BackgroundProps
}
export interface ObjectOptions extends ImageProps, PositionProps, ShapeProps, TableCellProps, TextPropsOptions {
	_placeholderIdx?: number
	_placeholderType?: PLACEHOLDER_TYPE
	/** placeholder text direction (`p:ph@orient`) */
	orient?: 'horz' | 'vert'
	/** placeholder size (`p:ph@sz`) */
	sz?: 'full' | 'half' | 'quarter'
	/** author-placed rather than layout furniture (`p:nvPr@userDrawn`) */
	userDrawn?: boolean
	/** image added without `w`/`h`: size it from the image itself during export @internal */
	_sizeFromImage?: boolean
	/** Caller set this axis; placeholder geometry must not overwrite it. */
	_explicitX?: boolean
	_explicitY?: boolean
	_explicitW?: boolean
	_explicitH?: boolean

	cx?: Coord
	cy?: Coord
	margin?: Margin
	colW?: number | number[] // table
	rowH?: number | number[] // table
	// MS-PPTX §2.3.3.14 media extras + §2.2.14 narration (media objects only)
	trim?: { st?: number; end?: number }
	fade?: { in?: number; out?: number }
	bookmarks?: { name: string; time: number }[]
	isNarration?: boolean
	// Playback behaviour (ECMA-376 §19.5 CT_TLMediaNode — drives the slide timing tree)
	autoplay?: boolean
	loop?: boolean
	fullScreen?: boolean
	mute?: boolean
	/** MIME type of referenced media (`a:audioFile@contentType`) @internal */
	contentType?: string
	/** CD audio track range (`a:audioCd`) @internal */
	audioCd?: AudioCdProps
	/** media frame marked as a photo (`p:nvPr@isPhoto`) @internal */
	isPhoto?: boolean
	/** media referenced rather than embedded @internal */
	isLinked?: boolean
	// MS-PPTX §2.8 CT_ZoomObjectProperties (zoom objects only)
	returnToParent?: boolean
	showBg?: boolean
	transitionDur?: number
	// MS-PPTX §2.11 CT_SummaryZoomObject attrs (summary zoom only)
	zoomTitle?: string
	zoomDescr?: string
	offsetFactorX?: number
	offsetFactorY?: number
	scaleFactorX?: number
	scaleFactorY?: number
	// MS-PPTX §2.2.17–§2.2.19 / §2.22 nvPr extensions (opt-in)
	designElem?: boolean
	classification?: ClassificationOutcome
	designPr?: DesignerProps
	phTypeExt?: PlaceholderTypeExt
}
export interface SlideBaseProps {
	_allocChartId: () => number
	_bkgdImgRid?: number
	_margin?: Margin
	_name?: string
	_presLayout: PresLayout
	_rels: ISlideRel[]
	_relsChart: ISlideRelChart[] // needed as we use args:"PresSlide|SlideLayout" often
	_relsMedia: ISlideRelMedia[] // needed as we use args:"PresSlide|SlideLayout" often
	_slideNum: number | null
	_slideNumberProps?: SlideNumberProps
	_slideObjects: ISlideObject[]

	background?: BackgroundProps
	/**
	 * @deprecated v3.3.0 - use `background`
	 */
	bkgd?: string | BackgroundProps
}
export interface SlideLayout extends SlideBaseProps {
	layoutType?: SlideLayoutType
	matchingName?: string
	preserve?: boolean
	showMasterShapes?: boolean
	showMasterPlaceholderAnimation?: boolean
	userDrawn?: boolean
	colorMapOverride?: ColorMapOverrideProps
	transition?: SlideTransitionProps
	_slide?: {
		_bkgdImgRid?: number
		back: string
		color: string
		hidden?: boolean
	}
}
export interface PresSlide extends SlideBaseProps {
	_rId: number
	_slideLayout: SlideLayout
	_slideId: number

	addChart: (type: CHART_NAME | CHARTEX_NAME | IChartMulti[], data: IOptsChartData[], options?: IChartOpts) => PresSlide
	addImage: (options: ImageProps) => PresSlide
	addMedia: (options: MediaProps) => PresSlide
	addNotes: (notes: string) => PresSlide
	addShape: (shapeName: SHAPE_NAME, options?: ShapeProps) => PresSlide
	addTable: (tableRows: TableRow[], options?: TableProps) => PresSlide
	addText: (text: string | TextProps[], options?: TextPropsOptions) => PresSlide
	/**
	 * Group shape (`p:grpSp`). Child `x`/`y` are relative to the group origin.
	 * Holds shapes, text, images, and nested groups — not tables, charts, or media.
	 */
	addGroup: (options: GroupProps, build?: (group: Group) => void) => PresSlide
	/**
	 * Connector shape (`p:cxnSp`). Additive convenience over `line.isConnector`.
	 * Glue with `start`/`end` `objectName`s, or pass numeric `line.sourceId`/`targetId`.
	 */
	addConnector: (options?: ConnectorProps) => PresSlide
	/**
	 * WordArt: text with a warp (`presetShape` / `a:prstTxWarp`) and/or a gradient run fill.
	 * Defaults to centered `textNoShape` (no transform) unless `options` override them.
	 */
	addWordArt: (text: string | TextProps[], options?: TextPropsOptions) => PresSlide

	/**
	 * Background color or image (`color` | `path` | `data`)
	 * @example { color: 'FF3399' } - hex color
	 * @example { color: 'FF3399', transparency:50 } - hex color with 50% transparency
	 * @example { path: 'https://onedrives.com/myimg.png` } - retrieve image via URL
	 * @example { path: '/home/gitbrent/images/myimg.png` } - retrieve image via local path
	 * @example { data: 'image/png;base64,iVtDaDrF[...]=' } - base64 string
	 * @since v3.3.0
	 */
	background?: BackgroundProps
	/**
	 * Default text color (hex format)
	 * @example 'FF3399'
	 * @default '000000' (DEF_FONT_COLOR)
	 */
	color?: HexColor
	/**
	 * Whether slide is hidden
	 * @default false
	 */
	hidden?: boolean
	/**
	 * Slide number options
	 */
	slideNumber?: SlideNumberProps
	/**
	 * Slide transition. Emitted as `<p:transition>` (ECMA-376 §19.3.1.50 `CT_SlideTransition`).
	 * @example { type: 'fade', duration: 700 }
	 * @example { type: 'push', direction: 'l', advClick: false, advTm: 3000 }
	 */
	transition?: SlideTransitionProps
	/**
	 * Add a slide transition (convenience method; sets `transition`).
	 * @example slide.addTransition({ type: 'morph', duration: 800 })
	 */
	addTransition: (options: SlideTransitionProps) => PresSlide
	/**
	 * Attach an object animation to the most recently added shape/text/image.
	 * Equivalent to passing `animation` on that object's options.
	 * @example slide.addText('Hello', { x: 0.5, y: 0.5, w: 3, h: 0.5 }).addAnimation('fadein')
	 */
	addAnimation: (animation: string | AnimationConfig) => PresSlide
	/**
	 * Threaded comments on this slide (MS-PPTX §2.16). Emitted to `ppt/comments/commentSlide<N>.xml`.
	 */
	comments?: CommentProps[]
	/**
	 * Add a threaded comment to this slide.
	 * @example slide.addComment({ text: 'Review this', author: 'Ada', x: 1, y: 1 })
	 */
	addComment: (comment: CommentProps) => PresSlide
	/**
	 * Slide creation identifier (MS-PPTX §2.3.1.4 `p14:creationId` on `cSld`).
	 * Opt-in — omitted unless set. `true` assigns a reproducible id from the slide number.
	 * @example 123456789
	 * @example true
	 */
	creationId?: number | true
	/**
	 * Add a Slide Zoom object linking to another slide (MS-PPTX §2.10 `p16:sldZm`).
	 * Rendered inside `mc:AlternateContent` with a `pic` fallback for older readers.
	 * @example slide.addZoom({ slideNum: 3, x: 1, y: 4, w: 2, h: 1.13 })
	 */
	addZoom: (options: ZoomProps) => PresSlide
	/**
	 * Add a Section Zoom object linking to a section's first slide (MS-PPTX §2.9 `p16:sectionZm`).
	 * Rendered inside `mc:AlternateContent` with a `pic` fallback.
	 * @example slide.addSectionZoom({ sectionTitle: 'Intro', x: 1, y: 4, w: 2, h: 1.13 })
	 */
	addSectionZoom: (options: SectionZoomProps) => PresSlide
	/**
	 * Add a Summary Zoom object linking to a section (MS-PPTX §2.11 `p16:summaryZm`).
	 * Rendered inside `mc:AlternateContent` with a `grpSp` fallback.
	 * @example slide.addSummaryZoom({ sectionTitle: 'Intro', x: 1, y: 4, w: 2, h: 1.13 })
	 */
	addSummaryZoom: (options: SummaryZoomProps) => PresSlide
	/**
	 * Recorded laser traces. MS-PPTX §2.3.1.17 `p14:laserTraceLst` on `sld`.
	 * Each inner array is one `tracePtLst`. `t` is milliseconds; `x`/`y` are EMU.
	 */
	laserTraces?: LaserTracePoint[][]
	/**
	 * Recorded slide-show events. MS-PPTX §2.3.1.26 `p14:showEvtLst` on `sld`.
	 */
	showEvents?: SlideShowEvent[]
	/**
	 * Embed a content part (MS-PPTX §2.2.3 `p:contentPart`).
	 * Emitted inside `mc:AlternateContent` with an `sp` fallback. Opt-in — not written unless called.
	 * @example slide.addContentPart({ data: '<payload/>', x: 1, y: 1, w: 2, h: 1 })
	 */
	addContentPart: (options: ContentPartProps) => PresSlide
	/**
	 * Embed ink as a content part (MS-PPTX §2.2.3.1).
	 * Emitted inside `mc:AlternateContent` with a `pic` fallback. Opt-in — not written unless called.
	 * @example slide.addInk({ data: inkMl, cover: 'data:image/png;base64,...', x: 1, y: 1, w: 2, h: 1 })
	 */
	addInk: (options: InkProps) => PresSlide
	/**
	 * Reference an Office App / web extension (MS-PPTX §2.2.13, MS-OWEXML `webextensionref`).
	 * Emitted inside `mc:AlternateContent` with a `pic` fallback. Opt-in — not written unless called.
	 * @example slide.addOfficeApp({ reference: { id: 'WA00000', version: '1.0.0.0', store: 'en-US', storeType: 'OMEX' }, x: 1, y: 1, w: 3, h: 2 })
	 */
	addOfficeApp: (options: OfficeAppProps) => PresSlide
	/**
	 * Designer Service tags on this slide's `p:sldId`. MS-PPTX §2.2.20 `designTagLst`.
	 * Emitted only when set. URI `{E3EDB536-0D56-4F60-86BA-61A60CA02DAB}`.
	 */
	designTags?: DesignerTag[]
}
/** Base Zoom navigation options. MS-PPTX §2.8 `CT_ZoomObjectProperties`. */
interface ZoomBaseProps extends PositionProps, ObjectNameProps {
	/** Cover/thumbnail image (base64 data URI or path). Defaults to a plain preview tile. */
	cover?: string
	/** Return to the zoom-source slide after viewing the target. @default true */
	returnToParent?: boolean
	/** Use the destination slide's background. @default true */
	showBg?: boolean
	/** Zoom transition duration (ms). Omit to use the destination slide's own transition. */
	transitionDur?: number
	/** Optional alt text. */
	altText?: string
}
/** A Slide Zoom navigation object. MS-PPTX §2.10 `CT_SlideZoom`. */
export interface ZoomProps extends ZoomBaseProps {
	/** 1-based slide number to zoom to. */
	slideNum: number
}
/** A Section Zoom navigation object. MS-PPTX §2.9 `CT_SectionZoom`. */
export interface SectionZoomProps extends ZoomBaseProps {
	/** Title of the target section (must match an `addSection({ title })`). */
	sectionTitle: string
}
/** A Summary Zoom navigation object. MS-PPTX §2.11 `CT_SummaryZoom`. */
export interface SummaryZoomProps extends ZoomBaseProps {
	/** Title of the target section (must match an `addSection({ title })`). */
	sectionTitle?: string
	/** Additional section titles (each emits a `p16:summaryZmObj`). */
	sectionTitles?: string[]
	/** Alt-text title on the zoom object. */
	title?: string
	/** Alt-text description on the zoom object. */
	descr?: string
	/** X offset from default layout (percent, 100000 = 100%). @default 0 */
	offsetFactorX?: number
	/** Y offset from default layout (percent). @default 0 */
	offsetFactorY?: number
	/** X scale from default layout (percent). @default 100000 */
	scaleFactorX?: number
	/** Y scale from default layout (percent). @default 100000 */
	scaleFactorY?: number
}

/** ST_BlackWhiteMode values accepted on `p:contentPart` (MS-PPTX §2.3.2.2). */
export type ContentPartBwMode = 'clr' | 'auto' | 'gray' | 'ltGray' | 'invGray' | 'grayWhite' | 'blackGray' | 'blackWhite' | 'black' | 'white' | 'hidden'

/** MS-OWEXML CT_OsfWebExtensionReference `storeType` values. */
export type OfficeAppStoreType = 'OMEX' | 'SPCatalog' | 'SPApp' | 'Exchange' | 'FileSystem' | 'Registry' | 'ExCatalog' | 'WOPICatalog'

/** Catalog reference for an Office Add-in (MS-OWEXML CT_OsfWebExtensionReference). */
export interface OfficeAppReference {
	/** Add-in id within the catalog provider. */
	id: string
	/** Add-in version. @default '1.0.0.0' */
	version?: string
	/** Marketplace / store instance. */
	store?: string
	/** Marketplace type. @default SPCatalog */
	storeType?: OfficeAppStoreType | string
}

/** A content part (MS-PPTX §2.2.3). Opt-in; emits `mc:AlternateContent` with an `sp` fallback. */
export interface ContentPartProps extends PositionProps, ObjectNameProps {
	/** XML payload written as the related package part. */
	data: string
	/** Part content type. @default 'application/xml' */
	contentType?: string
	/** Optional file name (used as the part leaf). */
	fileName?: string
	/** Black/white render mode (MS-PPTX §2.3.2.2). */
	bwMode?: ContentPartBwMode | string
	/** Optional alt text. */
	altText?: string
}

/** Ink content part (MS-PPTX §2.2.3.1). Opt-in; emits `mc:AlternateContent` with a `pic` fallback. */
export interface InkProps extends ContentPartProps {
	/** Cover/thumbnail image for the mandated `pic` fallback (base64 data URI). */
	cover?: string
}

/** An Office App / content add-in (MS-PPTX §2.2.13, MS-OWEXML webextensionref). */
export interface OfficeAppProps extends PositionProps, ObjectNameProps {
	/** Instance id on `we:webextension`. Generated when omitted. */
	id?: string
	/** Primary catalog reference (required). */
	reference: OfficeAppReference
	/** Custom properties written to `we:properties`. */
	properties?: Record<string, string> | Array<{ name: string, value: string }>
	/** When true, the add-in is non-interactive (`frozen`). */
	frozen?: boolean
	/** Cover/thumbnail image for the mandated `pic` fallback (base64 data URI). */
	cover?: string
	/** Optional alt text. */
	altText?: string
}

/**
 * Slide transition options. ECMA-376 §19.3.1.50 `CT_SlideTransition`.
 * Modern (MS-PPTX) transition types are emitted inside `<mc:AlternateContent>` with a base-type fallback.
 */
export interface SlideTransitionProps {
	/**
	 * Transition type.
	 * ECMA-376 base: 'blinds'|'checker'|'circle'|'comb'|'cover'|'cut'|'diamond'|'dissolve'|'fade'|
	 * 'newsflash'|'none'|'plus'|'pull'|'push'|'random'|'randomBar'|'split'|'strips'|'wedge'|'wheel'|'wipe'|'zoom'.
	 * MS-PPTX 2010+ (emitted via AlternateContent): 'conveyor'|'doors'|'ferris'|'flash'|'flip'|'flythrough'|
	 * 'gallery'|'glitter'|'honeycomb'|'morph'|'pan'|'prism'|'reveal'|'ripple'|'shred'|'switch'|'vortex'|'warp'|'wheelReverse'|'window'.
	 */
	type: TRANSITION_TYPE
	/**
	 * Transition direction. OOXML tokens or friendly aliases (`left`→`l`, `up`→`u`, `horizontal`→`horz`).
	 * side (push/wipe/vortex/pan): 'l'|'r'|'u'|'d'; orientation (blinds/checker/comb/randomBar/doors): 'horz'|'vert';
	 * eight-dir (cover/pull/ferris/gallery/conveyor/flip/switch): 'l'|'r'|'u'|'d'|'lu'|'ru'|'ld'|'rd';
	 * corner (strips): 'lu'|'ru'|'ld'|'rd' (ECMA-376 §19.5.74 / ST_TransitionCornerDirectionType);
	 * in/out (split `dir` / zoom / warp): 'in'|'out'.
	 */
	direction?: string
	/**
	 * Split-only orientation (`CT_SplitTransition@orient`, ECMA-376 §19.5.71).
	 * Accepts 'horz'|'vert' or 'horizontal'|'vertical'. When omitted, `direction` of horz/vert is used.
	 */
	orient?: 'horz' | 'vert' | 'horizontal' | 'vertical'
	/**
	 * Transition speed.
	 * @default 'fast'
	 */
	speed?: 'slow' | 'med' | 'fast'
	/**
	 * Duration in milliseconds (MS-PPTX `p14:dur` extension; overrides `speed`).
	 */
	duration?: number
	/** Advance on mouse click. @default true */
	advClick?: boolean
	/** Auto-advance after N milliseconds. */
	advTm?: number
	/** `wheel` only: number of spokes. @default 4 */
	spokes?: number
	/** `fade`/`cut` only: transition through black. @default false */
	thruBlk?: boolean
}
export interface AddSlideProps {
	masterName?: string // TODO: 20200528: rename to "masterTitle" (createMaster uses `title` so lets be consistent)
	sectionTitle?: string
	/** Optional slide transition applied at creation (same as `slide.addTransition()`). */
	transition?: SlideTransitionProps
}
/**
 * Slide-show options written to `ppt/presProps.xml` as `p:showPr` (ECMA-376 §19.2.1.30).
 * Opt-in: unset writes no `showPr`. The present/browse/kiosk choice is required when `showPr` is emitted.
 */
export interface SlideShowProps {
	/**
	 * How the slide show runs (`p:showPr` choice).
	 * - `present`: full screen, presenter-driven
	 * - `browse`: windowed, viewer-driven
	 * - `kiosk`: full screen, self-running
	 * @default 'present'
	 */
	mode?: 'present' | 'browse' | 'kiosk'
	/** Restart the show after the last slide. @default false */
	loop?: boolean
	/** Play recorded narration. @default true */
	showNarration?: boolean
	/** Play animations. @default true */
	showAnimation?: boolean
	/** Use the slide timings recorded in the file. @default true */
	useTimings?: boolean
	/**
	 * Show the scrollbar when `mode` is `browse` (`p:browse@showScrollbar`).
	 * Distinct from `browseMode` (MS-PPTX status-bar `p14:browseMode@showStatus`).
	 */
	showScrollbar?: boolean
	/**
	 * Status-bar visibility in browse mode (MS-PPTX §2.3.1.2 `p14:browseMode@showStatus`).
	 * Merges with the presentation-level `browseMode` property.
	 */
	browseMode?: boolean
	/**
	 * Laser-pointer color (MS-PPTX §2.3.1.16 `p14:laserClr`).
	 * Merges with the presentation-level `laserColor` property.
	 */
	laserColor?: Color
}

/**
 * Additional document properties (ECMA-376 15.2 and the OPC core properties)
 * - each is omitted when unset, so `docProps` output is unchanged by default
 */
export interface DocumentProps {
	/** `dc:description` - the Comments field in PowerPoint's Info pane */
	description?: string
	/** `dc:language`, ex: 'en-US' */
	language?: string
	/** `dc:identifier` */
	identifier?: string
	/** `cp:keywords`, comma-separated */
	keywords?: string
	/** `cp:category` */
	category?: string
	/** `cp:contentStatus`, ex: 'Draft' */
	contentStatus?: string
	/** `cp:version` */
	version?: string
	/** `cp:lastPrinted`, ISO 8601 */
	lastPrinted?: string
	/** `Manager` in app.xml */
	manager?: string
	/** `Template` in app.xml */
	template?: string
	/** `HyperlinkBase` in app.xml - the base for relative hyperlinks */
	hyperlinkBase?: string
	/** `TotalTime` in app.xml - editing time in minutes */
	totalEditTime?: number
}
/**
 * Slide-size preset (`p:sldSz@type`)
 */
export type SlideSizeType =
	| 'screen4x3' | 'screen16x9' | 'screen16x10' | 'letter' | 'ledger' | 'a3' | 'a4' | 'b4ISO'
	| 'b5ISO' | 'b4JIS' | 'b5JIS' | 'hagakiCard' | '35mm' | 'overhead' | 'banner' | 'custom'
/**
 * Photo-album mode (`p:photoAlbum`)
 */
export interface PhotoAlbumProps {
	/** render in black and white */
	blackWhite?: boolean
	/** show captions below each picture */
	showCaptions?: boolean
	/** pictures per slide and orientation */
	layout?: 'fitToSlide' | '1pic' | '2pic' | '4pic' | '1picTitle' | '2picTitle' | '4picTitle'
	/** frame style drawn around each picture */
	frame?: 'frameStyle1' | 'frameStyle2' | 'frameStyle3' | 'frameStyle4' | 'frameStyle5' | 'frameStyle6' | 'frameStyle7'
}
/**
 * East Asian line-breaking rules (`p:kinsoku`)
 */
export interface KinsokuProps {
	/** language the rules apply to, ex: 'ja-JP' */
	lang?: string
	/** characters that may not start a line */
	invalidStartChars?: string
	/** characters that may not end a line */
	invalidEndChars?: string
}
/**
 * Print defaults stored with the deck (`p:prnPr` on `presentationPr`)
 */
export interface PrintProps {
	/** what to print */
	what?: 'slides' | 'handouts1' | 'handouts2' | 'handouts3' | 'handouts4' | 'handouts6' | 'handouts9' | 'notes' | 'outline'
	/** colour mode */
	colorMode?: 'bw' | 'gray' | 'clr'
	/** include hidden slides */
	hiddenSlides?: boolean
	/** scale to fit the paper */
	scaleToFitPaper?: boolean
	/** draw a frame around each slide */
	frameSlides?: boolean
}
/**
 * View properties stored in `ppt/viewProps.xml` (`p:viewPr`)
 * - unset values keep the literal prior versions wrote
 */
export interface ViewProps {
	/** zoom percent in the normal slide view @default 136 */
	zoom?: number
	/** snap objects to the grid @default false */
	snapToGrid?: boolean
	/** snap objects to each other @default true */
	snapToObjects?: boolean
	/** show drawing guides */
	showGuides?: boolean
	/** show comments and ink markup */
	showComments?: boolean
	/** grid spacing in inches @default 0.0833 (76200 EMU) */
	gridSpacing?: number
	/** view PowerPoint opens the deck in */
	lastView?: 'sldView' | 'sldMasterView' | 'notesView' | 'handoutView' | 'notesMasterView' | 'outlineView' | 'sldSorterView' | 'sldThumbnailView'
	/** classic drawing guides (`p:guideLst`), positioned in inches */
	guides?: GuideProps[]
}

export interface PresentationProps {
	author: string
	company: string
	/**
	 * OPC core property `dcterms:created` (W3CDTF). Defaults to export time.
	 */
	created?: Date
	/**
	 * OPC core property `dcterms:modified` (W3CDTF). Defaults to export time.
	 */
	modified?: Date
	/**
	 * How a failed image/media load is handled.
	 * - `'throw'` (default): abort the export (invalid paths, HTTP errors, decode failures)
	 * - `'placeholder'`: keep going and embed the broken-image sentinel for that asset only
	 * @default 'throw'
	 */
	mediaOnError?: MediaOnError
	/**
	 * Zip compression for exported files
	 * @default 'none'
	 * @since v4.1.0
	 */
	compression: CompressionLevel
	layout: string
	masterSlide: PresSlide
	/**
	 * Presentation's layout
	 * read-only
	 */
	presLayout: PresLayout
	revision: string
	/**
	 * Whether to enable right-to-left mode
	 * @default false
	 */
	rtlMode: boolean
	/**
	 * Custom table style definitions written into `ppt/tableStyles.xml`
	 * - reference one from a table with `tableStyleId`
	 */
	tableStyles?: TableStyleProps[]
	/**
	 * Starting slide number written to `ppt/presentation.xml` (`firstSlideNum`)
	 * - PowerPoint: Design > Slide Size > Custom Slide Size > Number slides from
	 * @default 1
	 * @example 0 // first slide displays as "0"
	 */
	firstSlideNum: number
	/**
	 * Alignment guides shown in PowerPoint's editor (ruler guides). MS-PPTX §2.4.3.3 `CT_ExtendedGuide`.
	 * Emitted as `p15:sldGuideLst` under `<p:presentation>` extLst.
	 * @example [{ orient: 'vert', pos: 3.5 }, { orient: 'horz', pos: 2, color: 'FF0000' }] // pos in inches
	 */
	guides?: GuideProps[]
	/**
	 * Alignment guides for notes page view. MS-PPTX §2.4.1.3 `notesGuideLst`.
	 * Emitted as `p15:notesGuideLst` under `<p:presentation>` extLst.
	 * @example [{ orient: 'vert', pos: 3.5 }]
	 */
	notesGuides?: GuideProps[]
	/**
	 * Default DPI used when compressing/saving images. MS-PPTX §2.3.1.5 `defaultImageDpi`.
	 * Only applies when image compression is on. `0` means "do not compress".
	 * @example 220
	 * @example 0
	 */
	defaultImageDpi?: number
	/**
	 * Slide-show options (`p:showPr`). Opt-in — omitted unless set.
	 * Emits the required present/browse/kiosk choice plus optional loop/narration/animation flags.
	 * Flat `browseMode` / `laserColor` still work and merge into this `showPr`.
	 * @example { mode: 'kiosk', loop: true }
	 */
	slideShow?: SlideShowProps
	/**
	 * Discard image editing data (crop info, imgProps) on save. MS-PPTX §2.3.1.6 `discardImageEditData`.
	 * @default false
	 */
	discardImageEditData?: boolean
	/**
	 * Recommend the document open read-only. MS-PPTX §2.14.1.1 `readonlyRecommended`.
	 * @default false
	 */
	readonlyRecommended?: boolean
	/**
	 * Chart data-point properties and datalabels follow their cell references.
	 * MS-PPTX §2.4.1.1 `chartTrackingRefBased` on `presentationPr` extLst
	 * (`uri="{FD5EFAAD-0ECE-453E-9831-46B23BE46B34}"`). Opt-in; unset is not emitted.
	 * @default unset
	 */
	chartTrackingRefBased?: boolean
	/**
	 * Status-bar visibility when the slide show is in browse mode.
	 * MS-PPTX §2.3.1.2 `p14:browseMode` on `presentationPr/showPr`.
	 */
	browseMode?: boolean
	/**
	 * Laser-pointer color. MS-PPTX §2.3.1.16 `p14:laserClr` on `presentationPr/showPr`.
	 * @example 'FF0000'
	 */
	laserColor?: HexColor
	/**
	 * Modern comment authors (MS-PPTX §2.16 `authorLst`). Emitted to `ppt/authors.xml`.
	 * Comments reference authors by index. Auto-populated from slide comments if left empty.
	 * @example [{ name: 'Ada Lovelace', initials: 'AL' }]
	 */
	commentAuthors?: CommentAuthorProps[]
	/**
	 * Revision Information part (MS-PPTX §2.1.2 `revInfo`). Opt-in — omitted unless set.
	 * `true` or `{}` emits an empty valid part; `clients` records collaborative revisions.
	 * @example { clients: [{ id: 'app-1', v: 1, dt: '2024-08-15T00:00:00Z' }] }
	 */
	revisionInfo?: boolean | RevisionInfoProps
	/**
	 * Changes Information part (MS-PPTX §2.1.4 `chgInfo`). Opt-in — omitted unless set.
	 * `true` or `{}` emits an empty valid part (zero-or-one cardinality).
	 */
	changesInfo?: boolean | ChangesInfoProps
	subject: string
	theme?: ThemeProps
	title: string
	/**
	 * Additional document properties written to `docProps`
	 */
	documentProps?: DocumentProps
	/**
	 * Slide-size preset (`p:sldSz@type`)
	 * - the dimensions come from the layout; this records which preset they match
	 */
	slideSizeType?: SlideSizeType
	/**
	 * Photo-album mode (`p:photoAlbum`)
	 */
	photoAlbum?: PhotoAlbumProps
	/**
	 * East Asian line-breaking rules (`p:kinsoku`)
	 */
	kinsoku?: KinsokuProps
	/**
	 * Print defaults stored with the deck (`p:prnPr` on `presentationPr`)
	 */
	printProps?: PrintProps
	/**
	 * Recently-used colours shown in the colour picker (`p:clrMru` on `presentationPr`)
	 */
	recentColors?: Color[]
	/**
	 * View properties (`ppt/viewProps.xml`). Unset keeps the previous hardcoded viewPr.
	 */
	viewProps?: ViewProps
}
/** One collaborating application instance in `revInfo` (MS-PPTX §2.7.3.1 `CT_ClientRevision`). */
export interface RevisionClientProps {
	/** Unique application-instance id (`ST_ClientID`). */
	id: string
	/** Latest revision saved by this instance (`ST_ClientRevisionNumber`). */
	v?: number
	/** Latest revision saved by another instance on this client's behalf. */
	vWet?: number
	/** Date/time of the later of `v` / `vWet` (`xsd:dateTime`). Defaults to now. */
	dt?: string
}
/** Revision Information part payload (MS-PPTX §2.7.1.1 `revInfo`). */
export interface RevisionInfoProps {
	/** Collaborative client revisions (`revLst`). Omit for an empty `revInfo`. */
	clients?: RevisionClientProps[]
}
/** Changes Information part payload (MS-PPTX §2.12.1.1 `chgInfo`). Empty object emits a valid empty part. */
export type ChangesInfoProps = Record<string, never>
/** A modern-comment author. MS-PPTX §2.16.3.1 `CT_Author`. */
export interface CommentAuthorProps {
	/** Author display name (required). */
	name: string
	/** Author initials. */
	initials?: string
	/** Stable GUID. Auto-generated if omitted. */
	id?: string
	/** Unique user id (presence). Defaults to `id`. */
	userId?: string
	/** Identity provider that produced userId. @default 'None' */
	providerId?: string
}
/** Author index into `pptx.commentAuthors` (0-based), display name, or author GUID. */
export type CommentAuthorRef = number | string
/** Modern comment status. MS-PPTX §2.16 `ST_CommentStatus`. @default 'active' */
export type CommentStatus = 'active' | 'resolved' | 'closed'
/** Comment-level change bits. MS-PPTX §2.19 `ST_CommentV2ChangeBit`. */
export type CommentChangeBit = 'add' | 'del' | 'mod' | 'modTsk' | 'modRxn'
/** Reply-level change bits. MS-PPTX §2.19 `ST_CommentReplyV2ChangeBit`. */
export type CommentReplyChangeBit = 'add' | 'del' | 'mod' | 'modRxn'
/** Task history event kinds. MS-PPTX §2.20 `CT_TaskHistoryEvent`. */
export type CommentTaskEventKind = 'add' | 'asgn' | 'title' | 'date' | 'pcntCmplt' | 'unasgnAll' | 'undo' | 'unknown'
/** One user's instance of a reaction. MS-PPTX §2.21 `CT_ReactionInstance`. */
export interface CommentReactionInstanceProps {
	/** Author index, name, or GUID. */
	author?: CommentAuthorRef
	/** ISO date; defaults to now. */
	time?: string
}
/** A reaction on a comment or reply. MS-PPTX §2.21 `CT_Reaction`. */
export interface CommentReactionProps {
	/** Reaction type. SHOULD be a Unicode emoji. */
	type: string
	/** Authors who reacted (shorthand for one instance each). */
	authors?: CommentAuthorRef[]
	/** ISO date applied to shorthand `authors` instances. */
	time?: string
	/** Explicit per-author instances (wins over `authors` when both are set). */
	instances?: CommentReactionInstanceProps[]
}
/** One task-history event. MS-PPTX §2.20 `CT_TaskHistoryEvent`. */
export interface CommentTaskEventProps {
	kind: CommentTaskEventKind
	/** Author who initiated the change (`atrbtn`). */
	author?: CommentAuthorRef
	/** ISO date; defaults to now. */
	time?: string
	/** Event GUID. Auto-generated if omitted. */
	id?: string
	/** Assignee for `asgn`. */
	assignTo?: CommentAuthorRef
	/** Title for `title`. */
	title?: string
	/** Schedule start for `date`. */
	startDate?: string
	/** Schedule due for `date`. */
	endDate?: string
	/** Percent complete 0–100 (or `"50%"`) for `pcntCmplt`. */
	complete?: number | string
	/** History-event GUID undone by `undo`. */
	undoId?: string
}
/** Extra task history (`taskDetails`). MS-PPTX §2.20. */
export interface CommentTaskProps {
	history: CommentTaskEventProps[]
}
/** Edits to a reply. MS-PPTX §2.19 `CT_CommentReplyV2Changes`. */
export interface CommentReplyChangeProps {
	chg: CommentReplyChangeBit | CommentReplyChangeBit[]
	/** Reply GUID. Defaults to the matching reply's `id`. */
	replyId?: string
}
/** Edits to a comment. MS-PPTX §2.19 `CT_CommentV2Changes` / `cmChg`. */
export interface CommentChangeProps {
	chg: CommentChangeBit | CommentChangeBit[]
	replies?: CommentReplyChangeProps[]
}
/** A reply on a threaded comment. MS-PPTX §2.16.3.4 `CT_CommentReply`. */
export interface CommentReplyProps {
	/** Reply body text. */
	text: string
	/** Author index, name, or GUID. @default 0 */
	author?: CommentAuthorRef
	/** Stable GUID. Auto-generated if omitted. */
	id?: string
	/** ISO created date; defaults to the parent comment date. */
	created?: string
	/** Reply status. @default 'active' */
	status?: CommentStatus
	/** Reactions on this reply. MS-PPTX §2.21. */
	reactions?: CommentReactionProps[]
}
/** A threaded comment on a slide. MS-PPTX §2.16.3.3 `CT_Comment`. */
export interface CommentProps {
	/** Comment body text. */
	text: string
	/** Author index into `pptx.commentAuthors` (0-based), name, or GUID. @default 0 */
	author?: CommentAuthorRef
	/** Stable GUID. Auto-generated if omitted. */
	id?: string
	/** X position (inches) of the comment badge. */
	x?: number
	/** Y position (inches) of the comment badge. */
	y?: number
	/** Replies to this comment. */
	replies?: CommentReplyProps[]
	/** Required `created` timestamp. Defaults to `startDate` or now. */
	created?: string
	/** Optional thread start date. */
	startDate?: string
	/** Comment status. @default 'active' */
	status?: CommentStatus
	/** Task due date. */
	dueDate?: string
	/** Authors assigned to this comment-as-task. */
	assignedTo?: CommentAuthorRef | CommentAuthorRef[]
	/** Percent complete 0–100 (or `"50%"`). */
	complete?: number | string
	/** Task title. */
	title?: string
	/** Reactions on this comment. MS-PPTX §2.21. */
	reactions?: CommentReactionProps[]
	/** Task history (`taskDetails`). MS-PPTX §2.20. */
	task?: CommentTaskProps
	/** Comment-change records (`cmChg`). MS-PPTX §2.19. */
	changes?: CommentChangeProps[]
}
/** A laser-pointer sample. MS-PPTX §2.3.3.9 `CT_LaserTracePoint`. `t` is ms; `x`/`y` are EMU. */
export interface LaserTracePoint {
	/** Time from the start of the slide timeline, in milliseconds. */
	t: number
	/** Horizontal location in EMU from the top-left of the slide. */
	x: number
	/** Vertical location in EMU from the top-left of the slide. */
	y: number
}
/** ECMA-376 `ST_TLTriggerEvent` values used by `p14:triggerEvt`. */
export type SlideShowTriggerType =
	| 'onBegin'
	| 'onEnd'
	| 'begin'
	| 'end'
	| 'onClick'
	| 'onDblClick'
	| 'onMouseOver'
	| 'onMouseOut'
	| 'onNext'
	| 'onPrev'
	| 'onStopAudio'
/**
 * A recorded slide-show event. MS-PPTX §2.3.3.28 `CT_ShowEventRecordList`.
 * `time` is milliseconds from the slide timeline; `objId` is the drawing element id.
 */
export interface SlideShowEvent {
	type: 'trigger' | 'play' | 'stop' | 'pause' | 'resume' | 'seek' | 'null'
	time: number
	objId: number
	/** `triggerEvt` only. @default 'onClick' */
	trigger?: SlideShowTriggerType
	/** `seekEvt` only. Seek offset in milliseconds. */
	seek?: number
}
/**
 * An editor alignment guide. MS-PPTX §2.4.3.3 `CT_ExtendedGuide` / §2.4.3.4 `CT_ExtendedGuideList`.
 */
export interface GuideProps {
	/** Unique id within the parent guide list (MS-PPTX §2.4.3.3). Auto-assigned 1-based if omitted. */
	id?: number
	/** Guide orientation. @default 'vert' */
	orient?: 'horz' | 'vert'
	/** Position from the left (vert) or top (horz) edge of the slide, in inches. @default 0 */
	pos?: number
	/** Guide line color (hex). @default theme accent */
	color?: HexColor
	/** Optional guide name. */
	name?: string
	/** Mark as user-drawn. @default true */
	userDrawn?: boolean
}
// PRIVATE interface
export interface IPresentationProps extends PresentationProps {
	sections: SectionProps[]
	slideLayouts: SlideLayout[]
	slides: PresSlide[]
}
