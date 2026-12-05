/**
 * Post-processes the auto-generated Rslib type bundle (`types/index.d.ts`) into
 * conditional ESM/CJS/legacy declaration entry points:
 *
 *   - `types/core.d.ts`   — canonical declarations + `PptxGenJS` namespace +
 *                           `export as namespace PptxGenJS` + `export = PptxGenJS`
 *                           (used by `exports["."].require.types` & UMD globals)
 *   - `types/index.d.mts` — ESM wrapper re-exporting default `PptxGenJS` and
 *                           all named types (used by `exports["."].import.types`
 *                           for `NodeNext`/`Node16`/`bundler` ESM consumers)
 *   - `types/index.d.ts`  — legacy default-export + named-type wrapper using
 *                           `import PptxGenJS = require('./core')` (used by
 *                           top-level `"types": "types"`, `pptxgenjs-plus/types`,
 *                           and ambient UMD references)
 *
 * Runs as the final step of `bun run build` (after Rslib writes the bundle).
 */
import { existsSync, readFileSync, readdirSync, unlinkSync, writeFileSync } from 'node:fs'
import { join, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = join(dirname(fileURLToPath(import.meta.url)), '..')
const typesDir = join(root, 'types')
const corePath = join(typesDir, 'core.d.ts')
const esmPath = join(typesDir, 'index.d.mts')
const legacyPath = join(typesDir, 'index.d.ts')

const WRAPPER_MARKER = "import PptxGenJS = require('./core')"
const DECL_RE = /^declare (?:interface|type|class|enum|const enum|function|const|namespace)\s+([A-Za-z0-9_]+)/gm

function readRawBundle () {
	if (existsSync(legacyPath)) {
		const content = readFileSync(legacyPath, 'utf8')
		if (!content.startsWith(WRAPPER_MARKER)) {
			return content
		}
		if (existsSync(corePath)) {
			return readFileSync(corePath, 'utf8')
		}
	}

	const generated = readdirSync(typesDir).filter(
		name => name.endsWith('.d.ts') && name !== 'core.d.ts' && name !== 'index.d.ts'
	)
	if (generated.length === 1) {
		const generatedPath = join(typesDir, generated[0])
		const content = readFileSync(generatedPath, 'utf8')
		unlinkSync(generatedPath)
		return content
	}

	if (existsSync(corePath)) {
		return readFileSync(corePath, 'utf8')
	}

	throw new Error(`expected Rslib declaration bundle in types/, found: ${readdirSync(typesDir).join(', ') || '(none)'}`)
}

let bundle = readRawBundle()

// Strip any previously generated footer (idempotent re-runs) and Rslib ESM exports.
bundle = bundle
	.replace(/\r\n/g, '\n')
	.replace(/\n?declare namespace PptxGenJS \{[\s\S]*$/, '')
	.replace(/\n?export as namespace PptxGenJS[\s\S]*$/, '')
	.replace(/^export default PptxGenJS;?\n?/gm, '')
	.replace(/^export = PptxGenJS;?\n?/gm, '')
	.replace(/^export\s*\{\s*\};?\n?/gm, '')
	.trimEnd()

const declared = new Set()
for (const match of bundle.matchAll(DECL_RE)) {
	declared.add(match[1])
}
if (!declared.has('PptxGenJS')) {
	throw new Error('expected `declare class PptxGenJS` in bundled declarations')
}
declared.delete('PptxGenJS')

const sorted = [...declared].sort()

const namespaceBlock =
	'\n\n' +
	'declare namespace PptxGenJS {\n' +
	sorted.map(n => `\texport { ${n} }`).join('\n') +
	'\n}\n\n' +
	'export as namespace PptxGenJS\n' +
	'export = PptxGenJS\n'

const namedTypeList = sorted.map(n => `\t${n},`).join('\n')

const esmWrapper =
	"import PptxGenJS from './core.js'\n\n" +
	'export default PptxGenJS\n' +
	`export type {\n${namedTypeList}\n} from './core.js'\n`

const legacyWrapper =
	`${WRAPPER_MARKER}\n\n` +
	'export default PptxGenJS\n' +
	`export type {\n${namedTypeList}\n} from './core'\n`

writeFileSync(corePath, bundle + namespaceBlock)
writeFileSync(esmPath, esmWrapper)
writeFileSync(legacyPath, legacyWrapper)

console.log(`types/: emitted core.d.ts, index.d.mts, index.d.ts with ${sorted.length} exported members`)
