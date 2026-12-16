/**
 * Creates `src/option-names.ts`: the names of all options, which the library uses to warn about the ones it does not know.
 * They come from the type definitions, so those remain the only place where options are defined.
 *
 * Usage: `npm run names` (`--check` only tells whether the file is up to date, and whether every option has a description)
 */

import { readFileSync, writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import ts from 'typescript'

const TYPES = fileURLToPath(new URL('../../types/index.d.ts', import.meta.url))
const OUTPUT = fileURLToPath(new URL('../../src/option-names.ts', import.meta.url))

/** Types of what users pass to the library. The types of their options are found from there */
const ROOTS = [
	'AddSlideProps', 'BackgroundProps', 'ChartOptions', 'ChartSeries', 'ComboChart', 'ConnectorProps', 'GroupProps', 'ImageProps', 'LayoutProps', 'MediaProps',
	'PlaceholderProps', 'SectionProps', 'ShapeProps', 'SlideMasterProps', 'SlideNumberProps', 'TableCell', 'TableCellProps', 'TableProps', 'TableToSlidesProps',
	'TextProps', 'TextPropsOptions', 'ThemeProps', 'TransitionProps', 'WriteFileProps', 'WriteProps',
]

const program = ts.createProgram([TYPES], { strict: true, noEmit: true, lib: ['lib.es2020.d.ts', 'lib.dom.d.ts'] })
const checker = program.getTypeChecker()
const source = program.getSourceFile(TYPES)
const namespace = checker.getSymbolAtLocation(source.statements.find(statement => ts.isModuleDeclaration(statement)).name)
const exported = new Map(checker.getExportsOfModule(namespace).map(symbol => [symbol.name, symbol]))

/** Name of each type which has been read, or is being read */
const names = new Map()
const result = {}

/** Objects with options of their own, among everything a value can be */
function getObjectTypes (type) {
	if (type.isUnion()) return type.types.flatMap(getObjectTypes)
	if (checker.isArrayType(type) || checker.isTupleType(type)) return checker.getTypeArguments(type).flatMap(getObjectTypes)
	// Text with a few known values is written as `string & {}`
	if (type.isIntersection()) return type.types.some(part => !(part.flags & ts.TypeFlags.Object)) ? [] : [type]
	if (!(type.flags & ts.TypeFlags.Object) || type.getCallSignatures().length > 0) return []
	// Only the types of this library, and not `Date` and the like
	const declarations = type.getSymbol()?.getDeclarations() ?? []
	return declarations.length === 0 || declarations.some(declaration => declaration.getSourceFile() === source) ? [type] : []
}

function read (type, fallbackName) {
	if (names.has(type)) return names.get(type)
	const symbol = type.aliasSymbol ?? type.getSymbol()
	const name = symbol && exported.get(symbol.name) === symbol ? symbol.name : fallbackName
	names.set(type, name)

	const nested = {}
	const keys = checker.getPropertiesOfType(type).map((property) => {
		const types = [...new Set(getObjectTypes(checker.getTypeOfSymbol(property)))]
		// Options which can be one of several kinds of objects, such as the points of a custom shape, are not looked into
		if (types.length === 1) nested[property.name] = read(types[0], `${name}.${property.name}`)
		return property.name
	})
	if (result[name] && result[name][0] !== keys.join(' ')) throw new Error(`Two different types are named ${name}`)
	result[name] = [keys.join(' '), nested]
	return name
}

for (const root of ROOTS) {
	const symbol = exported.get(root)
	if (!symbol) throw new Error(`There is no type named ${root}`)
	read(checker.getDeclaredTypeOfSymbol(symbol), root)
}

const lines = Object.keys(result).sort().map((name) => {
	const [keys, nested] = result[name]
	const children = Object.keys(nested).map(key => `${key}: '${nested[key]}'`).join(', ')
	return `\t'${name}': ['${keys}'${children ? `, { ${children} }` : ''}],`
})
const content = `// Generated from types/index.d.ts by \`npm run names\`. Do not edit

/** Names of the options of each type, followed by the types of the options which have options themselves */
export const OPTION_NAMES = {
${lines.join('\n')}
} as const

export type OptionsType = keyof typeof OPTION_NAMES
`

/**
 * Options which have no description. Editors show the description while people type, and AI agents read it to know what an option does
 * @returns {string[]} their names, with the line they are on
 */
function findUndescribed () {
	const found = []
	const visit = (node) => {
		// NOTE: Only what interfaces list themselves. Small objects inside of an option are described by that option
		if (ts.isPropertySignature(node) && ts.isInterfaceDeclaration(node.parent) && ts.getJSDocCommentsAndTags(node).length === 0) {
			found.push(`${node.parent.name.text}.${node.name.getText(source)} (line ${source.getLineAndCharacterOfPosition(node.getStart()).line + 1})`)
		}
		ts.forEachChild(node, visit)
	}
	visit(source)
	return found
}

if (process.argv.includes('--check')) {
	if (readFileSync(OUTPUT, 'utf8') !== content) {
		console.error('src/option-names.ts is out of date: run `npm run names`')
		process.exit(1)
	}
	const undescribed = findUndescribed()
	if (undescribed.length > 0) {
		console.error(`These options have no description in types/index.d.ts. Add a comment (/** ... */) which says what they do:\n  ${undescribed.join('\n  ')}`)
		process.exit(1)
	}
} else {
	writeFileSync(OUTPUT, content)
	console.log(`Wrote the options of ${lines.length} types to src/option-names.ts`)
}
