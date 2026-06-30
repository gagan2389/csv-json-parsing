/**
 * Type declarations for file-to-json.js
 * Zero-dependency, browser-only CSV / .xlsx / XML -> JSON converter.
 */

export type Grid = string[][]

export interface Sheet {
	/** Worksheet name (xlsx), file name (csv), or "tag (count)" (xml). */
	name: string
	/** Dense rows-of-cells; every row padded to the same width. */
	grid: Grid
}

export interface ParseResult {
	/** "table" for csv/xlsx, "xml" for XML (each candidate record element is a sheet). */
	kind: "table" | "xml"
	sheets: Sheet[]
}

export interface ColumnMapping {
	/** Zero-based column index into the source grid. */
	sourceIndex: number
	/** Output JSON key for this column. */
	fieldName: string
	/** Whether this column is emitted into the JSON. */
	include: boolean
}

export interface MappingConfig {
	/** Which sheet the config was built for (informational). */
	sheetIndex: number
	/** Zero-based row used to derive default field names. */
	headerRowIndex: number
	/** Zero-based row at which data records begin. */
	dataStartRowIndex: number
	columns: ColumnMapping[]
	/** When true, numeric/boolean/blank strings are coerced to number/boolean/null. */
	coerceTypes: boolean
}

export type FileFormat = "csv" | "xlsx" | "xml" | "xls"

/** Detect the format from a file name and/or its leading bytes. */
export declare const detectFormat: ( name: string, bytes?: Uint8Array ) => FileFormat

/** Parse a File (csv/.xlsx/xml) into a ParseResult. Throws on .xls and invalid input. */
export declare const parseFile: ( file: File ) => Promise<ParseResult>

/** Parse CSV/TSV text into a normalized grid (delimiter auto-sniffed). */
export declare const parseCsv: ( input: string ) => Grid

/** Guess a sensible default mapping (header row, columns, field names) for a grid. */
export declare const buildDefaultConfig: ( grid: Grid, sheetIndex?: number ) => MappingConfig

/** Apply a MappingConfig to a grid to produce JSON records. */
export declare const toRecords: ( grid: Grid, config: MappingConfig ) => Array<Record<string, unknown>>
