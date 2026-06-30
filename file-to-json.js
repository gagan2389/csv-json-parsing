/**
 * file-to-json
 * ------------
 * Zero-dependency, browser-only converter: CSV / .xlsx / XML  ->  JSON.
 *
 * Uses ONLY native browser APIs (File, DecompressionStream, DOMParser,
 * TextDecoder). Nothing is sent anywhere — parsing happens entirely on the
 * user's device. Legacy .xls (binary) is intentionally NOT supported.
 *
 * Public API:
 *   parseFile(file)            -> Promise<ParseResult>
 *   buildDefaultConfig(grid)   -> MappingConfig
 *   toRecords(grid, config)    -> Array<Object>
 *   detectFormat(name, bytes)  -> "csv" | "xlsx" | "xml" | "xls"
 *
 * Typical flow:
 *   const result = await parseFile(file)
 *   const grid   = result.sheets[0].grid          // string[][]
 *   const config = buildDefaultConfig(grid)        // header/columns guessed
 *   const json   = toRecords(grid, config)         // Array<Object>
 */

/* ------------------------------------------------------------------ */
/* Format detection                                                    */
/* ------------------------------------------------------------------ */

export const detectFormat = ( name, bytes ) => {
	const lower = ( name || "" ).toLowerCase()

	if ( bytes && bytes.length >= 4 ) {
		// "PK" zip header -> xlsx (xlsx is a zip of XML parts)
		if ( bytes[ 0 ] === 0x50 && bytes[ 1 ] === 0x4b && ( bytes[ 2 ] === 0x03 || bytes[ 2 ] === 0x05 || bytes[ 2 ] === 0x07 ) ) {
			return "xlsx"
		}
		// OLE2 compound-file header -> legacy .xls (unsupported)
		if ( bytes[ 0 ] === 0xd0 && bytes[ 1 ] === 0xcf && bytes[ 2 ] === 0x11 && bytes[ 3 ] === 0xe0 ) {
			return "xls"
		}
	}

	if ( lower.endsWith( ".xlsx" ) ) return "xlsx"
	if ( lower.endsWith( ".xls" ) ) return "xls"
	if ( lower.endsWith( ".csv" ) || lower.endsWith( ".tsv" ) ) return "csv"
	if ( lower.endsWith( ".xml" ) ) return "xml"

	if ( bytes ) {
		const head = new TextDecoder().decode( bytes.subarray( 0, 256 ) ).trimStart()
		if ( head.startsWith( "<" ) ) return "xml"
	}
	return "csv"
}

/* ------------------------------------------------------------------ */
/* Entry point                                                         */
/* ------------------------------------------------------------------ */

export const parseFile = async ( file ) => {
	const buffer = await file.arrayBuffer()
	const bytes = new Uint8Array( buffer )
	const format = detectFormat( file.name, bytes )

	if ( format === "xls" ) {
		throw new Error(
			"Legacy .xls files aren't supported. Please re-save the file as .xlsx or .csv and upload again.",
		)
	}
	if ( format === "xlsx" ) return parseXlsx( buffer )

	const text = new TextDecoder().decode( bytes )
	if ( format === "xml" ) return parseXml( text )
	return { kind: "table", sheets: [ { name: file.name, grid: parseCsv( text ) } ] }
}

/* ------------------------------------------------------------------ */
/* CSV / TSV                                                           */
/* ------------------------------------------------------------------ */

const sniffDelimiter = ( text ) => {
	const firstLine = text.split( /\r?\n/, 1 )[ 0 ] || ""
	const counts = { ",": 0, "\t": 0, ";": 0, "|": 0 }
	let inQuotes = false
	for ( const ch of firstLine ) {
		if ( ch === '"' ) inQuotes = !inQuotes
		else if ( !inQuotes && ch in counts ) counts[ ch ]++
	}
	let best = ","
	let bestCount = -1
	for ( const delim of Object.keys( counts ) ) {
		if ( counts[ delim ] > bestCount ) {
			bestCount = counts[ delim ]
			best = delim
		}
	}
	return best
}

export const parseCsv = ( input ) => {
	let text = input
	if ( text.charCodeAt( 0 ) === 0xfeff ) text = text.slice( 1 ) // strip BOM

	const delim = sniffDelimiter( text )
	const grid = []
	let row = []
	let field = ""
	let inQuotes = false

	for ( let i = 0; i < text.length; i++ ) {
		const ch = text[ i ]
		if ( inQuotes ) {
			if ( ch === '"' ) {
				if ( text[ i + 1 ] === '"' ) {
					field += '"'
					i++
				} else {
					inQuotes = false
				}
			} else {
				field += ch
			}
			continue
		}
		if ( ch === '"' ) {
			inQuotes = true
		} else if ( ch === delim ) {
			row.push( field )
			field = ""
		} else if ( ch === "\n" ) {
			row.push( field )
			grid.push( row )
			row = []
			field = ""
		} else if ( ch === "\r" ) {
			if ( text[ i + 1 ] !== "\n" ) {
				row.push( field )
				grid.push( row )
				row = []
				field = ""
			}
		} else {
			field += ch
		}
	}
	if ( field.length > 0 || row.length > 0 ) {
		row.push( field )
		grid.push( row )
	}

	return normalizeWidth( grid )
}

/* ------------------------------------------------------------------ */
/* XLSX (zip of XML)                                                   */
/* ------------------------------------------------------------------ */

const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

const parseXlsx = async ( buffer ) => {
	const wanted = ( n ) =>
		n === "xl/workbook.xml" ||
		n === "xl/_rels/workbook.xml.rels" ||
		n === "xl/sharedStrings.xml" ||
		n.startsWith( "xl/worksheets/" )

	const files = await unzip( buffer, wanted )
	const decode = ( name ) => new TextDecoder().decode( files.get( name ) )
	const parser = new DOMParser()

	// Shared string table
	const sst = []
	if ( files.has( "xl/sharedStrings.xml" ) ) {
		const doc = parser.parseFromString( decode( "xl/sharedStrings.xml" ), "application/xml" )
		for ( const si of Array.from( doc.getElementsByTagName( "si" ) ) ) {
			let value = ""
			for ( const t of Array.from( si.getElementsByTagName( "t" ) ) ) value += t.textContent
			sst.push( value )
		}
	}

	// Workbook -> sheet names + relationship ids
	const workbook = parser.parseFromString( decode( "xl/workbook.xml" ), "application/xml" )
	const rels = new Map()
	if ( files.has( "xl/_rels/workbook.xml.rels" ) ) {
		const rdoc = parser.parseFromString( decode( "xl/_rels/workbook.xml.rels" ), "application/xml" )
		for ( const r of Array.from( rdoc.getElementsByTagName( "Relationship" ) ) ) {
			rels.set( r.getAttribute( "Id" ), r.getAttribute( "Target" ) )
		}
	}

	const sheets = []
	for ( const sheetEl of Array.from( workbook.getElementsByTagName( "sheet" ) ) ) {
		const name = sheetEl.getAttribute( "name" ) || `Sheet${ sheets.length + 1 }`
		const rid = sheetEl.getAttributeNS( REL_NS, "id" ) || sheetEl.getAttribute( "r:id" )
		const target = rels.get( rid )
		let path
		if ( target ) {
			path = target.startsWith( "/" ) ? target.slice( 1 ) : "xl/" + target.replace( /^\.\//, "" )
		}
		if ( !path || !files.has( path ) ) path = `xl/worksheets/sheet${ sheets.length + 1 }.xml`
		if ( !files.has( path ) ) continue

		const doc = parser.parseFromString( decode( path ), "application/xml" )
		sheets.push( { name, grid: parseSheetXml( doc, sst ) } )
	}

	if ( sheets.length === 0 ) throw new Error( "No worksheets found in the workbook." )
	return { kind: "table", sheets }
}

const columnRefToIndex = ( ref ) => {
	let i = 0
	let n = 0
	while ( i < ref.length ) {
		const c = ref.charCodeAt( i )
		if ( c >= 65 && c <= 90 ) {
			n = n * 26 + ( c - 64 )
			i++
		} else if ( c >= 97 && c <= 122 ) {
			n = n * 26 + ( c - 96 )
			i++
		} else {
			break
		}
	}
	return n - 1
}

const parseSheetXml = ( doc, sst ) => {
	const rowEls = Array.from( doc.getElementsByTagName( "row" ) )
	const rowMap = new Map()
	let maxRow = 0
	let maxCol = 0
	let fallbackIndex = 0

	for ( const rowEl of rowEls ) {
		const rIdx = parseInt( rowEl.getAttribute( "r" ) || "0", 10 ) - 1
		const rowKey = rIdx >= 0 ? rIdx : fallbackIndex++
		const cells = []
		for ( const cell of Array.from( rowEl.getElementsByTagName( "c" ) ) ) {
			const ref = cell.getAttribute( "r" )
			const col = ref ? columnRefToIndex( ref ) : cells.length
			const type = cell.getAttribute( "t" )
			let value = ""

			if ( type === "inlineStr" ) {
				value = Array.from( cell.getElementsByTagName( "t" ) ).map( ( t ) => t.textContent ).join( "" )
			} else {
				const v = cell.getElementsByTagName( "v" )[ 0 ]
				const raw = v ? v.textContent : ""
				if ( type === "s" ) value = sst[ parseInt( raw, 10 ) ] ?? ""
				else if ( type === "b" ) value = raw === "1" ? "TRUE" : "FALSE"
				else value = raw
			}

			cells[ col ] = value
			if ( col + 1 > maxCol ) maxCol = col + 1
		}
		rowMap.set( rowKey, cells )
		if ( rowKey + 1 > maxRow ) maxRow = rowKey + 1
	}

	const grid = []
	for ( let r = 0; r < maxRow; r++ ) {
		const cells = rowMap.get( r ) || []
		const out = []
		for ( let c = 0; c < maxCol; c++ ) out.push( cells[ c ] ?? "" )
		grid.push( out )
	}
	return grid
}

/* ------------------------------------------------------------------ */
/* Minimal ZIP reader (uses native DecompressionStream for inflate)    */
/* ------------------------------------------------------------------ */

const inflateRaw = async ( bytes ) => {
	const stream = new Response( bytes ).body.pipeThrough( new DecompressionStream( "deflate-raw" ) )
	return new Uint8Array( await new Response( stream ).arrayBuffer() )
}

const unzip = async ( buffer, wantedPredicate ) => {
	const bytes = new Uint8Array( buffer )
	const view = new DataView( buffer )

	// Locate End Of Central Directory record (scan backwards for its signature)
	let eocd = -1
	for ( let i = bytes.length - 22; i >= 0; i-- ) {
		if ( view.getUint32( i, true ) === 0x06054b50 ) {
			eocd = i
			break
		}
	}
	if ( eocd < 0 ) throw new Error( "Not a valid .xlsx (zip) file." )

	const entryCount = view.getUint16( eocd + 10, true )
	let p = view.getUint32( eocd + 16, true )

	const entries = new Map()
	for ( let i = 0; i < entryCount; i++ ) {
		if ( view.getUint32( p, true ) !== 0x02014b50 ) break
		const method = view.getUint16( p + 10, true )
		const compSize = view.getUint32( p + 20, true )
		const nameLen = view.getUint16( p + 28, true )
		const extraLen = view.getUint16( p + 30, true )
		const commentLen = view.getUint16( p + 32, true )
		const localOffset = view.getUint32( p + 42, true )
		const name = new TextDecoder().decode( bytes.subarray( p + 46, p + 46 + nameLen ) )
		p += 46 + nameLen + extraLen + commentLen
		if ( wantedPredicate && !wantedPredicate( name ) ) continue
		entries.set( name, { method, compSize, localOffset } )
	}

	const out = new Map()
	for ( const [ name, entry ] of entries ) {
		const lh = entry.localOffset
		if ( view.getUint32( lh, true ) !== 0x04034b50 ) throw new Error( `Corrupt zip entry: ${ name }` )
		const lnameLen = view.getUint16( lh + 26, true )
		const lextraLen = view.getUint16( lh + 28, true )
		const dataStart = lh + 30 + lnameLen + lextraLen
		const compressed = bytes.subarray( dataStart, dataStart + entry.compSize )

		if ( entry.method === 0 ) out.set( name, compressed )
		else if ( entry.method === 8 ) out.set( name, await inflateRaw( compressed ) )
		else throw new Error( `Unsupported zip compression method (${ entry.method }) for ${ name }` )
	}
	return out
}

/* ------------------------------------------------------------------ */
/* XML                                                                 */
/* ------------------------------------------------------------------ */

const parseXml = ( text ) => {
	const doc = new DOMParser().parseFromString( text, "application/xml" )
	const error = doc.getElementsByTagName( "parsererror" )
	if ( error.length ) throw new Error( "Invalid XML: " + ( error[ 0 ].textContent || "parse error" ) )

	const candidates = findRecordCandidates( doc )
	if ( candidates.length === 0 ) {
		const root = doc.documentElement
		return { kind: "xml", sheets: [ { name: root.tagName, grid: projectXmlByTag( doc, root.tagName ) } ] }
	}

	const sheets = candidates.map( ( c ) => ( {
		name: `${ c.tag } (${ c.count })`,
		grid: projectXmlByTag( doc, c.tag ),
	} ) )
	return { kind: "xml", sheets }
}

// A "record element" is any tag that repeats as a sibling under the same parent.
const findRecordCandidates = ( doc ) => {
	const counts = new Map()
	for ( const el of Array.from( doc.getElementsByTagName( "*" ) ) ) {
		const byTag = new Map()
		for ( const child of Array.from( el.children ) ) {
			byTag.set( child.tagName, ( byTag.get( child.tagName ) || 0 ) + 1 )
		}
		for ( const [ tag, n ] of byTag ) {
			if ( n >= 2 ) counts.set( tag, ( counts.get( tag ) || 0 ) + n )
		}
	}
	return Array.from( counts.entries() )
		.map( ( [ tag, count ] ) => ( { tag, count } ) )
		.sort( ( a, b ) => b.count - a.count )
}

const projectXmlByTag = ( doc, tag ) => {
	const records = Array.from( doc.getElementsByTagName( tag ) )
	const headerOrder = []
	const seen = new Set()
	const addKey = ( k ) => {
		if ( !seen.has( k ) ) {
			seen.add( k )
			headerOrder.push( k )
		}
	}

	const rows = []
	for ( const rec of records ) {
		const obj = {}
		for ( const attr of Array.from( rec.attributes || [] ) ) {
			const key = "@" + attr.name
			addKey( key )
			obj[ key ] = attr.value
		}
		if ( rec.children.length === 0 ) {
			addKey( "#text" )
			obj[ "#text" ] = ( rec.textContent || "" ).trim()
		} else {
			const byTag = new Map()
			for ( const child of Array.from( rec.children ) ) {
				const key = child.tagName
				const value = ( child.textContent || "" ).trim()
				byTag.set( key, byTag.has( key ) ? byTag.get( key ) + " | " + value : value )
			}
			for ( const [ key, value ] of byTag ) {
				addKey( key )
				obj[ key ] = value
			}
		}
		rows.push( obj )
	}

	const grid = [ headerOrder.slice() ]
	for ( const obj of rows ) grid.push( headerOrder.map( ( h ) => obj[ h ] ?? "" ) )
	return grid
}

/* ------------------------------------------------------------------ */
/* Grid -> records (the configurable mapping step)                     */
/* ------------------------------------------------------------------ */

export const buildDefaultConfig = ( grid, sheetIndex = 0 ) => {
	let headerRowIndex = 0
	for ( let i = 0; i < grid.length; i++ ) {
		if ( grid[ i ].some( ( c ) => String( c ).trim() !== "" ) ) {
			headerRowIndex = i
			break
		}
	}

	const maxCols = grid.reduce( ( m, r ) => Math.max( m, r.length ), 0 )
	const header = grid[ headerRowIndex ] || []
	const used = new Map()
	const columns = []

	for ( let i = 0; i < maxCols; i++ ) {
		let name = String( header[ i ] ?? "" ).trim()
		if ( !name ) name = `Column ${ i + 1 }`
		const base = name
		const seenCount = used.get( base ) || 0
		if ( seenCount > 0 ) name = `${ base }_${ seenCount + 1 }`
		used.set( base, seenCount + 1 )
		columns.push( { sourceIndex: i, fieldName: name, include: true } )
	}

	return {
		sheetIndex,
		headerRowIndex,
		dataStartRowIndex: headerRowIndex + 1,
		columns,
		coerceTypes: true,
	}
}

const coerceValue = ( value ) => {
	const s = String( value )
	const t = s.trim()
	if ( t === "" ) return null
	// keep leading-zero / id-like strings as text
	if ( /^-?\d+$/.test( t ) && !/^-?0\d/.test( t ) ) {
		const n = Number( t )
		if ( Number.isSafeInteger( n ) ) return n
	}
	if ( /^-?\d*\.\d+$/.test( t ) ) return Number( t )
	const low = t.toLowerCase()
	if ( low === "true" ) return true
	if ( low === "false" ) return false
	return s
}

export const toRecords = ( grid, config ) => {
	const start = config.dataStartRowIndex
	const cols = config.columns.filter( ( c ) => c.include )
	const out = []

	for ( let r = start; r < grid.length; r++ ) {
		const row = grid[ r ] || []
		if ( row.every( ( c ) => String( c ?? "" ).trim() === "" ) ) continue
		const obj = {}
		for ( const c of cols ) {
			const raw = row[ c.sourceIndex ] ?? ""
			obj[ c.fieldName ] = config.coerceTypes ? coerceValue( raw ) : String( raw )
		}
		out.push( obj )
	}
	return out
}

/* ------------------------------------------------------------------ */
/* helpers                                                             */
/* ------------------------------------------------------------------ */

const normalizeWidth = ( grid ) => {
	const maxCol = grid.reduce( ( m, r ) => Math.max( m, r.length ), 0 )
	return grid.map( ( r ) => {
		const out = r.slice()
		while ( out.length < maxCol ) out.push( "" )
		return out
	} )
}
