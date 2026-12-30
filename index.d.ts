export declare interface Buffer extends ArrayBuffer { }

/**
 * The content of a file: a Buffer of Node, a Uint8Array or an ArrayBuffer
 */
export type BinaryData = Buffer | ArrayBuffer | Uint8Array;

// A project for the browser has no types of Node. There these two are `any`, and not an error
// @ts-ignore
type NodeStream = import('stream').Stream;
// @ts-ignore
type NodeEventEmitter = import('events').EventEmitter;
// @ts-ignore
type NodeBuffer = globalThis.Buffer;

// `import ExcelJS from 'exceljs'` works without `esModuleInterop` too
import { all } from './lib/default-export';
export default all;

/**
 * What `writeBuffer` gives: a Buffer of Node, which goes everywhere that a `Buffer` or a
 * `Uint8Array` goes. It is also an `ArrayBuffer` for the compiler, because ExcelJS says that and
 * there is code with `const data: ArrayBuffer = await workbook.xlsx.writeBuffer()`. It is none:
 * `data.buffer` has one, which can be longer. Without the types of Node this is only `Buffer`
 */
export type WrittenBuffer = 0 extends 1 & NodeBuffer
	? Buffer
	: Buffer & Omit<NodeBuffer, keyof ArrayBuffer> & {
		slice: ArrayBuffer['slice'] & NodeBuffer['slice'];
		// each of the two has the name of its own class here
		// @ts-ignore
		readonly [Symbol.toStringTag]: any;
		// old compilers leave it out of `Omit`
		// @ts-ignore
		[Symbol.iterator]: NodeBuffer[typeof Symbol.iterator];
	};

export declare enum RelationshipType {
	None = 0,
	OfficeDocument = 1,
	Worksheet = 2,
	CalcChain = 3,
	SharedStrings = 4,
	Styles = 5,
	Theme = 6,
	Hyperlink = 7
}

export declare enum DocumentType {
	Xlsx = 1
}

export const enum PaperSize {
	Legal = 5,
	Executive = 7,
	A3 = 8,
	A4 = 9,
	A5 = 11,
	B5 = 13,
	Envelope_10 = 20,
	Envelope_DL = 27,
	Envelope_C5 = 28,
	Envelope_B5 = 34,
	Envelope_Monarch = 37,
	Double_Japan_Postcard_Rotated = 82,
	K16_197x273_mm = 119,
}

export interface WorksheetViewCommon {
	/**
	 * Sets the worksheet view's orientation to right-to-left, `false` by default
	 */
	rightToLeft: boolean;

	/**
	 * The currently selected cell
	 */
	activeCell: string;

	/**
	 * Shows or hides the ruler in Page Layout, `true` by default
	 */
	showRuler: boolean;

	/**
	 * Shows or hides the row and column headers (e.g. A1, B1 at the top and 1,2,3 on the left,
	 * `true` by default
	 */
	showRowColHeaders: boolean;

	/**
	 * Shows or hides the gridlines (shown for cells where borders have not been defined),
	 * `true` by default
	 */
	showGridLines: boolean;

	/**
	 * 	Percentage zoom to use for the view, `100` by default
	 */
	zoomScale: number;

	/**
	 * 	Normal zoom for the view, `100` by default
	 */
	zoomScaleNormal: number;
}

export interface WorksheetViewNormal {
	/**
	 * Controls the view state
	 */
	state: 'normal';

	/**
	 * Presentation style
	 */
	style: 'pageBreakPreview' | 'pageLayout';
}

export interface WorksheetViewFrozen {
	/**
	 * Where a number of rows and columns to the top and left are frozen in place.
	 * Only the bottom left section will scroll
	 */
	state: 'frozen';

	/**
	 * Presentation style
	 */
	style?: 'pageBreakPreview';

	/**
	 * How many columns to freeze. To freeze rows only, set this to 0 or undefined
	 */
	xSplit?: number;

	/**
	 * How many rows to freeze. To freeze columns only, set this to 0 or undefined
	 */
	ySplit?: number;

	/**
	 * Which cell will be top-left in the bottom-right pane. Note: cannot be a frozen cell.
	 * Defaults to first unfrozen cell
	 */
	topLeftCell?: string;
}

export interface WorksheetViewSplit {
	/**
	 * Where the view is split into 4 sections, each semi-independently scrollable.
	 */
	state: 'split';

	/**
	 * Presentation style
	 */
	style?: 'pageBreakPreview' | 'pageLayout';

	/**
	 * How many points from the left to place the splitter.
	 * To split vertically, set this to 0 or undefined
	 */
	xSplit?: number;

	/**
	 * How many points from the top to place the splitter.
	 * To split horizontally, set this to 0 or undefined
	 */
	ySplit?: number;

	/**
	 * Which cell will be top-left in the bottom-right pane
	 */
	topLeftCell?: string;

	/**
	 * Which pane will be active
	 */
	activePane?: 'topLeft' | 'topRight' | 'bottomLeft' | 'bottomRight';
}

export type WorksheetView =
	& WorksheetViewCommon
	& (WorksheetViewNormal | WorksheetViewFrozen | WorksheetViewSplit);

export interface WorkbookView {
	x: number;
	y: number;
	width: number;
	height: number;
	firstSheet: number;
	activeTab: number;
	visibility: string;
}

export type FillPatterns =
	| 'none' | 'solid'
	| 'darkVertical' | 'darkHorizontal' | 'darkGrid' | 'darkTrellis' | 'darkDown' | 'darkUp'
	| 'lightVertical' | 'lightHorizontal' | 'lightGrid' | 'lightTrellis' | 'lightDown' | 'lightUp'
	| 'darkGray' | 'mediumGray' | 'lightGray' | 'gray125' | 'gray0625';

export interface FillPattern {
	type: 'pattern';
	pattern: FillPatterns;
	fgColor?: Partial<Color>;
	bgColor?: Partial<Color>;
}

export interface GradientStop {
	position: number;
	color: Partial<Color>;
}

export interface FillGradientAngle {
	type: 'gradient';
	gradient: 'angle';

	/**
	 * For 'angle' gradient, specifies the direction of the gradient. 0 is from the left to the right.
	 * Values from 1 - 359 rotates the direction clockwise
	 */
	degree: number;

	/**
	 * Specifies the gradient colour sequence. Is an array of objects containing position and
	 * color starting with position 0 and ending with position 1.
	 * Intermediary positions may be used to specify other colours on the path.
	 */
	stops: GradientStop[];
}

export interface FillGradientPath {
	type: 'gradient';
	gradient: 'path';

	/**
	 * For 'path' gradient. Specifies the relative coordinates for the start of the path.
	 * 'left' and 'top' values range from 0 to 1
	 */
	center: { left: number; top: number };

	/**
	 * Specifies the gradient colour sequence. Is an array of objects containing position and
	 * color starting with position 0 and ending with position 1.
	 * Intermediary positions may be used to specify other colours on the path.
	 */
	stops: GradientStop[];
}

export type Fill = FillPattern | FillGradientAngle | FillGradientPath;

export interface Font {
	name: string;
	size: number;
	family: number;
	scheme: 'minor' | 'major' | 'none';
	charset: number;
	color: Partial<Color>;
	bold: boolean;
	italic: boolean;
	underline: boolean | 'none' | 'single' | 'double' | 'singleAccounting' | 'doubleAccounting';
	vertAlign: 'superscript' | 'subscript';
	strike: boolean;
	outline: boolean;
}

export type BorderStyle =
	| 'thin' | 'dotted' | 'hair' | 'medium' | 'double' | 'thick' | 'dashed' | 'dashDot'
	| 'dashDotDot' | 'slantDashDot' | 'mediumDashed' | 'mediumDashDotDot' | 'mediumDashDot';

export interface Color {
	/**
	 * Hex string for alpha-red-green-blue e.g. FF00FF00
	 */
	argb: string;

	/**
	 * Choose a theme by index
	 */
	theme: number;

	/**
	 * How much lighter (up to 1) or darker (down to -1) the color is
	 */
	tint?: number;

	/**
	 * Number of a color in the palette of the file
	 */
	indexed?: number;

	/**
	 * The automatic color, such as that of the text of the system
	 */
	auto?: boolean;
}

export interface Border {
	style: BorderStyle;
	color: Partial<Color>;
}

export interface BorderDiagonal extends Border {
	up: boolean;
	down: boolean;
}

export interface Borders {
	top: Partial<Border>;
	left: Partial<Border>;
	bottom: Partial<Border>;
	right: Partial<Border>;
	diagonal: Partial<BorderDiagonal>;
}

export interface Margins {
	top: number;
	left: number;
	bottom: number;
	right: number;
	header: number;
	footer: number;
}

export declare enum ReadingOrder {
	LeftToRight = 1,
	RightToLeft = 2,
}

export interface Alignment {
	horizontal: 'left' | 'center' | 'right' | 'fill' | 'justify' | 'centerContinuous' | 'distributed';
	vertical: 'top' | 'middle' | 'bottom' | 'distributed' | 'justify';
	wrapText: boolean;
	shrinkToFit: boolean;
	indent: number;
	readingOrder: 'rtl' | 'ltr';
	textRotation: number | 'vertical';
	/** With `horizontal: 'distributed'`: the last line is as wide as the others */
	justifyLastLine?: boolean;
}

export interface Protection {
	locked: boolean;
	hidden: boolean;
}

export interface Style {
	numFmt: string;
	font: Partial<Font>;
	alignment: Partial<Alignment>;
	protection: Partial<Protection>;
	border: Partial<Borders>;
	fill: Fill;
	/** The cell shows the arrow of a field of a pivot table, as it did in the file */
	pivotButton?: boolean;
	/** The text was typed with an apostrophe before it, so Excel does not make a number or a formula of it */
	quotePrefix?: boolean;
	/** The checkbox of a cell with `true` or `false`, as a number in a part of the file that it came from. Another workbook has no such part, and there it is left out */
	complement?: string;
}

export type DataValidationOperator =
	| 'between' | 'notBetween' | 'equal' | 'notEqual' | 'greaterThan' | 'lessThan'
	| 'greaterThanOrEqual' | 'lessThanOrEqual';

export interface DataValidation {
	type: 'list' | 'whole' | 'decimal' | 'date' | 'time' | 'textLength' | 'custom';
	formulae: any[];
	allowBlank?: boolean;
	operator?: DataValidationOperator;
	error?: string;
	errorTitle?: string;
	errorStyle?: string;
	prompt?: string;
	promptTitle?: string;
	showErrorMessage?: boolean;
	showInputMessage?: boolean;
	/**
	 * As in the file: true hides the arrow of a list
	 */
	showDropDown?: boolean;
	/**
	 * The items of a list of a file where one of them has a comma: `1,"2,3"`. Excel 2010 and later use
	 * this in place of the formula, that has the same without the quotes: `"1,2,3"`. With other values
	 * in the formula it has no meaning
	 */
	listItems?: string;
	imeMode?: 'noControl' | 'off' | 'on' | 'disabled' | 'hiragana' | 'fullKatakana' | 'halfKatakana' | 'fullAlpha' | 'halfAlpha' | 'fullHangul' | 'halfHangul';
}

export declare enum ErrorValue {
	NotApplicable = '#N/A',
	Ref = '#REF!',
	Name = '#NAME?',
	DivZero = '#DIV/0!',
	Null = '#NULL!',
	Value = '#VALUE!',
	Num = '#NUM!',
}

export interface CellErrorValue {
	error: '#N/A' | '#REF!' | '#NAME?' | '#DIV/0!' | '#NULL!' | '#VALUE!' | '#NUM!';
	/**
	 * The picture that Excel shows in the cell in place of the error, as an id for
	 * `Workbook.getImage`. The streaming writer writes only the error
	 */
	imageId?: number;
	/**
	 * The alternative text of that picture
	 */
	altText?: string;
}

export interface RichText {
	text: string;
	font?: Partial<Font>;
}

export interface CellRichTextValue {
	richText: RichText[];
}

export interface CellHyperlinkValue {
	/**
	 * In a workbook that was read from a file this can be a `CellRichTextValue`, if the text of the link
	 * has more than one font. Then `cell.text` is a string. It can also be a number, a date, a boolean or a
	 * `CellErrorValue`, if that is what the cell has. The new file has the same
	 */
	text: string;
	hyperlink: string;
	tooltip?: string;
}

export interface CellFormulaValue {
	formula: string;
	result?: number | string | boolean | Date | CellErrorValue;
	date1904?: boolean;
	/**
	 * `array` if the formula is for all the cells of `ref`
	 */
	shareType?: 'array' | 'shared';
	ref?: string;
	/**
	 * With `shareType: 'array'`: the formula fills as many cells as it needs, like `FILTER` and `SORT`,
	 * and Excel shows it without {}. `ref` is where it was the last time. `WorkbookWriter` does not write it
	 */
	isDynamic?: boolean;
}

/**
 * The first cell of a what-if data table. The other cells of `ref` have only their last results
 */
export interface CellDataTableValue {
	shareType: 'dataTable';
	ref: string;
	result?: number | string | boolean | Date | CellErrorValue;
	/**
	 * As in the file: `r1` and `r2` are the input cells, `dt2D` is '1' if there are two, and `dtr` is
	 * '1' if the only one is for a row
	 */
	dataTable: {
		r1?: string; r2?: string; dt2D?: string; dtr?: string; del1?: string; del2?: string; ca?: string;
	};
}

export interface CellSharedFormulaValue {
	sharedFormula: string;
	readonly formula?: string;
	result?: number | string | boolean | Date | CellErrorValue;
	date1904?: boolean;
}

export declare enum ValueType {
	Null = 0,
	Merge = 1,
	Number = 2,
	String = 3,
	Date = 4,
	Hyperlink = 5,
	Formula = 6,
	SharedString = 7,
	RichText = 8,
	Boolean = 9,
	Error = 10
}

export declare enum FormulaType {
	None = 0,
	Master = 1,
	Shared = 2
}

export type CellValue =
	| null | number | string | boolean | Date | undefined
	| CellErrorValue
	| CellRichTextValue | CellHyperlinkValue
	| CellFormulaValue | CellSharedFormulaValue | CellDataTableValue;


	export interface CommentMargins {
		insetmode: 'auto' | 'custom';
		inset: Number[];
	}

	export interface CommentProtection {
		locked: 'True' | 'False';
		lockText: 'True' | 'False';
	}

	export type CommentEditAs = 'twoCells' | 'oneCells' | 'absolute';

	export interface Comment {
		texts?: RichText[];
		margins?: Partial<CommentMargins>;
		protection?: Partial<CommentProtection>;
		editAs?: CommentEditAs;
		author?: string;
		/**
		 * the size of the box, in pixels at 96 dpi
		 */
		size?: { width?: number; height?: number };
		/**
		 * whether the box is always there, and not only when the pointer is on the cell
		 */
		visible?: boolean;
	}

export interface CellModel {
	address: Address;
	style: Style;
	type: ValueType;
	text?: string;
	hyperlink?: string;
	value?: CellValue;
	master: string;
	formula?: string;
	sharedFormula?: string;
	result?: string | number | any;
	comment: Comment;
}

export interface Cell extends Style, Address {
	readonly worksheet: Worksheet;
	readonly workbook: Workbook;

	readonly effectiveType: ValueType;
	/**
	 * The font that Excel shows: `font`, or else the default font of the workbook. `font` is
	 * undefined in a cell without a font of its own. This is a copy: to change the font of the
	 * cell, set `font`. It is empty when a stream is read without its styles
	 */
	readonly effectiveFont: Readonly<Partial<Font>>;
	readonly isMerged: boolean;
	/**
	 * The cell of a merge that has the value: the first one
	 */
	readonly isMergeMaster: boolean;
	/**
	 * Any other cell of a merge
	 */
	readonly isMergeChild: boolean;
	readonly master: Cell;
	readonly isHyperlink: boolean;
	readonly hyperlink: string;	// todo
	readonly text: string;
	readonly fullAddress: {
		sheetName: string;
		address: string;
		row: number;
		col: number;
	};
	model: CellModel;
	/**
	 * Assign (or get) a name for a cell (will overwrite any other names that cell had)
	 */
	name: string;

	/**
	 * Assign (or get) an array of names for a cell (cells can have more than one name)
	 */
	names: string[];

	/**
	 * Cells can define what values are valid or not and provide
	 * prompting to the user to help guide them.
	 */
	dataValidation: DataValidation;

	/**
	 * Value of the cell
	 */
	value: CellValue;

	/**
	 * The number, date or result of the cell as a time in milliseconds. For cells with a duration (`[h]:mm`) or a
	 * time of the day (`h:mm`), whose `value` is a Date in the last days of 1899 or later. 36 hours are 129600000
	 */
	readonly duration: number | undefined;

	/**
	 * comment of the cell
	 */
	note: string | Comment;

	/**
	 * convenience getter to access the formula
	 */
	readonly formula: string;

	/**
	 * convenience getter to access the formula result
	 */
	readonly result: number | string | Date;

	/**
	 * The type of the cell's value
	 */
	readonly type: ValueType;

	/**
	 * The type of the cell's formula
	 */
	readonly formulaType: FormulaType;

	/**
	 * The styles of the cell
	 */
	style: Partial<Style>;

	addName(name: string): void;

	/**
	 * Remove a name from a cell
	 */
	removeName(name: string): void;
	removeAllNames(): void;

	destroy(): void;
	toCsvString(): string;
	release(): void;
	addMergeRef(): void;
	releaseMergeRef(): void;
	merge(master: Cell, ignoreStyle?: boolean): void;
	unmerge(): void;
	isMergedTo(master: Cell): boolean;
	toString(): string;
}

export interface RowModel {
	cells: CellModel[];
	number: number;
	min: number;
	max: number;
	height: number;
	style: Partial<Style>;
	hidden: boolean;
	outlineLevel: number;
	collapsed: boolean;
}

export interface Row extends Style {
	readonly worksheet: Worksheet;
	readonly hasValues: boolean;
	/**
	 * The numbers of the first and the last column that have a value, or null if none has
	 */
	readonly dimensions: { min: number; max: number } | null;
	model: Partial<RowModel> | null;
	/**
	 * Set a specific row height
	 */
	height: number;

	/**
	 * Make row hidden
	 */
	hidden: boolean;

	/**
	 * Get a row as a sparse array
	 */
	// readonly values: CellValue[];
	values: CellValue[] | { [key: string]: CellValue };

	/**
	 * Set an outline level for rows
	 */
	outlineLevel?: number;

	/**
	 * The row number
	 */
	readonly number: number;

	/**
	 * Indicate the collapsed state based on outlineLevel
	 */
	readonly collapsed: boolean;

	/**
	 * Number of cells including empty ones
	 */
	readonly cellCount: number;

	/**
	 * Number of non-empty cells
	 */
	readonly actualCellCount: number;

	/**
	 * Get cell by column number (the first is 1), column letter or column key
	 */
	getCell(colNumberOrKey: number | string): Cell;

	/**
	 * The cell of a column number (the first is 1), or undefined if there is none
	 */
	findCell(colNumber: number): Cell | undefined;

	getCellEx(address: Address): Cell;

	/**
	 * Iterate over all non-null cells in a row
	 */
	eachCell(callback: (cell: Cell, colNumber: number) => void): void;

	/**
	 * Iterate over all cells in a row (including empty cells)
	 */
	eachCell(opt: { includeEmpty: boolean }, callback: (cell: Cell, colNumber: number) => void): void;

	/**
	 * Cut one or more cells (cells to the right are shifted left)
	 *
	 * Note: this operation will not affect other rows
	 */
	splice(start: number, count: number, ...insert: any[]): void;

	/**
	 * Commit a completed row to stream. With the streaming writer, it gives false if the
	 * destination is slower than the rows: see WorkbookWriter.waitForDrain
	 */
	commit(): boolean | undefined;
	destroy(): void;
	addPageBreak(lft?: number, rght?: number): void;
}

export interface Column {
	/**
	 * Can be a string to set one row high header or an array to set multi-row high header
	 */
	header?: string | string[];

	/**
	 * The name of the properties associated with this column in each row
	 */
	key?: string;

	/**
	 * The width of the column
	 */
	width?: number;

	/**
	 * Set an outline level for columns
	 */
	outlineLevel: number;

	/**
	 * Hides the column
	 */
	hidden: boolean;

	/**
	 * Styles applied to the column
	 */
	style: Partial<Style>;

	/**
	 * The cell values in the column
	 */
	values: CellValue;

	/**
	 * Column letter key
	 */
	readonly letter: string;
	readonly number: number;
	readonly worksheet: Worksheet;
	readonly isCustomWidth: boolean;
	readonly headers: string[];
	readonly isDefault: boolean;
	readonly headerCount: number;

	/**
	 * Below properties read from style
	 */
	border?: Partial<Borders>;
	fill?: Fill;
	numFmt?: string;
	font?: Partial<Font>;
	alignment?: Partial<Alignment>;
	protection?: Partial<Protection>;

	toString(): string
	equivalentTo(other: Column): boolean

	/**
	 * indicate the collapsed state based on outlineLevel
	 */
	readonly collapsed: boolean;

	/**
	 * Iterate over all current cells in this column
	 */
	eachCell(callback: (cell: Cell, rowNumber: number) => void): void;

	/**
	 * Iterate over all current cells in this column including empty cells
	 */
	eachCell(opt: { includeEmpty: boolean }, callback: (cell: Cell, rowNumber: number) => void): void;

	defn: any; //todo
}
export interface PageSetup {
	/**
	 * Whitespace on the borders of the page. Units are inches.
	 */
	margins: Margins;

	/**
	 * Orientation of the page - i.e. taller (`'portrait'`) or wider (`'landscape'`).
	 *
	 * `'portrait'` by default
	 */
	orientation: 'portrait' | 'landscape';

	/**
	 * Horizontal Dots per Inch. Default value is 4294967295
	 */
	horizontalDpi: number;

	/**
	 * Vertical Dots per Inch. Default value is 4294967295
	 */
	verticalDpi: number;

	/**
	 * Whether to use fitToWidth and fitToHeight or scale settings.
	 *
	 * Default is based on presence of these settings in the pageSetup object - if both are present,
	 * scale wins (i.e. default will be false)
	 */
	fitToPage: boolean;

	/**
	 * How many pages wide the sheet should print on to. Active when fitToPage is true
	 *
	 * Default is 1
	 */
	fitToWidth: number;

	/**
	 * How many pages high the sheet should print on to. Active when fitToPage is true
	 *
	 * Default is 1
	 */
	fitToHeight: number;

	/**
	 * Percentage value to increase or reduce the size of the print. Active when fitToPage is false
	 *
	 * Default is 100
	 */
	scale: number;

	/**
	 * Which order to print the pages.
	 *
	 * Default is `downThenOver`
	 */
	pageOrder: 'downThenOver' | 'overThenDown';

	/**
	 * Print without colour
	 *
	 * false by default
	 */
	blackAndWhite: boolean;

	/**
	 * Print with less quality (and ink)
	 *
	 * false by default
	 */
	draft: boolean;

	/**
	 * Where to place comments
	 *
	 * Default is `None`
	 */
	cellComments: 'atEnd' | 'asDisplayed' | 'None';

	/**
	 * Where to show errors
	 *
	 * Default is `displayed`
	 */
	errors: 'dash' | 'blank' | 'NA' | 'displayed';

	/**
	 * 	What paper size to use (see below)
	 *
	 * | Name                          | Value       |
	 * | ----------------------------- | ---------   |
	 * | Letter                        | `undefined` |
	 * | Legal                         |  `5`        |
	 * | Executive                     |  `7`        |
	 * | A3                            |  `8`        |
	 * | A4                            |  `9`        |
	 * | A5                            |  `11`       |
	 * | B5 (JIS)                      |  `13`       |
	 * | Envelope #10                  |  `20`       |
	 * | Envelope DL                   |  `27`       |
	 * | Envelope C5                   |  `28`       |
	 * | Envelope B5                   |  `34`       |
	 * | Envelope Monarch              |  `37`       |
	 * | Double Japan Postcard Rotated |  `82`       |
	 * | 16K 197x273 mm                |  `119`      |
	 */
	paperSize: PaperSize;

	/**
	 * Whether to show the row numbers and column letters, `false` by default
	 */
	showRowColHeaders: boolean;

	/**
	 * Whether to show grid lines, `false` by default
	 */
	showGridLines: boolean;

	/**
	 * Which number to use for the first page
	 */
	firstPageNumber: number;

	/**
	 * Whether `firstPageNumber` is in use. In a new sheet it is, if there is one
	 */
	useFirstPageNumber?: boolean;

	/**
	 * 	Whether to center the sheet data horizontally, `false` by default
	 */
	horizontalCentered: boolean;

	/**
	 * 	Whether to center the sheet data vertically, `false` by default
	 */
	verticalCentered: boolean;

	/**
	 * Set Print Area for a sheet, e.g. `'A1:G20'`
	 */
	printArea: string;

	/**
	 * Repeat specific rows on every printed page, e.g. `'1:3'`
	 */
	printTitlesRow: string;

	/**
	 * Repeat specific columns on every printed page, e.g. `'A:C'`
	 */
	printTitlesColumn: string;
}

export interface HeaderFooter {
	/**
	 * Set the value of differentFirst as true, which indicates that headers/footers for first page are different from the other pages, `false` by default
	 */
	differentFirst: boolean,
	/**
	 * Set the value of differentOddEven as true, which indicates that headers/footers for odd and even pages are different, `false` by default
	 */
	differentOddEven: boolean,
	/**
	 * Set header string for odd pages, could format the string and `null` by default
	 */
	oddHeader: string,
	/**
	 * Set footer string for odd pages, could format the string and `null` by default
	 */
	oddFooter: string,
	/**
	 * Set header string for even pages, could format the string and `null` by default
	 */
	evenHeader: string,
	/**
	 * Set footer string for even pages, could format the string and `null` by default
	 */
	evenFooter: string,
	/**
	 * Set header string for the first page, could format the string and `null` by default
	 */
	firstHeader: string,
	/**
	 * Set footer string for the first page, could format the string and `null` by default
	 */
	firstFooter: string
}

export type AutoFilter = string | {
	from: string | { row: number; column: number };
	to: string | { row: number; column: number };
};

export interface WorksheetProtection {
	objects: boolean;
	scenarios: boolean;
	selectLockedCells: boolean;
	selectUnlockedCells: boolean;
	formatCells: boolean;
	formatColumns: boolean;
	formatRows: boolean;
	insertColumns: boolean;
	insertRows: boolean;
	insertHyperlinks: boolean;
	deleteColumns: boolean;
	deleteRows: boolean;
	sort: boolean;
	autoFilter: boolean;
	pivotTables: boolean;
	spinCount: number;
}
export interface Image {
	extension: 'jpeg' | 'png' | 'gif';
	base64?: string;
	filename?: string;
	buffer?: Buffer;
}
export interface IAnchor {
	col: number;
	row: number;
	nativeCol: number;
	nativeRow: number;
	nativeColOff: number;
	nativeRowOff: number;
}
export class Anchor implements IAnchor {
	col: number;
	nativeCol: number;
	nativeColOff: number;
	nativeRow: number;
	nativeRowOff: number;
	row: number;

	private readonly colWidth: number;
	private readonly rowHeight: number;
	worksheet: Worksheet;

	constructor(model?: IAnchor | object);
}
export interface ImageRange {
	tl: Anchor;
	br: Anchor;
}

/**
 * A point of the sheet. Columns and rows start at 0, and 1.5 is the middle of the second. In the
 * native form, the offsets are from the start of the cell, in EMU (9525 for each pixel)
 */
export type ImageAnchor =
	| { col: number; row: number }
	| { nativeCol: number; nativeRow: number; nativeColOff?: number; nativeRowOff?: number };

export interface ImagePosition {
	tl: { col: number; row: number };
	ext: { width: number; height: number };
}

/** Columns stand and bars lie */
export type ChartType =
	| 'column'
	| 'bar'
	| 'line'
	| 'area'
	| 'pie'
	| 'doughnut'
	| 'scatter'
	| 'bubble'
	| 'radar'
	| 'stock';

/** `'#C00000'`, or as in the style of a cell */
export type ChartColor = string | (Partial<Color> & { tint?: number });

/** `false` for no line */
export type ChartLine = false | {
	color?: ChartColor;
	/** In points */
	width?: number;
	dash?: 'solid' | 'roundDot' | 'squareDot' | 'dash' | 'dashDot' | 'longDash' | 'longDashDot' | 'longDashDotDot';
};

/** That of a cell can be given: a chart has no place for `family`, `charset`, `scheme`, `outline` and `vertAlign` */
export type ChartFont = Omit<Partial<Font>, 'color'> & { color?: ChartColor };

/** A text, that of a cell (`{formula: 'Data!B1'}`), or one with parts */
export type ChartText = string | { text: string } | { formula: string } | { richText: Array<{ text: string; font?: ChartFont }> };

/** `false` for no title */
export type ChartTitle = false | string | (Exclude<ChartText, string> & {
	font?: ChartFont;
	/** Over the chart, and not next to it */
	overlay?: boolean;
});

export type ChartLegendPosition = 'right' | 'left' | 'top' | 'bottom' | 'topRight';

export interface ChartLegend {
	/** @default 'bottom' */
	position?: ChartLegendPosition;
	overlay?: boolean;
	font?: ChartFont;
}

export interface ChartLabels {
	/** @default true, if nothing else is asked for */
	value?: boolean;
	category?: boolean;
	series?: boolean;
	/** Only in a pie and a doughnut */
	percent?: boolean;
	/** Only in a `bubble` chart */
	size?: boolean;
	legendKey?: boolean;
	/** Between the parts of a label */
	separator?: string;
	/**
	 * - `column` and `bar`: `outsideEnd` (not if they are stacked), `insideEnd`, `center`, `insideBase`
	 * - `line`, `scatter`, `bubble` and `stock`: `above`, `below`, `left`, `right`, `center`
	 * - `pie`: `bestFit`, `outsideEnd`, `insideEnd`, `center`
	 * - `area`, `doughnut` and `radar`: only where Excel puts them
	 */
	position?: 'center' | 'insideEnd' | 'insideBase' | 'outsideEnd' | 'bestFit' | 'above' | 'below' | 'left' | 'right';
	numFmt?: string;
	font?: ChartFont;
	fill?: ChartColor;
	border?: ChartLine;
}

export interface ChartMarker {
	symbol?: 'auto' | 'none' | 'circle' | 'square' | 'diamond' | 'triangle' | 'x' | 'star' | 'dot' | 'dash' | 'plus';
	/** From 2 to 72 */
	size?: number;
	color?: ChartColor;
	line?: ChartLine;
}

/** One point of a series that looks different */
export interface ChartPoint {
	/** The first one is 0 */
	index: number;
	color?: ChartColor;
	line?: ChartLine;
	marker?: boolean | ChartMarker;
	/** How far a slice is from the middle, from 0 to 400 */
	explosion?: number;
}

/** A line that shows where the values of a series go. Not for a series on top of others */
export interface ChartTrendline {
	type: 'linear' | 'exponential' | 'logarithmic' | 'power' | 'polynomial' | 'movingAverage';
	/** Of a `polynomial`, from 2 to 6 @default 2 */
	order?: number;
	/** Of a `movingAverage`, from 2 to 255 @default 2 */
	period?: number;
	/** How far it goes on after the last value, in categories or in units of X. Not for a `movingAverage` */
	forward?: number;
	/** The same before the first value */
	backward?: number;
	/** Where it crosses the axis of the values. For `linear`, `exponential` and `polynomial` */
	intercept?: number;
	/** Writes its equation in the chart */
	equation?: boolean;
	rSquared?: boolean;
	/** In the legend */
	name?: string;
	line?: ChartLine;
}

export interface ChartErrorBars {
	type: 'fixed' | 'percentage' | 'standardDeviation' | 'standardError' | 'custom';
	/** For `fixed`, `percentage` and `standardDeviation`, that need it */
	value?: number;
	/** Cells with the length of each bar, for `custom` */
	plus?: string;
	minus?: string;
	/** @default 'both' */
	direction?: 'both' | 'plus' | 'minus';
	/** @default true */
	endCap?: boolean;
	line?: ChartLine;
}

/**
 * Cells are a text: `A2:A13` of the sheet with the chart, `Data!A2:A13`, `'My sheet'!A2:A13`, whole
 * columns (`Data!B:B`) or the column of a table (`Sales[Total]`)
 */
export interface ChartSeries {
	name?: ChartText;
	/** In a `scatter` and a `bubble` these are the values of X, and they need them */
	categories?: string;
	/** Needed, if the chart has no `data` */
	values?: string;
	/** The cells with the sizes of the bubbles. A `bubble` needs them */
	sizes?: string;
	/** Another type than the one of the chart. `column`, `line` and `area` go together */
	type?: ChartType;
	/** @default 'primary' */
	axis?: 'primary' | 'secondary';
	color?: ChartColor;
	line?: true | ChartLine;
	marker?: boolean | ChartMarker;
	/** @default false */
	smooth?: boolean;
	labels?: boolean | ChartLabels;
	points?: ChartPoint[];
	explosion?: number;
	trendline?: ChartTrendline;
	errorBars?: ChartErrorBars;
	/** Along X, for a `scatter` and a `bubble` */
	xErrorBars?: ChartErrorBars;
}

export interface ChartAxis {
	title?: ChartTitle;
	/** In an axis of categories, this and the units make it an axis of dates */
	min?: number | Date;
	max?: number | Date;
	majorUnit?: number;
	minorUnit?: number;
	/** That of the cells, if it is not given */
	numFmt?: string;
	/** From 2 to 1000 */
	logBase?: number;
	/** From the other side */
	reverse?: boolean;
	/** @default true, if the categories are dates */
	dates?: boolean;
	baseTimeUnit?: 'days' | 'months' | 'years';
	majorTimeUnit?: 'days' | 'months' | 'years';
	minorTimeUnit?: 'days' | 'months' | 'years';
	gridlines?: boolean | ChartLine;
	minorGridlines?: boolean | ChartLine;
	line?: ChartLine;
	font?: ChartFont;
	/** In degrees, from -90 to 90 */
	textRotation?: number;
	tickLabels?: 'nextTo' | 'low' | 'high' | 'none';
	majorTicks?: 'none' | 'inside' | 'outside' | 'cross';
	minorTicks?: 'none' | 'inside' | 'outside' | 'cross';
	/** 2 for the label of every second category */
	labelInterval?: number;
	/** Where this axis crosses the other one: a value of the other one, or one of its ends */
	crosses?: 'auto' | 'min' | 'max' | number;
	hidden?: boolean;
}

export interface ChartOptions {
	type: ChartType;
	/** The values of the series on top of each other. For `column`, `bar`, `line` and `area` */
	grouping?: 'stacked' | 'percentStacked';
	/**
	 * A range with the names of the series in its first row and the categories in its first column, or
	 * the name of a table. A range of one column has no categories. In a `bubble` chart the first column is
	 * X, and then come two for each series: the values and the sizes
	 */
	data?: string;
	/** @default 'columns' */
	seriesIn?: 'columns' | 'rows';
	/** With `data`, what is here is added to the series of the range, in their order */
	series?: ChartSeries[];
	/** If it is not given, a chart with one series has the name of the series */
	title?: ChartTitle;
	/** If it is not given, it is at the bottom, and a chart with one series has none */
	legend?: boolean | ChartLegendPosition | ChartLegend;
	/** The categories, also in a `bar` chart, where they are on the left */
	xAxis?: ChartAxis;
	yAxis?: ChartAxis;
	/** The axes of the series with `axis: 'secondary'` */
	x2Axis?: ChartAxis;
	y2Axis?: ChartAxis;
	/** For all the series */
	labels?: boolean | ChartLabels;
	font?: ChartFont;
	fill?: false | ChartColor;
	border?: ChartLine;
	plotFill?: false | ChartColor;
	/** Between the categories, in % of the width of a column, from 0 to 500 */
	gapWidth?: number;
	/** Of the columns of one category, in %, from -100 to 100 */
	overlap?: number;
	/** Of a doughnut, in %, from 10 to 90 */
	holeSize?: number;
	/** Of a pie or a doughnut, in degrees */
	firstSliceAngle?: number;
	/** The size of the bubbles, in %, from 0 to 300 @default 100 */
	bubbleScale?: number;
	/** `standard` has only lines, and `marker` points too @default 'standard' */
	radarStyle?: 'standard' | 'marker' | 'filled';
	/** @default 'gap' */
	emptyCells?: 'gap' | 'zero' | 'connect';
	/** @default false */
	showHiddenCells?: boolean;
	name?: string;
	/** For those who do not see the chart */
	altText?: string;
}

/** `'E2:L18'`, one cell (`'E2'`, the chart has 480 × 288 pixels then), or as in `addImage` */
export type ChartRange =
	| string
	| { editAs?: 'oneCell' | 'twoCell' | 'absolute'; tl: ImageAnchor; br: ImageAnchor }
	| { editAs?: 'oneCell' | 'twoCell' | 'absolute'; tl: ImageAnchor; ext?: ImagePosition['ext'] };

/** A chart of `addChart` */
export interface Chart {
	readonly isFromFile: false;
	readonly type: ChartType;
	readonly name: string | undefined;
	readonly worksheet: Worksheet;
	/** A copy. Give new options to change the chart: `chart.options = {...chart.options, title: 'New'}` */
	options: ChartOptions;
	/** Where it is. It has `br` or `ext` */
	range: { tl: Anchor; br?: Anchor; ext?: ImagePosition['ext']; editAs?: string };
}

export interface FileChartSeries {
	/** That of `addChart`, or the one of the file if it has no such type: `bar3D`, `surface`, `waterfall`... */
	readonly type: ChartType | (string & {});
	readonly name?: string | { formula: string };
	/** The values of X in a `scatter` and a `bubble` */
	readonly categories?: string;
	readonly values?: string;
	readonly sizes?: string;
}

/**
 * A chart that came with the file. It stays in the file as it is, and here it can only be read. The cells
 * and the sheets are those of now
 */
export interface FileChart {
	readonly isFromFile: true;
	readonly name: string | undefined;
	/** The one of its first series */
	readonly type: ChartType | (string & {}) | undefined;
	readonly title: string | { formula: string } | undefined;
	readonly series: FileChartSeries[];
	readonly worksheet: Worksheet;
	/** A copy. `undefined` if the chart is not at a cell */
	readonly range:
		| {
				readonly tl: Readonly<Anchor>;
				readonly br?: Readonly<Anchor>;
				readonly ext?: Readonly<ImagePosition['ext']>;
				readonly editAs: string;
		  }
		| undefined;
	readonly options: undefined;
}

/** A sheet that is only a chart, of `addChartsheet` */
export interface Chartsheet {
	name: string;
	state: WorksheetState;
	properties: { tabColor?: ChartColor };
	readonly chart: Pick<Chart, 'isFromFile' | 'type' | 'name' | 'options'>;
}

export interface ImageHyperlinkValue {
	hyperlink: string;
	tooltip?: string;
}

export interface Range extends Location {
	sheetName: string;

	tl: string;
	$t$l: string;

	br: string;
	$b$r: string;

	range: string;
	$range: string;

	shortRange: string;
	$shortRange: string;

	count: number;

	decode(): void;
	decode(v: Range): void;
	decode(v: string): void;
	decode(v: Location): void;
	decode(top: number, left: number, bottom: number, right: number, sheetName?: string): void;
	decode(tl: string, br: string, sheetName?: string): void;
	decode(v: [string, string]): void;
	decode(v: [string, string, string]): void;
	decode(v: [number, number, number, number]): void;
	decode(v: [number, number, number, number, string]): void;

	expand(top: number, left: number, bottom: number, right: number): void;

	expandRow(row: Row): void;

	expandToAddress(addressStr: string): void;

	toString(): string;

	intersects(other: Range): boolean;

	contains(addressStr: string): boolean;

	/**
	 * Calls back for each cell, one column after the other
	 */
	forEachAddress(callback: (address: string, row: number, col: number) => void): void;

	containsEx(address: Partial<{
		sheetName: string;
		row: number;
		col: number;
	}>): boolean;
}

export interface RowBreak {
	id: number;
	max: number;
	min: number;
	man: number;
}

export interface WorksheetModel {
	id: number;
	name: string;
	// dataValidations: this.dataValidations.model,
	properties: WorksheetProperties;
	pageSetup: Partial<PageSetup>;
	headerFooter: Partial<HeaderFooter>;
	rowBreaks: RowBreak[];
	views: WorksheetView[];
	autoFilter: AutoFilter;
	media: Media[];
	merges: Range['range'][];
}
export type WorksheetState = 'visible' | 'hidden' | 'veryHidden';

export type CellIsOperators = 'equal' | 'greaterThan' | 'lessThan' | 'between';

export type ContainsTextOperators = 'containsText' | 'notContainsText' | 'beginsWith' | 'endsWith' | 'containsBlanks' | 'notContainsBlanks' | 'containsErrors' | 'notContainsErrors';

export type TimePeriodTypes = 'lastWeek' | 'thisWeek' | 'nextWeek' | 'yesterday' | 'today' | 'tomorrow' | 'last7Days' | 'lastMonth'
	| 'thisMonth' | 'nextMonth';

export type IconSetTypes = '5Arrows' | '5ArrowsGray' | '5Boxes' | '5Quarters' | '5Rating' | '4Arrows' | '4ArrowsGray'
	| '4Rating' | '4RedToBlack' | '4TrafficLights' | 'NoIcons' | '3Arrows' | '3ArrowsGray' | '3Flags' | '3Signs'
	| '3Stars' | '3Symbols' | '3Symbols2' | '3TrafficLights1' | '3TrafficLights2' | '3Triangles';

export type CfvoTypes = 'percentile' | 'percent' | 'num' | 'min' | 'max' | 'formula' | 'autoMin' | 'autoMax';

export interface Cvfo {
	type: CfvoTypes;
	/**
	 * A number, or a formula like '$B$1'
	 */
	value?: number | string;
	/**
	 * For the limit of an icon: false if a value that is equal gets the icon below
	 * @default true
	 */
	gte?: boolean;
}
export interface ConditionalFormattingBaseRule {
	priority: number;
	/**
	 * The next rules do not apply to a cell where this one does
	 */
	stopIfTrue?: boolean;
	style?: Partial<Style>;
}
export interface ExpressionRuleType extends ConditionalFormattingBaseRule {
	type: 'expression';
	formulae?: any[];
}

export interface CellIsRuleType extends ConditionalFormattingBaseRule {
	type: 'cellIs';
	formulae?: any[];
	operator?: CellIsOperators;
}

export interface Top10RuleType extends ConditionalFormattingBaseRule {
	type: 'top10';
	rank: number;
	percent: boolean;
	bottom: boolean;
}

export interface AboveAverageRuleType extends ConditionalFormattingBaseRule {
	type: 'aboveAverage';
	aboveAverage: boolean;
	/**
	 * Values that are equal to the average count too
	 */
	equalAverage?: boolean;
	/**
	 * How many standard deviations above or below the average
	 */
	stdDev?: number;
}

export interface DuplicateValuesRuleType extends ConditionalFormattingBaseRule {
	type: 'duplicateValues' | 'uniqueValues';
}

export interface ColorScaleRuleType extends ConditionalFormattingBaseRule {
	type: 'colorScale';
	cfvo?: Cvfo[];
	color?: Partial<Color>[];
}

export interface IconSetRuleType extends ConditionalFormattingBaseRule {
	type: 'iconSet';
	showValue?: boolean;
	reverse?: boolean;
	custom?: boolean;
	iconSet?: IconSetTypes;
	cfvo?: Cvfo[];
}

export interface ContainsTextRuleType extends ConditionalFormattingBaseRule {
	type: 'containsText';
	operator?: ContainsTextOperators;
	text?: string;
}

export interface TimePeriodRuleType extends ConditionalFormattingBaseRule {
	type: 'timePeriod';
	timePeriod?: TimePeriodTypes;
}

export interface DataBarRuleType extends ConditionalFormattingBaseRule {
	type: 'dataBar';
	gradient?: boolean;
	minLength?: number;
	maxLength?: number;
	showValue?: boolean;
	color?: Partial<Color>;
	border?: boolean;
	borderColor?: Partial<Color>;
	negativeFillColor?: Partial<Color>;
	negativeBorderColor?: Partial<Color>;
	axisColor?: Partial<Color>;
	negativeBarColorSameAsPositive?: boolean;
	negativeBarBorderColorSameAsPositive?: boolean;
	axisPosition?: 'auto' | 'middle' | 'none';
	direction?: 'context' | 'leftToRight' | 'rightToLeft';
	/** `leftToRight` is what a file without a direction has. With `true` the file says it, as the one that it came from */
	isDirectionFixed?: boolean;
	cfvo?: Cvfo[];
}

export type ConditionalFormattingRule = DuplicateValuesRuleType | ExpressionRuleType | CellIsRuleType | Top10RuleType | AboveAverageRuleType | ColorScaleRuleType | IconSetRuleType
	| ContainsTextRuleType | TimePeriodRuleType | DataBarRuleType;


export type RowValues = CellValue[] | { [key: string]: CellValue } | undefined | null; 

export interface ConditionalFormattingOptions {
	ref: string;
	rules: ConditionalFormattingRule[];
	/** The rules are those of a pivot table, and Excel moves them with it */
	pivot?: boolean;
}

/**
 * The data validations of a worksheet. An address is that of a cell, or a range like `'A2:A9999'`
 */
export interface DataValidations {
	/**
	 * The validation of each address
	 */
	model: { [address: string]: DataValidation | undefined };
	add(address: string, validation: DataValidation): DataValidation;
	find(address: string): DataValidation | undefined;
	remove(address: string): void;
}

export interface Worksheet {
	readonly id: number;
	name: string;
	readonly workbook: Workbook;
	readonly hasMerges: boolean;

	readonly dimensions: Range;
	/**
	 * Contains information related to how a worksheet is printed
	 */
	pageSetup: Partial<PageSetup>;

	/**
	 * Worksheet Header and Footer
	 */
	headerFooter: Partial<HeaderFooter>;

	/**
	 * Worksheet State
	 */
	state: WorksheetState;

	/**
	 * Worksheet Properties
	 */
	properties: WorksheetProperties;

	/**
	 * Open panes representing the sheet
	 */
	views: Array<Partial<WorksheetView>>;

	/**
	 * The data validations, for a range at once too
	 */
	readonly dataValidations: DataValidations;

	/**
	 * Apply an auto filter to your worksheet.
	 */
	autoFilter?: AutoFilter;

	destroy(): void;

	/**
	 * A count of the number of rows that have values. If a mid-document row is empty, it will not be included in the count.
	 */
	readonly actualRowCount: number;

	/**
	 * The total column size of the document. Equal to the maximum cell count from all of the rows
	 */
	readonly columnCount: number;

	/**
	 * Get the last column in a worksheet
	 */
	readonly lastColumn: Column | undefined;

	/**
	 * A count of the number of columns that have values.
	 */
	readonly actualColumnCount: number;

	getColumnKey(key: string): Column;

	setColumnKey(key: string, value: Column): void;

	deleteColumnKey(key: string): void;

	eachColumnKey(callback: (col: Column, index: number) => void): void;

	/**
	 * Access an individual columns by key, letter and 1-based column number
	 */
	getColumn(colNumberOrKey: number | string): Column;

	/**
	 * Cut one or more columns (columns to the right are shifted left)
	 * and optionally insert more
	 *
	 * If column properties have been definde, they will be cut or moved accordingly
	 *
	 * Merges, names, rules, tables, pictures, the filter and the print area follow, and the formulas with
	 * `workbook.moveFormulas`. If only empty cells move, all but the names stays where it is
	 *
	 * Also: If the worksheet has more rows than values in the colulmn inserts,
	 * the rows will still be shifted as if the values existed
	 */
	spliceColumns(start: number, count: number, ...insert: any[][]): void;

	/**
	 * Add column headers and define column keys and widths.
	 *
	 * Note: these column structures are a workbook-building convenience only,
	 * apart from the column width, they will not be fully persisted.
	 */
	columns: Array<Partial<Column>>;

	/**
	 * The total row size of the document. Equal to the row number of the last row that has values.
	 */
	readonly rowCount: number;

	/**
	 * Get the last editable row in a worksheet (or undefined if there are none)
	 */
	readonly lastRow: Row | undefined;

	/**
	 * Tries to find and return row for row no, else undefined
	 * 
	 * @param row The 1-index row number
	 */
	findRow(row: number): Row | undefined;

	/**
	 * Tries to find and return rows for row no start and length, else undefined
	 * 
	 * @param start The 1-index starting row number
	 * @param length The length of the expected array
	 */
	findRows(start: number, length: number): Row[] | undefined;

	/**
	 * Cut one or more rows (rows below are shifted up)
	 * and optionally insert more
	 *
	 * Merges, names, rules, tables, pictures, the filter and the print area follow, and the formulas with
	 * `workbook.moveFormulas`. If only empty cells move, all but the names stays where it is
	 */
	spliceRows(start: number, count: number, ...insert: any[][]): void;

	/**
	 * Add a couple of Rows by key-value, after the last current row, using the column keys,
	 * or add a row by contiguous Array (assign to columns A, B & C)
	 */
	addRow(data: any[] | any, style?: string): Row;

	/**
	 * Add multiple rows by providing an array of arrays or key-value pairs
	 */
	addRows(rows: any[], style?: string): Row[];

	/**
	 * Insert a Row by key-value, at the position (shifiting down all rows from position),
	 * using the column keys, or add a row by contiguous Array (assign to columns A, B & C)
	 */
	insertRow(pos: number, value: any[] | any, style?: string): Row;

	/**
	 * Insert multiple rows at position (shifiting down all rows from position)
	 * by providing an array of arrays or key-value pairs
	 */
	insertRows(pos: number, values: any[], style?: string): Row[];

	/**
	 * Duplicate rows and insert new rows
	 */
	duplicateRow(rowNum: number, count: number, insert: boolean): void;

	/**
	 * Get or create row by 1-based index
	 */
	getRow(rowNumber: number): Row;

	/**
	 * Get or create rows by 1-based index
	 */
	getRows(start: number, length: number): Row[] | undefined;

	/**
	 * Iterate over all rows that have values in a worksheet
	 */
	eachRow(callback: (row: Row, rowNumber: number) => void): void;

	/**
	 * Iterate over all rows (including empty rows) in a worksheet
	 */
	eachRow(opt: { includeEmpty: boolean }, callback: (row: Row, rowNumber: number) => void): void;

	/**
	 * return all rows as sparse array
	 */
	getSheetValues(): RowValues[];

	/**
	 * returns the cell at [r,c] or address given by r. If not found, return undefined
	 */
	findCell(r: number | string, c: number | string): Cell | undefined;

	/**
	 * Get or create cell
	 */
	getCell(r: number | string, c?: number | string): Cell;

	/**
	 * Merge cells, either:
	 *
	 * tlbr string, e.g. `'A4:B5'`
	 *
	 * tl string, br string, e.g. `'G10', 'H11'`
	 *
	 * t, l, b, r numbers, e.g. `10,11,12,13`
	 */
	mergeCells(): void;
	mergeCells(v: Range): void;
	mergeCells(v: string): void;
	mergeCells(v: Location): void;
	mergeCells(top: number, left: number, bottom: number, right: number, sheetName?: string): void;
	mergeCells(tl: string, br: string, sheetName?: string): void;
	mergeCells(v: [string, string]): void;
	mergeCells(v: [string, string, string]): void;
	mergeCells(v: [number, number, number, number]): void;
	mergeCells(v: [number, number, number, number, string]): void;
	mergeCellsWithoutStyle(): void;
	mergeCellsWithoutStyle(v: Range): void;
	mergeCellsWithoutStyle(v: string): void;
	mergeCellsWithoutStyle(v: Location): void;
	mergeCellsWithoutStyle(top: number, left: number, bottom: number, right: number, sheetName?: string): void;
	mergeCellsWithoutStyle(tl: string, br: string, sheetName?: string): void;
	mergeCellsWithoutStyle(v: [string, string]): void;
	mergeCellsWithoutStyle(v: [string, string, string]): void;
	mergeCellsWithoutStyle(v: [number, number, number, number]): void;
	mergeCellsWithoutStyle(v: [number, number, number, number, string]): void;

	/**
	 * unmerging the cells breaks the style links
	 */
	unMergeCells(): void;
	unMergeCells(v: Range): void;
	unMergeCells(v: string): void;
	unMergeCells(v: Location): void;
	unMergeCells(top: number, left: number, bottom: number, right: number, sheetName?: string): void;
	unMergeCells(tl: string, br: string, sheetName?: string): void;
	unMergeCells(v: [string, string]): void;
	unMergeCells(v: [string, string, string]): void;
	unMergeCells(v: [number, number, number, number]): void;
	unMergeCells(v: [number, number, number, number, string]): void;

	fillFormula(range: Range | string | Location, formula: string, results?: ((r: number, c: number) => string | number) | number[] | number[][]): void;

	/**
	 * Using the image id from `Workbook.addImage`, set the background to the worksheet
	 */
	addBackgroundImage(imageId: number): void;

	getBackgroundImageId(): string;

	/**
	 * Using the image id from `Workbook.addImage`,
	 * embed an image within the worksheet to cover a range
	 */
	addImage(imageId: number, range: string | { editAs?: string; } & { tl: ImageAnchor; br: ImageAnchor } & { hyperlinks?: ImageHyperlinkValue } | { editAs?: string; } & { tl: ImageAnchor; ext: ImagePosition['ext'] } & { hyperlinks?: ImageHyperlinkValue }): void;

	getImages(): Array<{
		type: 'image',
		imageId: string;
		range: ImageRange;
	}>;

	/**
	 * Put a chart of Excel in the sheet. The options are checked now, and an error says where the mistake is.
	 *
	 * In a `WorkbookWriter`, add the chart before the rows that it is about
	 */
	addChart(chart: ChartOptions, range: ChartRange): Chart;

	/** The charts that came with the file, that can only be read, and then those of `addChart` */
	getCharts(): Array<Chart | FileChart>;

	/** For a chart of `addChart`. One that came with the file is an error */
	removeChart(chart: Chart): void;

	commit(): void;

	model: WorksheetModel;

	/**
	 * Worksheet protection
	 */
	protect(password: string, options: Partial<WorksheetProtection>): Promise<void>;
	unprotect(): void;

	/**
	 * Add a new table and return a reference to it
	 */
	addTable(tableProperties: Omit<TableProperties, 'style'> & { style?: Omit<TableStyleProperties, 'theme'> & { theme?: TableStyleProperties['theme'] | null } }): Table;
	/**
	 * fetch table by name or id
	 */
	getTable(name: string): Table;
	/**
	 * delete table by name or id
	 */
	removeTable(name: string): void;
	/**
	 *  fetch table
	 */
	getTables(): [Table, void][];
	/**
	 * add conditionalFormattingOptions
	 */
	addConditionalFormatting(cf: ConditionalFormattingOptions): void;

	/**
	 * delete conditionalFormattingOptions
	 */
	removeConditionalFormatting(filter: any): void;
}

export interface CalculationProperties {
	/**
	 * Whether the application shall perform a full recalculation when the workbook is opened
	 */
	fullCalcOnLoad: boolean
}

export interface WorksheetProperties {
	/**
	 * Color of the tab
	 */
	tabColor: Partial<Color>;

	/**
	 * The worksheet column outline level (default: 0)
	 */
	outlineLevelCol: number;

	/**
	 * The worksheet row outline level (default: 0)
	 */
	outlineLevelRow: number;

	/**
 	 * The outline properties which controls how it will summarize rows and columns
   	 */
	outlineProperties: {
		summaryBelow: boolean,
		summaryRight: boolean,
	};
	/**
	 * Default row height (default: 15)
	 */
	defaultRowHeight: number;

	/**
	 * Default column width (optional)
	 */
	defaultColWidth?: number;

	/**
	 * default: 55
	 */
	dyDescent: number;
	showGridLines: boolean;
}

export interface AddWorksheetOptions {
	properties: Partial<WorksheetProperties>;
	pageSetup: Partial<PageSetup>;
	headerFooter: Partial<HeaderFooter>;
	views: Array<Partial<WorksheetView>>;
	state: WorksheetState;
}

export interface WorkbookProperties {
	/**
	 * Set workbook dates to 1904 date system
	 */
	date1904: boolean;
}

export interface JSZipGeneratorOptions {
	/**
	 * @default DEFLATE
	 */
	compression: 'STORE' | 'DEFLATE';
	compressionOptions: null | {
		/**
		 * @default 6
		 */
		level: number;
	};
}

export interface XlsxReadOptions {
	/**
	 * The list of XML node names to ignore while parsing an XLSX file
	 */
	ignoreNodes: string[];

	/**
	 * Looks for errors in all of the theme and of the parts of more than 1 MB that are only kept, such as
	 * the data of a pivot table. A damaged one is then left out of the new file, with a warning in
	 * `Workbook.warnings`. Without it only their start and their end count, because it takes time
	 * @default false
	 */
	checkParts?: boolean;

	/**
	 * Whether a file that is damaged, or that ends too early, gives a workbook with what is left of it. By
	 * default it is an error, because data that is missing must not look like data that was never there. With
	 * `true`, `Workbook.warnings` has an item with the feature `incomplete` for each sheet that lacks some of it.
	 * It is still an error if no data is left, or if nobody knows which sheets the file has. It changes nothing
	 * for a file that opens without it. A browser does not have it
	 */
	allowIncomplete?: boolean;

	/**
	 * The password of a file that is encrypted. Without the right one, the error has the code `OXCEL_PASSWORD`.
	 * It is for an .xlsx or .xlsb: an .xls opens only with the password that Excel tries by itself, and an
	 * .ods with a password does not open
	 */
	password?: string;
}

export interface XlsxWriteOptions extends Omit<stream.xlsx.WorkbookWriterOptions, 'date1904'> {
	/**
	 * The options of the zip, the same as those of JSZip#generateAsync(options)
	 */
	zip: Partial<JSZipGeneratorOptions>;

	/**
	 * `ods` writes an OpenDocument spreadsheet, for LibreOffice and others. `Workbook.warnings` says what is not
	 * in it. `writeFile` also does it for a name that ends with .ods if there is no `format`
	 * @default 'xlsx'
	 */
	format?: 'xlsx' | 'ods';

	/**
	 * Whether the macros of the file that was read go to the new one. Excel opens a file with macros
	 * only if its name ends with .xlsm (or .xltm or .xlam), and one without macros only if it does not.
	 * `writeFile` knows the name, so there the default is to keep them in such a file, and `true` with
	 * another name of Excel is an error. For `writeBuffer` and `write` the default is `false`.
	 */
	macros?: boolean;

	/**
	 * Encrypts the whole file with this password, as Excel does it (AES-256): nobody opens it without the
	 * password. 1 to 255 characters. Not for an .ods
	 */
	password?: string;
}

export interface Xlsx {
	/**
	 * read from a file. An old .xls (Excel 5.0 to 2003) is read too, whatever its name is,
	 * but only on a server with the Rust engine. So are an .xlsb and an .ods, everywhere. See `Workbook.warnings`
	 */
	readFile(path: string, options?: Partial<XlsxReadOptions>): Promise<Workbook>;

	/**
	 * read from a stream
	 * @param stream
	 */
	read(stream: NodeStream, options?: Partial<XlsxReadOptions>): Promise<Workbook>;

	/**
	 * load from an array buffer. It takes an old .xls, an .xlsb and an .ods too, like `readFile`
	 * @param buffer
	 */
	load(buffer: BinaryData, options?: Partial<XlsxReadOptions>): Promise<Workbook>;

	/**
	 * write to a buffer. With `{format: 'ods'}` it is an .ods
	 */
	writeBuffer(options?: Partial<XlsxWriteOptions>): Promise<WrittenBuffer>;

	/**
	 * write to a file. A name that ends with .ods gives an .ods
	 */
	writeFile(path: string, options?: Partial<XlsxWriteOptions>): Promise<void>;

	/**
	 * write to a stream
	 */
	write(stream: NodeStream, options?: Partial<XlsxWriteOptions>): Promise<void>;
}

// https://c2fo.github.io/fast-csv/docs/parsing/options

export type HeaderArray = (string | undefined | null)[];
export type HeaderTransformFunction = (headers: HeaderArray) => HeaderArray;
export interface FastCsvParserOptionsArgs {
	objectMode: boolean;
	delimiter: string;
	quote: string | null;
	escape: string;
	headers: boolean | HeaderTransformFunction | HeaderArray;
	renameHeaders: boolean;
	ignoreEmpty: boolean;
	comment: string;
	strictColumnHandling: boolean;
	discardUnmappedColumns: boolean;
	trim: boolean;
	ltrim: boolean;
	rtrim: boolean;
	encoding: string;
	maxRows: number;
	skipLines: number;
	skipRows: number;
}

export interface QuoteColumnMap {
	[s: string]: boolean;
}
export type QuoteColumns = boolean | boolean[] | QuoteColumnMap;

export interface RowMap {
	[key: string]: any;
}
export type RowHashArray = [string, any][];
export type RowArray = string[];
export type Rows = RowArray | RowMap | RowHashArray;
export type RowTransformCallback = (error?: Error | null, row?: Rows) => void;
export interface RowTransformFunction {
	(row: Rows, callback: RowTransformCallback): void;
	(row: Rows): Rows;
}

// https://c2fo.github.io/fast-csv/docs/formatting/options/
export interface FastCsvFormatterOptionsArgs {
	objectMode: boolean;
	delimiter: string;
	rowDelimiter: string;
	quote: string | boolean;
	escape: string;
	quoteColumns: QuoteColumns;
	quoteHeaders: QuoteColumns;
	headers: null | boolean | string[];
	includeEndRowDelimiter: boolean;
	writeBOM: boolean;
	transform: RowTransformFunction;
	alwaysWriteHeaders: boolean;
}

export interface CsvReadOptions {
	dateFormats: string[];
	map(value: any, index: number): any;
	sheetName: string;
	parserOptions: Partial<FastCsvParserOptionsArgs>;
}

/** What is in a cell with `values: 'plain'` */
export type PlainValue = number | string | boolean | Date | null | {error: string};

export interface ReadRowsOptions {
	/**
	 * the memory that the file may take, in MB, more than what an empty process needs (40 to 70).
	 * The default is 1/4 of the memory of the server or container, from 64 to 512
	 */
	memoryMB?: number;
	/**
	 * the time to wait for the rows, in milliseconds. What you do between two blocks does not count.
	 * The default is 30000
	 */
	timeoutMs?: number;
	/** how many files are read at the same time. Others wait, for `timeoutMs` at most. The default is 2 */
	maxProcesses?: number;
	/** about how much memory all the rows may need here if you keep them, in MB. The default is `memoryMB` */
	maxResultMB?: number;
	/** stops the read. The error is the reason of the signal */
	signal?: AbortSignal;

	/**
	 * only the sheets with these names, or in these places of `listSheets`. The first place is 1. The
	 * cells of the others are not read, and `maxSheets` does not count them. A sheet that is no
	 * worksheet has no rows, and is an error here
	 */
	sheets?: (string | number)[];
	/** more sheets than these are an error */
	maxSheets?: number;
	/** more rows with a value than these in a sheet are an error */
	maxRows?: number;
	/** a value after this column is an error */
	maxCols?: number;
	/** more cells with a value than these in the file are an error */
	maxCells?: number;

	/** the same as in `XlsxReadOptions`: what is left of a damaged Excel file, with a warning */
	allowIncomplete?: boolean;
	/** the same as in `XlsxReadOptions`: the password of an encrypted .xlsx */
	password?: string;
	/** `plain`: the result of a formula, the text of a link, and null for an empty cell */
	values?: 'plain';
	/** `false`: only the first one of merged cells has the value, and a row with nothing else is not there. The default is `true` */
	repeatMerged?: boolean;
	/** `cells`: only the warnings about what is in the cells and the names of the sheets. The default is all */
	warnings?: 'cells';
	/** without it, a path that ends with .csv is a CSV, and all else is an Excel file */
	format?: 'excel' | 'csv';
	/**
	 * for a CSV. No functions: they cannot go to another process. Without a `delimiter`, the first line
	 * says if it is a semicolon or a tab. `encoding` may be utf8, utf16le, utf16be, latin1 or windows-1252
	 */
	csv?: {
		dateFormats?: string[];
		sheetName?: string;
		parserOptions?: Partial<FastCsvParserOptionsArgs>;
	};
}

/** A sheet, without its cells */
export interface SheetInfo {
	id: number;
	name: string;
	state: WorksheetState;
	/** only a `worksheet` has rows. `readRows` gives no other */
	type: 'worksheet' | 'chartsheet' | 'dialogsheet' | 'macrosheet';
}

/** Some rows of a sheet */
export interface RowBlock<Value = CellValue> {
	sheet: SheetInfo;
	/** `values[1]` is the cell in column A, as in `Row.values` */
	rows: {number: number; values: Value[]}[];
	/** how many formulas of these rows have no result in the file. With `plain` their value is null */
	formulasWithoutResult: number;
	/**
	 * what the file has and the read does not, as in `Workbook.warnings`. The same list in each block.
	 * The feature `encoding` is for a CSV whose letters are wrong, `delimiter` for one that may have other
	 * columns, and `memory` for a system that refused the second limit of the memory
	 */
	warnings: WorkbookWarning[];
	/** how a CSV was read. Not there for an Excel file */
	csv?: {delimiter: string; encoding: 'utf8' | 'utf16le' | 'utf16be' | 'latin1' | 'windows-1252'};
}

/**
 * Reads the rows of an .xlsx, .xlsm, .xlsb, .xls, .ods or .csv in another process, with a limit for its memory and
 * its time. For files that come from people you do not know. Only on a server.
 */
// It needs `es2018` in the `lib` of the project. Without it the rest works
// @ts-ignore
export function readRows(source: string | ArrayBuffer | Uint8Array, options: ReadRowsOptions & {values: 'plain'}): AsyncGenerator<RowBlock<PlainValue>, void, undefined>;
// @ts-ignore
export function readRows(source: string | ArrayBuffer | Uint8Array, options?: ReadRowsOptions): AsyncGenerator<RowBlock, void, undefined>;

/**
 * The sheets of a file, in their order, and whether it has macros. It reads no cells. The process and
 * the errors are those of `readRows`
 */
export function listSheets(
	source: string | ArrayBuffer | Uint8Array,
	options?: Pick<ReadRowsOptions, 'memoryMB' | 'timeoutMs' | 'maxProcesses' | 'maxSheets' | 'signal' | 'format' | 'csv' | 'allowIncomplete' | 'password'>
): Promise<{
	sheets: SheetInfo[];
	hasMacros: boolean;
	/** only those about the process. `readRows` has those about the file */
	warnings: WorkbookWarning[];
}>;

/** The error of `readRows` and `listSheets`. A file that is not there has the code of the system, like ENOENT */
export class IsolatedReadError extends Error {
	code:
		| 'OXCEL_MEMORY' | 'OXCEL_TIMEOUT' | 'OXCEL_LIMIT' | 'OXCEL_INVALID_FILE' | 'OXCEL_PASSWORD'
		| 'OXCEL_NO_SHEET' | 'OXCEL_CRASHED' | 'OXCEL_BUSY' | 'OXCEL_NOT_STARTED' | string;
	/** the name of the part of the file that is damaged, if there is no data without it */
	part?: string;
}

export interface CsvWriteOptions {
	dateFormat: string;
	dateUTC: boolean;
	sheetName: string;
	sheetId: number;
	encoding: string;
	map(value: any, index: number): any;
	includeEmptyRows: boolean;
	formatterOptions: Partial<FastCsvFormatterOptionsArgs>;
}

export interface Csv {
	/**
	 * read from a file
	 */
	readFile(path: string, options?: Partial<CsvReadOptions>): Promise<Worksheet>;

	/**
	 * read from a stream
	 */
	read(stream: NodeStream, options?: Partial<CsvReadOptions>): Promise<Worksheet>;

	/**
	 * Create input stream for reading
	 */
	createInputStream(options?: Partial<CsvReadOptions>): NodeEventEmitter;

	/**
	 * write to a buffer
	 */
	writeBuffer(options?: Partial<CsvWriteOptions>): Promise<WrittenBuffer>;

	/**
	 * write to a file
	 */
	writeFile(path: string, options?: Partial<CsvWriteOptions>): Promise<void>;

	/**
	 * write to a stream
	 */
	write(stream: NodeStream, options?: Partial<CsvWriteOptions>): Promise<void>;
}

export interface Media {
	type: string;	// image,background
	name: string;
	extension: string;
	buffer: Buffer;
}

export interface Address {
	sheetName?: string;
	address: string;
	/**
	 * The number of the column. The first is 1. ExcelJS says `string` here, which it never was. It is
	 * `any` so that code like `parseInt(cell.col)` compiles, and `cell.col + 1` too. The same
	 * numbers with their own type are in `cell.fullAddress`
	 */
	col: any;
	/**
	 * The number of the row. The first is 1. It is `any` as `col` is
	 */
	row: any;
	$col$row: string;
}

export interface Location {
	top: number;
	left: number;
	bottom: number;
	right: number;
}

export interface CellMatrix {
	addCell(addressStr: string): void;
	getCell(addressStr: string): Cell;
	findCell(addressStr: string): Cell | undefined;
	findCellAt(sheetName: string, rowNumber: number, colNumber: number): Cell | undefined;
	addCellEx(address: string | Location): void;
	getCellEx(address: string | Location): Cell;
	findCellEx(address: string | Location, create: boolean): Cell | undefined;
	getCellAt(sheetName: string, rowNumber: number, colNumber: number): Cell;
	removeCellEx(address: string | Location): void;
	forEach(callback: (cell: Cell) => void): void;
	map<T>(callback: (cell: Cell) => T): T[];
	findSheet(address: string | Location, create: boolean): Cell[] | undefined;
	findSheetRow(sheet: Cell[][], address: string | Location, create: boolean): Row | undefined;
	findRowCell(row: any[], address: Address, create: boolean): Cell | undefined;
}

export interface DefinedNamesRanges {
	name: string;
	ranges: string[];
	/**
	 * What the name means if it is not a list of ranges, like `0.21` or `OFFSET(...)`. `ranges` is empty then
	 */
	formula?: string;
	/**
	 * The place in the workbook of the only sheet that knows the name
	 */
	localSheetId?: number;
	attributes?: { [name: string]: string };
}

export type DefinedNamesModel = DefinedNamesRanges[];

export interface DefinedNames {
	getMatrix(name: string): CellMatrix;
	// add a name to a cell. locStr in the form SheetName!$col$row or SheetName!$c1$r1:$c2:$r2
	add(locStr: string, name?: string): void;
	addEx(location: string | Location, name: string): Cell;

	remove(locStr: string | Location, name: string): void;
	removeEx(location: string | Location, name: string): void;
	removeAllNames(location: string | Location): void;

	forEach(callback: (name: string, cell: Cell) => void): void;

	// get all the names of a cell
	getNames(addressStr: string): string[];
	getNamesEx(address: string): string[];

	getRanges(name: string, matrix?: CellMatrix): DefinedNamesRanges;

	model: DefinedNamesModel;
}

export interface WorkbookModel {
	creator: string;
	lastModifiedBy: string;
	lastPrinted: Date;
	created: Date;
	modified: Date;
	properties: WorkbookProperties;
	worksheets: Worksheet[];
	sheets: WorksheetModel[];
	definedNames: DefinedNamesModel;
	views: WorkbookView[];
	company: string;
	manager: string;
	title: string;
	subject: string;
	keywords: string;
	category: string;
	description: string;
	language: string;
	revision: Date;
	contentStatus: string;
	themes: string[];
	media: Media[];
}

/**
 * Something that a file has and that is not in the workbook, or not in the file that was written
 */
export interface WorkbookWarning {
	/**
	 * What it is, like `charts`, `comments`, `signatures` or `macros`. It is `parts` for a part of the
	 * file that is missing or damaged, or whose checksum is wrong, and `incomplete` for what `allowIncomplete` leaves out
	 */
	feature: string;
	/**
	 * The name of the worksheet, if it is in one
	 */
	worksheet?: string;
	/**
	 * How many of them the file has. For `incomplete` it is at least how many things are not there: each cell
	 * without its value or its number format, and the end of the sheet
	 */
	count: number;
	/**
	 * Only for `incomplete`: the part of the file
	 */
	part?: string;
	/**
	 * Only for `incomplete`: the last cell of the sheet that could be read. Not there if there is none
	 */
	lastCell?: string;
	/**
	 * Only for `incomplete` and for `formulas` of an .xls. For `incomplete`, the cells that are not whole, such as
	 * `B7`. The value is `null` if it is not there. A number is there without its number format, so it may be a date.
	 * No more than the first 1,000 of a sheet, and 100,000 of a file. For `formulas`, the first cells with a formula
	 * about a sheet that is not in the file, which have their last value there. No more than 100 of a sheet
	 */
	cells?: string[];
	/**
	 * Only for `formulas` of an .xls: the formulas of `cells`, in the same order
	 */
	formulas?: string[];
	/**
	 * The same in a sentence
	 */
	message: string;
}

export class Workbook {
    category: string;
    company: string;
	creator: string;
    description: string;
    keywords: string;
	lastModifiedBy: string;
	created: Date;
    manager: string;
	modified: Date;
	lastPrinted: Date;
	properties: WorkbookProperties;
	subject: string;
    title: string;

	/**
	 * Workbook calculation Properties
	 */
	calcProperties: CalculationProperties;

	/**
	 * Move the addresses in the formulas of all sheets when rows or columns are inserted, removed
	 * or duplicated, as Excel does. Default: false. It is not written in the file.
	 *
	 * A new name of a sheet goes to the formulas at once too. Without this only the file has it there.
	 *
	 * With this `row.splice` takes the data validations of its cells too
	 *
	 * oxcel does not calculate: a formula that has other cells now loses its `result`, and the file says
	 * `fullCalcOnLoad` if `calcProperties` does not
	 */
	moveFormulas: boolean;

	/**
	 * true: each cell, row and column of a file has a style of its own, so that `cell.font.bold = true`
	 * changes only that one. Set it before you read the file. Default: false, because the cells of a file
	 * share their styles as in ExcelJS, and the copies take time and memory.
	 * `cell.font = {...cell.font, bold: true}` does not need it
	 */
	ownStyles: boolean;

	/**
	 * the font of the cells without one. After a file is read, the one of that file.
	 * Without it, a new file has Calibri 11
	 */
	defaultFont?: Partial<Font>;

	/**
	 * xlsx file format operations
	 */
	readonly xlsx: Xlsx;

	/**
	 * csv file format operations
	 */
	readonly csv: Csv;

	readonly nextId: number;

	readonly definedNames: DefinedNames;

	model: WorkbookModel;

	/**
	 * What the last file that was read had and is not in this workbook, and what is not in the
	 * file that was written, like the macros in an .xlsx
	 */
	warnings: WorkbookWarning[];

	/**
	 * The Workbook views controls how many separate windows Excel will open when viewing the workbook.
	 */
	views: WorkbookView[];

	/**
	 * return a clone of worksheets in order
	 */
	worksheets: Worksheet[];

	/**
	 * Add a new worksheet and return a reference to it
	 */
	addWorksheet(name?: string, options?: Partial<AddWorksheetOptions>): Worksheet;

	/**
	 * Add a sheet that is only a chart, after the sheets that there are now. Its cells need the name of
	 * their sheet: `Data!A1:C13`. In a `WorkbookWriter` this is an error
	 */
	addChartsheet(
		name: string,
		chart: ChartOptions,
		options?: { state?: WorksheetState; properties?: { tabColor?: ChartColor } }
	): Chartsheet;

	/** Those of `addChartsheet`. The ones that came with a file are kept, and are not in this list */
	readonly chartsheets: Chartsheet[];

	removeChartsheet(chartsheet: Chartsheet): void;

	removeWorksheetEx(worksheet: Worksheet): void;
	/**
	 * remove a sheet by name or id
	 */
	removeWorksheet(idOrName: number | string): void;

	/**
	 * fetch sheet by name or id. The id is that of `Worksheet.id`, and not the position of the
	 * sheet: for the first sheet, use `workbook.worksheets[0]`
	 */
	getWorksheet(idOrName?: number | string): Worksheet | undefined;

	/**
	 * Iterate over all sheets.
	 *
	 * Note: `workbook.worksheets.forEach` will still work but this is better.
	 */
	eachSheet(callback: (worksheet: Worksheet, id: number) => void): void;

	clearThemes(): void;

	/**
	 * Add Image to Workbook and return the id
	 */
	addImage(img: Omit<Image, 'buffer'> & { buffer?: BinaryData }): number;

	getImage(id: number): Image;
}

export interface TableStyleProperties {
	/**
	 * The colour theme of the table. `addTable` takes null too, for none
	 * @default 'TableStyleMedium2'
	 */
	theme?: 'TableStyleDark1' | 'TableStyleDark10' | 'TableStyleDark11' | 'TableStyleDark2' | 'TableStyleDark3' | 'TableStyleDark4' | 'TableStyleDark5' | 'TableStyleDark6' | 'TableStyleDark7' | 'TableStyleDark8' | 'TableStyleDark9' | 'TableStyleLight1' | 'TableStyleLight10' | 'TableStyleLight11' | 'TableStyleLight12' | 'TableStyleLight13' | 'TableStyleLight14' | 'TableStyleLight15' | 'TableStyleLight16' | 'TableStyleLight17' | 'TableStyleLight18' | 'TableStyleLight19' | 'TableStyleLight2' | 'TableStyleLight20' | 'TableStyleLight21' | 'TableStyleLight3' | 'TableStyleLight4' | 'TableStyleLight5' | 'TableStyleLight6' | 'TableStyleLight7' | 'TableStyleLight8' | 'TableStyleLight9' | 'TableStyleMedium1' | 'TableStyleMedium10' | 'TableStyleMedium11' | 'TableStyleMedium12' | 'TableStyleMedium13' | 'TableStyleMedium14' | 'TableStyleMedium15' | 'TableStyleMedium16' | 'TableStyleMedium17' | 'TableStyleMedium18' | 'TableStyleMedium19' | 'TableStyleMedium2' | 'TableStyleMedium20' | 'TableStyleMedium21' | 'TableStyleMedium22' | 'TableStyleMedium23' | 'TableStyleMedium24' | 'TableStyleMedium25' | 'TableStyleMedium26' | 'TableStyleMedium27' | 'TableStyleMedium28' | 'TableStyleMedium3' | 'TableStyleMedium4' | 'TableStyleMedium5' | 'TableStyleMedium6' | 'TableStyleMedium7' | 'TableStyleMedium8' | 'TableStyleMedium9';
	/**
	  * Highlight the first column (bold)
	  * @default false
	  */
	showFirstColumn?: boolean;
	/**
	  * Highlight the last column (bold)
	  * @default false
	  */
	showLastColumn?: boolean;
	/**
	  * Alternate rows shown with background colour
	  * @default false
	  */
	showRowStripes?: boolean;
	/**
	  * Alternate rows shown with background colour
	  * @default false
	  */
	showColumnStripes?: boolean;
}

export interface TableColumnProperties {
	/**
	  * The name of the column, also used in the header
	  */
	name: string;
	/**
	  * Switches the filter control in the header
	  * @default false
	  */
	filterButton?: boolean;
	/**
	  * Label to describe the totals row (first column)
	  * @default 'Total'
	  */
	totalsRowLabel?: string;
	/**
	  * Name of the totals function
	  * @default 'none'
	  */
	totalsRowFunction?: 'none' | 'average' | 'countNums' | 'count' | 'max' | 'min' | 'stdDev' | 'var' | 'sum' | 'custom';
	/**
	  * Optional formula for custom functions
	  */
	totalsRowFormula?: string;

	/**
	 * Formula that Excel puts in the new rows of the column. A table of a file does the same for a
	 * value that is `undefined`
	 */
	calculatedColumnFormula?: string;

	/**
	 * Width of the column in the sheet, as in `Column.width`
	 */
	width?: number;

	/**
	 * Styles applied to the column
	 */
	style?: Partial<Style>;
}


export interface TableProperties {
	/**
	 * The name of the table
	 */
	name: string;
	/**
	 * The display name of the table
	 */
	displayName?: string;
	/**
	 * Top left cell of the table
	 */
	ref: string;
	/**
	 * Show headers at top of table
	 * @default true
	 */
	headerRow?: boolean;
	/**
	 * Show totals at bottom of table
	 * @default false
	 */
	totalsRow?: boolean;
	/**
	 * Extra style properties
	 * @default {}
	 */
	style?: TableStyleProperties;
	/**
	 * Column definitions
	 */
	columns: TableColumnProperties[]
	/**
	 * Rows of data
	 */
	rows: any[][]
}

export type TableColumn = Required<TableColumnProperties>

export interface Table extends Required<TableProperties> {
	/**
	 * Commit changes
	 */
	commit: () => void
	/**
	 * Remove a rows of data
	 */
	removeRows: (rowIndex: number, count?: number) => void
	/**
	 * Add a row of data, either insert at rowNumber or append
	 */
	addRow: (values: any[], rowNumber?: number) => void
	/**
	 * Get column
	 */
	getColumn: (colIndex: number) => TableColumn
	/**
	 * Add a new column, including column defn and values
	 * inserts at colNumber or adds to the right
	 */
	addColumn: (column: TableColumnProperties, values: any[], colIndex?: number) => void
	/**
	 * Remove a column with data
	 */
	removeColumns: (colIndex: number, count?: number) => void
}

export namespace config {
	function setValue(key: 'promise', promise: any): void;
}

export namespace stream {
	namespace xlsx {
		interface WorkbookWriterOptions {
			/**
			 * Specifies a writable stream to write the XLSX workbook to.
			 */
			stream: NodeStream;

			/**
			 * 	If stream not specified, this field specifies the path to a file to write the XLSX workbook to.
			 */
			filename: string;

			/**
			 * 	Specifies whether to use shared strings in the workbook. Default is false for the
			 * 	streaming writer, and true for workbook.xlsx
			 */
			useSharedStrings: boolean;

			/**
			 * Whether the characters that XML has no place for are written with their numbers, as Excel does it:
			 * `\r`, `\u0001`... If not, they are left out, and `\r\n` is `\n` for who reads the file, as in
			 * ExcelJS. It needs `useSharedStrings`. The default is `false`, and for the `workbook.xlsx` of a
			 * file that has such texts it is `true`
			 */
			controlCharacters?: boolean;

			/**
			 * Specifies whether to add style information to the workbook.
			 * Styles can add some performance overhead. Default is false
			 */
			useStyles: boolean;

			/**
			 * the font of the cells without one. Default is Calibri 11
			 */
			defaultFont?: Partial<Font>;

			/**
			 * Whether the first day of the workbook is in 1904, as with `workbook.properties.date1904`. Only for
			 * the streaming writer, and only here: the rows that are written cannot change. The default is `false`
			 */
			date1904?: boolean;
		}

		interface ArchiverZipOptions {
			comment: string;
			forceLocalTime: boolean;
			forceZip64: boolean;
			store: boolean;
			zlib: Partial<ZlibOptions>;
		}

		interface ZlibOptions {
			/**
			 * @default constants.Z_NO_FLUSH
			 */
			flush: number;
			/**
			 * @default constants.Z_FINISH
			 */
			finishFlush: number;
			/**
			 * @default 16*1024
			 */
			chunkSize: number;
			windowBits: number;
			level: number; // compression only
			memLevel: number; // compression only
			strategy: number; // compression only
			dictionary: Buffer | ArrayBufferView | ArrayBuffer; // deflate/inflate only, empty dictionary by default
		}

		interface WorkbookStreamWriterOptions extends WorkbookWriterOptions {

			/**
			 * Specifies whether to add style information to the workbook.
			 * Styles can add some performance overhead. Default is false
			 */
			zip: Partial<ArchiverZipOptions>;
		}

		/**
		 * What a `Worksheet` has, and the sheet of a `WorkbookWriter` does not
		 */
		type NotInWorksheetWriter =
			| 'hasMerges'
			| 'actualRowCount'
			| 'columnCount'
			| 'lastColumn'
			| 'actualColumnCount'
			| 'spliceColumns'
			| 'rowCount'
			| 'findRows'
			| 'spliceRows'
			| 'insertRow'
			| 'insertRows'
			| 'duplicateRow'
			| 'getRows'
			| 'getSheetValues'
			| 'mergeCellsWithoutStyle'
			| 'unMergeCells'
			| 'fillFormula'
			| 'addImage'
			| 'getImages'
			| 'model'
			| 'addTable'
			| 'getTable'
			| 'removeTable'
			| 'getTables';

		/**
		 * The sheet of a `WorkbookWriter`, with only what it has. With this type, the compiler stops at
		 * what does not work in a stream:
		 *
		 * `const sheet: stream.xlsx.WorksheetWriter = writer.addWorksheet('Data');`
		 */
		interface WorksheetWriter extends Omit<Worksheet, NotInWorksheetWriter> {
			/**
			 * True after `commit()`
			 */
			readonly committed?: boolean;
		}

		/**
		 * What `addWorksheet` of a `WorkbookWriter` gives. It goes where a `Worksheet` goes, as in
		 * ExcelJS, but an editor strikes out what does not work in a stream. `WorksheetWriter` is the
		 * type without that
		 */
		interface WorksheetOfWriter extends Worksheet {
			/**
			 * True after `commit()`
			 */
			readonly committed?: boolean;
			/** @deprecated It does not exist in a stream */
			readonly hasMerges: Worksheet['hasMerges'];
			/** @deprecated It does not exist in a stream */
			readonly actualRowCount: Worksheet['actualRowCount'];
			/** @deprecated It does not exist in a stream */
			readonly columnCount: Worksheet['columnCount'];
			/** @deprecated It does not exist in a stream */
			readonly lastColumn: Worksheet['lastColumn'];
			/** @deprecated It does not exist in a stream */
			readonly actualColumnCount: Worksheet['actualColumnCount'];
			/** @deprecated It does not exist in a stream */
			spliceColumns: Worksheet['spliceColumns'];
			/** @deprecated It does not exist in a stream */
			readonly rowCount: Worksheet['rowCount'];
			/** @deprecated It does not exist in a stream */
			findRows: Worksheet['findRows'];
			/** @deprecated It does not exist in a stream */
			spliceRows: Worksheet['spliceRows'];
			/** @deprecated It does not exist in a stream */
			insertRow: Worksheet['insertRow'];
			/** @deprecated It does not exist in a stream */
			insertRows: Worksheet['insertRows'];
			/** @deprecated It does not exist in a stream */
			duplicateRow: Worksheet['duplicateRow'];
			/** @deprecated It does not exist in a stream */
			getRows: Worksheet['getRows'];
			/** @deprecated It does not exist in a stream */
			getSheetValues: Worksheet['getSheetValues'];
			/** @deprecated It does not exist in a stream */
			mergeCellsWithoutStyle: Worksheet['mergeCellsWithoutStyle'];
			/** @deprecated It does not exist in a stream */
			unMergeCells: Worksheet['unMergeCells'];
			/** @deprecated It does not exist in a stream */
			fillFormula: Worksheet['fillFormula'];
			/** @deprecated It does not exist in a stream */
			addImage: Worksheet['addImage'];
			/** @deprecated It does not exist in a stream */
			getImages: Worksheet['getImages'];
			/** @deprecated It does not exist in a stream */
			model: Worksheet['model'];
			/** @deprecated It does not exist in a stream */
			addTable: Worksheet['addTable'];
			/** @deprecated It does not exist in a stream */
			getTable: Worksheet['getTable'];
			/** @deprecated It does not exist in a stream */
			removeTable: Worksheet['removeTable'];
			/** @deprecated It does not exist in a stream */
			getTables: Worksheet['getTables'];
		}

		class WorkbookWriter extends Workbook {
			constructor(options: Partial<WorkbookStreamWriterOptions>);
			addWorksheet(name?: string, options?: Partial<AddWorksheetOptions>): WorksheetOfWriter;
			getWorksheet(idOrName?: number | string): WorksheetOfWriter | undefined;
			/** @deprecated A stream does not write it */
			company: string;
			/** @deprecated A stream does not write it */
			manager: string;
			/** @deprecated It does not exist in a stream */
			properties: WorkbookProperties;
			/** @deprecated It does nothing in a stream */
			moveFormulas: boolean;
			/** @deprecated It does not exist in a stream, which writes to its `stream` or `filename` */
			readonly xlsx: Xlsx;
			/** @deprecated It does not exist in a stream */
			readonly csv: Csv;
			/** @deprecated It does not exist in a stream */
			model: WorkbookModel;
			/** @deprecated It does not exist in a stream. `getWorksheet` does */
			worksheets: Worksheet[];
			/** @deprecated It does not exist in a stream */
			readonly chartsheets: Chartsheet[];
			/** @deprecated In a stream this is an error */
			addChartsheet(
				name: string,
				chart: ChartOptions,
				options?: { state?: WorksheetState; properties?: { tabColor?: ChartColor } }
			): Chartsheet;
			/** @deprecated It does not exist in a stream */
			removeChartsheet(chartsheet: Chartsheet): void;
			/** @deprecated It does not exist in a stream */
			removeWorksheetEx(worksheet: Worksheet): void;
			/** @deprecated It does not exist in a stream */
			removeWorksheet(idOrName: number | string): void;
			/** @deprecated It does not exist in a stream */
			eachSheet(callback: (worksheet: Worksheet, id: number) => void): void;
			/** @deprecated It does not exist in a stream */
			clearThemes(): void;
			/**
			 * Where the file goes: the `stream` of the options, that of `filename`, or one in memory
			 */
			readonly stream: NodeStream;
			// commit all worksheets, then add suplimentary files
			commit(): Promise<void>;
			/**
			 * Waits until the destination took enough of the rows that are in memory, or fails if the
			 * destination did. To call when `commit()` of a row gives false
			 */
			waitForDrain(): Promise<void>;
			addStyles(): Promise<void>;
			addThemes(): Promise<void>;
			addOfficeRels(): Promise<void>;
			addContentTypes(): Promise<void>;
			addApp(): Promise<void>;
			addCore(): Promise<void>;
			addSharedStrings(): Promise<void>;
			addWorkbookRels(): Promise<void>;
			addWorkbook(): Promise<void>;
		}


		interface WorkbookStreamReaderOptions {
			/**
			 * @default 'emit'
			 */
			worksheets?: 'emit' | 'ignore';
			/**
			 * @default 'cache'
			 */
			sharedStrings?: 'cache' | 'emit' | 'ignore';
			/**
			 * @default 'ignore'
			 */
			hyperlinks?: 'cache' | 'emit' | 'ignore';
			/**
			 * @default 'ignore'
			 */
			styles?: 'cache' | 'ignore';
			/**
			 * With `styles: 'cache'`: each cell and row has a style of its own. See `Workbook.ownStyles`
			 * @default false
			 */
			ownStyles?: boolean;
			/**
			 * @default 'ignore'
			 */
			entries?: 'emit' | 'ignore';
			/**
			 * A text with more than one font that is in the cell itself, and not in the shared strings, is a
			 * plain text for a stream, as in ExcelJS. With `true` it is `{richText}`, as it is for
			 * `workbook.xlsx.load` and for the shared strings
			 * @default false
			 */
			inlineRichText?: boolean;
			/**
			 * A date of a file can have parts of a millisecond, as `=NOW()` gives, and a `Date` has no place for them.
			 * With `true` they come with the date, and `WorkbookWriter` and `workbook.xlsx` write the same number again
			 * for as long as nobody changes it. `workbook.xlsx.load` always does this. It takes some time for each date,
			 * so a stream does it only if you ask
			 * @default false
			 */
			exactDates?: boolean;
		}

		class WorkbookReader extends Workbook {
			constructor(input: string | NodeStream, options: Partial<WorkbookStreamReaderOptions>);
			read(): Promise<void>;
			/**
			 * The parts of the file that are missing or damaged (only these have the feature `parts`), and what the file has and
			 * a stream does not give: `charts`, `images`, `pivotTables`, `macros`, `controls`, `formulas`... All of
			 * them are there after the last row. It does not look at the checksums
			 */
			readonly warnings: WorkbookWarning[];
			// These need `es2018` in the `lib` of the project. Without it the rest works
			// @ts-ignore
			[Symbol.asyncIterator](): AsyncGenerator<WorksheetReader>;
			// @ts-ignore
			parse(): AsyncIterator<any>;
		}

		interface WorksheetReaderOptions {
			workbook: Workbook;
			id: number;
			entry: NodeStream;
			options: WorkbookStreamReaderOptions;
		}

		class WorksheetReader {
			constructor(options: WorksheetReaderOptions);
			/**
			 * The name of the worksheet
			 */
			readonly name: string;
			read(): Promise<void>;
			// @ts-ignore
			[Symbol.asyncIterator](): AsyncGenerator<Row>;
			// @ts-ignore
			parse(): AsyncIterator<Array<any>>;
			dimensions(): number;
			columns(): number;
			getColumn(c: number): Column;
		}
	}
}
