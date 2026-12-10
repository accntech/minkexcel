import { type Address } from './model-address.js';
export { cellAddress, parseAddress, XlsxError, XlsxLimitError } from './model-address.js';
import { DefinedNames, Table, type DataValidation, type CellNote, type Protection, type SheetProtection, type HeaderFooter, type WorksheetView, type WorkbookView, type WorksheetProperties, type ConditionalFormatting, type Image, type ImageRange, type WorksheetImage, type TableModel, type ColumnDefinition, type RowValues } from './model-features.js';
export * from './model-features.js';
export type FormulaResult = string | number | boolean | {
    error: string;
};
export type FormulaValue = {
    formula: string;
    result?: FormulaResult;
    shareType?: 'shared' | 'array';
    ref?: string;
};
export type CellValue = string | number | boolean | Date | null | FormulaValue | {
    sharedFormula: string;
    result?: FormulaResult;
} | {
    error: string;
} | {
    richText: Array<{
        text: string;
        font?: Font;
    }>;
} | {
    text: string;
    hyperlink: string;
    tooltip?: string;
};
export type Color = {
    argb?: string;
    theme?: number;
    indexed?: number;
    tint?: number;
    auto?: boolean;
};
export type Font = {
    name?: string;
    size?: number;
    bold?: boolean;
    italic?: boolean;
    color?: Color;
    underline?: boolean | 'single' | 'double' | 'singleAccounting' | 'doubleAccounting';
    strike?: boolean;
    outline?: boolean;
    shadow?: boolean;
    vertAlign?: 'superscript' | 'subscript';
    family?: number;
    charset?: number;
    scheme?: 'minor' | 'major' | 'none';
    condense?: boolean;
    extend?: boolean;
};
export type Alignment = {
    horizontal?: 'left' | 'center' | 'right' | 'fill' | 'justify' | 'centerContinuous' | 'distributed';
    vertical?: 'top' | 'middle' | 'bottom' | 'justify' | 'distributed';
    wrapText?: boolean;
    shrinkToFit?: boolean;
    indent?: number;
    readingOrder?: 'rtl' | 'ltr' | number;
    textRotation?: number | 'vertical';
    justifyLastLine?: boolean;
    relativeIndent?: number;
};
export type Fill = {
    type: 'pattern';
    pattern: string;
    fgColor?: Color;
    bgColor?: Color;
} | {
    type: 'gradient';
    gradient: 'angle' | 'path';
    degree?: number;
    center?: {
        left: number;
        top: number;
        right?: number;
        bottom?: number;
    };
    stops: Array<{
        position: number;
        color: Color;
    }>;
};
export type Border = {
    style?: 'thin' | 'dotted' | 'dashDot' | 'hair' | 'dashDotDot' | 'slantDashDot' | 'mediumDashed' | 'mediumDashDotDot' | 'mediumDashDot' | 'medium' | 'double' | 'thick' | 'dashed';
    color?: Color;
};
export type Borders = {
    top?: Border;
    left?: Border;
    bottom?: Border;
    right?: Border;
    diagonal?: Border & {
        up?: boolean;
        down?: boolean;
    };
};
export type Style = {
    font?: Font;
    alignment?: Alignment;
    fill?: Fill;
    numFmt?: string;
    border?: Borders;
    protection?: Protection;
};
export type PageSetup = {
    orientation?: 'portrait' | 'landscape';
    paperSize?: number;
    fitToPage?: boolean;
    fitToWidth?: number;
    fitToHeight?: number;
    horizontalCentered?: boolean;
    verticalCentered?: boolean;
    printTitlesRow?: string;
    printTitlesColumn?: string;
    printArea?: string;
    horizontalDpi?: number;
    verticalDpi?: number;
    pageOrder?: 'downThenOver' | 'overThenDown';
    blackAndWhite?: boolean;
    draft?: boolean;
    cellComments?: 'atEnd' | 'asDisplayed' | 'None';
    errors?: 'dash' | 'blank' | 'NA' | 'displayed';
    scale?: number;
    showRowColHeaders?: boolean;
    showGridLines?: boolean;
    firstPageNumber?: number;
    useFirstPageNumber?: boolean;
    copies?: number;
    margins?: {
        left: number;
        right: number;
        top: number;
        bottom: number;
        header: number;
        footer: number;
    };
};
export type WorksheetOptions = {
    views?: WorksheetView[];
    pageSetup?: PageSetup;
    headerFooter?: HeaderFooter;
    properties?: WorksheetProperties;
    state?: 'visible' | 'hidden' | 'veryHidden';
};
declare class Styled {
    style: Style;
    get fill(): Fill | undefined;
    set fill(value: Fill | undefined);
    get protection(): Protection;
    set protection(value: Protection);
    get border(): Borders;
    set border(value: Borders);
    get font(): Font;
    set font(value: Font);
    get alignment(): Alignment;
    set alignment(value: Alignment);
    get numFmt(): string;
    set numFmt(value: string);
}
export declare class Column extends Styled {
    number: number;
    readonly sheet?: Worksheet | undefined;
    width?: number;
    key?: string;
    header?: string | string[];
    hidden: boolean;
    outlineLevel: number;
    get collapsed(): boolean;
    constructor(number: number, sheet?: Worksheet | undefined);
    get letter(): string;
    eachCell(callback: (cell: Cell, row: number) => void): void;
    eachCell(options: {
        includeEmpty?: boolean;
    }, callback: (cell: Cell, row: number) => void): void;
}
export declare class Cell extends Styled {
    /** Indicates a BIFF8 formula when validation metadata was requested. */
    readonly legacyFormula?: boolean;
    /** Original numeric value of a date-formatted cell in validation mode. */
    readonly importDateSerial?: number;
    readonly row: Row;
    column: number;
    private content;
    master?: Cell;
    dataValidation?: DataValidation;
    note?: string | CellNote;
    get protection(): Protection;
    set protection(value: Protection);
    get hyperlink(): string | undefined;
    private get fullAddress();
    get names(): string[];
    set names(names: string[]);
    get name(): string | undefined;
    set name(name: string | undefined);
    addName(name: string): void;
    removeName(name: string): void;
    removeAllNames(): void;
    constructor(row: Row, column: number);
    get address(): string;
    get value(): CellValue;
    set value(value: CellValue);
    get text(): string;
    get resolvedStyle(): Style;
    get border(): Borders;
    set border(value: Borders);
    get font(): Font;
    set font(value: Font);
    get alignment(): Alignment;
    set alignment(value: Alignment);
    get numFmt(): string;
    set numFmt(value: string);
    get fill(): Fill | undefined;
    set fill(value: Fill | undefined);
}
export declare class Row extends Styled {
    readonly sheet: Worksheet;
    number: number;
    readonly cells: Map<number, Cell>;
    height?: number;
    hidden: boolean;
    outlineLevel: number;
    get collapsed(): boolean;
    addPageBreak(): void;
    constructor(sheet: Worksheet, number: number);
    get cellCount(): number;
    getCell(column: number | string): Cell;
    set values(values: RowValues);
    private replaceArrayValues;
    get values(): CellValue[];
    get actualCellCount(): number;
    eachCell(callback: (cell: Cell, column: number) => void): void;
    eachCell(options: {
        includeEmpty?: boolean;
    }, callback: (cell: Cell, column: number) => void): void;
}
export declare class Worksheet {
    readonly workbook?: Workbook | undefined;
    id: number;
    private sheetName;
    get name(): string;
    set name(name: string);
    private lastRow;
    readonly rows: Map<number, Row>;
    readonly columnDefinitions: Map<number, Column>;
    readonly merges: string[];
    views?: WorksheetOptions['views'];
    pageSetup: PageSetup;
    headerFooter: HeaderFooter;
    properties: WorksheetProperties;
    state: 'visible' | 'hidden' | 'veryHidden';
    readonly tables: Map<string, Table>;
    conditionalFormattings: ConditionalFormatting[];
    images: WorksheetImage[];
    backgroundImageId?: number;
    sheetProtection?: SheetProtection;
    rowBreaks: Array<{
        id: number;
        min?: number;
        max?: number;
        man?: boolean;
    }>;
    colBreaks: Array<{
        id: number;
        min?: number;
        max?: number;
        man?: boolean;
    }>;
    autoFilter?: {
        from: string | Address;
        to: string | Address;
    };
    constructor(name: string, options?: WorksheetOptions, workbook?: Workbook | undefined, id?: number);
    get rowCount(): number;
    get actualRowCount(): number;
    get columnCount(): number;
    getRow(number: number): Row;
    addRow(values: RowValues): Row;
    getCell(address: string): Cell;
    getCell(row: number, column: number): Cell;
    getColumn(number: number | string): Column;
    get columns(): Column[];
    set columns(columns: ColumnDefinition[]);
    eachRow(callback: (row: Row, number: number) => void): void;
    eachRow(options: {
        includeEmpty?: boolean;
    }, callback: (row: Row, number: number) => void): void;
    addRows(rows: RowValues[]): Row[];
    get actualColumnCount(): number;
    insertRow(position: number, values: RowValues): Row;
    insertRows(position: number, values: RowValues[]): Row[];
    spliceRows(start: number, count: number, ...inserts: RowValues[]): void;
    spliceColumns(start: number, count: number, ...inserts: unknown[][]): void;
    duplicateRow(number: number, count: number, insert?: boolean): void;
    unMergeCells(range: string): void;
    addConditionalFormatting(format: ConditionalFormatting): void;
    removeConditionalFormatting(index?: number): void;
    addTable(model: TableModel): Table;
    getTable(name: string): Table | undefined;
    getTables(): Table[];
    removeTable(name: string): void;
    addImage(imageId: number, range: ImageRange): void;
    getImages(): WorksheetImage[];
    addBackgroundImage(imageId: number): void;
    getBackgroundImageId(): number | undefined;
    private checkImage;
    protect(password: string, options?: SheetProtection): Promise<void>;
    unprotect(): void;
    fillFormula(range: string, formula: string, results?: FormulaResult[] | FormulaResult[][] | ((row: number, column: number) => FormulaResult), shareType?: 'shared' | 'array'): void;
    mergeCells(range: string): void;
    mergeCells(top: number, left: number, bottom: number, right: number): void;
}
export declare class Workbook {
    readonly worksheets: Worksheet[];
    private nextSheetId;
    readonly definedNames: DefinedNames;
    media: Image[];
    theme?: string;
    properties: {
        date1904?: boolean;
    };
    views: WorkbookView[];
    lastPrinted?: Date;
    title?: string;
    subject?: string;
    description?: string;
    keywords?: string;
    category?: string;
    company?: string;
    manager?: string;
    addImage(image: Image): number;
    getImage(id: number): Image | undefined;
    getWorksheetById(id: number): Worksheet | undefined;
    removeWorksheet(id: number): void;
    eachSheet(callback: (sheet: Worksheet, id: number) => void): void;
    creator: string;
    lastModifiedBy?: string;
    created: Date;
    modified: Date;
    calcProperties: {
        fullCalcOnLoad: boolean;
    };
    addWorksheet(name: string, options?: WorksheetOptions): Worksheet;
    getWorksheet(name: string | number): Worksheet | undefined;
}
