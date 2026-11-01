import type { CellValue, Font, Style, Worksheet } from './model.js';
export type DataValidation = {
    type: 'list' | 'whole' | 'decimal' | 'date' | 'textLength' | 'custom' | 'any';
    operator?: 'between' | 'notBetween' | 'equal' | 'notEqual' | 'lessThan' | 'lessThanOrEqual' | 'greaterThan' | 'greaterThanOrEqual';
    formulae?: Array<string | number | Date>;
    allowBlank?: boolean;
    showInputMessage?: boolean;
    showErrorMessage?: boolean;
    errorStyle?: 'stop' | 'warning' | 'information' | string;
    errorTitle?: string;
    error?: string;
    promptTitle?: string;
    prompt?: string;
};
export type CellNote = {
    texts: Array<{
        text: string;
        font?: Font;
    }>;
    margins?: {
        insetmode?: string;
        inset?: number[];
    };
    protection?: {
        locked?: string | boolean;
        lockText?: string | boolean;
    };
    editAs?: string;
};
export type Protection = {
    locked?: boolean;
    hidden?: boolean;
};
export type SheetProtection = {
    sheet?: boolean;
    algorithmName?: string;
    hashValue?: string;
    saltValue?: string;
    spinCount?: number;
    password?: string;
    selectLockedCells?: boolean;
    selectUnlockedCells?: boolean;
    formatCells?: boolean;
    formatColumns?: boolean;
    formatRows?: boolean;
    insertColumns?: boolean;
    insertRows?: boolean;
    insertHyperlinks?: boolean;
    deleteColumns?: boolean;
    deleteRows?: boolean;
    sort?: boolean;
    autoFilter?: boolean;
    pivotTables?: boolean;
    objects?: boolean;
    scenarios?: boolean;
};
export type HeaderFooter = {
    differentFirst?: boolean;
    differentOddEven?: boolean;
    oddHeader?: string;
    oddFooter?: string;
    evenHeader?: string;
    evenFooter?: string;
    firstHeader?: string;
    firstFooter?: string;
    alignWithMargins?: boolean;
    scaleWithDoc?: boolean;
};
export type WorksheetView = {
    state?: 'normal' | 'frozen' | 'split';
    xSplit?: number;
    ySplit?: number;
    topLeftCell?: string;
    activeCell?: string;
    activePane?: string;
    showGridLines?: boolean;
    showRowColHeaders?: boolean;
    showRuler?: boolean;
    rightToLeft?: boolean;
    zoomScale?: number;
    zoomScaleNormal?: number;
    style?: 'pageBreakPreview' | 'pageLayout';
    tabSelected?: boolean;
    workbookViewId?: number;
};
export type WorkbookView = {
    x?: number;
    y?: number;
    width?: number;
    height?: number;
    firstSheet?: number;
    activeTab?: number;
    visibility?: 'visible' | 'hidden' | 'veryHidden';
    minimized?: boolean;
    showHorizontalScroll?: boolean;
    showVerticalScroll?: boolean;
    showSheetTabs?: boolean;
};
export type WorksheetProperties = {
    tabColor?: import('./model.js').Color;
    outlineLevelCol?: number;
    outlineLevelRow?: number;
    defaultRowHeight?: number;
    defaultColWidth?: number;
    dyDescent?: number;
    outlineProperties?: {
        summaryBelow?: boolean;
        summaryRight?: boolean;
    };
};
export type ConditionalFormattingRule = {
    type: 'expression' | 'cellIs' | 'top10' | 'aboveAverage' | 'colorScale' | 'iconSet' | 'dataBar' | 'containsText' | 'timePeriod';
    priority?: number;
    stopIfTrue?: boolean;
    operator?: string;
    formulae?: Array<string | number>;
    style?: Style;
    rank?: number;
    percent?: boolean;
    bottom?: boolean;
    aboveAverage?: boolean;
    equalAverage?: boolean;
    stdDev?: number;
    cfvo?: Array<{
        type: string;
        value?: string | number;
        gte?: boolean;
    }>;
    color?: import('./model.js').Color[];
    iconSet?: string;
    reverse?: boolean;
    showValue?: boolean;
    text?: string;
    timePeriod?: string;
    direction?: string;
    borderColor?: import('./model.js').Color;
    negativeBorderColor?: import('./model.js').Color;
    negativeFillColor?: import('./model.js').Color;
    axisColor?: import('./model.js').Color;
    custom?: boolean;
    icons?: Array<{
        iconSet: string;
        iconId: number;
    }>;
    minLength?: number;
    maxLength?: number;
    gradient?: boolean;
    border?: boolean;
    negativeBarColorSameAsPositive?: boolean;
    negativeBarBorderColorSameAsPositive?: boolean;
    axisPosition?: string;
};
export type ConditionalFormatting = {
    ref: string;
    rules: ConditionalFormattingRule[];
};
export type Image = {
    extension: 'png' | 'jpeg' | 'gif';
    buffer?: Uint8Array | ArrayBuffer;
    base64?: string;
};
export type ImageAnchor = {
    col: number;
    row: number;
    nativeCol?: number;
    nativeRow?: number;
    nativeColOff?: number;
    nativeRowOff?: number;
};
export type ImageRange = string | {
    tl: ImageAnchor;
    br?: ImageAnchor;
    ext?: {
        width: number;
        height: number;
    };
    editAs?: 'oneCell' | 'absolute' | 'twoCell';
    hyperlinks?: {
        hyperlink: string;
        tooltip?: string;
    };
};
export type WorksheetImage = {
    imageId: number;
    range: ImageRange;
};
export type DefinedName = {
    name: string;
    ranges: string[];
    localSheetId?: number;
};
export type TableColumn = {
    name: string;
    filterButton?: boolean;
    totalsRowLabel?: string;
    totalsRowFunction?: 'none' | 'average' | 'countNums' | 'count' | 'max' | 'min' | 'stdDev' | 'var' | 'sum' | 'custom';
    totalsRowFormula?: string;
    totalsRowResult?: CellValue;
    style?: Style;
};
export type TableModel = {
    name: string;
    displayName?: string;
    ref: string;
    headerRow?: boolean;
    totalsRow?: boolean;
    style?: {
        theme?: string | null;
        showFirstColumn?: boolean;
        showLastColumn?: boolean;
        showRowStripes?: boolean;
        showColumnStripes?: boolean;
    };
    columns: TableColumn[];
    rows: CellValue[][];
};
export type ColumnDefinition = {
    header?: string | string[];
    key?: string;
    width?: number;
    hidden?: boolean;
    outlineLevel?: number;
    style?: Style;
};
export type RowValues = unknown[] | Record<string, unknown>;
export declare class DefinedNames {
    model: DefinedName[];
    add(location: string, name: string): void;
    remove(location: string, name: string): void;
    getRanges(name: string): DefinedName;
    getNames(location: string): string[];
    addEx(address: {
        sheetName: string;
        address: string;
    }, name: string): void;
    getNamesEx(address: {
        sheetName: string;
        address: string;
    }): string[];
    removeEx(address: {
        sheetName: string;
        address: string;
    }, name: string): void;
    removeAllNames(address: {
        sheetName: string;
        address: string;
    }): void;
}
export declare class Table {
    readonly sheet: Worksheet;
    readonly model: TableModel;
    private previous?;
    constructor(sheet: Worksheet, model: TableModel, commit?: boolean);
    get name(): string;
    get ref(): string;
    set ref(value: string);
    get headerRow(): boolean;
    set headerRow(value: boolean);
    get totalsRow(): boolean;
    set totalsRow(value: boolean);
    get style(): TableModel["style"];
    set style(value: TableModel['style']);
    getColumn(index: number): TableColumn;
    addRow(values: CellValue[], index?: number): void;
    removeRows(index: number, count?: number): void;
    addColumn(column: TableColumn, values?: CellValue[], index?: number): void;
    removeColumns(index: number, count?: number): void;
    private checkIndex;
    private validate;
    commit(): void;
    private clearPrevious;
}
export declare function protectionHash(password: string, options: SheetProtection): Promise<SheetProtection>;
