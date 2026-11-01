type Position = {
    row: number;
    column: number;
};
/** Parse once per master and shift only references, preserving strings and table selectors. */
export declare function sharedFormula(formula: string, from: Position): (to: Position) => string;
export {};
