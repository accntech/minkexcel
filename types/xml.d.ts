export declare const spreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
export declare const relationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export declare const declaration = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";
export declare function xml(value: string | number | boolean): string;
export declare function excelText(value: string): string;
export declare function decodeExcelText(value: string): string;
export declare function attributes(values: Record<string, string | number | boolean | undefined>): string;
export type XmlNode = {
    name: string;
    attributes: Record<string, string>;
    text: string;
    children: XmlNode[];
    source?: {
        start: number;
        end: number;
        openEnd: number;
        closeStart: number;
        qualified: string;
    };
};
export type XmlVisitor = (node: XmlNode, parent: XmlNode | undefined, depth: number) => boolean;
/** Focused XML 1.0 tokenizer. Never resolves DTDs or external entities. */
export declare function parseXml(input: string, onClose?: XmlVisitor, captureSource?: boolean): XmlNode;
export declare function children(node: XmlNode, name: string): XmlNode[];
export declare function child(node: XmlNode, name: string): XmlNode | undefined;
export declare function stringText(node: XmlNode): string;
