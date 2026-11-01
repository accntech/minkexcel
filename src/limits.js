import { XlsxLimitError } from './model-address.js';
/** Shared validation for numeric workbook import bounds. Zero disables the allowed capacity, not the check. */
export function validateImportLimit(key, value) {
    const valid = key === 'compressionRatio'
        ? Number.isFinite(value) && value > 0
        : Number.isSafeInteger(value) && value >= 0;
    if (!valid)
        throw new XlsxLimitError(`Invalid import limit: ${key}.`);
}
