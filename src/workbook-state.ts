import { XlsxError } from './model-address.js';

export function validateSheetId(value: string | number | undefined): number {
	if (typeof value === 'string' && !/^\d+$/.test(value)) throw new XlsxError('Invalid worksheet id.');
	const id = Number(value);
	if (!Number.isInteger(id) || id < 1 || id > 0xffffffff) throw new XlsxError('Invalid worksheet id.');
	return id;
}
export function validateSheetState(value = 'visible'): 'visible' | 'hidden' | 'veryHidden' {
	if (value !== 'visible' && value !== 'hidden' && value !== 'veryHidden') throw new XlsxError('Invalid worksheet state.');
	return value;
}
