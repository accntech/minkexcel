import { readFileSync } from 'node:fs';

/** Remove literal/comment contents while preserving source positions and newlines. */
function mask(source: string): string {
	return source.replace(/\/\*[\s\S]*?\*\/|\/\/[^\n]*|'(?:\\[\s\S]|[^'\\])*'|"(?:\\[\s\S]|[^"\\])*"|`(?:\\[\s\S]|[^`\\])*`/g,
		text => text.replace(/[^\n]/g, ' '));
}

/** Class member discovery follows the project's source declaration formatting. */
function classes(source: string): Map<string, { base?: string; members: Set<string> }> {
	const clean = mask(source);
	const found = new Map<string, { base?: string; members: Set<string> }>();
	for (const match of clean.matchAll(/\bclass\s+(\w+)(?:\s+extends\s+(\w+))?\s*\{/g)) {
		const members = new Set(['constructor']);
		const start = match.index! + match[0].length;
		let depth = 1, end = start;
		for (; end < clean.length && depth; end++) {
			if (clean[end] === '{') depth++;
			else if (clean[end] === '}') depth--;
		}
		const body = clean.slice(start, end - 1);
		depth = 0;
		let parentheses = 0;
		for (const line of body.split('\n')) {
			if (depth === 0 && parentheses === 0) {
				const header = line.match(/^\s*((?:(?:public|private|protected|readonly|override|static|declare|abstract|async|get|set)\s+)*)(\w+)\s*(?:[?!(=:;]|$)/);
				if (header && !/\b(private|protected|static)\b/.test(header[1])) members.add(header[2]);
			}
			for (const character of line) {
				if (character === '{') depth++;
				else if (character === '}') depth--;
				else if (character === '(') parentheses++;
				else if (character === ')') parentheses--;
			}
		}
		const constructor = body.match(/\bconstructor\s*\(([^]*?)\)\s*\{/);
		if (constructor) for (const property of constructor[1].matchAll(/\b(public|readonly)\s+(?:readonly\s+)?(\w+)\s*[?:=]/g)) members.add(property[2]);
		found.set(match[1], { base: match[2], members });
	}
	return found;
}

/** Runtime exports, constructors and declared members; types and native Error members have no separate workload. */
export function publicApiInventory(): string[] {
	const read = (name: string) => readFileSync(new URL(`../src/${name}.ts`, import.meta.url), 'utf8');
	const allClasses = new Map([...classes(read('model')), ...classes(read('model-features')), ...classes(read('model-address'))]);
	const exported = [...read('index').matchAll(/export\s*\{([^}]+)\}\s*from/g)]
		.flatMap(match => match[1].split(',').map(name => name.trim()).filter(name => name && !/^type\s/.test(name)));
	const result = new Set<string>();
	for (const name of exported) {
		if (!allClasses.has(name)) { result.add(name); continue; }
		let declaration = allClasses.get(name);
		while (declaration) {
			for (const member of declaration.members) result.add(`${name}.${member}`);
			declaration = declaration.base ? allClasses.get(declaration.base) : undefined;
		}
	}
	return [...result].sort();
}

export function validateCoverage(inventory: string[], cases: readonly { id: string; covers: readonly string[] }[]): void {
	const expected = new Set(inventory), claimed = new Set<string>(), ids = new Set<string>();
	for (const item of cases) {
		if (ids.has(item.id)) throw new Error(`Duplicate benchmark case ID: ${item.id}`);
		ids.add(item.id);
		for (const name of item.covers) {
			if (!expected.has(name)) throw new Error(`Unknown public API coverage: ${name}`);
			claimed.add(name);
		}
	}
	const missing = inventory.filter(name => !claimed.has(name));
	if (missing.length) throw new Error(`Missing public API benchmarks: ${missing.join(', ')}`);
}
