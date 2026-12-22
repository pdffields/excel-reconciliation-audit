#!/usr/bin/env node
/**
 * excel-reconciliation-audit
 * Zero-dependency MIT CLI to audit Excel (.xlsx) bank reconciliation workbooks before CPA
 * or client delivery: parses ZIP entries via built-in zlib with strict byte caps and flags
 * formula errors (#REF!, #VALUE!, #NAME?, #N/A, #DIV/0!), hidden sheets, external links,
 * and VBA macros.
 *
 * Web companion (generate formula-checked bank reconciliation Excel workbooks locally in browser RAM):
 * https://www.pdffields.com/bank-reconciliation-excel
 */

import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';

export const MAX_XLSX_BYTES = 25 * 1024 * 1024;
export const MAX_ENTRY_BYTES = 15 * 1024 * 1024;

function readZipEntries(buf) {
	let eocd = -1;
	const minOff = Math.max(0, buf.length - 65557);
	for (let i = buf.length - 22; i >= minOff; i--) {
		if (buf[i] === 0x50 && buf[i + 1] === 0x4b && buf[i + 2] === 0x05 && buf[i + 3] === 0x06) {
			eocd = i;
			break;
		}
	}
	if (eocd < 0) throw new Error('Invalid .xlsx: ZIP End of Central Directory not found.');

	const entryCount = buf.readUInt16LE(eocd + 10);
	const cdOffset = buf.readUInt32LE(eocd + 16);
	let pos = cdOffset;
	const entries = [];

	for (let i = 0; i < entryCount && pos + 46 <= buf.length; i++) {
		if (buf.readUInt32LE(pos) !== 0x02014b50) break;
		const method = buf.readUInt16LE(pos + 10);
		const compSize = buf.readUInt32LE(pos + 20);
		const uncompSize = buf.readUInt32LE(pos + 24);
		const nameLen = buf.readUInt16LE(pos + 28);
		const extraLen = buf.readUInt16LE(pos + 30);
		const commentLen = buf.readUInt16LE(pos + 32);
		const localOff = buf.readUInt32LE(pos + 42);
		const name = buf.subarray(pos + 46, pos + 46 + nameLen).toString('utf8');
		pos += 46 + nameLen + extraLen + commentLen;
		entries.push({ name, method, compSize, uncompSize, localOff });
	}
	return entries;
}

function extractText(buf, entry) {
	if (entry.uncompSize > MAX_ENTRY_BYTES) {
		throw new Error(`Entry ${entry.name} exceeds 15 MB safety cap.`);
	}
	const localOff = entry.localOff;
	if (localOff + 30 > buf.length || buf.readUInt32LE(localOff) !== 0x04034b50) {
		throw new Error(`Corrupt local header for ${entry.name}.`);
	}
	const lNameLen = buf.readUInt16LE(localOff + 26);
	const lExtraLen = buf.readUInt16LE(localOff + 28);
	const dataStart = localOff + 30 + lNameLen + lExtraLen;
	const slice = buf.subarray(dataStart, dataStart + entry.compSize);
	if (entry.method === 0) return slice.toString('utf8');
	if (entry.method === 8) {
		return zlib.inflateRawSync(slice, { maxOutputLength: MAX_ENTRY_BYTES }).toString('utf8');
	}
	throw new Error(`Unsupported ZIP compression method ${entry.method}.`);
}

export function auditReconciliationWorkbook(buffer) {
	const buf = Buffer.isBuffer(buffer) ? buffer : Buffer.from(buffer);
	if (buf.byteLength === 0) throw new Error('Input workbook is empty.');
	if (buf.byteLength > MAX_XLSX_BYTES) throw new Error('Input exceeds 25 MB limit.');
	if (buf.byteLength < 4 || buf[0] !== 0x50 || buf[1] !== 0x4b) {
		throw new Error('Invalid .xlsx: missing PK ZIP signature.');
	}

	const entries = readZipEntries(buf);
	const wbEntry = entries.find((e) => e.name === 'xl/workbook.xml');
	if (!wbEntry) throw new Error('Invalid .xlsx: xl/workbook.xml not found.');

	const wbXml = extractText(buf, wbEntry);
	const sheetTags = wbXml.match(/<sheet\b[^>]*>/g) || [];
	const hiddenSheets = sheetTags.filter((t) => /state="(?:hidden|veryHidden)"/i.test(t)).length;
	const hasMacros = entries.some((e) => /vbaProject\.bin$/i.test(e.name));
	const externalLinks = entries.filter((e) => /^xl\/externalLinks\//.test(e.name)).length;

	const errorTypes = ['#REF!', '#VALUE!', '#NAME?', '#N/A', '#DIV/0!', '#NUM!'];
	let formulaCount = 0;
	let errorCellCount = 0;
	const errorCodesFound = new Set();

	for (const e of entries) {
		if (!/^xl\/worksheets\/sheet\d+\.xml$/i.test(e.name)) continue;
		const xml = extractText(buf, e);
		formulaCount += (xml.match(/<f(?:\s|>)/g) || []).length;
		const errMatches = xml.match(/t="e"[^>]*>[\s\S]*?<v>([^<]+)<\/v>/g) || [];
		for (const m of errMatches) {
			errorCellCount++;
			for (const code of errorTypes) {
				if (m.includes(code)) errorCodesFound.add(code);
			}
		}
	}

	const findings = [];
	if (errorCellCount > 0) {
		findings.push(`${errorCellCount} formula error cell(s) detected (${[...errorCodesFound].join(', ')}).`);
	}
	if (hiddenSheets > 0) findings.push(`${hiddenSheets} hidden worksheet(s) detected.`);
	if (externalLinks > 0) findings.push(`${externalLinks} external workbook link file(s) detected.`);
	if (hasMacros) findings.push('Embedded VBA macro archive (vbaProject.bin) detected.');

	return {
		fileBytes: buf.byteLength,
		sheetCount: sheetTags.length,
		hiddenSheets,
		formulaCount,
		errorCellCount,
		errorCodesFound: [...errorCodesFound],
		externalLinks,
		hasMacros,
		findings
	};
}

function runCli(argv) {
	const args = argv.slice(2);
	if (args.length === 0 || args.includes('--help') || args.includes('-h')) {
		console.log(`excel-reconciliation-audit v1.0.0
Audit Excel (.xlsx) bank reconciliation workbooks for formula errors, hidden sheets, external links, and macros.

Usage:
  node cli.mjs <reconciliation.xlsx> [--json]

Web companion (build clean bank reconciliation Excel workbooks locally in browser RAM):
  https://www.pdffields.com/bank-reconciliation-excel`);
		process.exit(0);
	}
	const jsonOut = args.includes('--json');
	const filePath = args.find((a) => !a.startsWith('-'));
	if (!filePath) {
		console.error('Error: missing input .xlsx path.');
		process.exit(1);
	}
	const report = auditReconciliationWorkbook(fs.readFileSync(path.resolve(filePath)));
	if (jsonOut) {
		console.log(JSON.stringify(report, null, 2));
		process.exit(report.errorCellCount > 0 || report.hasMacros ? 2 : 0);
	}
	console.log(`File:     ${path.basename(filePath)} (${report.sheetCount} sheet(s), ${report.formulaCount} formula(s))`);
	console.log(`Checks:   errors=${report.errorCellCount} | hiddenSheets=${report.hiddenSheets} | externalLinks=${report.externalLinks} | macros=${report.hasMacros}`);
	if (report.findings.length > 0) {
		console.log('Findings:');
		for (const f of report.findings) console.log(`  - ${f}`);
	} else {
		console.log('Status:   CLEAN (zero formula errors, hidden sheets, external links, or macros)');
	}
}

if (import.meta.url === `file://${process.argv[1]}`) {
	runCli(process.argv);
}
