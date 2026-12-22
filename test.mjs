import assert from 'node:assert/strict';
import test from 'node:test';
import zlib from 'node:zlib';
import { auditReconciliationWorkbook } from './cli.mjs';

function buildZip(entries) {
	const locals = [];
	const centrals = [];
	let offset = 0;
	for (const { name, data } of entries) {
		const nameBuf = Buffer.from(name, 'utf8');
		const raw = Buffer.from(data, 'utf8');
		const comp = zlib.deflateRawSync(raw);
		const lh = Buffer.alloc(30 + nameBuf.length);
		lh.writeUInt32LE(0x04034b50, 0);
		lh.writeUInt16LE(20, 4);
		lh.writeUInt16LE(8, 8);
		lh.writeUInt32LE(comp.length, 18);
		lh.writeUInt32LE(raw.length, 22);
		lh.writeUInt16LE(nameBuf.length, 26);
		nameBuf.copy(lh, 30);
		locals.push(lh, comp);

		const ch = Buffer.alloc(46 + nameBuf.length);
		ch.writeUInt32LE(0x02014b50, 0);
		ch.writeUInt16LE(20, 4);
		ch.writeUInt16LE(20, 6);
		ch.writeUInt16LE(8, 10);
		ch.writeUInt32LE(comp.length, 20);
		ch.writeUInt32LE(raw.length, 24);
		ch.writeUInt16LE(nameBuf.length, 28);
		ch.writeUInt32LE(offset, 42);
		nameBuf.copy(ch, 46);
		centrals.push(ch);
		offset += lh.length + comp.length;
	}
	const cdBuf = Buffer.concat(centrals);
	const eocd = Buffer.alloc(22);
	eocd.writeUInt32LE(0x06054b50, 0);
	eocd.writeUInt16LE(entries.length, 8);
	eocd.writeUInt16LE(entries.length, 10);
	eocd.writeUInt32LE(cdBuf.length, 12);
	eocd.writeUInt32LE(offset, 16);
	return Buffer.concat([...locals, cdBuf, eocd]);
}

test('passes clean bank reconciliation workbook with formulas and zero errors', () => {
	const zip = buildZip([
		{ name: 'xl/workbook.xml', data: '<workbook><sheets><sheet name="Summary" sheetId="1"/><sheet name="Ledger" sheetId="2"/></sheets></workbook>' },
		{ name: 'xl/worksheets/sheet1.xml', data: '<worksheet><sheetData><row><c r="B2"><f>SUM(Ledger!C2:C50)</f><v>1200.50</v></c></row></sheetData></worksheet>' }
	]);
	const res = auditReconciliationWorkbook(zip);
	assert.equal(res.sheetCount, 2);
	assert.equal(res.formulaCount, 1);
	assert.equal(res.errorCellCount, 0);
	assert.equal(res.findings.length, 0);
});

test('flags #REF! / #DIV/0! formula errors, hidden sheets, external links, and VBA macros', () => {
	const zip = buildZip([
		{ name: 'xl/workbook.xml', data: '<workbook><sheets><sheet name="Reconcile" sheetId="1"/><sheet name="Scratch" sheetId="2" state="hidden"/></sheets></workbook>' },
		{ name: 'xl/worksheets/sheet1.xml', data: '<worksheet><sheetData><row><c r="C4" t="e"><f>A1/0</f><v>#DIV/0!</v></c><c r="C5" t="e"><f>#REF!</f><v>#REF!</v></c></row></sheetData></worksheet>' },
		{ name: 'xl/externalLinks/externalLink1.xml', data: '<externalLink/>' },
		{ name: 'xl/vbaProject.bin', data: 'macro' }
	]);
	const res = auditReconciliationWorkbook(zip);
	assert.equal(res.errorCellCount, 2);
	assert.equal(res.hiddenSheets, 1);
	assert.equal(res.externalLinks, 1);
	assert.equal(res.hasMacros, true);
	assert.ok(res.errorCodesFound.includes('#DIV/0!'));
	assert.ok(res.errorCodesFound.includes('#REF!'));
});

test('rejects non-ZIP input cleanly', () => {
	assert.throws(() => auditReconciliationWorkbook(Buffer.from('not xlsx')), /PK ZIP/);
});
