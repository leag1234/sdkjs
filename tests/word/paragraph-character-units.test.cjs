// SPDX-License-Identifier: AGPL-3.0-only
'use strict';
// #203: character indents and line spacing from DOCX.
// Run: node --test tests/word/paragraph-character-units.test.cjs
const {test} = require('node:test'), assert = require('node:assert/strict'), fs = require('node:fs'),
	path = require('node:path'), vm = require('vm');
const root = path.resolve(__dirname, '../..');
const styles = fs.readFileSync(path.join(root, 'word/Editor/Styles.js'), 'utf8');
const spacing = fs.readFileSync(path.join(root, 'word/Editor/Styles/para-spacing.js'), 'utf8');
const apiCommon = fs.readFileSync(path.join(root, 'common/apiCommon.js'), 'utf8');

function slice(text, from, to) {
	const a = text.indexOf(from);
	assert(a >= 0, from);
	const b = text.indexOf(to, a);
	assert(b > a, to);
	return text.slice(a, b);
}

function loadModels() {
	const ctx = vm.createContext({
		g_dKoef_pt_to_mm: 25.4 / 72,
		g_dKoef_twips_to_mm: 25.4 / 1440,
		Asc: {linerule_Auto: 0, linerule_Exact: 1, linerule_AtLeast: 2}
	});
	ctx.window = ctx;
	vm.runInContext(slice(styles, 'function CParaInd()', 'CParaInd.prototype.Is_Empty'), ctx);
	vm.runInContext(spacing, ctx);
	return ctx;
}

function loadApiModels() {
	const ctx = vm.createContext({window: {AscCommon: {}, Asc: {}}});
	vm.runInContext(slice(apiCommon, 'function asc_CParagraphSpacing', 'function asc_CParagraphProperty'), ctx);
	vm.runInContext(slice(apiCommon, 'window["AscCommon"].asc_CParagraphSpacing', 'window["Asc"]["asc_CParagraphProperty"]'), ctx);
	return ctx;
}

const ptToMM = pt => pt * 25.4 / 72;

test('character indents use paragraph font size and override twips', () => {
	const ctx = loadModels();
	const ind = new ctx.CParaInd();
	ind.FirstLineChars = 100;
	ind.FirstLine = ptToMM(42);
	ind.ApplyChars(10.5);
	assert.equal(ind.FirstLineChars, undefined);
	assert.ok(Math.abs(ind.FirstLine - ptToMM(10.5)) < 1e-9);
});

test('left, right, and hanging character indents compile to Word measurements', () => {
	const ctx = loadModels();
	const ind = new ctx.CParaInd();
	ind.LeftChars = 300;
	ind.HangingChars = 100;
	ind.ApplyChars(10.5);
	assert.ok(Math.abs(ind.Left - ptToMM(42)) < 1e-9);
	assert.ok(Math.abs(ind.FirstLine - ptToMM(-10.5)) < 1e-9);

	const right = new ctx.CParaInd();
	right.RightChars = 500;
	right.ApplyChars(10.5);
	assert.ok(Math.abs(right.Right - ptToMM(52.5)) < 1e-9);
});

test('line spacing uses the section grid or 12 points without a grid', () => {
	const ctx = loadModels();
	const grid = new ctx.AscWord.ParaSpacing();
	grid.BeforeLines = 100;
	grid.AfterLines = 50;
	grid.ApplyLines(360);
	assert.ok(Math.abs(grid.Before - ptToMM(18)) < 1e-9);
	assert.ok(Math.abs(grid.After - ptToMM(9)) < 1e-9);
	assert.equal(grid.BeforeLines, undefined);
	assert.equal(grid.AfterLines, undefined);

	const noGrid = new ctx.AscWord.ParaSpacing();
	noGrid.BeforeLines = 200;
	noGrid.AfterLines = 50;
	noGrid.ApplyLines(0);
	assert.ok(Math.abs(noGrid.Before - ptToMM(24)) < 1e-9);
	assert.ok(Math.abs(noGrid.After - ptToMM(6)) < 1e-9);
});

test('explicit twips and point spacing clear inherited character and line values', () => {
	const ctx = loadModels();
	const ind = new ctx.CParaInd();
	ind.LeftChars = 200;
	ind.RightChars = 100;
	ind.FirstLineChars = 100;
	ind.Merge({Left: 10, Right: 20, FirstLine: 30});
	assert.equal(ind.LeftChars, undefined);
	assert.equal(ind.RightChars, undefined);
	assert.equal(ind.FirstLineChars, undefined);

	const spacingModel = new ctx.AscWord.ParaSpacing();
	spacingModel.BeforeLines = 100;
	spacingModel.AfterLines = 50;
	spacingModel.Merge({Before: 10, After: 5});
	assert.equal(spacingModel.BeforeLines, undefined);
	assert.equal(spacingModel.AfterLines, undefined);
});

test('paragraph API wrappers round-trip character and line values', () => {
	const ctx = loadApiModels();
	const ind = new ctx.asc_CParagraphInd();
	ind.put_LeftChars(250);
	ind.put_RightChars(100);
	ind.put_FirstLineChars(150);
	ind.put_HangingChars(50);
	ind.put_CharUnit(3.5);
	assert.equal(ind.get_LeftChars(), 250);
	assert.equal(ind.get_RightChars(), 100);
	assert.equal(ind.get_FirstLineChars(), 150);
	assert.equal(ind.get_HangingChars(), 50);
	assert.equal(ind.get_CharUnit(), 3.5);

	const spacing = new ctx.asc_CParagraphSpacing();
	spacing.put_BeforeLines(50);
	spacing.put_AfterLines(25);
	spacing.put_LineUnit(6);
	assert.equal(spacing.get_BeforeLines(), 50);
	assert.equal(spacing.get_AfterLines(), 25);
	assert.equal(spacing.get_LineUnit(), 6);
});
