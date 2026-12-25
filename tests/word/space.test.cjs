// SPDX-License-Identifier: AGPL-3.0-only
'use strict';
// Run: node --test tests/word/space.test.cjs
const {test} = require('node:test'), assert = require('node:assert/strict'), fs = require('node:fs'),
	path = require('node:path'), vm = require('node:vm');

const root = path.resolve(__dirname, '../..');
const win = {};
const Asc = {};
win.Asc = Asc;
win.AscWord = {CRunElementBase: function () {}, CPdfRunText: function () {}, fontslot_ASCII: 0,
	TEXTWIDTH_DIVIDER: 16384};
win.AscFonts = {NO_GRAPHEME: -1, IsCheckSymbols: false};
win.AscBidi = {TYPE: {WS: 0}};
win.AscCommon = {vertalign_Baseline: 0};
win.para_Space = 0x20;
win.para_PdfSpace = 0x50;
win.editor = {ShowParaMarks: true};
win.g_dKoef_pt_to_mm = 1;

const ctx = vm.createContext({window: win, AscWord: win.AscWord, AscFonts: win.AscFonts,
	AscBidi: win.AscBidi, AscCommon: win.AscCommon, editor: win.editor,
	g_dKoef_pt_to_mm: win.g_dKoef_pt_to_mm, para_Space: win.para_Space,
	para_PdfSpace: win.para_PdfSpace, console});
vm.runInContext(fs.readFileSync(path.join(root, 'word/Editor/Paragraph/RunContent/Space.js'), 'utf8'),
	ctx, {filename: 'Space.js'});

function createSpace(value, width, fontSize) {
	const space = new win.AscWord.CRunSpace(value);
	space.Flags = (fontSize * 64) << 16;
	space.Width = width * win.AscWord.TEXTWIDTH_DIVIDER;
	return space;
}

function createContext() {
	const calls = [];
	return {
		calls,
		SetFontSlot: (...args) => calls.push(['SetFontSlot', ...args]),
		FillText: (...args) => calls.push(['FillText', ...args]),
		drawHorLine: (...args) => calls.push(['drawHorLine', ...args]),
		drawVerLine: (...args) => calls.push(['drawVerLine', ...args])
	};
}

test('an ideographic space formatting mark is a centered square', () => {
	const context = createContext();
	createSpace(0x3000, 20, 12).Draw(10, 30, context);
	const size = 12 * 0.6;
	const lineW = 12 / 18;
	const x = 10 + (20 - size) / 2;
	const bottom = 30 + size * 0.15;
	const top = bottom - size;
	const right = x + size;

	assert.deepEqual(context.calls, [
		['SetFontSlot', 0, 1],
		['drawHorLine', 0, top, x, right, lineW],
		['drawHorLine', 0, bottom, x, right, lineW],
		['drawVerLine', 0, x, top, bottom, lineW],
		['drawVerLine', 0, right, top, bottom, lineW]
	]);
});

test('a normal space formatting mark remains a middle dot', () => {
	const context = createContext();
	createSpace(0x20, 20, 12).Draw(10, 30, context);

	assert.deepEqual(context.calls, [
		['SetFontSlot', 0, 1],
		['FillText', 10, 30, '·']
	]);
});
