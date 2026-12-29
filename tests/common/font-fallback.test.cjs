// SPDX-License-Identifier: AGPL-3.0-only
'use strict';
// A font file that cannot be read must not stop the text shaping (leag1234/elixiroffice#229).
// Run: node --test tests/common/font-fallback.test.cjs
const {test} = require('node:test'), assert = require('node:assert/strict'), fs = require('node:fs'),
	path = require('node:path'), vm = require('node:vm');
const root = path.resolve(__dirname, '../..');

// fonts: [name, status of its file]; status 0 is loaded, 1 is a file that could not be read
function load(fonts) {
	const shaped = [];
	const win = {};
	win.AscWord = {fontslot_None: 0, fontslot_ASCII: 1};
	win.Asc = {LigaturesType: {None: 0}};
	win.AscFonts = {
		MEASURE_FONTSIZE: 1000, HB_STRING_MAX_LEN: 255,
		HB_SCRIPT: {HB_SCRIPT_INHERITED: 1, HB_SCRIPT_COMMON: 0}, HB_DIRECTION: {HB_DIRECTION_LTR: 4, HB_DIRECTION_RTL: 5},
		hb_get_script_by_unicode: () => 2, hb_get_script_horizontal_direction: () => 4,
		HB_StartString() {}, HB_AppendToString() {}, HB_EndString() {},
		HB_ShapeString: (shaper, id, style, font) => shaped.push([font.m_pFaceInfo.family_name, shaper.Buffer.length]),
		CFontManager: function() { this.m_pFont = null; this.Initialize = this.SetHintsProps = () => {}; },
		g_font_files: fonts.map(f => ({Status: f[1]})),
		g_font_infos: fonts.map((f, i) => ({Name: f[0], indexR: i})),
		g_fontApplication: {LoadFont(name, loader, manager) {
			const font = fonts.find(f => f[0] === name);
			if (!font || 0 !== font[1])
				return null; // as CFontManager.LoadFont: the current font does not change
			return manager.m_pFont = {m_pFaceInfo: {family_name: name}, GetGIDByUnicode: () => 1};
		}}
	};
	win.AscCommon = {
		CGrRFonts: function() {}, CFontSetup: function() {}, FontNameMap: {GetId: name => name}, g_font_loader: {}
	};
	const ctx = vm.createContext({window: win, AscFonts: win.AscFonts, AscCommon: win.AscCommon, AscWord: win.AscWord,
		Asc: win.Asc, FontStyle: {}, g_fontApplication: win.AscFonts.g_fontApplication, console});
	for (const f of ['textmeasurer.js', 'textshaper.js'])
		vm.runInContext(fs.readFileSync(path.join(root, 'common/libfont', f), 'utf8'), ctx, {filename: f});
	const shaper = new win.AscFonts.CTextShaper();
	shaper.GetFontSlot = () => 1;
	shaper.GetFontInfo = () => ({Name: 'Local Font', Style: 0, Size: 11});
	return {shaper, shaped};
}
const shape = (t, text) => { for (const c of text) t.shaper.AppendToString(c.codePointAt(0)); t.shaper.FlushWord(); };

test('the first font of the document is unreadable: Arial is used', () => {
	const t = load([['ASCW3', 0], ['Local Font', 1], ['Other', 0], ['Arial', 0]]);
	shape(t, 'Hello');
	assert.deepEqual(t.shaped, [['Arial', 5]]);
});

test('Arial is not available either: any loaded text font is used, never the symbol font', () => {
	const t = load([['ASCW3', 0], ['Local Font', 1], ['Other', 0], ['Arial', 1]]);
	shape(t, 'Hello');
	assert.deepEqual(t.shaped, [['Other', 5]]);
});

test('no font at all: the word is skipped without an error', () => {
	const t = load([['ASCW3', 0], ['Local Font', 1], ['Arial', 1]]);
	shape(t, 'Hello');
	assert.deepEqual(t.shaped, []);
	assert.equal(t.shaper.Buffer.length, 0);
});

test('a readable font is used as before', () => {
	const t = load([['ASCW3', 0], ['Local Font', 0], ['Arial', 0]]);
	shape(t, 'Hello');
	assert.deepEqual(t.shaped, [['Local Font', 5]]);
});
