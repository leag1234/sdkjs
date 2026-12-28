/**
 * SPDX-FileCopyrightText: 2026 ElixirOffice contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */
'use strict';
// A PDF made without the editor (x2t, docbuilder) has no balloons in its margin. Text deleted with track changes must
// be shown in its line there: in a balloon it is nowhere on the page.
// Run: node --test tests/word/native-deleted-text.test.cjs
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const {test} = require('node:test');

const root = path.join(__dirname, '../..');
const read = file => fs.readFileSync(path.join(root, file), 'utf8');

// The text of a statement, from its first words to its closing line.
function statement(source, start, end) {
	const from = source.indexOf(start);
	assert(from >= 0, start + ' found');
	return source.slice(from, source.indexOf(end, from) + end.length);
}

// Runs the real asc_nativeOpenFile of the document editor, and returns the document it opened.
function openWithoutEditor() {
	const context = vm.createContext({console});
	vm.runInContext('var window = this, Asc = {}, AscCommon = {}, AscCommonWord = {}, asc_docs_api = function() {};'
		+ statement(read('common/commonDefines.js'), 'var c_oAscReviewBalloonMode = {', '};')
		+ 'Asc.c_oAscReviewBalloonMode = c_oAscReviewBalloonMode;'
		+ 'window["asc_docs_api"] = asc_docs_api;'
		+ statement(read('word/api.js'), 'window["asc_docs_api"].prototype["asc_nativeOpenFile"]', '\n\t};'), context);
	vm.runInContext(`
		var g_oIdCounter = {Set_Load: function() {}};
		var DocumentPageSize = {getSize: function() { return {w_mm: 210, h_mm: 297}; }};
		AscCommon.asc_CUser = function() { this.setId = this.setUserName = function() {}; };
		AscCommonWord.BinaryFileReader = function() { this.Read = function() { return true; }; };
		var editor = new asc_docs_api();
		editor.WordControl = {Init: function() {}, m_oDrawingDocument: {}};
		editor.InitEditor = function() {
			// As the constructor of CDocument leaves it
			this.WordControl.m_oLogicDocument = {CopyStyle: function() {}, ReviewBalloonMode: Asc.c_oAscReviewBalloonMode.Revisions};
		};
		editor["asc_isSupportFeature"] = function() { return false; };
		editor.sync_DocSizeCallback = editor.sync_PageOrientCallback = editor.get_DocumentOrientation = function() {};
		editor["asc_nativeOpenFile"]([]);
	`, context);
	return vm.runInContext('editor.WordControl.m_oLogicDocument', context);
}

test('a document opened without the editor shows deleted text in its line', () => {
	const inline = 2; // Asc.c_oAscReviewBalloonMode.Inline
	assert.equal(openWithoutEditor().ReviewBalloonMode, inline);
});
