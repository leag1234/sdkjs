// SPDX-License-Identifier: AGPL-3.0-only
'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const {test} = require('node:test');

const root = path.resolve(__dirname, '../..');

function extractMethod(source, name) {
	const marker = `${name} = function`;
	const start = source.indexOf(marker);
	assert.notEqual(start, -1, `${name} is missing`);
	const end = source.indexOf('};', start);
	assert.notEqual(end, -1, `${name} is not closed`);
	return source.slice(start, end + 3);
}

test('document language applies to every paragraph and restores selection', () => {
	const source = fs.readFileSync(path.join(root, 'word/Editor/Document.js'), 'utf8');
	const method = extractMethod(source, 'CDocument.prototype.SetAllTextLanguage');
	const context = vm.createContext({
		CDocument: function() {},
		docpostype_Content: 0,
		AscCommonWord: {
			ParaTextPr: function(value) { this.value = value; }
		}
	});
	vm.runInContext(`CDocument.prototype.SetAllTextLanguage = ${method};`, context);

	const paragraphs = [
		{TextPr: {Lang: {Val: 1033}}},
		{TextPr: {Lang: {Val: 1036}}}
	];
	const selection = {cursor: 7};
	const document = {
		paragraphs,
		selectedAll: false,
		restoredSelection: null,
		posType: 2, // cursor in a header
		GetSelectionState() { return selection; },
		RemoveSelection() {},
		SetDocPosType(type) { this.posType = type; },
		SelectAll() { assert.equal(this.posType, 0, 'main text selected'); this.selectedAll = true; },
		AddToParagraph(textPr) {
			assert.equal(textPr.value.Lang.Val, 1049);
			this.paragraphs.forEach(paragraph => paragraph.TextPr.Lang.Val = textPr.value.Lang.Val);
		},
		SetSelectionState(state) { this.restoredSelection = state; this.selectedAll = false; }
	};

	context.CDocument.prototype.SetAllTextLanguage.call(document, 1049);

	assert.deepEqual(paragraphs.map(paragraph => paragraph.TextPr.Lang.Val), [1049, 1049]);
	assert.equal(document.selectedAll, false);
	assert.equal(document.restoredSelection, selection);
});

test('document language is one history action', () => {
	const source = fs.readFileSync(path.join(root, 'word/api.js'), 'utf8');
	const method = extractMethod(source, 'asc_docs_api.prototype.asc_setDocumentLanguage');
	const context = vm.createContext({
		AscCommon: {changestype_Document_Content: 1},
		AscDFH: {historydescription_Document_SetTextLang: 2}
	});
	vm.runInContext(`asc_docs_api = function() {}; asc_docs_api.prototype.asc_setDocumentLanguage = ${method};`, context);

	const calls = [];
	const logicDocument = {
		Document_Is_SelectionLocked(type) { calls.push(['lock', type]); return false; },
		StartAction(type) { calls.push(['start', type]); },
		SetDefaultLanguage(lang) { calls.push(['default', lang]); },
		SetAllTextLanguage(lang) { calls.push(['apply', lang]); },
		Spelling: {CheckCurrentParagraph() { calls.push(['spell']); }},
		Recalculate() { calls.push(['recalculate']); },
		UpdateInterface() { calls.push(['interface']); },
		FinalizeAction() { calls.push(['finalize']); }
	};
	const api = new context.asc_docs_api();
	api.WordControl = {m_oLogicDocument: logicDocument};

	api.asc_setDocumentLanguage(1049);

	assert.equal(calls.filter(call => call[0] === 'start').length, 1);
	assert.equal(calls.filter(call => call[0] === 'finalize').length, 1);
	assert.deepEqual(calls.filter(call => ['default', 'apply'].includes(call[0])), [['default', 1049], ['apply', 1049]]);
});
