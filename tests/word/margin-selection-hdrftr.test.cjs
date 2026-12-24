// SPDX-License-Identifier: AGPL-3.0-only
'use strict';
// #207: the left margin selection bar (#136) also works on header and footer lines while they are edited.
// Run: node --test tests/word/margin-selection-hdrftr.test.cjs
const {test} = require('node:test'), assert = require('node:assert/strict'), fs = require('node:fs'), path = require('node:path');
const src = fs.readFileSync(path.resolve(__dirname, '../../word/Editor/Document.js'), 'utf8');
function grab(name) {
	const start = src.indexOf('CDocument.prototype.' + name + ' = function');
	assert.ok(start >= 0, name + ' exists');
	const end = src.indexOf('\n};', start);
	return src.slice(src.indexOf('function', start), end + 2);
}
const docpostype_Content = 0, docpostype_HdrFtr = 1;
const make = new Function('docpostype_Content', 'docpostype_HdrFtr',
	'return {hit: ' + grab('private_IsLeftMarginHit') + ', inHdrFtr: ' + grab('private_IsMarginSelectionInHdrFtr') +
	', point: ' + grab('private_GetMarginSelectionPoint') + '};')(docpostype_Content, docpostype_HdrFtr);
function doc(type, cur) {
	return {Pages: [{}], HdrFtr: {CurHdrFtr: cur}, GetDocPosType: () => type,
		GetPageContentFrame: () => ({X: 25, Y: 40, XLimit: 185, YLimit: 260}),
		private_IsMarginSelectionInHdrFtr: make.inHdrFtr, private_IsLeftMarginHit: make.hit};
}
test('body: margin beside body lines only', () => {
	const d = doc(docpostype_Content, null);
	assert.equal(make.hit.call(d, 10, 100, 0), true);
	assert.equal(make.hit.call(d, 10, 20, 0), false, 'header zone is not the body selection bar');
	assert.equal(make.hit.call(d, 30, 100, 0), false, 'text area');
	assert.equal(make.point.call(d, 10, 20, 0).Y, 40, 'body point clamped to the content frame');
});
test('header/footer editing: margin beside header and footer lines', () => {
	const d = doc(docpostype_HdrFtr, {});
	assert.equal(make.hit.call(d, 10, 20, 0), true, 'header line');
	assert.equal(make.hit.call(d, 10, 280, 0), true, 'footer line');
	assert.equal(make.hit.call(d, 10, 100, 0), false, 'body lines stay inactive while the header is edited');
	assert.equal(make.point.call(d, 10, 20, 0).Y, 20, 'header point not clamped to the body');
});
