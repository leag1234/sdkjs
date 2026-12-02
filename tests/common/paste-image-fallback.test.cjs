// SPDX-FileCopyrightText: 2026 ElixirOffice contributors
// SPDX-License-Identifier: AGPL-3.0-only
'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const {test} = require('node:test');

const source = fs.readFileSync(path.join(__dirname, '../../common/wordcopypaste.js'), 'utf8');

function declaredFunction(name)
{
	const start = source.indexOf('function ' + name + '(');
	assert(start >= 0, 'missing ' + name);
	const brace = source.indexOf('{', start);
	let depth = 0;
	for (let i = brace; i < source.length; ++i)
	{
		if (source[i] === '{') ++depth;
		else if (source[i] === '}' && --depth === 0)
			return source.slice(start, i + 1);
	}
	assert.fail('unterminated ' + name);
}

function load(name, globals)
{
	const context = vm.createContext(Object.assign({}, globals));
	vm.runInContext(declaredFunction(name), context);
	return context[name];
}

function node(images)
{
	return {querySelectorAll: selector => (assert.equal(selector, 'img[data-eo-src]'), images.map(([key, value]) => ({
		getAttribute: name => name === 'data-eo-src' ? key : name === 'src' ? value : null
	})))};
}

test('paste fallback maps blob: sources to data: renderings only', () =>
{
	const collect = load('eoCollectPasteImageFallback', {Object});
	const map = collect(node([
		['blob:eoapp://desktop.elixiroffice.invalid/a', 'data:image/png;base64,AAAA'],
		['https://example.com/x.png', 'data:image/png;base64,BBBB'],
		['blob:eoapp://desktop.elixiroffice.invalid/b', 'https://example.com/x.png'],
		['blob:eoapp://desktop.elixiroffice.invalid/a', 'data:image/png;base64,CCCC']
	]));
	assert.deepEqual(JSON.parse(JSON.stringify(map)), {'blob:eoapp://desktop.elixiroffice.invalid/a': 'data:image/png;base64,AAAA'});
	assert.equal(collect(node([])), null);
	assert.equal(collect(null), null);
});

test('paste fallback stops at the total size cap', () =>
{
	const collect = load('eoCollectPasteImageFallback', {Object});
	const big = 'data:image/png;base64,' + 'A'.repeat(60 * 1024 * 1024);
	const map = collect(node([['blob:x/1', big], ['blob:x/2', big]]));
	assert.deepEqual(Object.keys(map), ['blob:x/1']);
});

test('copied pictures keep only the blob: URL the binary writer emits', () =>
{
	const urls = {getImageLocal: id => id === 'blob:local' ? null : 'image1.png', getImageUrl: local => local === 'image1.png' ? 'blob:eoapp://h/1' : null};
	const source = load('eoClipboardImageSource', {AscCommon: {g_oDocumentUrls: urls}});
	const picture = fill => ({isImage: () => true, blipFill: fill});
	assert.equal(source(picture({RasterImageId: 'media/image1.png'})), 'blob:eoapp://h/1');
	assert.equal(source(picture({RasterImageId: 'media/image1.png', srcRect: {l: 10}})), null);
	assert.equal(source({isImage: () => false, blipFill: {RasterImageId: 'media/image1.png'}}), null);
	assert.equal(source(picture({RasterImageId: 'blob:local'})), null);
	assert.equal(source(null), null);
});

test('paste publishes the fallback map before dispatching the binary content', () =>
{
	const start = source.indexOf('Start : function (node, nodeDisplay, bDuplicate, fromBinary, text, callback) {');
	assert(start >= 0);
	const body = source.slice(start, start + 700);
	assert.match(body, /if \(!this\.bNested && \(node \|\| !fromBinary\)\)\s*window\['AscCommon'\]\['g_eoPasteImageFallback'\] = eoCollectPasteImageFallback\(node\);/);
	assert.equal((source.match(/\["data-eo-src"\] = CopyPasteCorrectString\(/g) || []).length, 3);
});
