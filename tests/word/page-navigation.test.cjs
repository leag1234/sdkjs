/*
 * SPDX-FileCopyrightText: 2026 ElixirOffice contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */
'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const {test} = require('node:test');

const source = fs.readFileSync(path.join(__dirname, '../../word/Drawing/PageNavigation.js'), 'utf8');
const window = {};
vm.runInNewContext(source, {window});
const navigation = window.AscCommon.PageNavigation;

test('multipage zoom uses three pages when the result stays readable', () => {
	const zoom = navigation.calculateMultipageZoom({
		viewportWidth: 1200,
		viewportHeight: 800,
		pageWidthMm: 210,
		pageHeightMm: 297,
		horizontalGapPx: 10,
		mmToPix: 96 / 25.4
	});
	assert.equal(zoom, 48); // three A4 pages side by side in 1200 px
});

test('multipage zoom falls back to two pages when three pages are too small', () => {
	const zoom = navigation.calculateMultipageZoom({
		viewportWidth: 300,
		viewportHeight: 800,
		pageWidthMm: 210,
		pageHeightMm: 297,
		horizontalGapPx: 10,
		mmToPix: 96 / 25.4
	});
	assert.equal(zoom, 17); // two A4 pages side by side in 300 px
});

test('multipage zoom keeps one whole page height in the viewport', () => {
	const zoom = navigation.calculateMultipageZoom({
		viewportWidth: 1200,
		viewportHeight: 300,
		pageWidthMm: 210,
		pageHeightMm: 297,
		horizontalGapPx: 10,
		mmToPix: 96 / 25.4
	});
	assert.equal(zoom, 25);
});

test('page down stops at every crossed page top', () => {
	const pageTops = [0, 1000, 2000];
	assert.equal(navigation.getNextStop({pageTops, currentScroll: 0, viewHeight: 600, direction: 1}), 600);
	assert.equal(navigation.getNextStop({pageTops, currentScroll: 600, viewHeight: 600, direction: 1}), 1000);
	assert.equal(navigation.getNextStop({pageTops, currentScroll: 1500, viewHeight: 1000, direction: 1}), 2000);
});

test('page up stops at the nearest crossed page top', () => {
	const pageTops = [0, 1000, 2000];
	assert.equal(navigation.getNextStop({pageTops, currentScroll: 1500, viewHeight: 1000, direction: -1}), 1000);
	assert.equal(navigation.getNextStop({pageTops, currentScroll: 1000, viewHeight: 1000, direction: -1}), 0);
	assert.equal(navigation.getNextStop({pageTops, currentScroll: 500, viewHeight: 1000, direction: -1}), 0);
});

test('multipage rows can be represented by their unique page tops', () => {
	const pageTops = [0, 1000];
	assert.equal(navigation.getNextStop({pageTops, currentScroll: 0, viewHeight: 800, direction: 1}), 800);
	assert.equal(navigation.getNextStop({pageTops, currentScroll: 800, viewHeight: 800, direction: 1}), 1000);
	assert.equal(navigation.getNextStop({
		pageTops, currentScroll: 1000, viewHeight: 800, direction: -1, snapToPageTop: true
	}), 0);
});
