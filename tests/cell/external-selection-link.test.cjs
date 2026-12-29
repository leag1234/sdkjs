// SPDX-License-Identifier: AGPL-3.0-only
'use strict';
// A formula that points to another open workbook keeps the folder of that workbook, and its own window comes back
// at the end (leag1234/elixiroffice#223).
// Run: node --test tests/cell/external-selection-link.test.cjs
const {test} = require('node:test'), assert = require('node:assert/strict'), fs = require('node:fs'),
	path = require('node:path'), vm = require('node:vm');
const source = fs.readFileSync(path.resolve(__dirname, '../../cell/view/WorkbookView.js'), 'utf8');
const start = source.indexOf('function CExternalSelectionController(wb)'), end = source.indexOf('//---', start);
const context = vm.createContext({window: {}, Math});
vm.runInContext(source.slice(start, end) + ';this.Controller = CExternalSelectionController;', context);
const settle = () => new Promise(resolve => setImmediate(resolve));

// workbooks: {id: link given by the desktop application, or false without it}
function open(workbooks) {
	const all = {}, activated = [];
	for (const id of Object.keys(workbooks)) {
		const wb = {
			isFormulaEditMode: false, isCellEditMode: false,
			getCellEditMode() { return this.isCellEditMode; },
			closeCellEditor(cancel) { this.isCellEditMode = false; this.cancelled = cancel; },
			Api: {
				DocInfo: {Id: id},
				broadcastChannel: {postMessage(data) {
					for (const other of Object.keys(all)) {
						if (other === id) continue;
						if (data.type === 'SetFormulaEditMode') all[other].onExternalSetFormulaMode(data);
						if (data.type === 'ExternalDocumentPath') all[other].onExternalDocumentPath(data);
					}
				}}
			}
		};
		if (workbooks[id] !== false)
			wb.Api.eoExternalLinks = {
				documentPath: async () => '/books/' + id,
				linkFrom: async owner => { wb.asked = owner; return workbooks[id]; },
				activate: () => activated.push(id)
			};
		const controller = all[id] = new context.Controller(wb);
		controller.onOpenCellEditor = () => { wb.isCellEditMode = wb.isFormulaEditMode = true; };
	}
	return {all, activated, begin(id) {
		all[id].wb.isCellEditMode = all[id].wb.isFormulaEditMode = true;
		all[id].sendExternalSetFormulaEditMode();
	}};
}

test('the workbook that is pointed to writes a link with its folder', async () => {
	const {all, begin} = open({target: 'target.xlsx', source: "Bob's/2026/Sales data.xlsx"});
	begin('target');
	await settle();
	assert.equal(all.source.wb.asked, '/books/target');
	assert.equal(all.source.getLocalLinkPrefix('Data'), "'Bob''s/2026/[Sales data.xlsx]Data'!");
	assert.equal(all.target.getLocalLinkPrefix('Sheet1'), null);
});

test('Windows and same folder links', async () => {
	for (const [link, expected] of [['file:///D:\\Books\\Sales.xlsx', "'file:///D:\\Books\\[Sales.xlsx]Data'!"], ['Sales.xlsx', "'[Sales.xlsx]Data'!"]]) {
		const {all, begin} = open({target: 'x', source: link});
		begin('target');
		await settle();
		assert.equal(all.source.getLocalLinkPrefix('Data'), expected);
	}
});

test('Enter in the other workbook comes back to the workbook of the formula only', async () => {
	const {all, activated, begin} = open({target: 'x', source: 'Sales.xlsx', third: 'Third.xlsx'});
	begin('target');
	await settle();
	all.source.sendExternalCloseEditor(true);
	assert.deepEqual(activated, ['target']);
	assert.equal(all.target.wb.cancelled, false);
	assert.equal(all.source.getLocalLinkPrefix('Data'), null);
	assert.equal(all.third.getLocalLinkPrefix('Data'), null);
});

test('Enter in the workbook of the formula does not change the window', async () => {
	const {all, activated, begin} = open({target: 'x', source: 'Sales.xlsx'});
	begin('target');
	await settle();
	all.target.sendExternalCloseEditor(true);
	assert.deepEqual(activated, []);
});

test('nothing changes without the desktop application, or for a workbook that was never saved', async () => {
	for (const link of [false, null]) {
		const {all, begin} = open({target: link, source: link});
		begin('target');
		await settle();
		assert.equal(all.source.getLocalLinkPrefix('Data'), null);
	}
});
