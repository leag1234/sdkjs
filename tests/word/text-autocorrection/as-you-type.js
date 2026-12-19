/*
 * Copyright (C) Ascensio System SIA, 2009-2026
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation, together with the
 * additional terms provided in the LICENSE file.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. For
 * details, see the GNU AGPL at: https://www.gnu.org/licenses/agpl-3.0.html
 *
 * You can contact Ascensio System SIA by email at info@onlyoffice.com
 * or by postal mail at 20A-6 Ernesta Birznieka-Upisha Street, Riga,
 * LV-1050, Latvia, European Union.
 *
 * The interactive user interfaces in modified versions of the Program
 * are required to display Appropriate Legal Notices in accordance with
 * Section 5 of the GNU AGPL version 3.
 *
 * No trademark rights are granted under this License.
 *
 * All non-code elements of the Product, including illustrations,
 * icon sets, and technical writing content, are licensed under the
 * Creative Commons Attribution-ShareAlike 4.0 International License:
 * https://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 * This license applies only to such non-code elements and does not
 * modify or replace the licensing terms applicable to the Program's
 * source code, which remains licensed under the GNU Affero General
 * Public License v3.
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

$(function ()
{
	AscCommon.CFirstLetterExceptions.prototype.GetMaxLen = function()
	{
		return 7;
	}
	
	let logicDocument = AscTest.CreateLogicDocument();
	let p;
	
	QUnit.module("Test 'as you type' autocorrections");
	
	QUnit.testStart(function()
	{
		AscTest.ClearDocument();
	});
	
	function enterAndCheckText(assert, text, checkText)
	{
		p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);
		AscTest.MoveCursorToParagraph(p, true);
		AscTest.EnterText(text);
		AscTest.PressKey(AscTest.Key.space);
		assert.strictEqual(AscTest.GetParagraphText(p), checkText + " ", text + " -> " + checkText);
	}
	
	QUnit.test("Test: capitalize first letter of the sentence", function (assert)
	{
		logicDocument.SetAutoCorrectFirstLetterOfSentences(true);
		enterAndCheckText(assert, "hello", "Hello");
		enterAndCheckText(assert, "привет", "Привет");
		enterAndCheckText(assert, "გამარჯობა", "გამარჯობა"); // bug 69089
		enterAndCheckText(assert, "Hello world! hello", "Hello world! Hello");
		enterAndCheckText(assert, "Hello world! hello world", "Hello world! hello world");
		enterAndCheckText(assert, "One. two", "One. Two");
		enterAndCheckText(assert, "Is it? yes", "Is it? Yes");
		enterAndCheckText(assert, "e.g. test", "e.g. test");
	});
	
	QUnit.test("Test: correct two initial capitals", function (assert)
	{
		logicDocument.SetAutoCorrectTwoInitialCapitals(true);
		enterAndCheckText(assert, "THe", "The");
		enterAndCheckText(assert, "WOrd.", "Word.");
		enterAndCheckText(assert, "IDs", "IDs");
		enterAndCheckText(assert, "NASA", "NASA");
		enterAndCheckText(assert, "AB", "AB");
		enterAndCheckText(assert, "Hello world. THe", "Hello world. The");

		p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);
		AscTest.MoveCursorToParagraph(p, true);
		AscTest.EnterText("THe");
		AscTest.PressKey(AscTest.Key.space);
		assert.strictEqual(AscTest.GetParagraphText(p), "The ", "THe correction is one undo step");
		logicDocument.Document_Undo();
		assert.strictEqual(AscTest.GetParagraphText(p), "THe ", "one undo reverts THe correction");

		logicDocument.SetAutoCorrectTwoInitialCapitals(false);
		enterAndCheckText(assert, "THe", "THe");
		logicDocument.SetAutoCorrectTwoInitialCapitals(true);
	});

	QUnit.test("Test: hyphen autocorrect", function (assert)
	{
		let doc = logicDocument;
		AscTest.ClearDocument();
		p = AscTest.CreateParagraph();
		doc.PushToContent(p);
		AscTest.MoveCursorToParagraph(p, true);
		AscTest.EnterText("a--b ");
		assert.strictEqual(AscTest.GetParagraphText(p), "a—b ", "Check em dash after word character");

		AscTest.ClearDocument();
		p = AscTest.CreateParagraph();
		doc.PushToContent(p);
		AscTest.MoveCursorToParagraph(p, true);
		"A -- b ".split("").forEach(function(ch) {AscTest.EnterText(ch);});
		assert.strictEqual(AscTest.GetParagraphText(p), "A – b ", "Check en dash between words");

		AscTest.ClearDocument();
		p = AscTest.CreateParagraph();
		doc.PushToContent(p);
		AscTest.MoveCursorToParagraph(p, true);
		AscTest.EnterText("---");
		assert.strictEqual(AscTest.GetParagraphText(p), "---", "Check no em dash without word character");
	});

	function typeLineAndEnter(text)
	{
		AscTest.ClearDocument();
		p = AscTest.CreateParagraph();
		logicDocument.PushToContent(p);
		AscTest.MoveCursorToParagraph(p, true);
		text.split("").forEach(function(ch) {AscTest.EnterText(ch);});
		AscTest.PressKey(AscTest.Key.enter);
		return p;
	}
	function getBottomBorder(para)
	{
		let brd = para.Get_CompiledPr2(false).ParaPr.Brd.Bottom;
		return brd;
	}

	QUnit.test("Test: border lines on Enter", function (assert)
	{
		let doc = logicDocument;
		let pt  = g_dKoef_pt_to_mm;
		let types = AscWord.BorderType;
		let cases = [
			["---", types.single, 0.75],
			["___", types.single, 1.5],
			["===", types.double, 0.75],
			["***", types.dotted, 3],
			["~~~", types.wave, 0.75],
			["###", types.thinThickThinSmallGap, 2.25],
			["-----", types.single, 0.75]
		];
		cases.forEach(function(c)
		{
			let first = typeLineAndEnter(c[0]);
			assert.strictEqual(doc.GetElementsCount(), 2, c[0] + ": two paragraphs");
			let second = doc.GetElement(1);
			assert.strictEqual(AscTest.GetParagraphText(first), "", c[0] + ": text removed");
			let brd = getBottomBorder(first);
			assert.strictEqual(brd.Value, c[1], c[0] + ": border type");
			assert.ok(Math.abs(brd.Size - c[2] * pt) < 0.001, c[0] + ": border size");
			assert.ok(Math.abs(brd.Space - pt) < 0.001, c[0] + ": border space 1pt");
			assert.strictEqual(getBottomBorder(second).Value, types.none, c[0] + ": new paragraph has no border");
		});

		let first = typeLineAndEnter("---");
		doc.Document_Undo();
		assert.strictEqual(AscTest.GetParagraphText(doc.GetElement(0)), "---", "one undo restores the typed characters");
		assert.strictEqual(getBottomBorder(doc.GetElement(0)).Value, types.none, "one undo removes the border");

		first = typeLineAndEnter("--");
		assert.strictEqual(AscTest.GetParagraphText(first), "--", "two characters are not a line");
		assert.strictEqual(getBottomBorder(first).Value, types.none, "two characters: no border");

		first = typeLineAndEnter("X ---");
		assert.strictEqual(AscTest.GetParagraphText(first), "X ---", "text before the line: unchanged");
		assert.strictEqual(getBottomBorder(first).Value, types.none, "text before the line: no border");

		first = typeLineAndEnter("-=-");
		assert.strictEqual(getBottomBorder(first).Value, types.none, "mixed characters: no border");

		doc.SetAutoCorrectBorderLines(false);
		first = typeLineAndEnter("---");
		assert.strictEqual(AscTest.GetParagraphText(first), "---", "setting off: text kept");
		assert.strictEqual(getBottomBorder(first).Value, types.none, "setting off: no border");
		doc.SetAutoCorrectBorderLines(true);
	});

	QUnit.test("Test: table from +---+ on Enter", function (assert)
	{
		let doc = logicDocument;
		typeLineAndEnter("+---+---+");
		let table = doc.GetElement(0);
		assert.ok(table.IsTable(), "a table replaced the paragraph");
		assert.strictEqual(table.GetRowsCount(), 1, "one row");
		assert.strictEqual(table.GetRow(0).GetCellsCount(), 2, "two cells");
		assert.strictEqual(doc.GetElementsCount(), 2, "table + paragraph after it");
		assert.ok(doc.GetElement(1).IsParagraph() && "" === AscTest.GetParagraphText(doc.GetElement(1)), "empty paragraph after the table");
		assert.strictEqual(doc.GetCurrentParagraph().GetParent().IsTableCellContent(), true, "caret is in a cell");
		assert.strictEqual(doc.GetCurrentParagraph(), table.GetRow(0).GetCell(0).GetContent().GetElement(0), "caret in the first cell");

		doc.Document_Undo();
		assert.strictEqual(doc.GetElement(0).IsParagraph(), true, "undo: paragraph again");
		assert.strictEqual(AscTest.GetParagraphText(doc.GetElement(0)), "+---+---+", "undo restores the text");

		typeLineAndEnter("+--+------+");
		table = doc.GetElement(0);
		assert.ok(table.IsTable(), "second table");
		let g = table.TableGrid;
		assert.ok(Math.abs(g[1] / g[0] - 3) < 0.01, "widths proportional to dash counts");

		let para = typeLineAndEnter("+--");
		assert.ok(doc.GetElement(0).IsParagraph() && "+--" === AscTest.GetParagraphText(para), "+-- stays text");
		para = typeLineAndEnter("+--+x");
		assert.ok(doc.GetElement(0).IsParagraph(), "+--+x stays text");

		AscTest.ClearDocument();
		let cellTable = AscTest.CreateTable(1, 1);
		doc.PushToContent(cellTable);
		let cellPara = cellTable.GetRow(0).GetCell(0).GetContent().GetElement(0);
		AscTest.MoveCursorToParagraph(cellPara, true);
		"+---+---+".split("").forEach(function(ch) {AscTest.EnterText(ch);});
		AscTest.PressKey(AscTest.Key.enter);
		assert.strictEqual(cellTable.GetRow(0).GetCellsCount(), 1, "inside a table cell: no nested table");
		assert.strictEqual(AscTest.GetParagraphText(cellPara), "+---+---+", "inside a table cell: text kept");

		doc.SetAutoCorrectTables(false);
		para = typeLineAndEnter("+---+---+");
		assert.ok(doc.GetElement(0).IsParagraph() && "+---+---+" === AscTest.GetParagraphText(para), "setting off: no table");
		doc.SetAutoCorrectTables(true);
	});

	QUnit.test("Test: capitalize first letter of the sentence in table and capitalize first letter of table cell", function (assert)
	{
		let table = AscTest.CreateTable(3, 3);
		logicDocument.AddToContent(0, table);
		let dc = table.GetRow(0).GetCell(0).GetContent();
		let p;
		
		function enterAndCheckTextToCell(assert, text, checkText)
		{
			dc.ClearContent(false);
			p = AscTest.CreateParagraph();
			dc.AddToContent(0, p);
			AscTest.MoveCursorToParagraph(p, true);
			AscTest.EnterText(text);
			AscTest.PressKey(AscTest.Key.space);
			assert.strictEqual(AscTest.GetParagraphText(p), checkText + " ", text + " -> " + checkText);
		}
		
		logicDocument.SetAutoCorrectFirstLetterOfCells(false);
		logicDocument.SetAutoCorrectFirstLetterOfSentences(false);
		enterAndCheckTextToCell(assert, "hello", "hello");
		enterAndCheckTextToCell(assert, "привет", "привет");
		enterAndCheckTextToCell(assert, "Hello world! hello", "Hello world! hello");
		enterAndCheckTextToCell(assert, "Hello world! hello world", "Hello world! hello world");
		
		logicDocument.SetAutoCorrectFirstLetterOfCells(true);
		logicDocument.SetAutoCorrectFirstLetterOfSentences(true);
		enterAndCheckTextToCell(assert, "hello", "Hello");
		enterAndCheckTextToCell(assert, "привет", "Привет");
		enterAndCheckTextToCell(assert, "Hello world! hello", "Hello world! Hello");
		enterAndCheckTextToCell(assert, "Hello world! hello world", "Hello world! hello world");
		enterAndCheckTextToCell(assert, "One. two", "One. Two");
		
		logicDocument.SetAutoCorrectFirstLetterOfCells(false);
		logicDocument.SetAutoCorrectFirstLetterOfSentences(true);
		enterAndCheckTextToCell(assert, "hello", "hello");
		enterAndCheckTextToCell(assert, "привет", "привет");
		enterAndCheckTextToCell(assert, "Hello world! hello", "Hello world! Hello");
		enterAndCheckTextToCell(assert, "Hello world! hello world", "Hello world! hello world");
		
		logicDocument.SetAutoCorrectFirstLetterOfCells(true);
		logicDocument.SetAutoCorrectFirstLetterOfSentences(false);
		enterAndCheckTextToCell(assert, "hello", "Hello");
		enterAndCheckTextToCell(assert, "привет", "Привет");
		enterAndCheckTextToCell(assert, "Hello world! hello", "Hello world! hello");
		enterAndCheckTextToCell(assert, "Hello world! hello world", "Hello world! hello world");
	});
});
