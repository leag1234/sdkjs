/*
 * (c) Copyright Ascensio System SIA 2010-2024
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation. In accordance with
 * Section 7(a) of the GNU AGPL its Section 15 shall be amended to the effect
 * that Ascensio System SIA expressly excludes the warranty of non-infringement
 * of any third-party rights.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR  PURPOSE. For
 * details, see the GNU AGPL at: http://www.gnu.org/licenses/agpl-3.0.html
 *
 * The  interactive user interfaces in modified source and object code versions
 * of the Program must display Appropriate Legal Notices, as required under
 * Section 5 of the GNU AGPL version 3.
 *
 * All the Product's GUI elements, including illustrations and icon sets, as
 * well as technical writing content are licensed under the terms of the
 * Creative Commons Attribution-ShareAlike 4.0 International. See the License
 * terms at http://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 */

$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();
	if (!AscTest.DrawingDocument.IsMobileVersion)
		AscTest.DrawingDocument.IsMobileVersion = function() { return false; };

	QUnit.module("Word end-of-row mark");

	QUnit.testStart(function()
	{
		AscTest.ClearDocument();
	});

	function createTable(rows, cols)
	{
		let widths = [];
		for (let i = 0; i < cols; ++i)
			widths.push(40);

		let table = AscTest.CreateTable(rows, cols, widths);
		logicDocument.AddToContent(0, table);
		for (let r = 0; r < rows; ++r)
		{
			for (let c = 0; c < cols; ++c)
			{
				let p = table.GetRow(r).GetCell(c).GetContent().GetElement(0);
				AscTest.AddTextToParagraph(p, "r" + r + "c" + c);
			}
		}
		AscTest.Recalculate();
		return table;
	}

	function rowY(table, row)
	{
		let info = table.RowsInfo[row];
		return info.Y[0] + info.H[0] / 2;
	}

	function clickRightOfRow(table, row)
	{
		let x = table.GetPageBounds(0).Right + 5;
		AscTest.ClickMouseButton(x, rowY(table, row), 0);
	}

	function clickInCell(table, row, cell)
	{
		let info = table.GetRow(row).GetCellInfo(cell);
		AscTest.ClickMouseButton(table.Pages[0].X + info.X_cell_start + 3, rowY(table, row), 0);
	}

	function keyDown(code)
	{
		let e = new AscCommon.CMouseEventHandler();
		e.KeyCode = code;
		logicDocument.OnKeyDown(e);
	}

	function rowTexts(table, row)
	{
		let res = [];
		let r = table.GetRow(row);
		for (let c = 0; c < r.GetCellsCount(); ++c)
			res.push(AscTest.GetParagraphText(r.GetCell(c).GetContent().GetElement(0)));
		return res;
	}

	function addTrailingParagraph()
	{
		logicDocument.AddToContent(logicDocument.GetElementsCount(), AscTest.CreateParagraph());
		AscTest.Recalculate();
	}

	QUnit.test("Enter on the end-of-row mark adds rows below and keeps the mark", function (assert)
	{
		let table = createTable(2, 1);
		addTrailingParagraph();

		clickRightOfRow(table, 0);
		assert.ok(logicDocument.TableRowEndMark && logicDocument.TableRowEndMark.Table === table, "click right of row 1 sets the mark");
		assert.strictEqual(logicDocument.TableRowEndMark.Row, table.GetRow(0), "mark is on row 1");

		AscTest.PressKey(AscTest.Key.enter);
		assert.strictEqual(table.GetRowsCount(), 3, "one row added");
		assert.deepEqual(rowTexts(table, 0), ["r0c0"], "row 1 unchanged");
		assert.deepEqual(rowTexts(table, 1), [""], "new row is empty and inserted after row 1");
		assert.deepEqual(rowTexts(table, 2), ["r1c0"], "old row 2 moved down");
		assert.strictEqual(table.GetRow(1).GetCell(0).GetContent().GetElementsCount(), 1, "new cell has one paragraph");
		assert.strictEqual(logicDocument.TableRowEndMark.Row, table.GetRow(1), "mark moved to the new row");
		assert.ok(!table.IsSelectionUse(), "no selection after adding the row");

		AscTest.PressKey(AscTest.Key.enter);
		assert.strictEqual(table.GetRowsCount(), 4, "second Enter adds another row");
		assert.deepEqual(rowTexts(table, 1), [""], "row 2 still empty");
		assert.deepEqual(rowTexts(table, 2), [""], "row 3 empty");
		assert.deepEqual(rowTexts(table, 3), ["r1c0"], "old row 2 is now last");
		assert.strictEqual(logicDocument.TableRowEndMark.Row, table.GetRow(2), "mark on the newest row");
	});

	QUnit.test("Undo removes one row per Enter", function (assert)
	{
		let table = createTable(3, 2);
		addTrailingParagraph();

		clickRightOfRow(table, 0);
		AscTest.PressKey(AscTest.Key.enter);
		AscTest.PressKey(AscTest.Key.enter);
		assert.strictEqual(table.GetRowsCount(), 5, "two rows added");
		assert.deepEqual(rowTexts(table, 1), ["", ""], "new row has all cells empty");
		assert.deepEqual(rowTexts(table, 3), ["r1c0", "r1c1"], "old rows keep their text");

		logicDocument.Document_Undo();
		assert.strictEqual(table.GetRowsCount(), 4, "one undo removes one row");
		logicDocument.Document_Undo();
		assert.strictEqual(table.GetRowsCount(), 3, "second undo removes the other row");
		assert.deepEqual(rowTexts(table, 1), ["r1c0", "r1c1"], "original rows restored");
	});

	QUnit.test("Enter on the end mark of the last row appends a row", function (assert)
	{
		let table = createTable(2, 2);
		addTrailingParagraph();
		let count = logicDocument.GetElementsCount();

		clickRightOfRow(table, 1);
		AscTest.PressKey(AscTest.Key.enter);
		assert.strictEqual(table.GetRowsCount(), 3, "row appended");
		assert.deepEqual(rowTexts(table, 2), ["", ""], "new last row is empty");
		assert.strictEqual(logicDocument.GetElementsCount(), count, "no paragraph added after the table");
	});

	QUnit.test("Mark is cleared by typing, arrows, a click and a selection", function (assert)
	{
		let table = createTable(2, 1);
		addTrailingParagraph();

		clickRightOfRow(table, 0);
		keyDown(39); // right arrow
		assert.strictEqual(logicDocument.TableRowEndMark, null, "arrow clears the mark");
		AscTest.PressKey(AscTest.Key.enter);
		assert.strictEqual(table.GetRowsCount(), 2, "Enter after an arrow adds no row");

		clickRightOfRow(table, 0);
		AscTest.PressKey(AscTest.Key.a);
		assert.strictEqual(logicDocument.TableRowEndMark, null, "typing clears the mark");

		clickRightOfRow(table, 0);
		AscTest.ClickMouseButton(table.Pages[0].X + 1, rowY(table, 1), 0);
		assert.strictEqual(logicDocument.TableRowEndMark, null, "click inside a cell clears the mark");

		clickRightOfRow(table, 0);
		logicDocument.MoveCursorLeft(true, false);
		let rows = table.GetRowsCount();
		AscTest.PressKey(AscTest.Key.enter);
		assert.strictEqual(table.GetRowsCount(), rows, "a selection invalidates the mark, Enter adds no row");
	});

	QUnit.test("Enter inside a cell still adds a paragraph to the cell", function (assert)
	{
		let table = createTable(2, 2);
		addTrailingParagraph();

		clickInCell(table, 1, 1);
		assert.strictEqual(logicDocument.TableRowEndMark, null, "no mark after a click inside a cell");
		AscTest.PressKey(AscTest.Key.enter);
		assert.strictEqual(table.GetRowsCount(), 2, "row count unchanged");
		assert.strictEqual(table.GetRow(1).GetCell(1).GetContent().GetElementsCount(), 2, "cell now has two paragraphs");
	});

	QUnit.test("Right-to-left table: click right of the row sets no mark", function (assert)
	{
		let table = createTable(2, 1);
		table.Set_BidiVisual(true);
		addTrailingParagraph();
		AscTest.Recalculate();

		clickRightOfRow(table, 0);
		assert.strictEqual(logicDocument.TableRowEndMark, null, "no mark in an RTL table");
		let rows = table.GetRowsCount();
		AscTest.PressKey(AscTest.Key.enter);
		assert.strictEqual(table.GetRowsCount(), rows, "Enter adds no row");
	});
	QUnit.test("Caret is drawn right of the row border while the mark is active", function (assert)
	{
		let table = createTable(2, 1);
		addTrailingParagraph();

		let targets = [];
		let dd      = AscTest.DrawingDocument;
		let origin  = dd.UpdateTarget;
		dd.UpdateTarget = function(x, y, page)
		{
			targets.push({x : x, y : y, page : page});
			if (origin)
				origin.apply(dd, arguments);
		};

		try
		{
			clickRightOfRow(table, 0);
			logicDocument.RecalculateCurPos();
			let borderX = table.Pages[0].X + table.GetRow(0).GetCellInfo(0).X_cell_end;
			let last    = targets[targets.length - 1];
			assert.ok(last, "caret position was updated");
			assert.close(last.x, borderX + AscWord.TABLE_ROW_END_MARK_OFFSET, 0.01, "caret is right of the row border");
			assert.close(last.y, table.RowsInfo[0].Y[0], 0.01, "caret is at the row top");

		}
		finally
		{
			dd.UpdateTarget = origin;
		}
	});
});
