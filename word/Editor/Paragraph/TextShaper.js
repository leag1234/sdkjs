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

/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * Modified by Euro-Office contributors, see MODIFICATIONS.txt
 */

"use strict";

(function(window)
{
	const CODEPOINT_TYPE = {
		BASE              : 0,
		LIGATURE          : 1,
		LIGATURE_CONTINUE : 2,
		COMBINING_MARK    : 3
	};

	/**
	 *
	 * @constructor
	 */
	function CParagraphTextShaper()
	{
		AscFonts.CTextShaper.call(this);

		this.Parent    = null;
		this.Paragraph = null;
		this.TextPr    = null;
		this.Temporary = false;
		this.Ligatures = Asc.LigaturesType.None;
		this.Spacing   = 0;
		this.AscFont   = false; // A special case when the font used is ASCW3, and not the one set in the settings
		
		this.GridParagraph = null; // Paragraph for which GridSpacing is calculated
		this.GridSpacing   = 0;    // Extra character spacing of the East Asian document grid (mm)
		
		this.MaskSymbol = null; // Символ, который используется для маскирования текста в полях ввода
	}
	CParagraphTextShaper.prototype = Object.create(AscFonts.CTextShaper.prototype);
	CParagraphTextShaper.prototype.constructor = CParagraphTextShaper;

	CParagraphTextShaper.prototype.Init = function(isTemporary)
	{
		this.Parent    = null;
		this.Paragraph = null;
		this.TextPr    = null;
		this.Temporary = isTemporary;
		this.Ligatures = Asc.LigaturesType.None;
		this.Spacing   = 0;
		this.AscFont   = false;
		
		this.GridParagraph = null;
		this.GridSpacing   = 0;
		
		this.ClearBuffer();
	};
	CParagraphTextShaper.prototype.GetCodePoint = function(oItem)
	{
		if (null !== this.MaskSymbol)
			return this.MaskSymbol;
		
		let nCodePoint = oItem.GetCodePoint();

		if (this.TextPr && (this.TextPr.Caps || this.TextPr.SmallCaps))
			nCodePoint = (String.fromCharCode(nCodePoint).toUpperCase()).charCodeAt(0);

		return nCodePoint;
	};
	CParagraphTextShaper.prototype.GetFontInfo = function(nFontSlot)
	{
		if (!this.TextPr)
			return AscFonts.DEFAULT_TEXTFONTINFO;

		let oFontInfo = this.TextPr.GetFontInfo(nFontSlot);

		if (this.AscFont)
			oFontInfo.Name = "ASCW3";

		return oFontInfo;
	};
	CParagraphTextShaper.prototype.GetFontSlot = function(nUnicode)
	{
		let oTextPr = this.TextPr;
		if (!oTextPr)
			return AscWord.fontslot_None;

		return AscWord.GetFontSlotByTextPr(nUnicode, oTextPr);
	};
	CParagraphTextShaper.prototype.GetLigaturesType = function(textScript)
	{
		// bug-73560 
		let result = this.Ligatures;
		if (AscFonts.HB_SCRIPT.HB_SCRIPT_ARABIC === textScript)
			result |= Asc.LigaturesType.Standard;
		
		return result;
	};
	CParagraphTextShaper.prototype.Shape = function(oParagraph)
	{
		this.Init(false);
		let oThis = this;
		oParagraph.CheckRunContent(function(oRun, nStartPos, nEndPos)
		{
			oThis.HandleRun(oRun, nStartPos, nEndPos);
		});
		this.FlushWord();
		this.ApplyAutoSpace(oParagraph);
	};
	CParagraphTextShaper.prototype.ShapeRange = function(oParagraph, oStart, oEnd, isTemporary)
	{
		this.Init(isTemporary);
		let oThis = this;
		oParagraph.CheckRunContent(function(oRun, nStartPos, nEndPos)
		{
			oThis.HandleRun(oRun, nStartPos, nEndPos);
		}, oStart, oEnd);
		this.FlushWord();
		this.ApplyAutoSpace(oParagraph, oStart, oEnd);
	};
	CParagraphTextShaper.prototype.ShapeRun = function(run)
	{
		this.Init(false);
		this.HandleRun(run, 0, run.GetElementsCount());
		this.FlushWord();
		// No auto-space pass here: ShapeRun only reshapes an isolated run (field numbering result), and a
		// paragraph-wide pass would add the gap again to items of runs that were not reshaped.
	};
	CParagraphTextShaper.prototype.ApplyAutoSpace = function(oParagraph, oStart, oEnd)
	{
		let oParaPr = oParagraph.Get_CompiledPr2(false).ParaPr;
		let isDE = oParaPr.AutoSpaceDE !== false;
		let isDN = oParaPr.AutoSpaceDN !== false;
		if (!isDE && !isDN)
			return;

		let hasEastAsian = false;
		let oThis = this;
		oParagraph.CheckRunContent(function(oRun, nStartPos, nEndPos)
		{
			for (let nPos = nStartPos; nPos < nEndPos; ++nPos)
			{
				let oItem = oRun.GetElement(nPos);
				if (oItem.IsText() && !oItem.IsNBSP() && !oItem.IsPdfText()
					&& AscWord.isEastAsianCodePoint(oThis.GetCodePoint(oItem)))
				{
					hasEastAsian = true;
					return true;
				}
			}
			return false;
		}, oStart, oEnd);
		if (!hasEastAsian)
			return;

		let oPrev = null;
		let oPrevRun = null;
		oParagraph.CheckRunContent(function(oRun, nStartPos, nEndPos)
		{
			for (let nPos = nStartPos; nPos < nEndPos; ++nPos)
			{
				let oItem = oRun.GetElement(nPos);
				if (!oItem.IsText() || oItem.IsNBSP() || oItem.IsPdfText())
				{
					oPrev = null;
					continue;
				}
				if (oPrev)
				{
					let nPrevClass = AscWord.getAutoSpaceClass(oThis.GetCodePoint(oPrev));
					let nCurrClass = AscWord.getAutoSpaceClass(oThis.GetCodePoint(oItem));
					let isHit = (AscWord.AUTOSPACE_CLASS.EAST_ASIAN === nPrevClass
						&& ((AscWord.AUTOSPACE_CLASS.LATIN === nCurrClass && isDE)
							|| (AscWord.AUTOSPACE_CLASS.DIGIT === nCurrClass && isDN)))
						|| (AscWord.AUTOSPACE_CLASS.EAST_ASIAN === nCurrClass
							&& ((AscWord.AUTOSPACE_CLASS.LATIN === nPrevClass && isDE)
								|| (AscWord.AUTOSPACE_CLASS.DIGIT === nPrevClass && isDN)));
					if (isHit)
					{
						let nGapEm = AscWord.getAutoSpaceGapEm(nPrevClass, nCurrClass,
							oPrevRun.Get_CompiledPr(false).RFonts.Ascii.Name);
						if (0 === nGapEm)
						{
							oPrev = oItem;
							oPrevRun = oRun;
							continue;
						}
						oPrev.AddAutoSpaceWidth(oPrev.GetFontSize() * nGapEm * AscWord.AUTOSPACE_PT_TO_MM); // font size is in pt, widths in mm
					}
				}
				oPrev = oItem;
				oPrevRun = oRun;
			}
		}, oStart, oEnd);
	};
	CParagraphTextShaper.prototype.HandleRun = function(oRun, nStartPos, nEndPos)
	{
		this.private_CheckRun(oRun);

		for (let nPos = nStartPos; nPos < nEndPos; ++nPos)
		{
			let oItem = oRun.GetElement(nPos);
			if (oItem.IsPdfText())
			{
				this.FlushWord();
				this.private_HandlePdfText(oItem);
			}
			else if (!oItem.IsText())
			{
				this.FlushWord();
				if (oItem.IsSpace())
					this.private_HandleSpace(oItem);
			}
			else if (oItem.IsNBSP())
			{
				this.FlushWord();
				this.private_HandleNBSP(oItem);
			}
			else if (oItem.IsDigit() && this.private_IsReplaceToHindiDigits())
			{
				this.FlushWord();
				this.private_HandleHindiDigit(oItem);
			}
			else
			{
				this.AppendToString(oItem);

				if (oItem.IsSpaceAfter())
					this.FlushWord();
			}
		}
	};
	CParagraphTextShaper.prototype.FlushGrapheme = function(nGrapheme, nWidth, nCodePointsCount, isLigature)
	{
		if (nCodePointsCount <= 0)
			return;
		
		let curIndex = 0;
		
		if (this.IsRtlDirection())
		{
			if (this.BufferIndex - nCodePointsCount < 0)
				return;
			
			this.BufferIndex -= nCodePointsCount;
			curIndex = this.BufferIndex;
		}
		else
		{
			if (this.BufferIndex + nCodePointsCount - 1 >= this.Buffer.length)
				return;
			
			curIndex = this.BufferIndex;
			this.BufferIndex += nCodePointsCount;
		}
		
		let _nWidth = (nWidth + (this.Spacing / this.FontSize)) / nCodePointsCount;
		if (1 === nCodePointsCount)
		{
			this.private_HandleItem(this.Buffer[curIndex], nGrapheme, _nWidth, this.FontSize, this.FontSlot, CODEPOINT_TYPE.BASE);
		}
		else
		{
			if (this.IsRtlDirection())
			{
				this.private_HandleItem(this.Buffer[curIndex], AscFonts.NO_GRAPHEME, _nWidth, this.FontSize, this.FontSlot, isLigature ? CODEPOINT_TYPE.LIGATURE : CODEPOINT_TYPE.BASE);
				this.private_HandleItem(this.Buffer[curIndex + nCodePointsCount - 1], nGrapheme, _nWidth, this.FontSize, this.FontSlot, isLigature ? CODEPOINT_TYPE.LIGATURE_CONTINUE : CODEPOINT_TYPE.COMBINING_MARK);
			}
			else
			{
				this.private_HandleItem(this.Buffer[curIndex], nGrapheme, _nWidth, this.FontSize, this.FontSlot, isLigature ? CODEPOINT_TYPE.LIGATURE : CODEPOINT_TYPE.BASE);
				this.private_HandleItem(this.Buffer[curIndex + nCodePointsCount - 1], AscFonts.NO_GRAPHEME, _nWidth, this.FontSize, this.FontSlot, isLigature ? CODEPOINT_TYPE.LIGATURE_CONTINUE : CODEPOINT_TYPE.COMBINING_MARK);
			}
			
			for (let nIndex = 1; nIndex < nCodePointsCount - 1; ++nIndex)
			{
				this.private_HandleItem(this.Buffer[++curIndex], AscFonts.NO_GRAPHEME, _nWidth, this.FontSize, AscWord.fontslot_ASCII, isLigature ? CODEPOINT_TYPE.LIGATURE_CONTINUE : CODEPOINT_TYPE.COMBINING_MARK);
			}
		}
	};
	/**
	 * Hidden text (w:vanish) takes no room and is not drawn, unless the formatting marks are shown
	 * @param {AscWord.CTextPr} textPr
	 * @returns {boolean}
	 */
	AscWord.IsHiddenText = function(textPr)
	{
		return !!(textPr && textPr.Vanish && !(Asc.editor && Asc.editor.ShowParaMarks));
	};
	CParagraphTextShaper.prototype.private_CheckRun = function(oRun)
	{
		let oRunParent = oRun.GetParent();
		let oTextPr    = oRun.Get_CompiledPr(false);

		if (this.Parent !== oRunParent || !this.IsEqualTextPr(oTextPr))
			this.FlushWord();

		let oForm      = oRun.GetParentForm();
		let isCombForm = oForm && oForm.IsTextForm() && oForm.GetTextFormPr().IsComb();

		this.Paragraph = oRun.GetParagraph();
		this.Parent    = oRunParent;
		this.TextPr    = oTextPr;
		this.Hidden    = AscWord.IsHiddenText(oTextPr);
		this.Spacing   = isCombForm ? 0 : oTextPr.Spacing + this.private_GetDocGridSpacing(oTextPr);
		this.Ligatures = isCombForm || Math.abs(this.Spacing) > 0.001 ? Asc.LigaturesType.None : oTextPr.Ligatures;
		this.AscFont   = oRun.IsUseAscFont(oTextPr);
	};
	/**
	 * East Asian document grid with character pitch (w:docGrid linesAndChars): Word adds charSpace (1/4096 pt) to the
	 * advance of every character, except in runs with snapToGrid=false
	 * @returns {number} extra character spacing in mm
	 */
	CParagraphTextShaper.prototype.private_GetDocGridSpacing = function(oTextPr)
	{
		if (false === oTextPr.SnapToGrid || !this.Paragraph)
			return 0;
		
		if (this.GridParagraph !== this.Paragraph)
		{
			this.GridParagraph = this.Paragraph;
			this.GridSpacing   = 0;
			
			let oSectPr  = this.Paragraph.Get_SectPr();
			let oDocGrid = oSectPr ? oSectPr.GetDocGrid() : undefined;
			if (oDocGrid && oDocGrid.IsChars() && oDocGrid.CharSpace)
				this.GridSpacing = oDocGrid.CharSpace / 4096 * 25.4 / 72;
		}
		return this.GridSpacing;
	};
	CParagraphTextShaper.prototype.private_HandleNBSP = function(oItem)
	{
		let oFontInfo = this.TextPr.GetFontInfo(AscWord.fontslot_ASCII);
		let nGrapheme = AscCommon.g_oTextMeasurer.GetGraphemeByUnicode(0x00B0, oFontInfo.Name, oFontInfo.Style);
		let nSpace    = AscCommon.g_oTextMeasurer.GetGraphemeByUnicode(0x0020, oFontInfo.Name, oFontInfo.Style);
		this.private_HandleItem(oItem, nGrapheme, AscFonts.GetGraphemeWidth(nSpace), oFontInfo.Size, AscWord.fontslot_ASCII, false, false, false);
	};
	CParagraphTextShaper.prototype.private_HandlePdfText = function(item)
	{
		let fontInfo = this.TextPr.GetFontInfo(AscWord.fontslot_ASCII);
		let gid = item.GetGid();
		
		let grapheme;
		if (gid)
			grapheme = AscCommon.g_oTextMeasurer.GetGraphemeByGid(gid, fontInfo.Name, fontInfo.Style, item.GetCodePoint());
		else
			grapheme = AscCommon.g_oTextMeasurer.GetGraphemeByUnicode(item.GetCodePoint(), fontInfo.Name, fontInfo.Style);
		
		let width = AscFonts.GetGraphemeWidth(grapheme);
		
		item.SetGrapheme(grapheme);
		item.SetMetrics(fontInfo.Size, AscWord.fontslot_ASCII, this.TextPr);
		item.SetWidth(width, this.TextPr, width);
		
		if (item.IsText())
			item.SetCodePointType(AscWord.CODEPOINT_TYPE.BASE);
	};
	CParagraphTextShaper.prototype.private_HandleItem = function(oItem, nGrapheme, nWidth, nFontSize, nFontSlot, nCodePointType)
	{
		if (this.Hidden)
			nWidth = 0;

		if (this.Temporary)
		{
			oItem.ResetTemporaryGrapheme();
			if (nGrapheme !== oItem.GetGrapheme()
				|| nCodePointType !== oItem.GetCodePointType()
				|| Math.abs(nWidth - oItem.GetMeasuredWidth()) > 0.001)
			{
				oItem.SetTemporaryGrapheme(nGrapheme);
				oItem.SetTemporaryCodePointType(nCodePointType);
				oItem.SetTemporaryWidth(nWidth);
			}
		}
		else
		{
			oItem.SetGrapheme(nGrapheme);
			oItem.SetMetrics(nFontSize, nFontSlot, this.TextPr);
			oItem.SetCodePointType(nCodePointType);
			oItem.SetWidth(nWidth);
		}
	};
	CParagraphTextShaper.prototype.private_HandleSpace = function(item)
	{
		let codePoint = this.MaskSymbol ? this.MaskSymbol : item.GetCodePoint();
		
		let fontInfo = this.TextPr.GetFontInfo(AscWord.fontslot_ASCII);
		let grapheme = AscCommon.g_oTextMeasurer.GetGraphemeByUnicode(codePoint, fontInfo.Name, fontInfo.Style);
		
		let width   = AscFonts.GetGraphemeWidth(grapheme);
		let enWidth = getEastAsiaEnWidth(fontInfo.Name, fontInfo.Style);
		
		item.SetGrapheme(this.MaskSymbol ? grapheme : AscFonts.NO_GRAPHEME);
		item.SetMetrics(fontInfo.Size, AscWord.fontslot_ASCII, this.TextPr);
		if (this.Hidden)
			width = enWidth = 0;
		item.SetWidth(width, this.TextPr, enWidth);
	};
	CParagraphTextShaper.prototype.IsEqualTextPr = function(oTextPr)
	{
		// Here we do not use the standard CTextPr.IsEqual function, because it compares for full
		// match of the objects, and we are interested only in the match of the settings that do not interfere with text assembly

		if (!oTextPr || !this.TextPr)
			return false;

		let t = this.TextPr;

		return (t.Bold === oTextPr.Bold
			&& t.BoldCS === oTextPr.BoldCS
			&& t.Italic === oTextPr.Italic
			&& t.ItalicCS === oTextPr.ItalicCS
			&& IsEqualNullableFloatNumbers(t.FontSize, oTextPr.FontSize)
			&& IsEqualNullableFloatNumbers(t.FontSizeCS, oTextPr.FontSizeCS)
			&& t.VertAlign === oTextPr.VertAlign
			&& IsEqualNullableFloatNumbers(t.Spacing, oTextPr.Spacing)
			&& t.SmallCaps === oTextPr.SmallCaps
			&& t.Position === oTextPr.Position
			&& t.CS === oTextPr.CS
			&& t.RTL === oTextPr.RTL
			&& t.Vanish === oTextPr.Vanish
			&& t.Ligatures === oTextPr.Ligatures
			&& t.SnapToGrid === oTextPr.SnapToGrid
			&& t.RFonts.IsEqualSlot(oTextPr.RFonts, this.FontSlot));
	};
	CParagraphTextShaper.prototype.GetTextScript = function(nUnicode)
	{
		// TODO: Remove it after implementing bigi algorithm
		// Check bugs 66317, 66435
		if (0x060C <= nUnicode && nUnicode <= 0x074A)
			return AscFonts.HB_SCRIPT.HB_SCRIPT_ARABIC;
		
		let script = AscFonts.hb_get_script_by_unicode(nUnicode);
		if (AscFonts.HB_SCRIPT.HB_SCRIPT_COMMON === script && this.TextPr && this.TextPr.CS)
			return AscFonts.HB_SCRIPT.HB_SCRIPT_INHERITED;
		
		return script;
	};
	CParagraphTextShaper.prototype.ShapeRunTextItem = function(item, textPr)
	{
		let fontSlot = item.GetFontSlot(textPr);
		let fontInfo = textPr.GetFontInfo(fontSlot);
		let grapheme = AscCommon.g_oTextMeasurer.GetGraphemeByUnicode(item.GetCodePoint(), fontInfo.Name, fontInfo.Style);
		item.SetGrapheme(grapheme);
		item.SetMetrics(fontInfo.Size, fontSlot, textPr);
		item.SetCodePointType(CODEPOINT_TYPE.BASE);
		item.SetWidth(AscFonts.GetGraphemeWidth(grapheme));
	};
	CParagraphTextShaper.prototype.private_IsReplaceToHindiDigits = function()
	{
		if (this.MaskSymbol)
			return false;

		if (Asc.editor && Asc.editor.isPdfEditor())
		{
			let oParent = this.Paragraph.GetParent();
			if (oParent.ParentPDF && oParent.ParentPDF.IsForm())
				return oParent.ParentPDF.IsHindiDigits();

			return false;
		}

		let logicDocument = this.Paragraph ? this.Paragraph.GetLogicDocument() : undefined;
		return (logicDocument
			&& logicDocument.IsDocumentEditor()
			&& Asc.c_oNumeralType.hindi === logicDocument.GetNumeralType());
	};
	CParagraphTextShaper.prototype.private_HandleHindiDigit = function(oItem)
	{
		let oFontInfo = this.TextPr.GetFontInfo(AscWord.fontslot_ASCII);
		let nGrapheme = AscCommon.g_oTextMeasurer.GetGraphemeByUnicode(oItem.GetCodePoint() + (0x0660 - 0x0030), oFontInfo.Name, oFontInfo.Style);
		this.private_HandleItem(oItem, nGrapheme, AscFonts.GetGraphemeWidth(nGrapheme), oFontInfo.Size, AscWord.fontslot_ASCII, false, false, false);
	};
	CParagraphTextShaper.prototype.SetMaskSymbol = function(maskSymbol)
	{
		if (typeof maskSymbol === 'string')
			this.MaskSymbol = maskSymbol.codePointAt(0);
		else if (!isNaN(maskSymbol))
			this.MaskSymbol = maskSymbol;
		else
			this.MaskSymbol = null;
	};
	CParagraphTextShaper.prototype.GetMaskSymbol = function()
	{
		if (typeof maskSymbol === 'string')
			this.MaskSymbol = maskSymbol.codePointAt(0);
		else if (!isNaN(maskSymbol))
			this.MaskSymbol = maskSymbol;
		else
			this.MaskSymbol = null;
	};
	
	let enWidth = {};
	function getEastAsiaEnWidth(fontName, fontStyle)
	{
		if (!enWidth[fontName])
			enWidth[fontName] = {};
		
		if (undefined !== enWidth[fontName][fontStyle])
			return enWidth[fontName][fontStyle];
		
		function getWidth(codePoint, flags)
		{
			let grapheme = AscCommon.g_oTextMeasurer.GetGraphemeByUnicode(codePoint, fontName, fontStyle);
			if (AscFonts.NO_GRAPHEME === grapheme)
				return 0;
			
			let fontId = AscFonts.GetGraphemeFontId(grapheme);
			let fName  = AscFonts.GetFontNameByFontId(fontId);
			let fStyle = AscFonts.GetFontStyleByFontId(fontId);
			
			let info = AscCommon.g_oTextMeasurer.GetFontBySymbol(codePoint, null, false);
			let fontFace = info.Font && info.Font && info.Font.m_pFaceInfo ? info.Font.m_pFaceInfo : null;
			if (info.CodePoint !== codePoint
				|| !fontFace
				|| fName !== fontFace.family_name
				|| fStyle !== fontStyle
				|| 0 === (fontFace.os2_ulCodePageRange1 & flags))
				return 0;
			
			return AscFonts.GetGraphemeWidth(grapheme) / 2;
		}

		function getProbeWidth(codePoint, flags)
		{
			let picker = AscFonts.FontPickerByCharacter;
			if (!picker)
				return getWidth(codePoint, flags);

			// This Hangul lookup measures a metric; it is not document content.
			picker.__elixirEastAsiaWidthProbe = (picker.__elixirEastAsiaWidthProbe || 0) + 1;
			try
			{
				return getWidth(codePoint, flags);
			}
			finally
			{
				picker.__elixirEastAsiaWidthProbe--;
			}
		}
		
		let w = getWidth(0xE400, 0x160000); // (1 << 17) | (1 << 18) | (1 << 20);
		if (0 !== w)
			return w;
		
		w = getProbeWidth(0xAC00, 0x280000); // (1 << 19) | (1 << 21);
		w = 0 !== w ? w : 25.4 / 72 / 2;
		enWidth[fontName][fontStyle] = w;
		return w;
	}
	
	//--------------------------------------------------------export----------------------------------------------------
	window['AscWord'] = window['AscWord'] || {};
	window['AscWord'].CODEPOINT_TYPE      = CODEPOINT_TYPE;
	window['AscWord'].ParagraphTextShaper = new CParagraphTextShaper();
	window['AscWord'].stringShaper        = new AscFonts.StringShaper();

})(window);
