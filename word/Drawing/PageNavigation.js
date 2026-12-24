/*
 * (c) Copyright Ascensio System SIA 2010-2024
 *
 * This program is a free software product; you can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Section 7(a) of the GNU Affero General
 * Public License version 3.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.
 */

"use strict";

(function(window)
{
	const PageNavigation = {};

	PageNavigation.calculateMultipageZoom = function(options)
	{
		const viewportWidth  = options.viewportWidth;
		const viewportHeight = options.viewportHeight;
		const pageWidthMm    = options.pageWidthMm;
		const pageHeightMm   = options.pageHeightMm;
		const horizontalGap  = options.horizontalGapPx || 0;
		const verticalGap    = options.verticalPaddingPx === undefined ? 10 : options.verticalPaddingPx;
		const horizontalPad  = options.horizontalPaddingPx === undefined ? 10 : options.horizontalPaddingPx;
		const mmToPix        = options.mmToPix;

		if (viewportWidth <= 0 || viewportHeight <= 0 || pageWidthMm <= 0 ||
			pageHeightMm <= 0 || mmToPix <= 0)
		{
			return 100;
		}

		const widthZoom = function(pageCount)
		{
			return 100 * (viewportWidth - horizontalPad - (pageCount - 1) * horizontalGap) /
				(pageCount * pageWidthMm * mmToPix);
		};
		const heightZoom = 100 * (viewportHeight - verticalGap) / (pageHeightMm * mmToPix);

		let pageCount = 2;
		if (Math.min(widthZoom(3), heightZoom) >= 40)
			pageCount = 3;

		let zoom = Math.min(widthZoom(pageCount), heightZoom) - 0.5;
		zoom = parseInt(zoom, 10);
		return Math.max(5, Math.min(500, zoom));
	};

	PageNavigation.getNextStop = function(options)
	{
		const pageTops    = options.pageTops || [];
		const current     = options.currentScroll || 0;
		const viewHeight  = options.viewHeight || 0;
		const isPageUp    = options.direction < 0;
		const snapToTop   = !!options.snapToPageTop;

		if (0 === pageTops.length || viewHeight <= 0)
			return current;

		if (isPageUp)
		{
			if (snapToTop)
			{
				for (let i = pageTops.length - 1; i >= 0; i--)
				{
					if (pageTops[i] < current)
						return pageTops[i];
				}
				return 0;
			}

			const target = current - viewHeight;
			for (let i = 0; i < pageTops.length; i++)
			{
				if (pageTops[i] >= target && pageTops[i] < current)
					return pageTops[i];
			}
			return Math.max(0, target);
		}

		if (snapToTop)
		{
			for (let i = 0; i < pageTops.length; i++)
			{
				if (pageTops[i] > current)
					return pageTops[i];
			}
			return current;
		}

		const target = current + viewHeight;
		let stop = target;
		for (let i = 0; i < pageTops.length; i++)
		{
			if (pageTops[i] > current && pageTops[i] <= target)
				stop = pageTops[i];
		}
		return stop;
	};

	window.AscCommon = window.AscCommon || {};
	window.AscCommon.PageNavigation = PageNavigation;
})(window);
