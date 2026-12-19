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

(/**
 * @param {Window} window
 * @param {undefined} undefined
 */
function (window, undefined) {
	var cErrorType = AscCommonExcel.cErrorType;
	var cNumber = AscCommonExcel.cNumber;
	var cString = AscCommonExcel.cString;
	var cBool = AscCommonExcel.cBool;
	var cError = AscCommonExcel.cError;
	var cArea = AscCommonExcel.cArea;
	var cArea3D = AscCommonExcel.cArea3D;
	var cEmpty = AscCommonExcel.cEmpty;
	var cArray = AscCommonExcel.cArray;
	var cRef = AscCommonExcel.cRef;
	var cRef3D = AscCommonExcel.cRef3D;
	var cBaseFunction = AscCommonExcel.cBaseFunction;
	var cFormulaFunctionGroup = AscCommonExcel.cFormulaFunctionGroup;
	var cElementType = AscCommonExcel.cElementType;
	var argType = Asc.c_oAscFormulaArgumentType;

	cFormulaFunctionGroup['Logical'] = cFormulaFunctionGroup['Logical'] || [];
	cFormulaFunctionGroup['Logical'].push(cAND, cFALSE, cIF, cIFERROR, cIFNA, cIFS, cLAMBDA, cLET, cNOT, cOR, cSWITCH, cTRUE, cXOR);

	/**
	 * @constructor
	 * @extends {AscCommonExcel.cBaseFunction}
	 */
	function cAND() {
	}

	//***array-formula***
	cAND.prototype = Object.create(cBaseFunction.prototype);
	cAND.prototype.constructor = cAND;
	cAND.prototype.name = 'AND';
	cAND.prototype.argumentsMin = 1;
	cAND.prototype.returnValueType = AscCommonExcel.cReturnFormulaType.array;
	cAND.prototype.argumentsType = [[argType.logical]];
	cAND.prototype.enabledToSingle = {"*": true};
	function collectLogicalArguments(arg) {
		const values = [];
		let error;

		const addValue = function (elem, isRange) {
			if (elem instanceof cError) {
				error = elem;
			} else if (elem instanceof cEmpty) {
				if (!isRange) {
					values.push(false);
				}
			} else if (elem instanceof cString) {
				if (!isRange) {
					error = new cError(cErrorType.wrong_value_type);
				}
			} else {
				const boolValue = elem.tocBool();
				if (boolValue instanceof cError) {
					error = boolValue;
				} else {
					values.push(boolValue.value);
				}
			}
		};

		for (let i = 0; i < arg.length; i++) {
			const argI = arg[i];
			if (argI instanceof cArea || argI instanceof cArea3D) {
				argI.getValue().forEach(function (elem) {
					addValue(elem, true);
				});
			} else if (argI instanceof cArray) {
				argI.foreach(function (elem) {
					addValue(elem, true);
				});
			} else if (argI instanceof cRef || argI instanceof cRef3D) {
				addValue(argI.getValue(), true);
			} else {
				addValue(argI, false);
			}
			if (error) {
				return {values: values, error: error};
			}
		}

		return {values: values, error: error};
	}

	cAND.prototype.Calculate = function (arg) {
		const collected = collectLogicalArguments(arg);
		if (collected.error) {
			return collected.error;
		}
		if (collected.values.length === 0) {
			return new cError(cErrorType.wrong_value_type);
		}
		return new cBool(collected.values.every(function (value) { return value; }));
	};

	/**
	 * @constructor
	 * @extends {AscCommonExcel.cBaseFunction}
	 */
	function cFALSE() {
	}

	//***array-formula***
	cFALSE.prototype = Object.create(cBaseFunction.prototype);
	cFALSE.prototype.constructor = cFALSE;
	cFALSE.prototype.name = 'FALSE';
	cFALSE.prototype.argumentsMax = 0;
	cFALSE.prototype.argumentsType = null;
	cFALSE.prototype.Calculate = function () {
		return new cBool(false);
	};

	/**
	 * @constructor
	 * @extends {AscCommonExcel.cBaseFunction}
	 */
	function cIF() {
	}

	//***array-formula***
	cIF.prototype = Object.create(cBaseFunction.prototype);
	cIF.prototype.constructor = cIF;
	cIF.prototype.name = 'IF';
	cIF.prototype.argumentsMin = 2;
	cIF.prototype.argumentsMax = 3;
	cIF.prototype.numFormat = AscCommonExcel.cNumFormatNone;
	cIF.prototype.argumentsType = [argType.logical, argType.any, argType.any];
	cIF.prototype.arrayIndexes = {1: 1, 2: 1};
	cIF.prototype.getArrayIndex = function (index, type, args) {
		let res = false;

		//TODO need recheck
		if (args && args[0].type === cElementType.array) {
			return false;
		}

		if (type === cElementType.array) {
			return false;
		}
		if (this.arrayIndexes) {
			res = this.arrayIndexes[index];
		}
		return res;
	};
	cIF.prototype.enabledToSingle = {"1": true, "2": true};
	cIF.prototype.Calculate = function (arg) {
		var arg0 = arg[0], arg1 = arg[1], arg2 = arg[2];

		if (arg0 instanceof cArray) {
			arg0 = arg0.getElement(0);
		}
		if (arg1 instanceof cArray) {
			arg1 = arg1.getElement(0);
		}
		if (arg2 instanceof cArray) {
			arg2 = arg2.getElement(0);
		}

		arg0 = arg0.tocBool();
		if (arg0 instanceof cError) {
			return arg0;
		} else if (arg0 instanceof cString) {
			return new cError(cErrorType.wrong_value_type);
		} else if (arg0.value) {
			return arg1 ? arg1 instanceof cEmpty ? new cNumber(0) : arg1 : new cBool(true);
		} else {
			return arg2 ? arg2 instanceof cEmpty ? new cNumber(0) : arg2 : new cBool(false);
		}
	};

	/**
	 * @constructor
	 * @extends {AscCommonExcel.cBaseFunction}
	 */
	function cIFERROR() {
	}

	//***array-formula***
	cIFERROR.prototype = Object.create(cBaseFunction.prototype);
	cIFERROR.prototype.constructor = cIFERROR;
	cIFERROR.prototype.name = 'IFERROR';
	cIFERROR.prototype.argumentsMin = 2;
	cIFERROR.prototype.argumentsMax = 2;
	cIFERROR.prototype.argumentsType = [argType.any, argType.any];
	cIFERROR.prototype.enabledToSingle = {"1": true};
	cIFERROR.prototype.Calculate = function (arg) {
		var arg0 = arg[0];
		if (arg0 instanceof cArray) {
			arg0 = arg0.getElement(0);
		}
		if (arg0 instanceof AscCommonExcel.cRef || arg0 instanceof AscCommonExcel.cRef3D) {
			arg0 = arg0.getValue();
		}
		if (arg0 instanceof cArea || arg0 instanceof cArea3D) {
			arg0 = arg0.cross(arguments[1]);
		}

		if (arg0 instanceof cError) {
			return arg[1] instanceof cArray ? arg[1].getElement(0) : arg[1];
		} else {
			return arg[0];
		}
	};

	/**
	 * @constructor
	 * @extends {AscCommonExcel.cBaseFunction}
	 */
	function cIFNA() {
	}

	//***array-formula***
	cIFNA.prototype = Object.create(cBaseFunction.prototype);
	cIFNA.prototype.constructor = cIFNA;
	cIFNA.prototype.name = 'IFNA';
	cIFNA.prototype.argumentsMin = 2;
	cIFNA.prototype.argumentsMax = 2;
	cIFNA.prototype.isXLFN = true;
	cIFNA.prototype.argumentsType = [argType.any, argType.any];
	cIFNA.prototype.enabledToSingle = {"1": true};
	cIFNA.prototype.Calculate = function (arg) {
		var arg0 = arg[0];
		if (arg0 instanceof cArray) {
			arg0 = arg0.getElement(0);
		}
		if (arg0 instanceof AscCommonExcel.cRef || arg0 instanceof AscCommonExcel.cRef3D) {
			arg0 = arg0.getValue();
		}
		if (arg0 instanceof cArea || arg0 instanceof cArea3D) {
			arg0 = arg0.cross(arguments[1]);
		}

		if (arg0 instanceof cError && cErrorType.not_available === arg0.errorType) {
			return arg[1] instanceof cArray ? arg[1].getElement(0) : arg[1];
		} else {
			return arg[0];
		}
	};

	/**
	 * @constructor
	 * @extends {AscCommonExcel.cBaseFunction}
	 */
	function cIFS() {
	}

	//***array-formula***
	cIFS.prototype = Object.create(cBaseFunction.prototype);
	cIFS.prototype.constructor = cIFS;
	cIFS.prototype.name = 'IFS';
	cIFS.prototype.argumentsMin = 2;
	cIFS.prototype.isXLFN = true;
	cIFS.prototype.argumentsType = [[argType.logical, argType.any]];
	cIFS.prototype.enabledToSingle = {"odd": true};
	cIFS.prototype.Calculate = function (arg) {
		var oArguments = this._prepareArguments(arg, arguments[1], true);
		var argClone = oArguments.args;

		var res = null;
		for (var i = 0; i < arg.length; i++) {
			var argN = argClone[i];
			if (cElementType.error === argN.type) {
				res = argN;
				break;
			} else if (cElementType.string === argN.type) {
				res = new cError(cErrorType.wrong_value_type);
				break;
			} else if (cElementType.number === argN.type || cElementType.bool === argN.type) {
				if (!argClone[i + 1]) {
					res = new cError(cErrorType.not_available);
					break;
				}

				argN = argN.tocBool();
				if (true === argN.value) {
					res = argClone[i + 1];
					break;
				}
			}
			if (i === arg.length - 1) {
				res = new cError(cErrorType.not_available);
				break;
			}
			i++;
		}

		if (null === res) {
			return new cError(cErrorType.not_available);
		}

		return res;
	};

	/**
	 * @constructor
	 * @extends {AscCommonExcel.cBaseFunction}
	 */
	function cNOT() {
	}

	//***array-formula***
	cNOT.prototype = Object.create(cBaseFunction.prototype);
	cNOT.prototype.constructor = cNOT;
	cNOT.prototype.name = 'NOT';
	cNOT.prototype.argumentsMin = 1;
	cNOT.prototype.argumentsMax = 1;
	cNOT.prototype.argumentsType = [argType.logical];
	cNOT.prototype.Calculate = function (arg) {
		var arg0 = arg[0];
		if (arg0 instanceof cArray) {
			arg0 = arg0.getElement(0);
		}

		if (arg0 instanceof cArea || arg0 instanceof cArea3D) {
			arg0 = arg0.cross(arguments[1]);
		}

		if (arg0 instanceof cString) {
			var res = arg0.tocBool();
			if (res instanceof cString) {
				return new cError(cErrorType.wrong_value_type);
			} else {
				return new cBool(!res.value);
			}
		} else if (arg0 instanceof cError) {
			return arg0;
		} else {
			return new cBool(!arg0.tocBool().value);
		}
	};

	/**
	 * @constructor
	 * @extends {AscCommonExcel.cBaseFunction}
	 */
	function cOR() {
	}

	//***array-formula***
	cOR.prototype = Object.create(cBaseFunction.prototype);
	cOR.prototype.constructor = cOR;
	cOR.prototype.name = 'OR';
	cOR.prototype.argumentsMin = 1;
	cOR.prototype.returnValueType = AscCommonExcel.cReturnFormulaType.array;
	cOR.prototype.argumentsType = [[argType.logical]];
	cOR.prototype.enabledToSingle = {"*": true};
	cOR.prototype.Calculate = function (arg) {
		const collected = collectLogicalArguments(arg);
		if (collected.error) {
			return collected.error;
		}
		if (collected.values.length === 0) {
			return new cError(cErrorType.wrong_value_type);
		}
		return new cBool(collected.values.some(function (value) { return value; }));
	};

	/**
	 * @constructor
	 * @extends {AscCommonExcel.cBaseFunction}
	 */
	function cSWITCH() {
	}

	//***array-formula***
	cSWITCH.prototype = Object.create(cBaseFunction.prototype);
	cSWITCH.prototype.constructor = cSWITCH;
	cSWITCH.prototype.name = 'SWITCH';
	cSWITCH.prototype.argumentsMin = 3;
	cSWITCH.prototype.argumentsMax = 126;
	cSWITCH.prototype.isXLFN = true;
	cSWITCH.prototype.argumentsType = [argType.any, argType.any, argType.any, [argType.any, argType.any]];
	cSWITCH.prototype.enabledToSingle = {"evenFrom2": true};
	cSWITCH.prototype.Calculate = function (arg) {
		var oArguments = this._prepareArguments(arg, arguments[1], true);
		var argClone = oArguments.args;

		var argError;
		// only the value and the cases compared before the match count: an unused result or default can be an error
		if (argError = this._checkErrorArg([argClone[0]])) {
			return argError;
		}

		var arg0 = argClone[0].getValue();
		if (cElementType.cell === argClone[0].type || cElementType.cell3D === argClone[0].type) {
			arg0 = arg0.getValue()
		}


		var res = null;
		for (var i = 1; i < argClone.length; i++) {
			var argN = argClone[i].getValue();
			if (cElementType.cell === argClone[i].type || cElementType.cell3D === argClone[i].type) {
				argN = argN.getValue();
			}
			if (i < argClone.length - 1 && (argError = this._checkErrorArg([argClone[i]]))) {
				return argError;
			}
			if (arg0 === argN && i < argClone.length - 1) {
				res = argClone[i + 1];
				break;
			}
			if (i === argClone.length - 1) {
				res = argClone[i];
			}
			i++;
		}

		if (null === res) {
			return new cError(cErrorType.not_available);
		}

		return res;
	};

	/**
	 * @constructor
	 * @extends {AscCommonExcel.cBaseFunction}
	 */
	function cTRUE() {
	}

	//***array-formula***
	cTRUE.prototype = Object.create(cBaseFunction.prototype);
	cTRUE.prototype.constructor = cTRUE;
	cTRUE.prototype.name = 'TRUE';
	cTRUE.prototype.argumentsMax = 0;
	cTRUE.prototype.argumentsType = null;
	cTRUE.prototype.Calculate = function () {
		return new cBool(true);
	};

	/**
	 * @constructor
	 * @extends {AscCommonExcel.cBaseFunction}
	 */
	function cXOR() {
	}

	//***array-formula***
	cXOR.prototype = Object.create(cBaseFunction.prototype);
	cXOR.prototype.constructor = cXOR;
	cXOR.prototype.name = 'XOR';
	cXOR.prototype.argumentsMin = 1;
	cXOR.prototype.argumentsMax = 254;
	cXOR.prototype.isXLFN = true;
	cXOR.prototype.returnValueType = AscCommonExcel.cReturnFormulaType.array;
	cXOR.prototype.argumentsType = [[argType.logical]];
	cXOR.prototype.enabledToSingle = {"*": true};
	cXOR.prototype.Calculate = function (arg) {
		const collected = collectLogicalArguments(arg);
		if (collected.error) {
			return collected.error;
		}
		if (collected.values.length === 0) {
			return new cError(cErrorType.wrong_value_type);
		}
		return new cBool(collected.values.filter(function (value) { return value; }).length % 2 === 1);
	};

	function cLET() {
	}

	cLET.prototype = Object.create(cBaseFunction.prototype);
	cLET.prototype.constructor = cLET;
	cLET.prototype.name = 'LET';
	cLET.prototype.argumentsMin = 3;
	cLET.prototype.argumentsMax = 253;
	cLET.prototype.isXLFN = true;
	cLET.prototype.argumentsType = [[argType.any]];
	cLET.prototype.Calculate = function () {
		return new AscCommonExcel.cError(AscCommonExcel.cErrorType.wrong_value_type);
	};

	function cLAMBDA() {
	}

	cLAMBDA.prototype = Object.create(cBaseFunction.prototype);
	cLAMBDA.prototype.constructor = cLAMBDA;
	cLAMBDA.prototype.name = 'LAMBDA';
	cLAMBDA.prototype.argumentsMin = 1;
	cLAMBDA.prototype.argumentsMax = 254;
	cLAMBDA.prototype.isXLFN = true;
	cLAMBDA.prototype.argumentsType = [[argType.any]];
	cLAMBDA.prototype.Calculate = function () {
		return new AscCommonExcel.cError(AscCommonExcel.cErrorType.array_not_calc);
	};
})(window);
