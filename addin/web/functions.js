// Pollis in Excel: the worksheet functions =JL.EVAL, =JL.CALL and those registered in Julia with `excel`.
// Each sends its arguments to the Julia server that served this file, and returns its answer as rows.

/**
 * The latest error of each cell, newest first. Excel for Mac does not show a function's own message, so the
 * pane lists them; a cell's error goes once the cell calculates without one.
 */
const recentErrors = [];
let onRecentErrorsChange = undefined;

function noteResult(invocation, message) {
	const cell = invocation && invocation.address || '';
	const index = recentErrors.findIndex(e => e.cell === cell);
	if (index >= 0) {
		recentErrors.splice(index, 1);
	}
	if (message) {
		recentErrors.unshift({ cell, message, time: new Date() });
		recentErrors.length = Math.min(recentErrors.length, 20);
	}
	if (index >= 0 || message) {
		onRecentErrorsChange?.();
	}
}

function fail(invocation, code, message) {
	noteResult(invocation, message);
	return new CustomFunctions.Error(code, message);
}

async function julia(path, body, invocation) {
	let response;
	try {
		response = await fetch(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
	} catch (e) {
		throw fail(invocation, CustomFunctions.ErrorCode.notAvailable, 'Julia is not answering: run serve() of PollisExcel in Julia.');
	}
	const answer = await response.json();
	if (!answer.ok) {
		throw fail(invocation, CustomFunctions.ErrorCode.invalidValue, answer.error);
	}
	noteResult(invocation, undefined);
	return answer.value;
}

/** =JL.EVAL(code) */
async function evalJulia(code, invocation) {
	if (typeof code !== 'string') {
		throw fail(invocation, CustomFunctions.ErrorCode.invalidValue, 'JL.EVAL takes Julia code as text, such as "sqrt(2)". To pass a cell to a Julia function, use JL.CALL with the name of the function and the cell.');
	}
	return julia('/eval', { code }, invocation);
}

/** =JL.CALL(name, arguments...) */
async function callJulia(name, args, invocation) {
	return julia('/call', { name, args: args || [] }, invocation);
}

CustomFunctions.associate('EVAL', evalJulia);
CustomFunctions.associate('CALL', callJulia);

/**
 * The functions registered in Julia, each called by its own name; the server appends the call with their ids and
 * numbers of arguments. Excel passes an invocation object after a function's own arguments, which is left out.
 */
function associateUserFunctions(functions) {
	for (const { id, arity } of functions) {
		CustomFunctions.associate(id, (...args) => julia('/call', { name: id, args: args.slice(0, arity) }, args[arity]));
	}
}
