// Pollis in Excel: the worksheet functions =JL.EVAL, =JL.CALL and those registered in Julia with `excel`.
// Each sends its arguments to the Julia server that served this file, and returns its answer as rows. The calls
// Excel makes in one recalculation go together, in one request, rather than one request a cell.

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

/** How long the calls of a recalculation are gathered, in milliseconds: Excel starts them one after another. */
const GATHER_MS = 15;

/** The most calls in one request, so that the first cells get their values while Julia computes the others. */
const MOST_CALLS = 200;

/** The calls waiting to be sent, each with its cell and how to settle its formula. */
let waiting = [];
let sendTimer = undefined;

/**
 * Sends a call to Julia with the others of the same recalculation: `{ code }` for JL.EVAL, `{ name, args }` for
 * JL.CALL and the registered functions. Resolves with the rows of its value.
 */
function julia(call, invocation) {
	return new Promise((resolve, reject) => {
		waiting.push({ call, invocation, resolve, reject });
		if (waiting.length >= MOST_CALLS) {
			sendWaiting();
		} else if (sendTimer === undefined) {
			sendTimer = setTimeout(sendWaiting, GATHER_MS);
		}
	});
}

async function sendWaiting() {
	clearTimeout(sendTimer);
	sendTimer = undefined;
	const batch = waiting;
	waiting = [];
	let answers;
	try {
		const response = await fetch('/batch', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ calls: batch.map(c => c.call) }) });
		if (!response.ok) {
			const message = await response.text();
			batch.forEach(c => c.reject(fail(c.invocation, CustomFunctions.ErrorCode.invalidValue, message)));
			return;
		}
		answers = (await response.json()).answers;
	} catch (e) {
		batch.forEach(c => c.reject(fail(c.invocation, CustomFunctions.ErrorCode.notAvailable, 'Julia is not answering: run serve() of PollisSpreadsheets in Julia.')));
		return;
	}
	batch.forEach((c, i) => {
		const answer = answers[i];
		if (answer.ok) {
			noteResult(c.invocation, undefined);
			c.resolve(answer.value);
		} else {
			c.reject(fail(c.invocation, CustomFunctions.ErrorCode.invalidValue, answer.error));
		}
	});
}

/** =JL.EVAL(code) */
async function evalJulia(code, invocation) {
	if (typeof code !== 'string') {
		throw fail(invocation, CustomFunctions.ErrorCode.invalidValue, 'JL.EVAL takes Julia code as text, such as "sqrt(2)". To pass a cell to a Julia function, use JL.CALL with the name of the function and the cell.');
	}
	return julia({ code }, invocation);
}

/** =JL.CALL(name, arguments...) */
async function callJulia(name, args, invocation) {
	return julia({ name, args: args || [] }, invocation);
}

CustomFunctions.associate('EVAL', evalJulia);
CustomFunctions.associate('CALL', callJulia);

/**
 * The functions registered in Julia, each called by its own name; the server appends the call with their ids and
 * numbers of arguments. Excel passes an invocation object after a function's own arguments, which is left out.
 */
function associateUserFunctions(functions) {
	for (const { id, arity } of functions) {
		CustomFunctions.associate(id, (...args) => julia({ name: id, args: args.slice(0, arity) }, args[arity]));
	}
}
