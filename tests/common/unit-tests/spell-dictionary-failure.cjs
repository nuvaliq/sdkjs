const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const vm = require("node:vm");

const languages = {
	1033: "en_US",
	1049: "ru_RU",
	1031: "de_DE",
	1036: "fr_FR",
	1040: "it_IT",
	1045: "pl_PL",
	1038: "hu_HU",
	1025: "ar",
	10241: "ar"
};
const enginePath = path.resolve(__dirname, "../../../common/spell/spell");
const workerMarker = "self.spellchecker = null;";

function createWorker(source, options = {})
{
	const requests = [];
	const aborts = [];
	const timers = [];
	const answers = [];
	const calls = [];
	const registered = new Set();
	let now = options.initialNow ?? 0;

	const heap = Buffer.alloc(8192);
	let allocated = 1024;
	let activeLanguage;
	const alloc = (length) => {
		const pointer = allocated;
		allocated += length;
		assert.ok(allocated <= heap.length);
		return pointer;
	};
	const read = (pointer) => heap.toString("utf8", pointer, heap.indexOf(0, pointer));
	const module = {
		HEAP8: heap,
		_Spellchecker_Create: () => 1,
		_Spellchecker_Malloc: alloc,
		_Spellchecker_Free() {},
		_Spellchecker_AddDictionary(engine, name) {
			const file = read(name);
			assert.ok(!registered.has(file), file);
			registered.add(file);
			calls.push(["add", file]);
		},
		_Spellchecker_RemoveDicrionary(engine, name) {
			assert.ok(registered.delete(read(name)));
		},
		_Spellchecker_RemoveEngine() {},
		_Spellchecker_Load(engine, aff, dic) {
			assert.ok(registered.has(read(aff)), read(aff));
			assert.ok(registered.has(read(dic)), read(dic));
			activeLanguage = read(aff).split(".")[0];
			calls.push(["load", activeLanguage]);
			return 1;
		},
		_Spellchecker_Spell(engine, word) {
			const text = read(word);
			calls.push(["spell", activeLanguage, text]);
			return text === "correct" ? 1 : 0;
		},
		_Spellchecker_Suggest(engine, word) {
			calls.push(["suggest", activeLanguage, read(word)]);
			const suggestion = Buffer.from(read(word).toUpperCase());
			heap.writeInt32LE(8 + suggestion.length, 4);
			heap.writeInt32LE(suggestion.length, 8);
			suggestion.copy(heap, 12);
			return 4;
		}
	};

	class XMLHttpRequest
	{
		open(method, url, async)
		{
			assert.equal(method, "GET");
			assert.equal(async, true);
			this.url = url;
		}
		overrideMimeType() {}
		send()
		{
			this.readyState = 1;
			requests.push(this);
		}
		complete(status = 200, response = new ArrayBuffer(4))
		{
			this.readyState = 4;
			this.status = status;
			this.response = response;
			this.onload();
		}
		error()
		{
			this.readyState = 4;
			this.onerror();
		}
		externalAbort()
		{
			this.readyState = 4;
			if (this.onabort)
				this.onabort();
		}
		abort()
		{
			assert.equal(this.readyState, 1);
			this.readyState = 0;
			aborts.push({url: this.url, answers: answers.length});
			if (this.onabort)
				this.onabort();
		}
	}

	const receive = (port, data) => answers.push({port, data: JSON.parse(JSON.stringify(data))});
	const self = {postMessage: (data) => receive("worker", data)};
	const globals = {self, Module: module, XMLHttpRequest, setTimeout: (callback) => timers.push(callback)};
	if (options.useDateClock)
		globals.Date = {now: () => now};
	else
		self.performance = {now: () => now};

	const context = vm.createContext(globals);
	const marker = source.indexOf(workerMarker);
	assert.notEqual(marker, -1);
	vm.runInContext(source.slice(marker), context);
	if (options.autoInit !== false)
	{
		self.onmessage({data: {type: "init", dictionaries_path: "/dictionaries", languages}});
		self.onEngineInit();
	}

	return {
		self, requests, calls, answers, timers, registered, aborts,
		setNow(value) { now = value; },
		advance(ms) { now += ms; },
		send(data) { self.onmessage({data}); },
		connect(name) {
			const port = {postMessage: (data) => receive(name, data)};
			self.onconnect({ports: [port]});
			return (data) => port.onmessage({data});
		},
		drainTimers() {
			while (timers.length)
				timers.shift()();
		}
	};
}

function message(type, ...usrLang)
{
	return {type, usrLang, usrWords: usrLang.map((lang, index) => "word" + index)};
}

function dictionaryRequests(worker, language)
{
	const name = languages[language];
	return worker.requests.filter((request) => request.url.startsWith("/dictionaries/" + name + "/"));
}

function completeDictionary(worker, language)
{
	const requests = dictionaryRequests(worker, language);
	assert.deepEqual(requests.map((request) => path.extname(request.url)), [".aff", ".dic"]);
	requests[0].complete();
	requests[1].complete();
}

test("spell.js and spell_ie.js keep identical worker runtime logic", () => {
	const wasmSource = fs.readFileSync(path.join(enginePath, "spell.js"), "utf8");
	const jsSource = fs.readFileSync(path.join(enginePath, "spell_ie.js"), "utf8");
	assert.equal(
		wasmSource.slice(wasmSource.indexOf(workerMarker)),
		jsSource.slice(jsSource.indexOf(workerMarker))
	);
});

for (const filename of ["spell.js", "spell_ie.js"])
{
	const source = fs.readFileSync(path.join(enginePath, filename), "utf8");

	for (const [failure, fail] of [
		["404", (request) => request.complete(404)],
		["503", (request) => request.complete(503)],
		["status 0 with a body", (request) => request.complete(0)],
		["200 without a response", (request) => request.complete(200, null)],
		["network error", (request) => request.error()],
		["external abort", (request) => request.externalAbort()]
	])
	{
		for (const fileIndex of [0, 1])
		{
			for (const lateEvent of ["success", "error", "abort"])
			{
				test(filename + " continues across ports after " + failure + " on " +
					(fileIndex === 0 ? ".aff" : ".dic") + " with late " + lateEvent, () => {
					const worker = createWorker(source);
					const sendFirst = worker.connect("first");
					const sendSecond = worker.connect("second");
					sendFirst(message("spell", 1049));
					sendSecond(message("spell", 1033));
					const requests = dictionaryRequests(worker, 1049);
					assert.equal(requests.length, 2);
					const pending = requests[1 - fileIndex];
					const spellchecker = worker.self.spellchecker;
					const checkMessage = spellchecker.checkMessage;
					const dictionary = spellchecker.readyLanguages[1049];
					let checks = 0;
					spellchecker.checkMessage = function() {
						checks++;
						checkMessage.call(this);
					};

					fail(requests[fileIndex]);
					assert.deepEqual(worker.aborts, [{url: pending.url, answers: 0}]);
					assert.deepEqual(worker.answers.map(({port, data}) => [port, data.usrCorrect]), [["first", [true]]]);
					assert.deepEqual(worker.calls, []);
					assert.equal(worker.timers.length, 1);

					worker.drainTimers();
					const checksBeforeLateEvent = checks;
					if (lateEvent === "success")
						pending.complete();
					else if (lateEvent === "error")
						pending.onerror();
					else
						pending.onabort();
					assert.equal(checks, checksBeforeLateEvent);
					assert.equal(worker.answers.length, 1);

					completeDictionary(worker, 1033);
					worker.drainTimers();
					assert.deepEqual(worker.answers.map(({port, data}) => [port, data.usrCorrect]),
						[["first", [true]], ["second", [false]]]);
					assert.deepEqual(worker.calls, [["add", "1033.aff"], ["add", "1033.dic"], ["load", "1033"], ["spell", "1033", "word0"]]);
					assert.equal(spellchecker.messages.length, 0);
					assert.equal(spellchecker.ports.length, 0);

					worker.advance(60000);
					sendFirst(message("spell", 1049));
					const retry = spellchecker.readyLanguages[1049];
					assert.ok(retry && retry !== dictionary);
					pending.complete();
					pending.error();
					pending.externalAbort();
					assert.equal(dictionary.dataAff, null);
					assert.equal(dictionary.dataDic, null);
					assert.equal(spellchecker.readyLanguages[1049], retry);
					assert.equal(worker.answers.length, 2);
					const [, , retryAff, retryDic] = dictionaryRequests(worker, 1049);
					retryDic.complete();
					assert.equal(worker.answers.length, 2);
					retryAff.complete();
					assert.deepEqual(worker.answers.at(-1), {port: "first", data: {...message("spell", 1049), usrCorrect: [false]}});
				});
			}
		}
	}

	for (const completedIndex of [0, 1])
	{
		test(filename + " releases a downloaded file when its partner fails (" + completedIndex + ")", () => {
			const worker = createWorker(source);
			worker.send(message("spell", 1049));
			const requests = dictionaryRequests(worker, 1049);
			const dictionary = worker.self.spellchecker.readyLanguages[1049];
			requests[completedIndex].complete();
			assert.ok(completedIndex === 0 ? dictionary.dataAff : dictionary.dataDic);
			assert.equal(worker.answers.length, 0);
			requests[1 - completedIndex].complete(503);
			assert.equal(dictionary.dataAff, null);
			assert.equal(dictionary.dataDic, null);
			assert.deepEqual(worker.aborts, []);
			assert.deepEqual(worker.calls, []);
			assert.deepEqual(worker.answers[0].data.usrCorrect, [true]);
		});
	}

	test(filename + " retries a failed pair on new messages at the end of each pause", () => {
		const worker = createWorker(source);
		worker.send(message("spell", 1049));
		worker.advance(10);
		for (const index of [0, 2])
		{
			dictionaryRequests(worker, 1049)[index].complete(503);
			worker.advance(59999);
			worker.send(message("suggest", 1049));
			assert.deepEqual(worker.answers.slice(-2), [
				{port: "worker", data: {...message("spell", 1049), usrCorrect: [true]}},
				{port: "worker", data: {...message("suggest", 1049), usrSuggest: [[]]}}
			]);
			worker.drainTimers();
			assert.equal(worker.requests.length, index + 2);
			assert.deepEqual(worker.calls, []);
			worker.advance(1);
			assert.equal(worker.requests.length, index + 2);
			worker.send(message("spell", 1049));
			assert.equal(worker.requests.length, index + 4);
		}
		const resultCount = worker.answers.length;
		const retry = dictionaryRequests(worker, 1049).slice(-2);
		retry[1].complete();
		assert.equal(worker.answers.length, resultCount);
		assert.deepEqual(worker.calls, []);
		retry[0].complete();
		const suggest = {...message("suggest", 1049), usrWords: ["newword"]};
		worker.send(suggest);
		assert.deepEqual(worker.answers.slice(-2), [
			{port: "worker", data: {...message("spell", 1049), usrCorrect: [false]}},
			{port: "worker", data: {...suggest, usrSuggest: [["NEWWORD"]]}}
		]);
		assert.deepEqual(worker.calls, [["add", "1049.aff"], ["add", "1049.dic"],
			["load", "1049"], ["spell", "1049", "word0"], ["load", "1049"], ["suggest", "1049", "newword"]]);
	});

	test(filename + " falls back to Date.now and stays safe if wall clock moves backward", () => {
		const worker = createWorker(source, {useDateClock: true, initialNow: 500000});
		worker.send(message("spell", 1049));
		worker.setNow(400000);
		dictionaryRequests(worker, 1049)[0].complete(503);
		assert.equal(worker.requests.length, 2);
		assert.deepEqual(worker.answers[0].data.usrCorrect, [true]);
		worker.drainTimers();

		worker.setNow(559999);
		worker.send(message("spell", 1049));
		assert.equal(worker.requests.length, 2);
		worker.drainTimers();

		worker.setNow(560000);
		worker.send(message("spell", 1049));
		assert.equal(worker.requests.length, 4);
	});

	test(filename + " retains the arrival time of an older mixed message and the next port", () => {
		const worker = createWorker(source);
		const first = worker.connect("first");
		const second = worker.connect("second");
		first(message("spell", 999999));
		assert.equal(worker.timers.length, 1);
		const mixed = message("spell", 1049, 1033, 1049);
		const queued = message("suggest", 1049, 1033);
		first(mixed);
		dictionaryRequests(worker, 1049)[0].complete(503);
		second(queued);
		worker.advance(60001);
		worker.timers.shift()();
		assert.equal(worker.requests.length, 4);
		assert.equal(worker.answers.length, 1);
		completeDictionary(worker, 1033);
		worker.drainTimers();
		assert.equal(worker.requests.length, 4);
		assert.deepEqual(worker.answers.slice(1), [
			{port: "first", data: {...mixed, usrCorrect: [true, false, true]}},
			{port: "second", data: {...queued, usrSuggest: [[], ["WORD1"]]}}
		]);
		assert.equal(worker.self.spellchecker.messages.length, 0);
		assert.equal(worker.self.spellchecker.ports.length, 0);
		second(message("spell", 1049));
		assert.equal(worker.requests.length, 6);
	});

	test(filename + " shares the pause across aliases while a registered alias still works", () => {
		const skipped = createWorker(source);
		skipped.send(message("spell", 1025));
		dictionaryRequests(skipped, 1025)[0].complete(503);
		skipped.send(message("spell", 10241, 1033));
		assert.equal(dictionaryRequests(skipped, 10241).length, 2);
		completeDictionary(skipped, 1033);
		assert.deepEqual(skipped.answers.at(-1).data.usrCorrect, [true, false]);
		skipped.advance(60000);
		skipped.send(message("spell", 10241));
		assert.equal(dictionaryRequests(skipped, 10241).length, 4);
		const retry = dictionaryRequests(skipped, 10241).slice(-2);
		retry[0].complete();
		retry[1].complete();
		skipped.send(message("spell", 1025));
		assert.equal(dictionaryRequests(skipped, 1025).length, 6);

		const worker = createWorker(source);
		worker.send(message("spell", 1025));
		completeDictionary(worker, 1025);
		worker.send(message("spell", 10241));
		dictionaryRequests(worker, 10241)[3].complete(503);
		worker.send(message("spell", 1025, 10241));
		worker.send(message("suggest", 1025, 10241));
		assert.equal(worker.requests.length, 4);
		assert.deepEqual(worker.answers.at(-2).data.usrCorrect, [false, true]);
		assert.deepEqual(worker.answers.at(-1).data.usrSuggest, [["WORD0"], []]);
		assert.deepEqual(worker.calls.slice(-4), [["load", "1025"], ["spell", "1025", "word0"],
			["load", "1025"], ["suggest", "1025", "word0"]]);
	});

	test(filename + " preserves word positions across available, unavailable, and unknown languages", () => {
		const worker = createWorker(source);
		const spell = {
			type: "spell",
			usrLang: [1033, 1049, 1033, 999999, "toString", 1031, 1033],
			usrWords: ["correct", "fail", "typo", "unknown", "proto", "typo", "correct"]
		};
		const suggest = {
			type: "suggest",
			usrLang: [1033, 1049, 1033, 999999, "toString", 1031, 1033],
			usrWords: ["word0", "word1", "word2", "word3", "word4", "word5", "word6"]
		};
		worker.send(spell);
		worker.send(suggest);
		completeDictionary(worker, 1033);
		dictionaryRequests(worker, 1049)[0].complete(404);
		completeDictionary(worker, 1031);
		worker.drainTimers();
		assert.equal(worker.requests.length, 6);
		assert.deepEqual(worker.answers[0].data.usrCorrect, [true, true, false, true, true, false, true]);
		assert.deepEqual(worker.answers[1].data.usrSuggest, [["WORD0"], [], ["WORD2"], [], [], ["WORD5"], ["WORD6"]]);
		assert.deepEqual(worker.calls.filter((call) => call[0] === "spell"), [
			["spell", "1033", "correct"], ["spell", "1033", "typo"], ["spell", "1031", "typo"], ["spell", "1033", "correct"]
		]);
		assert.deepEqual(worker.calls.filter((call) => call[0] === "suggest"), [
			["suggest", "1033", "word0"], ["suggest", "1033", "word2"], ["suggest", "1031", "word5"], ["suggest", "1033", "word6"]
		]);
	});

	test(filename + " keeps an active pause across eviction and can reload an evicted ready dictionary", () => {
		const worker = createWorker(source);
		worker.send(message("spell", 1049));
		dictionaryRequests(worker, 1049)[1].complete(404);
		worker.drainTimers();

		for (const language of [1033, 1031, 1036, 1040, 1045, 1038])
		{
			worker.send(message("spell", language));
			completeDictionary(worker, language);
			worker.drainTimers();
		}
		assert.equal(worker.registered.has("1033.aff"), false);
		assert.equal(worker.registered.size, 10);

		worker.send(message("suggest", 1049));
		worker.drainTimers();
		assert.deepEqual(worker.answers.at(-1).data.usrSuggest, [[]]);
		assert.equal(dictionaryRequests(worker, 1049).length, 2);

		worker.send(message("spell", 1033));
		const requests = dictionaryRequests(worker, 1033);
		assert.equal(requests.length, 4);
		requests[2].complete();
		requests[3].complete();
		worker.drainTimers();
		assert.deepEqual(worker.answers.at(-1).data.usrCorrect, [false]);

		const fresh = createWorker(source);
		fresh.send(message("spell", 1049));
		completeDictionary(fresh, 1049);
		assert.deepEqual(fresh.answers[0].data.usrCorrect, [false]);
	});

	test(filename + " handles delayed onEngineInit and repeated init from a second tab", () => {
		const worker = createWorker(source, {autoInit: false});
		const first = worker.connect("first");
		const second = worker.connect("second");
		first({type: "init", dictionaries_path: "/dictionaries", languages});
		first(message("spell", 1049));
		assert.equal(worker.requests.length, 0);

		worker.self.onEngineInit();
		assert.equal(worker.requests.length, 2);

		second({type: "init", dictionaries_path: "/other", languages: {1033: "en_US"}});
		second(message("spell", 1033));
		dictionaryRequests(worker, 1049)[0].complete(404);
		worker.drainTimers();
		completeDictionary(worker, 1033);
		worker.drainTimers();

		assert.deepEqual(worker.answers.map(({port, data}) => [port, data.usrCorrect]), [
			["first", [true]],
			["second", [false]]
		]);
		assert.equal(worker.self.spellchecker.messages.length, 0);
		assert.equal(worker.self.spellchecker.ports.length, 0);
	});

	test(filename + " drains queued messages for another language after partial 404 and 1,000 failed requests", () => {
		const repro = createWorker(source);
		repro.send(message("spell", 1033));
		const enRequests = dictionaryRequests(repro, 1033);
		enRequests[0].complete(200);
		enRequests[1].complete(404);
		for (let index = 0; index < 100; index++)
			repro.send({...message("spell", 1049), index});
		while (repro.timers.length)
		{
			repro.timers.shift()();
			for (const req of dictionaryRequests(repro, 1049))
			{
				if (req.readyState === 1)
					req.complete(200);
			}
		}
		assert.equal(repro.requests.length, 4);
		assert.equal(repro.answers.length, 101);
		assert.equal(repro.self.spellchecker.messages.length, 0);
		assert.deepEqual(repro.answers[0].data.usrCorrect, [true]);
		assert.deepEqual(repro.answers[100].data.usrCorrect, [false]);

		const flood = createWorker(source);
		const send = flood.connect("shared");
		for (let index = 0; index < 1000; index++)
			send({...message("spell", 1049), index});
		dictionaryRequests(flood, 1049)[1].complete(503);
		flood.drainTimers();
		assert.equal(flood.requests.length, 2);
		assert.deepEqual(flood.calls, []);
		assert.deepEqual(flood.answers.map(({port, data}) => [port, data.index, data.usrCorrect]),
			Array.from({length: 1000}, (_, index) => ["shared", index, [true]]));
		assert.equal(flood.self.spellchecker.messages.length, 0);
		assert.equal(flood.self.spellchecker.ports.length, 0);
	});
}
