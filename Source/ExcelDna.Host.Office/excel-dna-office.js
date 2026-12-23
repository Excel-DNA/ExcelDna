//  Copyright (c) Govert van Drimmelen. All rights reserved.
//  Excel-DNA is licensed under the zlib license. See LICENSE.txt for details.

// Runs an Excel-DNA add-in published for a browser inside an Office Add-in: its functions become custom functions.
// The add-in and its .NET runtime are WebAssembly in the Office Add-in's own page. This module stands where Excel
// stands for an .xll: it serves Excel12, keeps what xlfRegister says, and carries the values of a call across as
// XLOPER12 structures in the runtime's memory (32 bytes, `xltype` at 24, 32-bit pointers).
//
// Excel's JavaScript interface cannot answer while a function runs. So a call back into Excel for a worksheet
// function, a reference or a command fails with xlretFailed, and `XlCall.Excel` throws in the add-in.

const NUM = 1, STR = 2, BOOL = 4, ERR = 16, MULTI = 64, MISSING = 128, NIL = 256, INT = 2048, BIG_DATA = STR | INT;
const KIND = 0xfff, XL_FREE = 0x1000, DLL_FREE = 0x4000;
const SUCCESS = 0, INV_COUNT = 4, INV_XLOPER = 8, FAILED = 32, INV_ASYNC = 256;
const FN_FREE = 0x4000, FN_COERCE = 0x4002, FN_GET_NAME = 0x4009, FN_ASYNC_RETURN = 0x4010, FN_EVENT_REGISTER = 0x4011;
const FN_REGISTER = 149, FN_UNREGISTER = 201, FN_SET_NAME = 88, FN_GET_WORKSPACE = 186, FN_VOLATILE = 237;
const MAX_TEXT = 32767;

/** An Excel error, by its number in the C API. */
export class ExcelError {
    constructor(code) { this.code = code; }
}
const NAMES = new Map([["#NULL!", 0], ["#DIV/0!", 7], ["#VALUE!", 15], ["#REF!", 23], ["#NAME?", 29], ["#NUM!", 36], ["#N/A", 42]]);
/** What an operand that stands for an omitted argument is here. */
const OMITTED = Symbol("omitted");

/**
 * Starts the add-in. `file(name)` answers one published file's bytes and `home` is the address of `_framework/`.
 * The answer has the worksheet functions the add-in registered, and `call(function, values)`.
 */
export async function start({ home, resources, file }) {
    const { dotnet } = await import(new URL("dotnet.js", home).href);
    const runtime = await (file ? dotnet.withResourceLoader((type, name) => name.endsWith(".js")
        ? new URL(name, home).href
        : file("_framework/" + name).then(bytes => new Response(bytes, {
            headers: { "content-type": name.endsWith(".wasm") ? "application/wasm" : "application/octet-stream" },
        }))) : dotnet).create();

    let view;
    // Growing the memory replaces its buffer.
    const at = () => {
        const { buffer } = runtime.localHeapViewU8();
        return view?.buffer === buffer ? view : (view = new DataView(buffer));
    };
    const alloc = size => {
        const p = runtime.Module._malloc(size) >>> 0;
        if (!p) throw new RangeError("the add-in is out of memory");
        return p;
    };
    const release = blocks => { for (const p of blocks) runtime.Module._free(p); };

    // ---- values to and from operands
    const writeText = (text, blocks, counted, roomy) => {
        const n = Math.min(text.length, MAX_TEXT), p = alloc(2 * (roomy ? MAX_TEXT : n) + 2), d = at();
        blocks.push(p);
        if (counted) d.setUint16(p, n, true); else d.setUint16(p + 2 * n, 0, true);
        for (let i = 0; i < n; ++i) d.setUint16(p + (counted ? 2 : 0) + 2 * i, text.charCodeAt(i), true);
        return p;
    };
    const readText = (p, n) => {
        const units = new Uint16Array(at().buffer.slice(p, p + 2 * n));
        let text = "";
        for (let i = 0; i < units.length; i += 8192) text += String.fromCharCode(...units.subarray(i, i + 8192));
        return text;
    };
    // `blocks` collects what was allocated.
    const writeOper = (value, p, blocks) => {
        const kind = k => at().setUint32(p + 24, k, true);
        if (value === OMITTED) return kind(MISSING);
        if (value === null || value === undefined) return kind(NIL);
        if (typeof value === "number") { at().setFloat64(p, value, true); return kind(NUM); }
        if (typeof value === "boolean") { at().setInt32(p, value ? 1 : 0, true); return kind(BOOL); }
        if (typeof value === "string") { const q = writeText(value, blocks, true); at().setUint32(p, q, true); return kind(STR); }
        if (value instanceof ExcelError) { at().setInt32(p, value.code, true); return kind(ERR); }
        if (Array.isArray(value)) {
            const rows = value.length, columns = value[0].length, cells = alloc(32 * rows * columns);
            blocks.push(cells);
            new Uint8Array(at().buffer, cells, 32 * rows * columns).fill(0);
            value.forEach((row, i) => row.forEach((cell, j) => writeOper(cell, cells + 32 * (i * columns + j), blocks)));
            at().setUint32(p, cells, true); at().setInt32(p + 4, rows, true); at().setInt32(p + 8, columns, true);
            return kind(MULTI);
        }
        throw new TypeError("a value of this kind cannot be passed to an Excel-DNA function");
    };
    const readOper = p => {
        if (!p) return new ExcelError(36);
        const d = at(), kind = d.getUint32(p + 24, true) & KIND;
        switch (kind) {
            case NUM: { const n = d.getFloat64(p, true); return Number.isFinite(n) ? n : new ExcelError(36); }
            case INT: return d.getInt32(p, true);
            case BOOL: return d.getInt32(p, true) !== 0;
            case ERR: return new ExcelError(d.getInt32(p, true));
            case STR: { const q = d.getUint32(p, true); return readText(q + 2, d.getUint16(q, true)); }
            case NIL: return null;
            case MISSING: return OMITTED;
            case MULTI: {
                const cells = d.getUint32(p, true), rows = d.getInt32(p + 4, true), columns = d.getInt32(p + 8, true);
                return Array.from({ length: rows }, (_, i) => Array.from({ length: columns }, (_, j) => readOper(cells + 32 * (i * columns + j))));
            }
            default: throw new TypeError("an operand of type 0x" + kind.toString(16) + " is not a value");
        }
    };

    // ---- Excel12
    const FILE = "addin.xll", functions = new Map(), held = new Map(), waiting = new Map();
    let nextId = 1, nextCall = 1, exports;
    const register = args => {
        const [, procedure, types, name, argumentNames, macroType, category, , helpTopic, description, ...descriptions] = args.map(value => value === OMITTED || value === null ? undefined : value);
        const id = nextId++;
        const parsed = /^([>A-Z]%?)((?:[A-Z]%?)*)([!#$&]*)$/.exec(types ?? "");
        // Commands, and helpers that the add-in registers hidden, are no worksheet functions.
        if (parsed && (macroType ?? 1) === 1) {
            const names = argumentNames ? argumentNames.split(",") : [];
            const codes = parsed[2].match(/[A-Z]%?/g) ?? [];
            functions.set(id, {
                name, category, description, helpTopic, procedure: Number(procedure.slice(1)), result: parsed[1], codes,
                volatile: parsed[3].includes("!"),
                parameters: codes.filter(code => code !== "X").map((code, i) => ({ code, name: names[i] ?? "argument" + (i + 1), description: descriptions[i] })),
            });
        }
        return id;
    };
    const answer = (fn, args) => {
        switch (fn) {
            case FN_GET_NAME: return FILE;
            case FN_REGISTER: return register(args);
            case FN_UNREGISTER: return functions.delete(args[0]);
            case FN_SET_NAME: case FN_VOLATILE: return true;
            case FN_EVENT_REGISTER: return true;
            case FN_GET_WORKSPACE: if (args[0] === 2) return "16.0"; break;
            // A value that has the wanted type already. The rest of Excel's conversions are not guessed at here.
            case FN_COERCE: {
                const wanted = args.length > 1 && typeof args[1] === "number" ? args[1] : 0;
                const kind = { number: NUM, string: STR, boolean: BOOL }[typeof args[0]];
                if (kind && (!wanted || wanted & kind)) return args[0];
                if (kind === BOOL && wanted & NUM) return args[0] ? 1 : 0;
                if (kind === NUM && wanted & BOOL) return args[0] !== 0;
                break;
            }
        }
        return undefined;
    };
    const settle = (handle, value) => {
        const request = at().getUint32(handle, true), done = waiting.get(request);
        // A second result for one call, or one that comes too late, is taken and dropped, as in Excel.
        if (done) { waiting.delete(request); done(value); }
    };
    const asyncReturn = (handle, value) => {
        const d = at(), many = p => (d.getUint32(p + 24, true) & KIND) === MULTI
            ? Array.from({ length: d.getInt32(p + 4, true) * d.getInt32(p + 8, true) }, (_, i) => d.getUint32(p, true) + 32 * i) : null;
        const several = many(handle), handles = several ?? [handle], values = several ? many(value) : [value];
        if (!values || values.length !== handles.length) return INV_XLOPER;
        if (handles.some(p => (d.getUint32(p + 24, true) & KIND) !== BIG_DATA)) return INV_ASYNC;
        handles.forEach((p, i) => settle(p, readOper(values[i])));
        if (at().getUint32(value + 24, true) & DLL_FREE) exports.AutoFree(value);
        return SUCCESS;
    };
    const excel12 = (fn, count, operands, result) => {
        try {
            if (count < 0 || count > 255) return INV_COUNT;
            const pointers = Array.from({ length: count }, (_, i) => at().getUint32(operands + 4 * i, true));
            if (pointers.includes(0)) return INV_XLOPER;
            if (fn === FN_FREE) {
                for (const p of pointers) {
                    release(held.get(at().getUint32(p, true)) ?? []);
                    held.delete(at().getUint32(p, true));
                    at().setUint32(p + 24, NIL, true);
                }
                return SUCCESS;
            }
            if (fn === FN_ASYNC_RETURN) {
                if (result) at().setUint32(result + 24, NIL, true);
                return count === 2 ? asyncReturn(...pointers) : INV_COUNT;
            }
            const value = answer(fn, pointers.map(readOper));
            if (value === undefined) return FAILED;
            if (result) {
                const blocks = [];
                writeOper(value, result, blocks);
                if (blocks.length) held.set(at().getUint32(result, true), blocks);
            }
            return SUCCESS;
        } catch (e) {
            console.error("Excel-DNA: the call " + fn + " into Excel failed", e);
            return FAILED;
        }
    };

    // ---- calling a function
    // One argument in the form its type code asks for: a number itself, or the address of its bytes.
    const argument = (code, value, blocks) => {
        const cell = (size, write) => { const p = alloc(size); blocks.push(p); write(at(), p); return p; };
        switch (code) {
            case "E": return cell(8, (d, p) => d.setFloat64(p, value, true));
            case "L": return cell(2, (d, p) => d.setInt16(p, value ? 1 : 0, true));
            case "N": return cell(4, (d, p) => d.setInt32(p, value, true));
            case "C%": case "D%": case "F%": case "G%": return writeText(value ?? "", blocks, code === "D%" || code === "G%", code === "F%" || code === "G%");
            case "K%": return cell(8 + 8 * value.length * value[0].length, (d, p) => {
                d.setInt32(p, value.length, true); d.setInt32(p + 4, value[0].length, true);
                value.flat().forEach((n, i) => d.setFloat64(p + 8 + 8 * i, n, true));
            });
            case "Q": case "U": return cell(32, (d, p) => { new Uint8Array(d.buffer, p, 32).fill(0); writeOper(value, p, blocks); });
            default: throw new TypeError("the argument type " + code + " is not supported in an Office Add-in");
        }
    };
    const result = (code, p) => {
        if (code === ">") return undefined;
        const d = at();
        if (!p) return new ExcelError(36);
        const number = n => Number.isFinite(n) ? n : new ExcelError(36);
        switch (code) {
            case "Q": case "U": {
                const flags = d.getUint32(p + 24, true);
                try { return readOper(p); } finally { if (flags & (DLL_FREE | XL_FREE)) exports.AutoFree(p); }
            }
            case "E": return number(d.getFloat64(p, true));
            case "L": return d.getInt16(p, true) !== 0;
            case "N": return d.getInt32(p, true);
            case "D%": return readText(p + 2, d.getUint16(p, true));
            case "C%": { let n = 0; while (n < MAX_TEXT && d.getUint16(p + 2 * n, true)) ++n; return readText(p, n); }
            case "K%": {
                const rows = d.getInt32(p, true), columns = d.getInt32(p + 4, true);
                return Array.from({ length: rows }, (_, i) => Array.from({ length: columns }, (_, j) => number(d.getFloat64(p + 8 + 8 * (i * columns + j), true))));
            }
            default: throw new TypeError("the result type " + code + " is not supported in an Office Add-in");
        }
    };
    const call = (fn, values) => {
        const blocks = [];
        let given = 0, request = 0;
        try {
            const pointers = fn.codes.map(code => {
                if (code !== "X") return argument(code, values[given++], blocks);
                request = nextCall++;
                const p = alloc(32);
                blocks.push(p);
                at().setUint32(p, request, true); at().setUint32(p + 4, 4, true); at().setUint32(p + 24, BIG_DATA, true);
                return p;
            });
            const later = request ? new Promise(done => waiting.set(request, done)) : null;
            const list = alloc(4 * pointers.length + 4);
            blocks.push(list);
            pointers.forEach((p, i) => at().setUint32(list + 4 * i, p, true));
            const now = result(fn.result, exports.Call(fn.procedure, pointers.length, list) >>> 0);
            return later ?? now;
        } catch (e) {
            waiting.delete(request);
            throw e;
        } finally {
            release(blocks);
        }
    };

    runtime.setModuleImports("ExcelDna", { excel12 });
    exports = (await runtime.getAssemblyExports("ExcelDna.Loader.dll")).ExcelDna?.Loader?.BrowserAddIn;
    if (!exports) throw new Error("the add-in's Excel-DNA loader is not one for a browser");
    for (const [name, content] of resources) exports.AddResource(name === "addin.dna" ? "__MAIN__" : name, content);
    if (exports.AutoOpen() !== 1) throw new Error("the add-in did not open");
    return { functions: [...functions.values()], call };
}

// ---- custom functions

/** A name as custom functions take it: letters, digits, periods and underscores, in capitals. */
const officeName = name => name.toUpperCase().replace(/[^\p{L}\p{N}._]/gu, "_");
const officeId = name => officeName(name).replace(/[^A-Z0-9.]/g, c => ".x" + c.codePointAt(0).toString(16).toUpperCase() + ".");
const TYPES = { "B": "number", "E": "number", "N": "number", "J": "number", "I": "number", "H": "number", "A": "boolean", "L": "boolean", "C%": "string", "D%": "string", "F%": "string", "G%": "string" };

/** What Excel must know of the functions before it runs any: the contents of `functions.json`. */
export const metadata = functions => ({
    $schema: "https://developer.microsoft.com/json-schemas/office-js/custom-functions.schema.json",
    allowErrorForDataTypeAny: true,
    functions: functions.map(fn => ({
        id: officeId(fn.name), name: officeName(fn.name),
        ...(fn.description && { description: fn.description }),
        ...(/^https?:/.test(fn.helpTopic ?? "") && { helpUrl: fn.helpTopic }),
        // A value of any type can be an array, and only a function said to give one can.
        result: TYPES[fn.result] ? { type: TYPES[fn.result], dimensionality: "scalar" } : { type: fn.result === "K%" ? "number" : "any", dimensionality: "matrix" },
        parameters: fn.parameters.map(({ code, name, description }) => ({
            name, ...(description && { description }),
            ...(TYPES[code] ? { type: TYPES[code], dimensionality: "scalar" } : { type: code === "K%" ? "number" : "any", dimensionality: "matrix" }),
            // An .xll's function can be called with fewer arguments. A number is then 0, a text empty and a boolean FALSE.
            optional: true,
        })),
        ...(fn.volatile && { options: { volatile: true } }),
    })),
});

// An error argument is an object that names it. Nothing else among the values has a type of its own here.
const fromOffice = value => {
    if (Array.isArray(value)) return value.map(row => row.map(fromOffice));
    if (value && typeof value === "object") {
        const code = NAMES.get(value.basicValue ?? value.message ?? value.code);
        return new ExcelError(code ?? 15);
    }
    return value;
};
const toOffice = (value, matrix) => {
    const cell = value => {
        // As Excel does, an empty value from a function counts as 0.
        if (value === null || value === OMITTED) return 0;
        if (!(value instanceof ExcelError)) return value;
        const { ErrorCode } = CustomFunctions;
        const code = { 0: ErrorCode.nullReference, 7: ErrorCode.divisionByZero, 15: ErrorCode.invalidValue, 23: ErrorCode.invalidReference, 29: ErrorCode.invalidName, 36: ErrorCode.invalidNumber, 42: ErrorCode.notAvailable }[value.code];
        return new CustomFunctions.Error(code ?? ErrorCode.invalidValue);
    };
    if (matrix) return Array.isArray(value) ? value.map(row => row.map(cell)) : [[cell(value)]];
    const one = cell(value);
    if (one instanceof CustomFunctions.Error) throw one;
    return one;
};

/** Ties every function to its implementation. */
export const associate = ({ functions, call }) => {
    for (const fn of functions) {
        const matrix = !TYPES[fn.result];
        CustomFunctions.associate(officeId(fn.name), async (...given) => {
            const values = fn.parameters.map(({ code }, i) => {
                const value = fromOffice(given[i]);
                if (TYPES[code] || code === "K%") return value;
                if (value === null || value === undefined) return OMITTED;
                // One cell comes as an array of one. An .xll gets its value.
                return value.length === 1 && value[0].length === 1 ? value[0][0] : value;
            });
            return toOffice(await call(fn, values), matrix);
        });
    }
};
