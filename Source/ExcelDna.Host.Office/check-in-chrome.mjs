#!/usr/bin/env node
//  Copyright (c) Govert van Drimmelen. All rights reserved.
//  Excel-DNA is licensed under the zlib license. See LICENSE.txt for details.

// Opens a made Office Add-in in Chrome, with a stand-in for Excel's side, and calls its functions as Excel would:
//     node check-in-chrome.mjs <output directory of make-office-addin> <calls.json>
// calls.json is a list of { formula, id, arguments, expected }. It shows what the add-in's page does. It does not
// show that Excel accepts the add-in, or what Excel passes for a cell; only Excel can.
import { readFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { join, normalize } from "node:path";
const { chromium } = createRequire(import.meta.url)("playwright");
const [folder, list] = process.argv.slice(2), calls = JSON.parse(await readFile(list, "utf8"));
const kinds = { html: "text/html", js: "text/javascript", json: "application/json", wasm: "application/wasm" };
const browser = await chromium.launch(), page = await browser.newPage();
page.on("console", m => m.type() === "error" && console.error("page:", m.text()));
await page.route("**/*", async route => {
    const url = new URL(route.request().url());
    if (url.host === "appsforoffice.microsoft.com") return route.fulfill({ contentType: "text/javascript", body: `
        class CfError extends Error { constructor(code, message) { super(message ?? code); this.code = code; } }
        const associated = new Map();
        globalThis.CustomFunctions = { Error: CfError, associate: (id, run) => associated.set(id, run), associated, ErrorCode: {
            nullReference: "#NULL!", divisionByZero: "#DIV/0!", invalidValue: "#VALUE!", invalidReference: "#REF!", invalidName: "#NAME?", invalidNumber: "#NUM!", notAvailable: "#N/A" } };
        globalThis.Office = { onReady: async () => ({ host: "Excel", platform: "OfficeOnline" }) };` });
    try {
        const body = await readFile(join(folder, normalize(decodeURIComponent(url.pathname))));
        return route.fulfill({ body, contentType: kinds[url.pathname.split(".").pop()] ?? "application/octet-stream" });
    } catch { return route.fulfill({ status: 404, body: "" }); }
});
const began = Date.now();
await page.goto("https://addin.test/index.html");
await page.waitForFunction(() => !/^Starting/.test(document.getElementById("state").textContent));
console.log(await page.textContent("#state"), Date.now() - began + " ms");
const listed = JSON.parse(await readFile(join(folder, "functions.json"), "utf8")).functions.map(f => f.id).sort();
const tied = await page.evaluate(() => [...CustomFunctions.associated.keys()].sort());
if (listed.join() !== tied.join()) { console.error("functions.json and the page differ"); process.exitCode = 1; }
let same = 0;
for (const call of calls) {
    const got = await page.evaluate(async ({ id, args }) => {
        const plain = v => v instanceof CustomFunctions.Error ? v.code : Array.isArray(v) ? v.map(r => r.map(plain)) : v;
        try { return plain(await CustomFunctions.associated.get(id)(...args)); } catch (e) { return e instanceof CustomFunctions.Error ? e.code : "#VALUE!"; }
    }, { id: call.id, args: call.arguments });
    const value = Array.isArray(got) && !Array.isArray(call.expected) ? got[0][0] : got;
    const ok = JSON.stringify(value) === JSON.stringify(call.expected);
    same += ok;
    console.log((ok ? "same  " : "DIFFER") + " " + call.formula + " " + JSON.stringify(value) + (ok ? "" : "  Excel: " + JSON.stringify(call.expected)));
}
console.log(same + " of " + calls.length + " as expected");
await browser.close();
