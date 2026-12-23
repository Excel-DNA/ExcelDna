#!/usr/bin/env node
//  Copyright (c) Govert van Drimmelen. All rights reserved.
//  Excel-DNA is licensed under the zlib license. See LICENSE.txt for details.

// Serves a made Office Add-in to this computer's own Excel and browser, at https://localhost:<port>/:
//     dotnet dev-certs https --trust
//     dotnet dev-certs https -ep localhost.pfx -p <password>
//     node serve.mjs <output directory of make-office-addin> localhost.pfx <password> [port, 8443]
// Make the add-in for that address. The server answers this computer alone.
import { readFile } from "node:fs/promises";
import { createServer } from "node:https";
import { extname, resolve, sep } from "node:path";

const [folder, certificate, passphrase, port = "8443"] = process.argv.slice(2);
if (!passphrase) { console.error("usage: serve.mjs <directory> <certificate.pfx> <password> [port]"); process.exit(2); }
const root = resolve(folder) + sep;
const kinds = { ".html": "text/html; charset=utf-8", ".js": "text/javascript", ".json": "application/json", ".wasm": "application/wasm", ".png": "image/png", ".xml": "text/xml" };
createServer({ pfx: await readFile(certificate), passphrase }, async (request, response) => {
    // Excel on the web reads functions.json from its own address.
    const headers = { "access-control-allow-origin": "*", "cache-control": "no-cache" };
    try {
        const path = resolve(root, "." + decodeURIComponent(new URL(request.url, "https://localhost").pathname));
        if (!path.startsWith(root)) throw new Error("outside the directory");
        const body = await readFile(path);
        response.writeHead(200, { ...headers, "content-type": kinds[extname(path)] ?? "application/octet-stream" }).end(body);
    } catch { response.writeHead(404, headers).end(); }
}).listen(Number(port), "localhost", () => console.log(`https://localhost:${port}/index.html`));
