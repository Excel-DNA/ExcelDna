#!/usr/bin/env node
//  Copyright (c) Govert van Drimmelen. All rights reserved.
//  Excel-DNA is licensed under the zlib license. See LICENSE.txt for details.

// Makes an Office Add-in from an Excel-DNA add-in published for a browser:
//     node make-office-addin.mjs <package directory> <https address it will be served at> <output directory> [name]
// The package directory is the unpacked `-browser.zip` (obj/.../browser/package after a build). The output directory
// is what the web server serves; `manifest.xml` in it is what a person uploads in Excel.
import { cp, mkdir, readFile, readdir, writeFile } from "node:fs/promises";
import { createHash } from "node:crypto";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { deflateSync } from "node:zlib";
import { metadata, start } from "./excel-dna-office.js";

const [from, address, to, given] = process.argv.slice(2);
if (!to) { console.error("usage: make-office-addin.mjs <package directory> <https address> <output directory> [name]"); process.exit(2); }
const base = address.replace(/\/*$/, "/");
if (!base.startsWith("https://")) { console.error("Excel loads an Office Add-in from an https address only."); process.exit(2); }

const resources = [];
for (const entry of await readdir(from, { withFileTypes: true })) if (entry.isFile()) resources.push(entry.name);
const dna = await readFile(join(from, "addin.dna"), "utf8");
const name = given ?? /<DnaLibrary[^>]*\sName="([^"]+)"/.exec(dna)?.[1] ?? "ExcelDnaAddIn";
const namespace = name.toUpperCase().replace(/[^A-Z0-9_]/g, "").replace(/^(?=\d)/, "_");

// The add-in runs once here, to say which functions it has.
const addin = await start({
    home: pathToFileURL(resolve(from, "_framework") + "/").href,
    resources: await Promise.all(resources.map(async file => [file, await readFile(join(from, file))])),
});
const { functions } = addin;
if (!functions.length) { console.error("The add-in registers no worksheet functions."); process.exit(1); }

await mkdir(to, { recursive: true });
await cp(from, join(to, "addin"), { recursive: true });
await cp(join(dirname(fileURLToPath(import.meta.url)), "excel-dna-office.js"), join(to, "excel-dna-office.js"));
await writeFile(join(to, "functions.json"), JSON.stringify(metadata(functions), null, 2));

// The task pane is the page the functions run in, so it also says whether they do.
const text = s => s.replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;" })[c]);
await writeFile(join(to, "index.html"), `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>${text(name)}</title>
<script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script>
<script type="module" src="index.js"></script>
<style>body { font: 14px "Segoe UI", sans-serif; margin: 16px; }</style>
</head>
<body><h1>${text(name)}</h1><p id="state">Starting…</p></body>
</html>
`);
await writeFile(join(to, "index.js"), `import { associate, start } from "./excel-dna-office.js";

const files = ${JSON.stringify(resources)};
const state = document.getElementById("state");
try {
    await Office.onReady();
    const resources = await Promise.all(files.map(async name =>
        [name, new Uint8Array(await (await fetch("addin/" + encodeURIComponent(name))).arrayBuffer())]));
    const addin = await start({ home: new URL("addin/_framework/", document.baseURI).href, resources });
    associate(addin);
    state.textContent = addin.functions.length + " functions are ready. In a cell, type =${namespace}.";
} catch (e) {
    console.error(e);
    state.textContent = "The add-in could not start: " + e.message;
}
`);

// A plain square in Excel-DNA's green, as Office wants an icon in three sizes.
const crc = bytes => { let c = -1; for (const b of bytes) { c ^= b; for (let k = 0; k < 8; ++k) c = c >>> 1 ^ (c & 1 ? 0xedb88320 : 0); } return ~c >>> 0; };
const chunk = (kind, body) => {
    const bytes = Buffer.concat([Buffer.from(kind), body]), out = Buffer.alloc(bytes.length + 8);
    out.writeUInt32BE(body.length, 0); bytes.copy(out, 4); out.writeUInt32BE(crc(bytes), bytes.length + 4);
    return out;
};
const icon = size => {
    const head = Buffer.alloc(13); head.writeUInt32BE(size, 0); head.writeUInt32BE(size, 4); head.set([8, 2, 0, 0, 0], 8);
    const row = Buffer.concat([Buffer.from([0]), Buffer.alloc(3 * size, Buffer.from([0x21, 0x73, 0x46]))]);
    return Buffer.concat([Buffer.from("89504e470d0a1a0a", "hex"), chunk("IHDR", head), chunk("IDAT", deflateSync(Buffer.concat(Array(size).fill(row)))), chunk("IEND", Buffer.alloc(0))]);
};
for (const size of [16, 32, 64, 80]) await writeFile(join(to, `icon-${size}.png`), icon(size));

// The same add-in at the same address keeps its identity, so uploading it again updates it.
const h = createHash("sha256").update(base + name).digest("hex");
const id = `${h.slice(0, 8)}-${h.slice(8, 12)}-4${h.slice(13, 16)}-8${h.slice(17, 20)}-${h.slice(20, 32)}`;
await writeFile(join(to, "manifest.xml"), `<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0" xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="TaskPaneApp">
  <Id>${id}</Id>
  <Version>1.0.0.0</Version>
  <ProviderName>${text(name)}</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="${text(name)}"/>
  <Description DefaultValue="The Excel-DNA functions of ${text(name)}"/>
  <IconUrl DefaultValue="${base}icon-32.png"/>
  <HighResolutionIconUrl DefaultValue="${base}icon-64.png"/>
  <SupportUrl DefaultValue="${base}index.html"/>
  <AppDomains>
    <AppDomain>${new URL(base).origin}</AppDomain>
  </AppDomains>
  <Hosts>
    <Host Name="Workbook"/>
  </Hosts>
  <Requirements>
    <Sets DefaultMinVersion="1.1">
      <Set Name="SharedRuntime" MinVersion="1.1"/>
    </Sets>
  </Requirements>
  <DefaultSettings>
    <SourceLocation DefaultValue="${base}index.html"/>
  </DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Workbook">
        <Runtimes>
          <Runtime resid="Page.Url" lifetime="long"/>
        </Runtimes>
        <AllFormFactors>
          <ExtensionPoint xsi:type="CustomFunctions">
            <Script>
              <SourceLocation resid="Script.Url"/>
            </Script>
            <Page>
              <SourceLocation resid="Page.Url"/>
            </Page>
            <Metadata>
              <SourceLocation resid="Metadata.Url"/>
            </Metadata>
            <Namespace resid="Namespace"/>
          </ExtensionPoint>
        </AllFormFactors>
        <DesktopFormFactor>
          <GetStarted>
            <Title resid="Label"/>
            <Description resid="Tip"/>
            <LearnMoreUrl resid="Page.Url"/>
          </GetStarted>
          <FunctionFile resid="Page.Url"/>
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <OfficeTab id="TabHome">
              <Group id="Pane.Group">
                <Label resid="Label"/>
                <Icon>
                  <bt:Image size="16" resid="Icon.16"/>
                  <bt:Image size="32" resid="Icon.32"/>
                  <bt:Image size="80" resid="Icon.80"/>
                </Icon>
                <Control xsi:type="Button" id="Pane.Button">
                  <Label resid="Label"/>
                  <Supertip>
                    <Title resid="Label"/>
                    <Description resid="Tip"/>
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="Icon.16"/>
                    <bt:Image size="32" resid="Icon.32"/>
                    <bt:Image size="80" resid="Icon.80"/>
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <SourceLocation resid="Page.Url"/>
                  </Action>
                </Control>
              </Group>
            </OfficeTab>
          </ExtensionPoint>
        </DesktopFormFactor>
      </Host>
    </Hosts>
    <Resources>
      <bt:Images>
        <bt:Image id="Icon.16" DefaultValue="${base}icon-16.png"/>
        <bt:Image id="Icon.32" DefaultValue="${base}icon-32.png"/>
        <bt:Image id="Icon.80" DefaultValue="${base}icon-80.png"/>
      </bt:Images>
      <bt:Urls>
        <bt:Url id="Script.Url" DefaultValue="${base}index.js"/>
        <bt:Url id="Page.Url" DefaultValue="${base}index.html"/>
        <bt:Url id="Metadata.Url" DefaultValue="${base}functions.json"/>
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="Namespace" DefaultValue="${namespace}"/>
        <bt:String id="Label" DefaultValue="${text(name.slice(0, 125))}"/>
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="Tip" DefaultValue="Shows whether the functions of ${text(name)} are ready"/>
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
`);
console.log(`${name}: ${functions.length} functions, =${namespace}.${metadata(functions).functions[0].name}(…)`);
console.log(`Serve ${resolve(to)} at ${base} and upload its manifest.xml in Excel.`);
process.exit(0);
