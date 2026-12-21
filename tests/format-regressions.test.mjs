import assert from "node:assert/strict";
import { readFile, readdir } from "node:fs/promises";
import test from "node:test";
import { createOfficeEngine } from "../dist/engine.js";
import { extendedFormatPack } from "../dist/extended-formats.js";
import { readZipEntries, writeZipEntries } from "../scripts/accuracy-metamorphic.mjs";

const fixture = name => readFile(new URL(`fixtures/${name}`, import.meta.url));
const core = await readFile(new URL("../dist/office-viewer-core.wasm", import.meta.url));
const formatPack = async () => ({ load: async name => readFile(await extendedFormatPack.load(name)) });

async function snapshot(bytes) {
  const engine = await createOfficeEngine({ execution: "inline", wasm: core, formatPack });
  try {
    const doc = await engine.open(bytes);
    try {
      return { units: doc.info.units, objects: await doc.listObjects(), diagnostics: doc.diagnostics() };
    } finally { doc.close(); }
  } finally { engine.close(); }
}

function editPart(bytes, name, edit) {
  const entries = readZipEntries(bytes);
  const entry = entries.find(item => item.name === name);
  assert.ok(entry);
  const original = new TextDecoder().decode(entry.data);
  const changed = edit(original);
  assert.notEqual(changed, original);
  entry.data = new TextEncoder().encode(changed);
  return writeZipEntries(entries);
}

test("native Keynote objects and notes survive removal of the root poster", async () => {
  const bytes = await fixture("presenter-notes.key");
  const entries = readZipEntries(bytes);
  const without = entries.filter(e => !/^preview\.(jpg|png)$/u.test(e.name));
  assert.ok(without.length < entries.length);
  const original = await snapshot(bytes);
  assert.equal(original.units.length, 3);
  assert.ok(original.objects.some(o => o.text));
  assert.deepEqual(await snapshot(writeZipEntries(without)), original);
});

test("Word fields use Roman switches in the actual two-page footer", async () => {
  const bytes = await fixture("word-footer-page-count.docx");
  const changed = editPart(bytes, "word/footer1.xml", xml => xml
    .replace('w:instr="PAGE"', 'w:instr="PAGE \\* ROMAN \\* MERGEFORMAT"')
    .replace('w:instr="NUMPAGES"', 'w:instr="NUMPAGES \\* roman"'));
  const { objects } = await snapshot(changed);
  assert.deepEqual(objects.filter(o => o.text?.includes("第")).map(o => o.text.replaceAll(" ", "")),
    ["第I页/共ii页", "第II页/共ii页"]);
});

test("Word centers the footer drawing in its declared reference region", async () => {
  const bytes = await fixture("word-page-bottom-footer.docx");
  for (const reference of ["page", "paragraph", "line"]) {
    const changed = editPart(bytes, "word/footer1.xml", xml => xml.replace(
      '<wp:positionV relativeFrom="page"><wp:align>bottom',
      `<wp:positionV relativeFrom="${reference}"><wp:align>center`));
    const { units, objects } = await snapshot(changed);
    const paragraph = objects.find(o => o.id === "docx:footer:0:0").bounds;
    const drawing = objects.find(o => o.id.startsWith("docx:footer-drawing:")).bounds;
    const center = reference === "page" ? units[0].height / 2 : paragraph.y + paragraph.height / 2;
    assert.ok(Math.abs(drawing.y + drawing.height / 2 - center) < 0.1, reference);
  }
});

test("a stale PPT note reference preserves every slide and the other notes", async () => {
  const bytes = await fixture("presenter-notes.ppt");
  const original = await snapshot(bytes);
  const changed = Buffer.from(bytes);
  // The three 28-byte SlidePersistAtom records are consecutive in this fixture.
  const list = Buffer.from([0x2f, 0, 0xf0, 0x0f, 84, 0, 0, 0]);
  const offset = changed.indexOf(list);
  assert.ok(offset >= 0);
  assert.equal(changed.lastIndexOf(list), offset);
  assert.equal(changed.readUInt16LE(offset + 8 + 28 + 2), 0x03f3);
  changed.writeUInt32LE(0, offset + 8 + 28 + 8);
  const result = await snapshot(changed);
  assert.deepEqual(result.objects, original.objects);
  assert.deepEqual(result.units.map(u => u.speakerNotes),
    [original.units[0].speakerNotes, undefined, original.units[2].speakerNotes]);
  assert.ok(result.diagnostics.some(d => d.message.includes("speaker notes omitted")));
});

test("ODP and FODP notes use the scoped XML namespace", async () => {
  const edit = xml => xml.replace(/<presentation:notes\b[\s\S]*?<\/presentation:notes>/gu, notes =>
    notes.replace("<presentation:notes", '<presentation:notes xmlns:tx="urn:oasis:names:tc:opendocument:xmlns:text:1.0"')
      .replace(/(<\/?)(?:text):/gu, "$1tx:"));
  for (const ext of ["odp", "fodp"]) {
    const bytes = await fixture(`presenter-notes.${ext}`);
    const changed = ext === "odp" ? editPart(bytes, "content.xml", edit) : Buffer.from(edit(bytes.toString()));
    const original = await snapshot(bytes);
    assert.ok(original.units.every(u => u.speakerNotes?.length));
    assert.deepEqual((await snapshot(changed)).units, original.units);
  }
});

test("closing during format pack loading disposes the late engine", async () => {
  let start, load;
  const started = new Promise(resolve => { start = resolve; });
  const loaded = new Promise(resolve => { load = resolve; });
  const engine = await createOfficeEngine({ execution: "inline", wasm: core, formatPack: async () => ({
    async load() { start(); return loaded; },
  }) });
  let closeCount = 0;
  const opening = engine.open(await fixture("presenter-notes.fodp"));
  await started;
  engine.close();
  load({ async open() { assert.fail("late open"); }, close() { closeCount++; } });
  await assert.rejects(opening, error => error.code === "ENGINE_CLOSED");
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(closeCount, 1);
});

test("an SDK inventory missing a dispatched format pack fails validation", async () => {
  const { validateFormatPackFiles } = await import("../scripts/prepare-release.mjs");
  const files = await readdir(new URL("../dist/", import.meta.url));
  await validateFormatPackFiles(files);
  for (const name of ["office-viewer-pdf.wasm", "office-viewer-legacy-office.wasm", "office-viewer-odf.wasm"]) {
    await assert.rejects(validateFormatPackFiles(files.filter(file => file !== name)), { message: `Package is missing format pack: ${name}` });
  }
});

test("linked Word text and presentation table runs retain their exact source ranges", async () => {
  const bytes = editPart(await fixture("word-footer-page-count.docx"), "word/_rels/document.xml.rels",
    xml => xml.replace("</Relationships>", '<Relationship Id="link" TargetMode="External" '
      + 'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
      + 'Target="https://example.com/docs"/></Relationships>'));
  const word = await snapshot(editPart(bytes, "word/document.xml", xml => xml.replace(
    "<w:t>One</w:t></w:r>", '<w:t>O</w:t></w:r><w:hyperlink r:id="link"><w:r><w:t>ne</w:t></w:r></w:hyperlink>')));
  const links = word.objects.filter(o => o.source.kind === "hyperlink");
  assert.deepEqual(links.map(o => o.source.textRange), [[1, 3]]);
  assert.equal(links[0].actions[0].target, "https://example.com/docs");
  assert.ok(Object.isFrozen(links[0].source.textRange));
  const slide = await snapshot(await fixture("table-links.pptx"));
  const runs = slide.objects.filter(o => o.actions?.length);
  assert.deepEqual(runs.map(o => o.source.textRange), [[0, 4]]);
  assert.equal(runs[0].actions[0].target, "https://example.com/docs");
});

test("document links survive format dispatch and public object decoding", async () => {
  for (const extension of ["ppt", "pptx", "odp", "pdf", "xps", "ofd"]) {
    const { objects } = await snapshot(await fixture(`document-links.${extension}`));
    const targets = objects.flatMap(o => o.actions?.map(action => action.target) ?? []);
    assert.ok(targets.includes("https://example.com/docs"), extension);
    const destination = { pptx: "ppt/slides/slide2.xml", odp: "#Last" }[extension] ?? "1";
    assert.ok(targets.includes(destination), extension);
  }
  for (const extension of ["xls", "xlsx", "ods", "fods", "numbers"]) {
    const { objects } = await snapshot(await fixture(`cell-links.${extension}`));
    const targets = objects.flatMap(o => o.actions?.map(action => action.target) ?? []);
    assert.ok(targets.includes("https://example.org/guide"), extension);
    assert.ok(targets.includes(extension === "numbers" ? "1" : "Last Page!B2"), extension);
  }
});
