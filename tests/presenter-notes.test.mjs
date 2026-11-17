import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import test from "node:test";
import { createOfficeEngine as baseEngine } from "../dist/engine.js";
import { extendedFormatPack } from "../dist/extended-formats.js";
function createOfficeEngine(options) {
  return baseEngine({ fontPolicy: "local-first", formatPack: async () => ({
    async load(candidate) { return readFile(await extendedFormatPack.load(candidate)); }
  }), ...options });
}


test("real presentation notes survive format adapters and the Wasm protocol", async () => {
  const wasm = await readFile(new URL("../dist/office-viewer-core.wasm", import.meta.url));
  const engine = await createOfficeEngine({ wasm, execution: "inline" });
  try {
    for (const extension of ["ppt", "odp", "fodp", "key"]) {
      const document = await engine.open(await readFile(new URL(`fixtures/presenter-notes.${extension}`, import.meta.url)));
      try {
        assert.equal(document.info.units.length, 3);
        for (const [index, expected] of ["vehicle", "cost", "BTCS"].entries()) {
          const unit = document.info.units[index];
          assert.ok(unit.speakerNotes?.includes(expected), `${extension} slide ${index}: ${unit.speakerNotes}`);
          assert.ok(unit.speakerNotesPart);
        }
        const objects = await document.listObjects();
        assert.ok(!objects.some(object => object.text?.includes("The current demo validates BTCS ranging")));
      } finally { document.close(); }
    }
  } finally { engine.close(); }
});
