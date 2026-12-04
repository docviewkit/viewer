import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { createInterface } from "node:readline";
import { before, after, test } from "node:test";
import { chromium, webkit } from "playwright-core";

let server, url;
before(async () => {
  server = spawn(process.execPath, ["scripts/serve.mjs", "--port", "0"], { stdio: ["ignore", "pipe", "inherit"] });
  url = await new Promise((resolve, reject) => {
    createInterface({ input: server.stdout }).on("line", line => {
      const match = line.match(/https?:\/\/\S+/u);
      if (match) resolve(match[0]);
    });
    server.once("exit", code => reject(new Error(`Viewer server exited: ${code}`)));
  });
});
after(() => server?.kill());

for (const engine of [chromium, webkit]) {
  test(`${engine.name()}: Viewer input respects IME and keeps visible keyboard focus`, { timeout: 90_000 }, async t => {
    const browser = await engine.launch();
    t.after(() => browser.close());
    const page = await browser.newPage();
    const errors = [];
    page.on("pageerror", error => errors.push(error.message));
    page.on("console", message => { if (message.type() === "error") errors.push(message.text()); });
    await page.goto(`${url}examples/viewer.html?fixture=visual-baseline.pptx`);
    await page.waitForFunction(() => document.documentElement.dataset.ready === "true");
    const viewer = page.locator("docviewkit-viewer");
    await t.test("IME cancellation does not close document search", async () => {
      for (const composition of [{ isComposing: true }, { keyCode: 229 }]) {
        await viewer.locator('[data-action="search"]').click();
        const input = viewer.locator(".search-input");
        await input.fill("中文");
        await input.dispatchEvent("keydown", { key: "Escape", bubbles: true, ...composition });
        assert.equal(await input.isVisible(), true, `IME Escape must preserve search: ${JSON.stringify(composition)}`);
        assert.equal(await input.inputValue(), "中文");
        await input.press("Escape");
        assert.equal(await input.isVisible(), false);
        assert.equal(await viewer.locator('[data-action="search"]').evaluate(el => el.matches(":focus")), true);
      }
    });
    await t.test("IME confirmation does not commit a partial zoom", async () => {
      const zoom = viewer.locator(".zoom-input");
      for (const composition of [{ isComposing: true }, { keyCode: 229 }]) {
        const before = await viewer.evaluate(v => v.state.zoom);
        await zoom.fill("123");
        await zoom.dispatchEvent("keydown", { key: "Enter", bubbles: true, ...composition });
        assert.equal(await viewer.evaluate(v => v.state.zoom), before);
        await zoom.press("Escape");
      }
      await zoom.fill("125");
      await zoom.press("Enter");
      assert.equal(await viewer.evaluate(v => v.state.zoom), 1.25);
    });
    await t.test("search focus survives forced colors without relying on shadows", async () => {
      await page.emulateMedia({ forcedColors: "active" });
      const input = viewer.locator(".search-input");
      if (!await input.isVisible()) await viewer.locator('[data-action="search"]').click();
      await input.focus();
      const outline = await viewer.locator(".search").evaluate(el => {
        const style = getComputedStyle(el);
        return { width: parseFloat(style.outlineWidth), style: style.outlineStyle };
      });
      assert.ok(outline.width >= 2 && outline.style !== "none", JSON.stringify(outline));
    });
    assert.deepEqual(errors, []);
  });
}

for (const engine of [chromium, webkit]) {
  test(`${engine.name()}: Keynote bar lighting follows the native depth controls`, { timeout: 90_000 }, async t => {
    const browser = await engine.launch();
    t.after(() => browser.close());
    // Real Keynote controls, with only unused media and thumbnails removed.
    // Keynote's PDF exports put the long blue bar's center near RGB 125/199/254
    // at 60% slide width, with a much wider dark upper edge at 100% depth.
    for (const depth of [0, 100]) {
      const page = await browser.newPage();
      const errors = [];
      page.on("pageerror", error => errors.push(error.message));
      page.on("console", message => { if (message.type() === "error") errors.push(message.text()); });
      await page.goto(`${url}examples/viewer.html`);
      await page.waitForFunction(() => document.documentElement.dataset.ready === "true");
      await page.locator("#viewer-file-input").setInputFiles(`tests/fixtures/bar-depth${depth}-camera.key`);
      await page.waitForFunction(() => {
        const viewer = document.querySelector("docviewkit-viewer");
        return viewer.state.info?.format === "keynote" && viewer.state.status === "ready";
      });
      const surface = page.locator("docviewkit-viewer").locator("canvas.surface:visible").first();
      const samples = await surface.evaluate(canvas => {
        const { width, height } = canvas;
        const pixels = canvas.getContext("2d").getImageData(0, 0, width, height).data;
        return [0.22, 0.4, 0.6].map(fraction => {
          const x = Math.round(fraction * width);
          const rgb = y => pixels.subarray(4 * (y * width + x), 4 * (y * width + x) + 3);
          const blue = y => rgb(y)[2] - rgb(y)[0] > 40;
          let bottom = height - 1;
          while (bottom > 0 && !blue(bottom)) bottom--;
          let top = bottom;
          while (top > 0 && blue(top - 1)) top--;
          if (bottom - top < 8) throw new Error("Could not locate the long blue bar");
          return [0.05, 0.55].map(y => Array.from(rgb(Math.round(top + (bottom - top) * y))));
        });
      });
      const [[, left], [upper, middle], [, right]] = samples;
      assert.ok(right[0] - left[0] >= 12, `longitudinal highlight: ${left} to ${right}`);
      const native = depth === 0 ? [125, 199, 254] : [120, 190, 255];
      assert.ok(right.every((channel, i) => Math.abs(channel - native[i]) <= 15), `native ${native}, got ${right}`);
      const edgeContrast = middle[0] - upper[0];
      assert.ok(depth === 0 ? edgeContrast < 25 : edgeContrast > 30, `depth ${depth}, edge contrast ${edgeContrast}`);
      assert.deepEqual(errors, []);
      await page.close();
    }
  });
}
