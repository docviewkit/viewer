import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { createHash } from "node:crypto";
import { readFile } from "node:fs/promises";
import { createInterface } from "node:readline";
import { after, before, test } from "node:test";
import { chromium, webkit } from "playwright-core";
import { registerFonts } from "../dist/font.js";
import { readZipEntries, writeZipEntries } from "./accuracy-metamorphic.mjs";

const fixture = "word-page-bottom-footer.docx";
const entries = readZipEntries(await readFile(new URL(`../tests/fixtures/${fixture}`, import.meta.url)));
const blueFooter = writeZipEntries(entries.map(entry => {
  if (entry.name !== "word/footer1.xml") return entry;
  const xml = new TextDecoder().decode(entry.data).replaceAll('w:val="000000"', 'w:val="0066CC"');
  return { ...entry, data: new TextEncoder().encode(xml) };
}));

let server, url;
before(async () => {
  server = spawn(process.execPath, ["scripts/serve.mjs", "--port", "0"], { stdio: ["ignore", "pipe", "inherit"] });
  url = await new Promise((resolve, reject) => {
    createInterface({ input: server.stdout }).once("line", line => resolve(new URL(line.split(" ").at(-1))));
    server.once("error", reject);
    server.once("exit", code => reject(new Error(`Viewer server exited: ${code}`)));
  });
});
after(() => server?.kill());

test("the footer uses Aptos space advances only for its substitutes", async () => {
  for (const [authored, local, expected] of [
    ["Aptos", "Helvetica Neue", 416 / 2048], ["Aptos", "Carlito", 416 / 2048],
    ["Aptos", "Aptos", undefined], ["Aptos Narrow", "Helvetica Neue", undefined],
  ]) {
    const fonts = await registerFonts([], 100, {
      FontFace: class {
        constructor(_family, source) { this.source = source; }
        async load() {
          if (this.source !== `local("${local}")`) throw new Error("Font unavailable");
          return this;
        }
      },
      fontSet: { add() {}, delete() {}, check() { return true; } },
    }, undefined, [], [authored], {
      policy: "local-first", fontAlternateNames: [{ family: authored, names: ["Helvetica Neue"] }],
    });
    assert.equal(fonts.resolve(authored).spaceAdvanceEm, expected, `${authored} → ${local}`);
    fonts.close();
  }
});

// Compare the actual colors on the white page. The fixture's only marks are Body and the anchored footer.
function installPageSampler() {
  window.sampleWordPage = image => {
    const canvas = document.createElement("canvas");
    canvas.width = image.naturalWidth || image.width;
    canvas.height = image.naturalHeight || image.height;
    const ctx = canvas.getContext("2d");
    ctx.fillStyle = "white";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.drawImage(image, 0, 0);
    function strip(top, bottom) {
      const y = Math.floor(canvas.height * top);
      const height = Math.ceil(canvas.height * bottom) - y;
      const width = Math.ceil(canvas.width / 3);
      const { data } = ctx.getImageData(0, y, width, height);
      let darkest = [255, 255, 255];
      let lines = 0;
      let previousInk = false;
      for (let row = 0; row < height; row++) {
        let ink = false;
        for (let col = 0; col < width; col++) {
          const i = (row * width + col) * 4;
          if (data[i] < darkest[0]) darkest = [data[i], data[i + 1], data[i + 2]];
          if (data[i] < 235) ink = true;
        }
        if (ink && !previousInk) lines++;
        previousInk = ink;
      }
      return { darkest, lines };
    }
    return { top: strip(0, .06), body: strip(.06, .25), middle: strip(.44, .56), footer: strip(.8, 1), bottom: strip(.94, 1) };
  };
}

function checkPage(page, expectedInk, label) {
  assert.equal(page.top.lines, 0, `${label}: unexpected text in top margin`);
  assert.equal(page.bottom.lines, 1, `${label}: footer must fit on one line`);
  assert.ok(page.body.darkest.every(c => c < 20), `${label}: body text must stay black`);
  assert.ok(page.bottom.darkest.every((c, i) => Math.abs(c - expectedInk[i]) < 16),
    `${label}: expected ${expectedInk}, got ${page.bottom.darkest}`);
}

for (const browserType of [chromium, webkit]) {
  test(`${browserType.name()} renders uncached PAGE and NUMPAGES in the supplied Word footer`, async t => {
    // The original footer part is byte-for-byte intact. Two paragraphs
    // replace the supplied checklist to give the fields distinct page values.
    const browser = await browserType.launch();
    t.after(() => browser.close());
    const page = await browser.newPage();
    const original = "word-footer-page-count.docx";
    const roman = "roman-footer.docx";
    const bytes = await readFile(new URL(`../tests/fixtures/${original}`, import.meta.url));
    const romanFooter = writeZipEntries(readZipEntries(bytes).map(entry => {
      if (entry.name !== "word/footer1.xml") return entry;
      const xml = new TextDecoder().decode(entry.data)
        .replace('w:instr="PAGE"', 'w:instr="PAGE \\* ROMAN"')
        .replace('w:instr="NUMPAGES"', 'w:instr="NUMPAGES \\* roman"');
      return { ...entry, data: new TextEncoder().encode(xml) };
    }));
    await page.route(`**/tests/fixtures/${roman}`, route => route.fulfill({ body: Buffer.from(romanFooter) }));
    for (const [file, expected] of [
      [original, ["第1页/共2页", "第2页/共2页"]],
      [roman, ["第I页/共ii页", "第II页/共ii页"]],
    ]) {
      await page.goto(new URL(`examples/viewer.html?fixture=${file}`, url).href);
      await page.waitForFunction(() => document.documentElement.dataset.ready === "true");
      const viewer = page.locator("#viewer");
      assert.equal(await viewer.evaluate(element => element.state.unitCount), 2);
      await viewer.locator('[data-action="interaction-mode"][data-interaction-mode="text"]').click();
      for (const [unitIndex, text] of expected.entries()) {
        await viewer.evaluate((element, index) => element.reveal({ kind: "unit", unitIndex: index }), unitIndex);
        const footer = viewer.locator(`[data-object-id="docx:footer:${unitIndex}:0"][data-layout-source="render"]`);
        assert.equal((await footer.textContent()).replaceAll(" ", ""), text);
      }
    }
  });

  test(`${browserType.name()} paints a centered Word drawing at its declared anchor`, async t => {
    const browser = await browserType.launch();
    t.after(() => browser.close());
    const page = await browser.newPage({ viewport: { width: 1250, height: 1400 } });
    await page.addInitScript(installPageSampler);
    for (const reference of ["page", "paragraph", "line"]) {
      const file = `center-${reference}.docx`;
      const bytes = writeZipEntries(entries.map(entry => {
        if (entry.name !== "word/footer1.xml") return entry;
        const xml = new TextDecoder().decode(entry.data).replace(
          '<wp:positionV relativeFrom="page"><wp:align>bottom',
          `<wp:positionV relativeFrom="${reference}"><wp:align>center`);
        return { ...entry, data: new TextEncoder().encode(xml) };
      }));
      await page.route(`**/tests/fixtures/${file}`, route => route.fulfill({ body: Buffer.from(bytes) }));
      await page.goto(new URL(`examples/viewer.html?fixture=${file}`, url).href);
      await page.waitForFunction(() => document.documentElement.dataset.ready === "true");
      const pixels = await page.locator(".surface").evaluate(canvas => window.sampleWordPage(canvas));
      assert.equal(pixels.middle.lines, reference === "page" ? 1 : 0, reference);
      assert.equal(pixels.footer.lines, reference === "page" ? 0 : 1, reference);
    }
  });

  test(`${browserType.name()} paints anchored Word footer text in the screen and authored colors`, { timeout: 45_000 }, async t => {
    const browser = await browserType.launch();
    t.after(() => browser.close());
    const page = await browser.newPage({ viewport: { width: 1250, height: 1400 } });
    const errors = [];
    page.on("pageerror", error => errors.push(error.message));
    page.on("console", message => { if (message.type() === "error") errors.push(message.text()); });
    await page.addInitScript(installPageSampler);
    await page.route("**/tests/fixtures/blue-footer.docx", route => route.fulfill({ body: Buffer.from(blueFooter) }));
    for (const [file, authored, muted] of [
      [fixture, [0, 0, 0], [128, 128, 128]],
      ["blue-footer.docx", [0, 102, 204], [128, 179, 230]],
    ]) {
      await page.goto(new URL(`examples/viewer.html?fixture=${file}`, url).href);
      await page.waitForFunction(() => document.documentElement.dataset.ready === "true");
      checkPage(await page.locator(".surface").evaluate(canvas => window.sampleWordPage(canvas)), muted, `${file} Viewer`);
      const samples = await page.evaluate(async name => {
        const { createOfficeEngine } = await import("/dist/engine.js");
        const engine = await createOfficeEngine();
        const doc = await engine.open(new Uint8Array(await (await fetch(`/tests/fixtures/${name}`)).arrayBuffer()));
        try {
          const samples = [];
          for (const options of [{}, { dimHeaderFooterText: true }, { dimHeaderFooterText: false }]) {
            const frame = await doc.render({ unitIndex: 0, scale: 2, includeTextFragments: true, ...options });
            try {
              const fragments = frame.textFragments;
              const footer = fragments.find(fragment => fragment.text.includes("JOYNEXT"));
              samples.push({
                text: fragments.map(fragment => fragment.text).join(""),
                footerX: footer?.transform.e,
                pixels: window.sampleWordPage(frame.bitmap),
              });
            } finally { frame.bitmap.close(); }
          }
          return samples;
        } finally { doc.close(); engine.close(); }
      }, file);
      for (const [index, { text, footerX, pixels }] of samples.entries()) {
        assert.match(text, /Body/);
        assert.match(text, /JOYNEXT-Internal/);
        // Microsoft Word places the J at 49.78 pt on this US Letter page.
        assert.ok(Math.abs(footerX - 66.37) < 1.5, `Footer starts at ${footerX} CSS px`);
        checkPage(pixels, index === 1 ? muted : authored, `${file} SDK render ${index}`);
      }
      await page.evaluate(() => {
        const observer = new MutationObserver(() => {
          const frame = document.querySelector("body > iframe");
          if (!frame?.contentWindow) return;
          observer.disconnect();
          // Sample the images handed to the print dialog without opening a native dialog.
          frame.contentWindow.print = () => { frame.dataset.printReady = "true"; };
        });
        observer.observe(document.body, { childList: true });
        document.querySelector("#viewer").shadowRoot.querySelector('[data-action="print"]').click();
      });
      const printFrame = page.locator('body > iframe[data-print-ready="true"]');
      await printFrame.waitFor({ state: "attached", timeout: 10_000 });
      const printed = await printFrame.evaluate(frame => window.sampleWordPage(frame.contentDocument.querySelector(".print-page img")));
      checkPage(printed, authored, `${file} print`);
    }
    assert.deepEqual(errors, []);
  });
}

// The first section retains the supplied standard's frame styles, nested table,
// inline logo pictures, form fields and connectors. Positions are in CSS px
// on the 794 px wide page exported by Word.
for (const browserType of [chromium, webkit]) {
  test(`${browserType.name()} lays out the supplied standard cover`, async t => {
    const browser = await browserType.launch();
    t.after(() => browser.close());
    const page = await browser.newPage({ viewport: { width: 1400, height: 1250 } });
    const errors = [];
    page.on("pageerror", error => errors.push(error.message));
    page.on("console", message => { if (message.type() === "error") errors.push(message.text()); });
    await page.goto(new URL("examples/viewer.html?fixture=word-framed-standard-cover.docx", url).href);
    await page.waitForFunction(() => document.documentElement.dataset.ready === "true");
    const viewer = page.locator("#viewer");
    await viewer.locator('[data-interaction-mode="text"]').click();
    const cover = viewer.locator('.stage');
    await cover.locator(".text-layer-fragment").first().waitFor();
    const { fragments, rules, logoBottom } = await cover.evaluate(surface => {
      const pageBox = surface.getBoundingClientRect();
      const scale = 794 / pageBox.width;
      const fragments = [...surface.querySelectorAll(".text-layer-fragment")].map(el => {
        const rect = el.getBoundingClientRect();
        return { text: el.textContent, x: (rect.x - pageBox.x) * scale, y: (rect.y - pageBox.y) * scale };
      });
      const canvas = surface.querySelector("canvas");
      const ctx = canvas.getContext("2d");
      const ratio = canvas.width / 794;
      function ink(x, y, w, h) {
        const { data } = ctx.getImageData(Math.round(x * ratio), Math.round(y * ratio),
          Math.ceil(w * ratio), Math.ceil(h * ratio));
        let inkPixels = 0;
        for (let i = 0; i < data.length; i += 4) if (data[i + 3] > 128 && data[i] < 180) inkPixels++;
        return inkPixels / (data.length / 4);
      }
      function bottomOfInk(x, width) {
        for (let y = 151; y >= 80; y--) if (ink(x, y, width, 1) > .06) return y;
        return null;
      }
      return { fragments, rules: [283, 971].map(y => ink(100, y - 2, 630, 5)),
        logoBottom: [bottomOfInk(346, 45), bottomOfInk(393, 18), bottomOfInk(419, 270)] };
    });
    function near(text, x, y, dx = 10, dy = 10) {
      assert.ok(fragments.some(f => f.text === text && Math.abs(f.x - x) <= dx && Math.abs(f.y - y) <= dy),
        `Expected "${text}" near (${x}, ${y}), found ${JSON.stringify(fragments.filter(f => f.text === text))}`);
    }
    near("ICS", 91, 40);
    near("CCS", 91, 62);
    near("点击此处添加", 125, 40);
    near("点击此处添加", 125, 62);
    assert.ok(fragments.some(f => f.text === "ICCOA" && Math.abs(f.x - 416) < 12));
    assert.ok(logoBottom.every(y => y !== null && Math.abs(y - 135) <= 6),
      `Expected the two pictures and ICCOA to share Word's baseline: ${logoBottom}`);
    near("智慧车联开放联盟团体标准", 87, 157);
    near("T/ICCOA", 550, 219, 15);
    near("数字钥匙", 165, 436, 10, 12);
    near("部分：两轮车钥匙", 390, 436, 12, 12);
    near("Digital", 276, 504);
    near("草案版次选择", 368, 634);
    near("在提交反馈意见时，请将您知道的相关专利连同支持性文件一并附上。", 195, 731, 10, 16);
    near("智慧车联开放联", 290, 997, 12, 12);
    near("实施", 701, 950);
    assert.ok(rules.every(value => value > .07), `Missing horizontal rules: ${rules}`);
    assert.deepEqual(errors, []);
  });
}

for (const browserType of [chromium, webkit]) {
  test(`${browserType.name()} keeps the standard's glossary below its introduction`, async t => {
    const browser = await browserType.launch();
    t.after(() => browser.close());
    const page = await browser.newPage({ viewport: { width: 1400, height: 1250 } });
    await page.goto(new URL("examples/viewer.html?fixture=word-anchored-glossary.docx", url).href);
    await page.waitForFunction(() => document.documentElement.dataset.ready === "true");
    const viewer = page.locator("#viewer");
    await viewer.locator('[data-interaction-mode="text"]').click();
    const snapshot = await page.waitForFunction(() => {
      const sheets = document.querySelector("#viewer").shadowRoot.querySelectorAll('.stage, .continuous-page[data-unit-index="0"]');
      for (const sheet of sheets) {
        const rows = Array.from(sheet.querySelectorAll(".text-layer-fragment"), el => {
          const { top, bottom, left } = el.getBoundingClientRect();
          return { text: el.textContent.trim(), top, bottom, left };
        }).filter(row => row.bottom > row.top);
        if (rows.some(row => row.text === "API")) return rows;
      }
    });
    const lines = await snapshot.jsonValue();
    const find = text => {
      const fragment = lines.find(f => f.text === text);
      assert.ok(fragment, `Missing text fragment "${text}"`);
      return fragment;
    };
    for (const [number, heading] of [["3", "术语和定义"], ["4", "缩略语与符号"]]) {
      const title = find(heading);
      assert.ok(lines.some(f => f.text === number && f.left < title.left && Math.abs(f.top - title.top) < 5),
        `Incorrect chapter number for ${heading} at ${title.top}: ${JSON.stringify(lines.filter(f => f.text === number))}`);
    }
    find("3.1");
    const intro = find("以下缩略语适用于本文件：");
    const first = find("API");
    assert.ok(find("缩略语与符号").bottom < intro.top && intro.bottom <= first.top + 1,
      "The introduction must fit on one line above the table");
    const terms = ["API", "App", "BLE", "CA", "CSR", "DKF", "MTU", "NFC", "RKE", "RPA", "RSSI", "SE", "TEE", "SAR", "UWB"];
    const rows = terms.map(term => {
      const row = lines.find(f => f.text === term && f.top >= first.top && Math.abs(f.left - first.left) < 2);
      assert.ok(row, `Missing glossary entry ${term}`);
      return row;
    });
    assert.ok(rows.every((row, i) => i === 0 || row.top > rows[i - 1].top + 5));
    const nextHeading = lines.find(f => f.text === "系统架构及功能要求");
    if (nextHeading) {
      assert.ok(rows.at(-1).bottom < nextHeading.top);
    } else {
      await viewer.evaluate(element => element.reveal({ kind: "unit", unitIndex: 1 }));
      const nextPage = viewer.locator('.continuous-page[data-unit-index="1"]');
      await nextPage.getByText("系统架构及功能要求", { exact: true }).first().waitFor({ state: "attached" });
    }
  });
}

test("a text-anchored glossary that cannot fit moves with its anchor paragraph", async t => {
  const entries = readZipEntries(await readFile(new URL("../tests/fixtures/word-anchored-glossary.docx", import.meta.url)));
  // Change only the bottom margin to exercise the same source table near a page boundary.
  const shorter = writeZipEntries(entries.map(entry => entry.name !== "word/document.xml" ? entry : {
    ...entry, data: new TextEncoder().encode(new TextDecoder().decode(entry.data)
      .replace('w:bottom="1134"', 'w:bottom="3400"')),
  }));
  const browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  await page.route("**/tests/fixtures/short-glossary.docx", route => route.fulfill({ body: Buffer.from(shorter) }));
  await page.goto(new URL("examples/viewer.html?fixture=short-glossary.docx", url).href);
  await page.waitForFunction(() => document.documentElement.dataset.ready === "true");
  const pages = await page.evaluate(async () => {
    const { createOfficeEngine } = await import("/dist/engine.js");
    const engine = await createOfficeEngine();
    try {
      const doc = await engine.open(new Uint8Array(await (await fetch("/tests/fixtures/short-glossary.docx")).arrayBuffer()));
      try {
        const pages = [];
        for (let i = 0; i < doc.info.units.length; i++) {
          pages.push((await doc.listObjects({ unitIndex: i })).filter(o => o.text).map(o => ({ text: o.text, ...o.bounds })));
        }
        return pages;
      } finally { await doc.close(); }
    } finally { await engine.close(); }
  });
  assert.ok(pages[0].some(o => o.text === "缩略语与符号"));
  assert.ok(!pages[0].some(o => o.text === "API"));
  const intro = pages[1]?.find(o => o.text === "以下缩略语适用于本文件：");
  const first = pages[1]?.find(o => o.text === "API");
  assert.ok(intro && first && intro.y + intro.height <= first.y);
});

// Run with ICCOA_DOCX pointing to the complete supplied original. The page
// boundaries and geometry below were read from Word's 96 dpi native export.
for (const browserType of [chromium, webkit]) {
  test(`${browserType.name()} paginates the original ICCOA standard with Word's footers and centered figure 1`,
    { skip: !process.env.ICCOA_DOCX }, async t => {
      const bytes = await readFile(process.env.ICCOA_DOCX);
      assert.equal(createHash("sha256").update(bytes).digest("hex"),
        "34f552134a4e3dfa3c1b4b6a3e5276bd71a17fd1e5500aa6a2c460b416289029", "Original supplied DOCX");
      const browser = await browserType.launch();
      t.after(() => browser.close());
      const page = await browser.newPage({ viewport: { width: 1400, height: 1250 } });
      const errors = [];
      page.on("pageerror", error => errors.push(error.message));
      page.on("console", message => { if (message.type() === "error") errors.push(message.text()); });
      await page.route("**/tests/fixtures/iccoa-original.docx", route => route.fulfill({ body: bytes }));
      await page.goto(new URL("examples/viewer.html?fixture=iccoa-original.docx", url).href);
      await page.waitForFunction(() => document.documentElement.dataset.ready === "true");
      const viewer = page.locator("#viewer");
      assert.equal(await viewer.evaluate(v => v.state.unitCount), 32);
      await viewer.locator('[data-interaction-mode="text"]').click();
      async function renderedPage(number) {
        await viewer.evaluate((v, index) => v.reveal({ kind: "unit", unitIndex: index }), number - 1);
        const sheet = viewer.locator(`.continuous-page[data-unit-index="${number - 1}"][data-rendered="true"]`);
        await sheet.locator(".text-layer-fragment").first().waitFor();
        return sheet;
      }
      const footers = [];
      for (let number = 1; number <= 32; number++) {
        const sheet = await renderedPage(number);
        footers.push(await sheet.evaluate(el => {
          const canvas = el.querySelector("canvas");
          const left = canvas.getBoundingClientRect().left;
          const runs = [...el.querySelectorAll('[data-object-id^="docx:footer:"] .text-layer-fragment')];
          return {
            text: runs.map(run => run.textContent).join("").trim(),
            // At device scale 1 the text layer uses the rendered bitmap's pixels
            // even while the fit-to-width viewport is resizing.
            right: runs.length ? (runs.at(-1).getBoundingClientRect().right - left) * 794 / canvas.width : null,
          };
        }));
      }
      assert.deepEqual(footers.map(f => f.text), ["", "I", "II", "III", "IV",
        ...Array.from({ length: 27 }, (_, i) => String(i + 5))], "Word footer on each physical page");
      footers.slice(1).forEach(({ right }, i) => assert.ok(Math.abs(right - 703) < 3,
        `Page ${i + 2} footer ends at ${right}, expected 703 CSS px (227 twips inside the margin)`));
      const toc = await renderedPage(2);
      assert.ok((await toc.textContent()).includes("APDU"));
      assert.ok(!(await toc.textContent()).includes("总体介绍"));
      assert.ok((await (await renderedPage(3)).textContent()).includes("总体介绍"));
      assert.ok((await (await renderedPage(6)).textContent()).includes("系统架构及功能要求"));
      assert.ok((await (await renderedPage(8)).textContent()).includes("midShareCert"), "Certificate row starts on page 8");
      const figure = await renderedPage(10);
      const geometry = await figure.evaluate(el => {
        const page = el.getBoundingClientRect();
        const scale = 794 / page.width;
        const fragments = [...el.querySelectorAll(".text-layer-fragment")].map(f => {
          const r = f.getBoundingClientRect();
          return { text: f.textContent.trim(), x: (r.x - page.x) * scale, y: (r.y - page.y) * scale,
            end: (r.right - page.x) * scale };
        });
        const title = fragments.find(f => f.text === "开通车主钥匙证书关系");
        const label = title && fragments.find(f => f.text.startsWith("图") && Math.abs(f.y - title.y) < 4 && f.x < title.x);
        return { title, label };
      });
      assert.ok(geometry.title && geometry.label, "Figure 1 and its caption must appear together on page 10");
      assert.ok(Math.abs((geometry.label.x + geometry.title.end) / 2 - 406) < 5, "Caption group center");
      assert.ok(Math.abs(geometry.title.x - 354) < 8 && Math.abs(geometry.label.x - 319) < 8, "Figure number and text spacing");
      const image = await page.evaluate(async () => {
        const { createOfficeEngine } = await import("/dist/engine.js");
        const engine = await createOfficeEngine();
        try {
          const doc = await engine.open(new Uint8Array(await (await fetch("/tests/fixtures/iccoa-original.docx")).arrayBuffer()));
          try {
            return (await doc.listObjects({ unitIndex: 9 })).find(o => o.id.endsWith(":14") && o.id.startsWith("docx:drawing:"))?.bounds;
          } finally { doc.close(); }
        } finally { engine.close(); }
      });
      assert.ok(image && Math.abs(image.x + image.width / 2 - 408) < 4
        && Math.abs(image.width - 310) < 1 && Math.abs(image.height - 344) < 1, "Centered authored image extent");
      assert.ok(Math.abs(image.y - 445) < 15, "Figure follows the continued certificate table on page 10");
      assert.ok(geometry.title.y >= image.y + image.height && geometry.title.y - image.y - image.height < 24);
      assert.deepEqual(errors, []);
    });
}

for (const browserType of [chromium, webkit]) {
  test(`${browserType.name()} matches Word's table edges in the supplied TSP checklist`,
    { skip: !process.env.TSP_CHECKLIST_DOCX }, async t => {
      const bytes = await readFile(process.env.TSP_CHECKLIST_DOCX);
      assert.equal(createHash("sha256").update(bytes).digest("hex"),
        "6a4b6e9ba7a01d240ff90a4c242332450515600bae7ec9d3fe8ba7ac86aba13f");
      const browser = await browserType.launch();
      t.after(() => browser.close());
      const page = await browser.newPage();
      const errors = [];
      page.on("pageerror", error => errors.push(error.message));
      page.on("console", message => { if (message.type() === "error") errors.push(message.text()); });
      await page.route("**/tests/fixtures/tsp-checklist.docx", route => route.fulfill({ body: bytes }));
      await page.goto(new URL("examples/viewer.html?fixture=tsp-checklist.docx", url).href);
      await page.waitForFunction(() => document.documentElement.dataset.ready === "true");
      const cells = await page.evaluate(async () => {
        const { createOfficeEngine } = await import("/dist/engine.js");
        const engine = await createOfficeEngine();
        try {
          const doc = await engine.open(new Uint8Array(await (await fetch("/tests/fixtures/tsp-checklist.docx")).arrayBuffer()));
          try {
            const cells = [];
            for (const unit of doc.info.units) {
              for (const { id, bounds } of await doc.listObjects({ unitIndex: unit.index, types: ["cell"] })) {
                const match = /^docx:table:(\d+)(?::fragment:\d+)?:row:(\d+):column:(\d+):fragment:\d+$/.exec(id);
                if (match) cells.push({ table: +match[1], row: +match[2], col: +match[3], x: bounds.x, right: bounds.x + bounds.width });
              }
            }
            return cells;
          } finally { doc.close(); }
        } finally { engine.close(); }
      });
      // Vertical borders measured in Word's native 96 dpi export.
      const checklist = [68, 106, 472, 635, 695, 805, 1054];
      const edges = [[60, 174, 552, 665, 1047], ...Array(8).fill(checklist),
        [70, 266, 463, 660, 856, 1052], [60, 389, 718, 1047]];
      const rowCounts = [3, 7, 5, 9, 8, 5, 4, 3, 3, 2, 1];
      for (const [table, expected] of edges.entries()) {
        const actual = cells.filter(cell => cell.table === table);
        assert.equal(new Set(actual.map(cell => `${cell.row}:${cell.col}`)).size, rowCounts[table] * (expected.length - 1));
        for (const { row, col, x, right } of actual) {
          assert.ok(Math.abs(x - expected[col]) < 1.5 && Math.abs(right - expected[col + 1]) < 1.5,
            `Table ${table + 1}, row ${row + 1}, column ${col + 1}: ${x}–${right}, expected ${expected[col]}–${expected[col + 1]}`);
        }
      }
      assert.deepEqual(errors, []);
    });
}
