import { mkdtempSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import type { AddressInfo } from "node:net";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { pathToFileURL } from "node:url";
import { expect, test, type Page } from "@playwright/test";
import { version } from "../package.json";
import { readBack } from "./support/read-back";

const builtFile = resolve("dist/sub-doc-tool.html");
const draftFile = resolve("tests/fixtures/saved-by-word.docx");

let requests: string[];
let consoleErrors: string[];

test.beforeEach(async ({ page, context }) => {
  requests = [];
  consoleErrors = [];
  page.on("request", (request) => requests.push(request.url()));
  page.on("console", (message) => message.type() === "error" && consoleErrors.push(message.text()));
  page.on("pageerror", (error) => consoleErrors.push(error.message));
  await context.setOffline(true);
  await page.goto(pathToFileURL(builtFile).href);
});

const createButton = (page: Page) => page.getByRole("button", { name: "Create sub doc" });
const messages = (page: Page) => page.getByRole("status");

test("open from disk, select a draft, download the sub doc, with no network requests", async ({ page }) => {
  await expect(page.getByText(`Version ${version}`)).toBeVisible();

  await page.getByLabel("Article draft").setInputFiles(draftFile);
  const downloading = page.waitForEvent("download");
  await createButton(page).click();
  const download = await downloading;

  const name = "saved-by-word - sub doc, round 1.docx";
  expect(download.suggestedFilename()).toBe(name);
  const entries = readBack(readFileSync(await download.path()));
  expect(entries.map((entry) => [entry.heading, entry.fields.BTL])).toEqual([
    ["FN 1", ["Lantern Act 4 (invented)."]],
    ["FN 2", ["Id. at 7."]],
    ["FN 3", ["See Example v. Sample, 12 Inv. Rep. 34 (1911)."]],
  ]);
  await expect(messages(page)).toContainText(`Sub doc created with 3 entries, one per numbered footnote.`);
  await expect(messages(page)).toContainText(`Your browser is saving it as “${name}”.`);
  await expect(messages(page)).toContainText("If you already have a file with that name, the new one usually gets a number.");
  await expect(messages(page)).toContainText("1 note with its own mark, such as *, was left out");

  expect(requests.filter((url) => !/^(file|blob):/.test(url))).toEqual([]);
  expect(consoleErrors).toEqual([]);
  expect(readdirSync("dist")).toEqual(["sub-doc-tool.html"]);
});

test("the full sentence is on by default, and the lead can turn it off", async ({ page }) => {
  const withFullSentence = async () => {
    const downloading = page.waitForEvent("download");
    await createButton(page).click();
    const entries = readBack(readFileSync(await (await downloading).path()));
    return entries.filter((entry) => entry.fields["Full sentence"]).map((entry) => entry.heading);
  };
  const option = page.getByLabel("Show the full sentence when the ATL is only part of it");
  await page.getByLabel("Article draft").setInputFiles(draftFile);

  await expect(option).toBeChecked();
  expect(await withFullSentence()).toEqual(["FN 2"]);

  await option.uncheck();
  await expect(messages(page)).toBeEmpty();
  expect(await withFullSentence()).toEqual([]);
});

/** Tries each way a page can load or send something, and returns the policy rules that stopped it. */
const tryNetwork = (page: Page, port: number) =>
  page.evaluate(async (host) => {
    const url = `http://${host}/`;
    const blocked: string[] = [];
    document.addEventListener("securitypolicyviolation", (event) => blocked.push(event.effectiveDirective));
    const add = (tag: string, props: object) => document.body.append(Object.assign(document.createElement(tag), props));
    const attempts: (() => unknown)[] = [
      () => fetch(url, { mode: "no-cors" }),
      () => new WebSocket(`ws://${host}/`),
      () => new EventSource(url),
      () => navigator.sendBeacon(url, "x"),
      () => add("img", { src: url }),
      () => add("script", { src: url }),
      () => add("link", { rel: "stylesheet", href: url }),
      () => add("iframe", { src: url }),
      () => add("video", { src: url }),
      () => add("object", { data: url }),
      () => {
        add("iframe", { name: "elsewhere" });
        const form = Object.assign(document.createElement("form"), { action: url, method: "post", target: "elsewhere" });
        document.body.append(form);
        form.submit();
      },
    ];
    for (const attempt of attempts) {
      try {
        await attempt();
      } catch {
        // Blocked.
      }
    }
    await new Promise((done) => setTimeout(done, 1000));
    return blocked;
  }, `127.0.0.1:${port}`);

test("the content security policy blocks connections, scripts, styles, pictures, media, frames and forms", async ({ page, context }, testInfo) => {
  let connections = 0;
  const server = createServer((_, response) => response.end()).on("connection", () => connections++);
  await new Promise<void>((ready) => server.listen(0, "127.0.0.1", ready));
  const { port } = server.address() as AddressInfo;
  await context.setOffline(false);

  const blocked = await tryNetwork(page, port);
  expect(connections).toBe(0);
  for (const rule of ["connect-src", "img-src", "script-src-elem", "style-src-elem", "frame-src", "media-src", "object-src", "form-action"]) {
    expect(blocked).toContain(rule);
  }

  // The same attempts do reach the server from a copy without the policy, so the check above can fail.
  const copy = testInfo.outputPath("no-policy.html");
  writeFileSync(copy, readFileSync(builtFile, "utf8").replace(/<meta http-equiv="Content-Security-Policy"[^>]*>/, ""));
  await page.goto(pathToFileURL(copy).href);
  await tryNetwork(page, port);
  expect(connections).toBeGreaterThan(0);

  server.closeAllConnections();
  server.close();
});

test("a problem shows a clear message, downloads nothing, and clears once another file is selected", async ({ page }) => {
  let downloads = 0;
  page.on("download", () => downloads++);

  await createButton(page).click();
  await expect(messages(page)).toHaveText("Select an article draft first.");

  const notes = join(mkdtempSync(join(tmpdir(), "sub-doc-")), "notes.pdf");
  writeFileSync(notes, "%PDF-1.7 made up");
  await page.getByLabel("Article draft").setInputFiles(notes);
  await expect(messages(page)).toBeEmpty();
  await createButton(page).click();
  await expect(messages(page)).toHaveText(
    "This isn't a Word document. Select the article draft, saved as a Word Document (.docx).",
  );
  await expect(createButton(page)).toBeEnabled();

  await page.getByLabel("Article draft").setInputFiles(draftFile);
  await expect(messages(page)).toBeEmpty();
  expect(downloads).toBe(0);
});
