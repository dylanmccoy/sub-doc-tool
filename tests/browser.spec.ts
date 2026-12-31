import { mkdtempSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import type { AddressInfo } from "node:net";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { pathToFileURL } from "node:url";
import { expect, test, type Page } from "@playwright/test";
import { version } from "../package.json";
import { createSubDoc } from "../src/create-sub-doc";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { readSubDoc } from "../src/sub-doc-reader";
import { NOBODY, readBack, whoDoes } from "./support/read-back";
import { findDamage, readPictures, readWords } from "./support/sourcing";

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
  const subDoc = readFileSync(await download.path());
  expect(readSubDoc(subDoc).record).toMatchObject({ toolVersion: version, round: 1, footnotes: [{ id: "f1" }, { id: "f2" }, { id: "f3" }] });
  const entries = readBack(subDoc);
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

test("the lead is told what is damaged before a new round, can cancel or go on, and the screenshots and notes are in it", async ({ page }) => {
  const current = readFileSync("tests/fixtures/worked-in.docx");
  await page.getByLabel("The next round").check();
  await page.getByLabel("Current sub doc (.docx)").setInputFiles("tests/fixtures/worked-in.docx");
  await page.getByLabel("Article draft").setInputFiles(draftFile);
  let downloads = 0;
  page.on("download", () => downloads++);
  await createButton(page).click();

  // Something is wrong with it, so the lead decides first.
  const goOn = page.getByRole("button", { name: "Create it anyway" });
  const problem = "The tool can't tell which row belongs to these sources";
  await expect(messages(page).getByRole("heading")).toHaveText("Check the current sub doc first");
  await expect(messages(page).getByRole("listitem").first()).toContainText(problem);
  await expect(createButton(page)).toBeDisabled();
  await page.getByRole("button", { name: "Cancel" }).click();
  await expect(messages(page)).toHaveText("Canceled. No sub doc was made.");
  await expect(goOn).toBeHidden();
  await expect(createButton(page)).toBeFocused();
  expect(downloads).toBe(0);

  await createButton(page).click();
  const downloading = page.waitForEvent("download");
  await goOn.click();
  const subDoc = readFileSync(await (await downloading).path());
  await expect(messages(page)).toContainText("Round 2 sub doc created");
  await expect(messages(page)).toContainText(problem);
  await expect(goOn).toBeHidden();
  expect(consoleErrors).toEqual([]);
  expect(readPictures(subDoc)).toEqual(readPictures(current));
  expect(readWords(subDoc)).toContain("Notes See p. 4.");
  expect(findDamage(subDoc)).toEqual([]);
});

test("the lead can settle individual Unsure entries or skip them all in one click", async ({ page }) => {
  const draft = (old: boolean) => buildDraft({
    body: ["lamps in town glow at night.", "shops pay rent in June.", "roads cross the valley."].map((words, i) =>
      p(t((old ? "Most " : "Many ") + words), fn(i + 1))).join(""),
    footnotes: old ? { 1: "Doe, Lamps 5.", 2: "Roe, Shops 6.", 3: "Moss, Roads 7." } : { 1: "Hale, Ice 88.", 2: "Ash, Tar 9.", 3: "Reed, Oil 11." },
  });
  const file = (buffer: Uint8Array) => ({ name: "draft.docx", mimeType: "", buffer: Buffer.from(buffer) });
  const first = createSubDoc({ draft: draft(true), cc: [{ person: "Ana Lark", footnotes: "1-3" }] });
  await page.getByLabel("The next round").check();
  await page.getByLabel("Current sub doc (.docx)").setInputFiles(file(first.subDoc));
  await page.getByLabel("Article draft").setInputFiles(file(draft(false)));
  const review = page.getByText("Review 3 Unsure entries");
  await review.click({ timeout: 3000 });
  const one = page.getByRole("group", { name: "FN 1 and old FN 1" });
  await expect(one).toContainText("Most lamps in town glow at night.");
  await expect(one).toContainText("Many lamps in town glow at night.");
  await expect(one).toContainText("Doe, Lamps 5.");
  await expect(one).toContainText("Hale, Ice 88.");
  await one.getByLabel("Same footnote").press("Space");
  await page.getByRole("group", { name: "FN 2 and old FN 2" }).getByLabel("New footnote").check();
  const getEntries = async (button: string) => {
    const download = page.waitForEvent("download");
    await page.getByRole("button", { name: button }).click();
    return readBack(readFileSync(await (await download).path()));
  };
  const entries = await getEntries("Create sub doc");
  expect(entries.map(({ heading }) => heading.split("   ")[1])).toEqual(["Changed", "New", "Unsure", "Deleted"]);
  expect(entries[0]!.fields["Previous BTL"]).toEqual(["Doe, Lamps 5."]);
  expect(entries[1]!.sources[0]!.signOffs[0]!.who).toBe(NOBODY);
  expect(entries[3]!.heading).toContain("Old FN 2");
  expect(entries[3]!.sources[0]!.signOffs[0]!.who).toBe("Ana Lark");
  const skipped = await getEntries("Skip all and create");
  expect(skipped.map(({ heading }) => heading.split("   ")[1])).toEqual(["Unsure", "Unsure", "Unsure"]);
  await expect(messages(page)).toContainText("Check that both files are for the same article.");
  await page.getByLabel("Article draft").setInputFiles(file(draft(true)));
  await expect(review).toBeHidden();
  expect(consoleErrors).toEqual([]);
});

test("the next round is made from the current sub doc and a new draft, after a reminder that everyone should stop editing", async ({ page }) => {
  const reminder = page.getByText("Before you start, ask everyone to stop editing the current sub doc.");
  const notReady = page.getByText("The next round isn't ready for real use yet.");
  await expect(reminder).toBeHidden();
  await expect(notReady).toBeHidden();
  await page.getByLabel("Article draft").setInputFiles("tests/fixtures/known-answer/round-1.docx");
  await assign(page, "CC", "Ana Lark", "1-44");
  const first = page.waitForEvent("download");
  await createButton(page).click();
  const current = await (await first).path();

  await page.getByLabel("The next round").check();
  await expect(reminder).toBeVisible();
  await expect(notReady).toBeVisible();
  await expect(page.getByText("It carries over the sourcing and the sub doc comments.")).toBeVisible();
  // The people and settings come from the current sub doc.
  await expect(page.getByLabel("CC person")).toBeHidden();
  await expect(page.getByLabel("Custom fields")).toBeHidden();
  await expect(assignmentCheck(page)).toBeEmpty();
  await createButton(page).click();
  await expect(messages(page)).toHaveText("Select the current sub doc first.");

  await page.getByLabel("Current sub doc (.docx)").setInputFiles({ name: "current.docx", mimeType: "", buffer: readFileSync(current) });
  await page.getByLabel("Article draft").setInputFiles("tests/fixtures/known-answer/round-2.docx");
  await expect(messages(page)).toBeEmpty();
  const second = page.waitForEvent("download");
  await createButton(page).click();
  const download = await second;
  expect(download.suggestedFilename()).toBe("round-2 - sub doc, round 2.docx");
  const { record } = readSubDoc(readFileSync(await download.path()));
  expect(record.round).toBe(2);
  const count = (label: string) => `${record.footnotes.filter(({ change }) => change!.label === label).length} ${label}`;
  const counts = ["New", "Unsure", "Changed", "Minor", "Renumbered", "Deleted", "Unchanged"].map(count).join(", ");
  await expect(messages(page)).toContainText(`Round 2 sub doc created with ${record.footnotes.length} entries: ${counts}.`);
  await expect(messages(page)).toContainText(/Its index lists \d+ article comments and replies that are or may be new or edited\./);
  await expect(messages(page)).toContainText("It isn't ready for real use. Keep the current sub doc");
  await expect(assignmentCheck(page)).toBeEmpty();
  expect(requests.filter((url) => !/^(file|blob):/.test(url))).toEqual([]);
  expect(consoleErrors).toEqual([]);

  // A wrong file is explained as soon as it is selected.
  await page.getByLabel("Current sub doc (.docx)").setInputFiles(draftFile);
  await expect(assignmentCheck(page)).toContainText("doesn't have the information this tool stores in a sub doc");
  await page.getByLabel("Round 1, from the first draft").check();
  await expect(page.getByLabel("CC person")).toHaveValue("Ana Lark");
  await expect(reminder).toBeHidden();
});

const assignmentCheck = (page: Page) => page.getByRole("region", { name: "Assignment check" });

/** Fills in the last line of a job, CC or QC. */
async function assign(page: Page, job: string, person: string, footnotes: string) {
  await page.getByLabel(`${job} person`).last().fill(person);
  await page.getByLabel(`${job} footnotes`).last().fill(footnotes);
  await page.getByLabel(`${job} footnotes`).last().blur();
}

const createAndRead = async (page: Page) => {
  const downloading = page.waitForEvent("download");
  await createButton(page).click();
  return readBack(readFileSync(await (await downloading).path()));
};

test("the lead enters several people for CC and QC and custom fields, sees gaps and overlaps first, and can still continue", async ({ page }) => {
  await page.getByLabel("Article draft").setInputFiles(draftFile);
  await expect(assignmentCheck(page)).toContainText("CC: nobody for 1-3.");

  await assign(page, "CC", "Ana Lark", "1, 3");
  await page.getByRole("button", { name: "Add a person for CC" }).click();
  await expect(page.getByLabel("CC person").last()).toBeFocused();
  await assign(page, "CC", "Ben Moss", "3");
  await assign(page, "QC", "Cy Fenn", "1");
  await page.getByRole("button", { name: "Add a person for QC" }).click();
  await assign(page, "QC", "Di Reed", "2-3");
  await page.getByLabel("Custom fields").fill("Topic\nBluebook rule\n");

  await expect(assignmentCheck(page).getByRole("listitem")).toHaveText([
    "CC: nobody for 2.",
    "CC: more than one person for 3: Ana Lark; Ben Moss.",
  ]);
  await expect(messages(page)).toBeEmpty();

  const entries = await createAndRead(page);
  expect(entries.map((entry) => [entry.heading, whoDoes("CC", entry), whoDoes("QC", entry)])).toEqual([
    ["FN 1", [["Ana Lark"]], [["Cy Fenn"]]],
    ["FN 2", [[NOBODY]], [["Di Reed"]]],
    ["FN 3", [["Ana Lark", "Ben Moss"]], [["Di Reed"]]],
  ]);
  for (const { fields } of entries) {
    expect(Object.keys(fields).slice(-3)).toEqual(["Topic", "Bluebook rule", "Notes"]);
  }

  // Taking a person out updates the list.
  await page.getByRole("button", { name: "Remove" }).nth(1).click();
  await expect(assignmentCheck(page).getByRole("listitem")).toHaveText(["CC: nobody for 2."]);
  await expect(messages(page)).toBeEmpty();
  await assign(page, "CC", "Ana Lark", "1-3");
  await expect(assignmentCheck(page)).toHaveText("Every footnote has one person for CC and one person for QC.");
  expect(consoleErrors).toEqual([]);
});

test("the list of gaps stays while a line is half filled in", async ({ page }) => {
  await page.getByLabel("Article draft").setInputFiles(draftFile);
  await assign(page, "CC", "Ana", "1");
  await page.getByRole("button", { name: "Add a person for CC" }).click();
  await page.getByLabel("CC person").last().fill("Ben");
  await page.getByLabel("CC person").last().press("Tab");
  await expect(assignmentCheck(page).getByRole("listitem")).toHaveText([
    "Ben has no footnotes under CC. Enter some, such as 1-40, 75, or clear the name.",
    "CC: nobody for 2-3.",
    "QC: nobody for 1-3.",
  ]);
});

test("a range the tool can't read is shown right away, and no sub doc is made until it's fixed", async ({ page }) => {
  let downloads = 0;
  page.on("download", () => downloads++);
  const problem = "“1-O”, entered for Ana under CC, isn't a footnote number or range.";
  await page.getByLabel("Article draft").setInputFiles(draftFile);
  await assign(page, "CC", "Ana", "1-O");
  await expect(assignmentCheck(page)).toContainText(problem);
  await createButton(page).click();
  await expect(messages(page)).toContainText(problem);
  await expect(assignmentCheck(page)).toBeEmpty();
  expect(downloads).toBe(0);

  await assign(page, "CC", "Ana", "1-3");
  await expect(messages(page)).toBeEmpty();
  const [first] = await createAndRead(page);
  expect(whoDoes("CC", first!)).toEqual([["Ana"]]);
});

test("pressing Enter in a name doesn't create the sub doc, and Create uses what was typed last", async ({ page }) => {
  let downloads = 0;
  page.on("download", () => downloads++);
  await page.getByLabel("Article draft").setInputFiles(draftFile);
  await page.getByLabel("CC person").press("Enter");
  await page.getByLabel("CC person").pressSequentially("Ana");
  await page.getByLabel("CC person").press("Enter");
  await page.getByLabel("CC footnotes").pressSequentially("1-3");
  await page.getByLabel("CC footnotes").press("Enter");
  await expect(assignmentCheck(page).getByRole("listitem")).toHaveText(["QC: nobody for 1-3."]);
  expect(downloads).toBe(0);
  await page.getByLabel("CC footnotes").press("Backspace");
  await page.getByLabel("CC footnotes").press("2");
  const entries = await createAndRead(page); // The footnotes box still has the focus.
  expect(entries.flatMap((entry) => whoDoes("CC", entry))).toEqual([["Ana"], ["Ana"], [NOBODY]]);
  await expect(assignmentCheck(page).getByRole("listitem")).toHaveText(["CC: nobody for 3.", "QC: nobody for 1-3."]);
});

test("the full sentence is on by default, and the lead can turn it off", async ({ page }) => {
  const withFullSentence = async () => {
    const entries = await createAndRead(page);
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
