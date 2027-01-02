import { mkdtempSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import type { AddressInfo } from "node:net";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { pathToFileURL } from "node:url";
import { expect, test, type Page } from "@playwright/test";
import { version } from "../package.json";
import { createSubDoc } from "../src/create-sub-doc";
import { readSubDoc } from "../src/sub-doc-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { editRow } from "./support/edit-rows";
import { editEntries } from "./support/edit-word";
import { NOBODY, readBack, readIndexTable, whoDoes } from "./support/read-back";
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
const draftPicker = (page: Page) => page.getByLabel(/^(Word draft|New article draft)/i);

test("required steps count file selections for the chosen round, even before validation", async ({ page }) => {
  const progress = page.getByText(/of 2 required steps complete/);
  const draft = draftPicker(page);
  await expect(progress).toHaveText("1 of 2 required steps complete");
  await expect(progress).toHaveAttribute("aria-live", "polite");
  await expect(page.getByRole("radio", { name: "First round" })).toBeChecked();
  await settings(page).click();
  await page.getByLabel("Custom fields").fill("Topic");
  await page.getByLabel("Custom fields").blur();
  await expect(progress).toHaveText("1 of 2 required steps complete");
  await createButton(page).click();
  await expect(messages(page)).toHaveText("Select an article draft first.");
  await draft.setInputFiles(draftFile);
  await expect(progress).toHaveText("2 of 2 required steps complete");
  await page.getByRole("radio", { name: "Next round" }).check();
  await expect(progress).toHaveText("1 of 2 required steps complete");
  await page.getByLabel("Current sub doc").setInputFiles(draftFile);
  await expect(progress).toHaveText("2 of 2 required steps complete");
  await expect(assignmentCheck(page)).toContainText("doesn't have the information this tool stores");
  await draft.setInputFiles([]);
  await expect(progress).toHaveText("1 of 2 required steps complete");
  await page.getByRole("radio", { name: "First round" }).check();
  await expect(progress).toHaveText("1 of 2 required steps complete");
});

test("choose a file, replace it by dropping a Word draft, and download offline", async ({ page }) => {
  const chooser = page.waitForEvent("filechooser");
  const draft = draftPicker(page);
  await expect(draft).toHaveAccessibleName("Word draft Choose file");
  expect((await draft.boundingBox())!.height).toBeGreaterThanOrEqual(44);
  await draft.click();
  await (await chooser).setFiles("tests/fixtures/known-answer/round-1.docx");
  await expect(page.getByText("round-1.docx", { exact: true })).toBeVisible();
  await draft.drop({
    files: { name: "replacement.docm", mimeType: "", buffer: readFileSync(draftFile) },
  });
  await expect(page.getByText("replacement.docm", { exact: true })).toBeVisible();
  await expect(page.getByText("round-1.docx", { exact: true })).toBeHidden();
  expect(await createAndRead(page)).toHaveLength(3);
  await expect(messages(page)).toContainText("replacement - sub doc, round 1.docx");
  expect(requests.filter((url) => !/^(file|blob):/.test(url))).toEqual([]);
  expect(consoleErrors).toEqual([]);
});

test("keyboard round setup fits a phone, including long filenames and the review table", async ({ page }) => {
  await page.setViewportSize({ width: 375, height: 800 });
  const fits = async () => expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBe(375);
  await expect(page.getByRole("heading", { name: "Round checklist" })).toBeVisible();
  // Give the browser time to enable file chooser interception before the key press.
  const chooser = page.waitForEvent("filechooser");
  const first = page.getByLabel("First round");
  await page.keyboard.press("Tab");
  await expect(first).toBeFocused();
  await page.keyboard.press("ArrowRight");
  await expect(page.getByLabel("Next round")).toBeChecked();
  await page.keyboard.press("ArrowLeft");
  await expect(first).toBeChecked();
  const draft = draftPicker(page);
  await page.keyboard.press("Tab");
  await expect(draft).toBeFocused();
  await page.keyboard.press("Enter");
  const name = "long".repeat(30) + ".docx";
  const buffer = readFileSync(draftFile);
  await (await chooser).setFiles({ name, mimeType: "", buffer });
  await expect(page.getByText(name, { exact: true })).toBeVisible();
  await page.locator("summary").filter({ hasText: "Assignments" }).press("Enter");
  await expect(page.getByLabel("CC person")).toBeVisible();
  await fits();
  await page.getByLabel("Next round").check();
  const subDoc = createSubDoc({ draft: buffer }).subDoc;
  await page.getByLabel("Current sub doc").drop({
    files: { name: "current.docx", mimeType: "", buffer: Buffer.from(subDoc) },
  });
  await expect(page.getByRole("table")).toBeVisible();
  const table = page.getByRole("region", { name: "Sign-offs to assign" });
  expect(await table.evaluate((el) => el.scrollWidth > el.clientWidth)).toBe(true);
  await fits();
});

test("open from disk, select a draft, download the sub doc, with no network requests", async ({ page }) => {
  await expect(page.getByText(`Version ${version}`)).toBeVisible();

  await draftPicker(page).setInputFiles(draftFile);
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
  await page.getByLabel("Next round").check();
  await page.getByLabel("Current sub doc").setInputFiles("tests/fixtures/worked-in.docx");
  await draftPicker(page).setInputFiles(draftFile);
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
  await page.getByLabel("Next round").check();
  await page.getByLabel("Current sub doc").setInputFiles(file(first.subDoc));
  await draftPicker(page).setInputFiles(file(draft(false)));
  const review = page.getByText("Review 3 Unsure entries");
  await review.click({ timeout: 3000 });
  const one = page.getByRole("group", { name: "FN 1 and old FN 1" });
  await expect(one).toContainText("Most lamps in town glow at night.");
  await expect(one).toContainText("Many lamps in town glow at night.");
  await expect(one).toContainText("Doe, Lamps 5.");
  await expect(one).toContainText("Hale, Ice 88.");
  const batch = page.getByRole("region", { name: "Assign CC and QC" });
  const rows = batch.locator("tbody tr");
  await rows.nth(1).getByRole("checkbox").check();
  await rows.nth(2).getByRole("checkbox").check();
  await batch.getByLabel("Person").fill("Cy Fenn");
  await batch.getByRole("button", { name: "Assign to selected" }).click();
  await one.getByLabel("Same footnote").press("Space");
  await page.getByRole("group", { name: "FN 2 and old FN 2" }).getByLabel("New footnote").check();
  await expect(batch.locator(".batch-label")).toHaveText(["Changed", "New", "Unsure"]);
  await expect(rows.nth(1)).not.toContainText("Cy Fenn");
  await expect(rows.nth(2)).toContainText("Cy Fenn");
  await expect(batch).toContainText("Review the assignments");
  // A rejected drop on either target must leave the files and pending review intact.
  for (const target of ["Current sub doc", "New article draft"]) {
    await page.getByLabel(target).drop({
      files: { name: "notes.pdf", mimeType: "application/pdf", buffer: Buffer.from("%PDF-1.7 made up") },
    });
    await expect(page.getByRole("alert")).toContainText("Drop a .docx or .docm file");
    await expect(rows.nth(2)).toContainText("Cy Fenn");
    await expect(one.getByLabel("Same footnote")).toBeChecked();
  }
  await page.getByLabel("First round").check();
  await page.getByLabel("Next round").check();
  await expect(one.getByLabel("Same footnote")).toBeChecked();
  await expect(batch.locator(".batch-label")).toHaveText(["Changed", "New", "Unsure"]);
  const getEntries = async (button: string) => {
    const download = page.waitForEvent("download");
    await page.getByRole("button", { name: button }).click();
    return readBack(readFileSync(await (await download).path()));
  };
  const entries = await getEntries("Create sub doc");
  expect(entries.map(({ heading }) => heading.split("   ")[1])).toEqual(["Changed", "New", "Unsure", "Deleted"]);
  expect(entries[0]!.fields["Previous BTL"]).toEqual(["Doe, Lamps 5."]);
  expect(entries[1]!.sources[0]!.signOffs[0]!.who).toBe(NOBODY);
  expect(entries[2]!.sources[0]!.signOffs[0]!.who).toBe("Cy Fenn");
  expect(entries[3]!.heading).toContain("Old FN 2");
  expect(entries[3]!.sources[0]!.signOffs[0]!.who).toBe("Ana Lark");
  const skipped = await getEntries("Skip all and create");
  expect(skipped.map(({ heading }) => heading.split("   ")[1])).toEqual(["Unsure", "Unsure", "Unsure"]);
  expect(skipped[1]!.sources[0]!.signOffs[0]!.who).toBe("Ana Lark");
  expect(skipped[2]!.sources[0]!.signOffs[0]!.who).toBe("Cy Fenn");
  await expect(batch.locator(".batch-label")).toHaveText(["Unsure", "Unsure", "Unsure"]);
  await expect(messages(page)).toContainText("Check that both files are for the same article.");
  await one.getByLabel("Same footnote").check();
  await expect(rows.nth(2)).toContainText("Cy Fenn");
  await draftPicker(page).drop({ files: file(draft(false)) });
  const notice = page.getByText("Your previous match choices and batch assignments were cleared");
  await expect(notice).toBeVisible();
  await expect(batch.locator(".batch-label")).toHaveText(["Unsure", "Unsure", "Unsure"]);
  await expect(rows.nth(2)).not.toContainText("Cy Fenn");
  // Replacing the other file too has nothing left to clear, but the lead may not have seen the notice yet.
  await page.getByLabel("Current sub doc").setInputFiles({ ...file(first.subDoc), name: "replacement.docx" });
  await expect(page.getByText("replacement.docx", { exact: true })).toBeVisible();
  await expect(batch.locator(".batch-label")).toHaveText(["Unsure", "Unsure", "Unsure"]);
  await expect(notice).toBeVisible();
  // A first round sub doc uses none of the cleared work, so the notice is still needed afterwards.
  await page.getByLabel("First round").check();
  await getEntries("Create sub doc");
  await page.getByLabel("Next round").check();
  await expect(notice).toBeVisible();
  await review.click(); // New files close the review.
  await one.getByLabel("Same footnote").check();
  await expect(notice).toBeHidden();
  await draftPicker(page).setInputFiles(file(draft(true)));
  await expect(review).toBeHidden();
  expect(consoleErrors).toEqual([]);
});

test("changing a match keeps an assignment on the second of two identical citations", async ({ page }) => {
  const doe = "Jane Doe, Lamps, 5 Inv. L. Rev. 4, 9 (1801).";
  const moss = "Carl Moss, Wax 7 (1805).";
  const draft = (old: boolean) => buildDraft({
    body: (old ? ["Lamps glow.", "Wicks smoke."] : ["Wicks smoke.", "Oils burn.", "Ice cracks."])
      .map((words, i) => p(t(words), fn(i + 1))).join(""),
    footnotes: old ? { 1: doe, 2: moss } : { 1: moss, 2: doe, 3: "See Hale, Ice 88 (1807). See Hale, Ice 88 (1807)." },
  });
  await assignSecondCitation(page, createSubDoc({ draft: draft(true) }).subDoc, draft(false), "New footnote");
});

test("confirming a match keeps assignments when a manual split changes the preceding rows", async ({ page }) => {
  const prefix = "For a comparison see supra note 1";
  const btl = `${prefix}; ${prefix}. See Hale, Ice 88 (1807). See Hale, Ice 88 (1807).`;
  const lamps = "Jane Doe, Lamps 5 (1801).";
  const wicks = "Carl Moss, Wicks 7 (1805).";
  const draft = (old: boolean) => buildDraft({
    body: (old ? ["Lamps light the streets.", "Wicks smoke indoors.", "Most oils burn in shops."]
      : ["Wicks smoke indoors.", "Lamps light the streets.", "Many oils burn in stores."])
      .map((words, i) => p(t(words), fn(i + 1))).join(""),
    footnotes: old ? { 1: lamps, 2: wicks, 3: btl } : { 1: wicks, 2: lamps, 3: btl.replaceAll("note 1", "note 2") },
  });
  const previous = editRow(createSubDoc({ draft: draft(true) }).subDoc, 2, (row) => {
    const half = (words: string) => row.replace(/(BTL part 1 of 3.*?xml:space="preserve"> {2}<\/w:t><\/w:r>).*?<\/w:p>/s,
      (_, start) => start + t(words) + "</w:p>");
    return half(prefix + ";") + half(prefix + ".").replace(/<w:bookmark(?:Start|End)[^>]*>/g, "");
  });
  await assignSecondCitation(page, previous, draft(false), "Same footnote");
});

async function assignSecondCitation(page: Page, previous: Uint8Array, draft: Uint8Array, choice: string) {
  const file = (buffer: Uint8Array) => ({ name: "draft.docx", mimeType: "", buffer: Buffer.from(buffer) });
  await page.getByLabel("Next round").check();
  await page.getByLabel("Current sub doc").setInputFiles(file(previous));
  await draftPicker(page).setInputFiles(file(draft));
  const batch = page.getByRole("region", { name: "Assign CC and QC" });
  const rows = batch.locator("tbody tr").filter({ hasText: "Hale, Ice" });
  await expect(rows).toHaveCount(2);
  await rows.nth(1).getByRole("checkbox").check();
  await batch.getByLabel("Person").fill("Cy Fenn");
  await batch.getByRole("button", { name: "Assign to selected" }).click();
  await page.getByText("Review 1 Unsure entry").click();
  await page.getByLabel(choice).check();
  await expect(rows.first()).not.toContainText("Cy Fenn");
  await expect(rows.nth(1)).toContainText("Cy Fenn");
  const download = page.waitForEvent("download");
  await createButton(page).click();
  const entries = readBack(readFileSync(await (await download).path()));
  expect(entries[2]!.sources.slice(-2).map(({ signOffs }) => signOffs.map(({ who }) => who))).toEqual([[NOBODY, NOBODY], ["Cy Fenn", "Cy Fenn"]]);
}

test("the next round is made from the current sub doc and a new draft, after a reminder that everyone should stop editing", async ({ page }) => {
  const reminder = page.getByText("Before you start, ask everyone to stop editing the current sub doc.");
  const notReady = page.getByText("The next round isn't ready for real use yet.");
  await expect(reminder).toBeHidden();
  await expect(notReady).toBeHidden();
  await draftPicker(page).setInputFiles("tests/fixtures/known-answer/round-1.docx");
  await assignments(page).click();
  await assign(page, "CC", "Ana Lark", "1-44");
  const first = page.waitForEvent("download");
  await createButton(page).click();
  const current = await (await first).path();

  await page.getByLabel("Next round").check();
  await expect(reminder).toBeVisible();
  await expect(notReady).toBeVisible();
  await expect(page.getByText("It carries over the sourcing and the sub doc comments.")).toBeVisible();
  // The people and settings come from the current sub doc.
  await expect(page.getByLabel("CC person")).toBeHidden();
  await expect(page.getByLabel("Custom fields")).toBeHidden();
  await expect(assignmentCheck(page)).toBeEmpty();
  await createButton(page).click();
  await expect(messages(page)).toHaveText("Select the current sub doc first.");

  await page.getByLabel("Current sub doc").setInputFiles({ name: "current.docx", mimeType: "", buffer: readFileSync(current) });
  await draftPicker(page).setInputFiles("tests/fixtures/known-answer/round-2.docx");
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
  await page.getByLabel("Current sub doc").setInputFiles(draftFile);
  await expect(assignmentCheck(page)).toContainText("doesn't have the information this tool stores in a sub doc");
  await page.getByLabel("First round").check();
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

const assignments = (page: Page) => page.getByText("Assignments", { exact: true });
const settings = (page: Page) => page.getByText("Document settings", { exact: true });

test("the lead enters several people for CC and QC and custom fields, sees gaps and overlaps first, and can still continue", async ({ page }) => {
  await draftPicker(page).setInputFiles(draftFile);
  await expect(assignmentCheck(page)).toContainText("CC: nobody for 1-3.");
  await expect(page.getByLabel("CC person")).toBeHidden();
  await expect(page.getByLabel("Custom fields")).toBeHidden();
  await assignments(page).click();

  await assign(page, "CC", "Ana Lark", "1, 3");
  await page.getByRole("button", { name: "Add a person for CC" }).click();
  await expect(page.getByLabel("CC person").last()).toBeFocused();
  await assign(page, "CC", "Ben Moss", "3");
  await assign(page, "QC", "Cy Fenn", "1");
  await page.getByRole("button", { name: "Add a person for QC" }).click();
  await assign(page, "QC", "Di Reed", "2-3");
  await settings(page).click();
  await page.getByLabel("Custom fields").fill("Topic\nBluebook rule\n");
  await assignments(page).click();
  await settings(page).click();
  await expect(page.getByLabel("CC person").first()).toBeHidden();
  await expect(page.getByLabel("Custom fields")).toBeHidden();
  await expect(page.getByText("2 of 2 required steps complete")).toBeVisible();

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
  await assignments(page).click();
  await page.getByRole("button", { name: "Remove" }).nth(1).click();
  await expect(assignmentCheck(page).getByRole("listitem")).toHaveText(["CC: nobody for 2."]);
  await expect(messages(page)).toBeEmpty();
  await assign(page, "CC", "Ana Lark", "1-3");
  await expect(assignmentCheck(page)).toHaveText("Every footnote has one person for CC and one person for QC.");
  expect(consoleErrors).toEqual([]);
});

test("the list of gaps stays while a line is half filled in", async ({ page }) => {
  await assignments(page).click();
  await draftPicker(page).setInputFiles(draftFile);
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
  await assignments(page).click();
  let downloads = 0;
  page.on("download", () => downloads++);
  const problem = "“1-O”, entered for Ana under CC, isn't a footnote number or range.";
  await draftPicker(page).setInputFiles(draftFile);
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
  await assignments(page).click();
  let downloads = 0;
  page.on("download", () => downloads++);
  await draftPicker(page).setInputFiles(draftFile);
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
  await settings(page).click();
  const withFullSentence = async () => {
    const entries = await createAndRead(page);
    return entries.filter((entry) => entry.fields["Full sentence"]).map((entry) => entry.heading);
  };
  const option = page.getByLabel("Show the full sentence when the ATL is only part of it");
  await draftPicker(page).setInputFiles(draftFile);

  await expect(option).toBeChecked();
  expect(await withFullSentence()).toEqual(["FN 2"]);

  await option.uncheck();
  await settings(page).click();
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
  await draftPicker(page).setInputFiles(notes);
  await expect(messages(page)).toBeEmpty();
  await createButton(page).click();
  await expect(messages(page)).toHaveText(
    "This isn't a Word document. Select the article draft, saved as a Word Document (.docx).",
  );
  await expect(createButton(page)).toBeEnabled();

  await draftPicker(page).setInputFiles(draftFile);
  await expect(messages(page)).toBeEmpty();
  expect(downloads).toBe(0);
});

test("in a later round, the lead sees sources needing sign-offs and assigns CC and QC in batches", async ({ page }) => {
  const doe = "Jane Doe, Lamps, 5 Inv. L. Rev. 4, 9 (1801)";
  const smith = "Smith v. Jones, 12 F.3d 45, 47 (2d Cir. 1999)";
  const roe = "Ruth Roe, Glass and Oil 88 (1850)";
  const makeDraft = (notes: { body: string; footnotes: Record<number, string> }) => Buffer.from(buildDraft(notes));
  const draft1 = makeDraft({
    body: p(t("Lamps glow."), fn(1)) + p(t("Oils burn."), fn(2)),
    footnotes: { 1: `See ${doe}; ${smith}.`, 2: `${roe}.` },
  });
  const r1Raw = createSubDoc({
    draft: draft1,
    cc: [{ person: "Ana Lark", footnotes: "1-2" }],
    qc: [{ person: "Ben Moss", footnotes: "1-2" }],
  }).subDoc;
  // Sign FN 1 source 1 (CC done, QC done) and source 2 (CC done, QC done). Leave FN 2 CC unfinished (blank) and QC unreadable date.
  const r1 = Buffer.from(
    editEntries(r1Raw, (xml) => {
      let nth = -1;
      return xml
        .split(/(?=<w:tr><w:tc><w:tcPr><w:tcW w:w="1008")/)
        .map((line) => {
          if (!/<w:t xml:space="preserve">(?:CC|QC)<\/w:t>/.test(line.slice(0, 900))) return line;
          nth++;
          const fill = (control: string, words: string) =>
            control.replace("<w:showingPlcHdr/>", "").replace(/<w:sdtContent>.*?<\/w:sdtContent>/, () => `<w:sdtContent>${t(words)}</w:sdtContent>`);
          const [before, nameControl, dateControl, ...others] = line.split(/(?=<w:sdt>)/);
          if (nth <= 3) {
            return [before, nameControl, fill(dateControl!, "Oct 6, 2026").replace("<w:date>", '<w:date w:fullDate="2026-10-06T00:00:00Z">'), ...others].join("");
          }
          if (nth === 5) {
            return [before, nameControl, fill(dateControl!, "soon"), ...others].join("");
          }
          return line;
        })
        .join("");
    }),
  );
  // In draft 2, FN 1 source 2 changes, FN 2 is unchanged (with unfinished CC & dated QC), and FN 3 is New.
  const draft2 = makeDraft({
    body: p(t("Lamps glow."), fn(1)) + p(t("Oils burn."), fn(2)) + p(t("Wax melts."), fn(3)),
    footnotes: { 1: `See ${doe}; ${smith.replace("47", "49")}.`, 2: `${roe}.`, 3: "Carl Moss, Wax 7 (1805)." },
  });

  await page.getByLabel("Next round").check();
  await page.getByLabel("Current sub doc").setInputFiles({ name: "round-1.docx", mimeType: "", buffer: r1 });
  await draftPicker(page).setInputFiles({ name: "draft-2.docx", mimeType: "", buffer: draft2 });

  const batch = page.getByRole("region", { name: "Assign CC and QC" });
  await expect(batch).toBeVisible();
  // Existing people are offered in the datalist.
  const options = await page.locator("#known-people option").evaluateAll((els) => els.map((el) => (el as HTMLOptionElement).value));
  expect(options).toEqual(["Ana Lark", "Ben Moss"]);

  const rows = batch.locator("tbody tr");
  await expect(rows).toHaveCount(4);
  // Row 0: FN 1 Changed (source 2), Row 1: FN 2 Unchanged (CC r1 Ana Lark), Row 2: FN 2 Unchanged (dated QC r1 Ben Moss), Row 3: FN 3 New.
  await expect(rows.nth(0)).toContainText("FN 1");
  await expect(rows.nth(0)).toContainText("Changed");
  await expect(rows.nth(0)).toContainText(smith.replace("47", "49"));
  await expect(rows.nth(1)).toContainText("FN 2");
  await expect(rows.nth(1)).toContainText("Unchanged");
  await expect(rows.nth(1)).toContainText(roe);
  await expect(rows.nth(2)).toContainText("soon");
  await expect(rows.nth(3)).toContainText("FN 3");
  await expect(rows.nth(3)).toContainText("New");
  await expect(rows.nth(3)).toContainText("Carl Moss, Wax 7 (1805).");

  // Select all selects only the 3 unworked rows (skips the dated row).
  await page.getByRole("button", { name: "Select all" }).click();
  await expect(rows.nth(0).getByRole("checkbox")).toBeChecked();
  await expect(rows.nth(1).getByRole("checkbox")).toBeChecked();
  await expect(rows.nth(2).getByRole("checkbox")).not.toBeChecked();
  await expect(rows.nth(3).getByRole("checkbox")).toBeChecked();

  // Assign CC only to a new person (pressing Enter in Person doesn't submit).
  await batch.getByLabel("Person").fill("Cy Fenn");
  await batch.getByLabel("Person").press("Enter");
  await expect(rows.nth(0).getByRole("checkbox")).toBeChecked();
  await page.getByLabel("QC", { exact: true }).uncheck();
  await page.getByRole("button", { name: "Assign to selected" }).click();
  await expect(rows.nth(0)).toContainText("Cy Fenn");
  await expect(rows.nth(1)).toContainText("Cy Fenn");
  await expect(rows.nth(3)).toContainText("Cy Fenn");

  // Select FN 1 and FN 3 and assign QC to an existing person (Ana Lark).
  await rows.nth(0).getByRole("checkbox").check();
  await rows.nth(3).getByRole("checkbox").check();
  await page.getByLabel("CC", { exact: true }).uncheck();
  await page.getByLabel("QC", { exact: true }).check();
  await batch.getByLabel("Person").fill("Ana Lark");
  await page.getByRole("button", { name: "Assign to selected" }).click();

  // Download (confirming the unreadable-date warning) and verify index + sign-off tables.
  await createButton(page).click();
  await expect(messages(page)).toContainText("Check the current sub doc first");
  const downloading = page.waitForEvent("download");
  await page.getByRole("button", { name: "Create it anyway" }).click();
  const subDoc = readFileSync(await (await downloading).path());

  const summary = (prefix: string) =>
    readBack(subDoc)
      .find(({ heading }) => heading.startsWith(prefix))!
      .sources.map((s) => s.signOffs.map(({ round, job, who, date }) => `${round} ${job} ${who === NOBODY ? "-" : who}${date === "[pick a date]" ? "" : `: ${date}`}`));

  expect(summary("FN 1")).toEqual([
    ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026"],
    ["1 CC Ana Lark: Oct 6, 2026", "1 QC Ben Moss: Oct 6, 2026", "2 CC Cy Fenn", "2 QC Ana Lark"],
  ]);
  expect(summary("FN 2")).toEqual([["1 CC Cy Fenn", "1 QC Ben Moss: soon"]]);
  expect(summary("FN 3")).toEqual([["2 CC Cy Fenn", "2 QC Ana Lark"]]);

  expect(readIndexTable(subDoc, "Needs attention this round").map(([who, job]) => `${who![0]} ${job![0]}`)).toEqual([
    "Ana Lark QC",
    "Ben Moss QC",
    "Cy Fenn CC",
  ]);
  expect(readIndexTable(subDoc, "All footnotes").map(([, , label, , , cc, qc]) => [label![0], cc, qc])).toEqual([
    ["Changed", ["Ana Lark", "Cy Fenn"], ["Ben Moss", "Ana Lark"]],
    ["Unchanged", ["Cy Fenn"], ["Ben Moss"]],
    ["New", ["Cy Fenn"], ["Ana Lark"]],
  ]);
  expect(requests.filter((url) => !/^(file|blob):/.test(url))).toEqual([]);
  expect(consoleErrors).toEqual([]);
});

test("UI does not falsely claim a dated row will finish when left unassigned, and names only the jobs actually updated", async ({ page }) => {
  const doe = "Jane Doe, Lamps, 5 Inv. L. Rev. 4, 9 (1801)";
  const draft = Buffer.from(buildDraft({ body: p(t("Lamps glow."), fn(1)), footnotes: { 1: `${doe}.` } }));
  const r1Raw = createSubDoc({
    draft,
    cc: [{ person: "Ana Lark", footnotes: "1" }],
    qc: [{ person: "Ben Moss", footnotes: "1" }],
  }).subDoc;
  // FN 1 CC finished; FN 1 QC has a valid date but blank name (wouldFinish).
  const r1 = Buffer.from(
    editEntries(r1Raw, (xml) => {
      let nth = -1;
      return xml
        .split(/(?=<w:tr><w:tc><w:tcPr><w:tcW w:w="1008")/)
        .map((line) => {
          if (!/<w:t xml:space="preserve">(?:CC|QC)<\/w:t>/.test(line.slice(0, 900))) return line;
          nth++;
          const fill = (control: string, words: string) =>
            control.replace("<w:showingPlcHdr/>", "").replace(/<w:sdtContent>.*?<\/w:sdtContent>/, () => `<w:sdtContent>${t(words)}</w:sdtContent>`);
          const [before, nameControl, dateControl, ...others] = line.split(/(?=<w:sdt>)/);
          const filledDate = fill(dateControl!, "Oct 6, 2026").replace("<w:date>", '<w:date w:fullDate="2026-10-06T00:00:00Z">');
          if (nth === 0) return [before, nameControl, filledDate, ...others].join("");
          const blankName = nameControl!.replace(/<w:sdtContent>.*?<\/w:sdtContent>/, () => `<w:sdtContent>${t("Unassigned: type a name")}</w:sdtContent>`).replace("<w:text/>", "<w:showingPlcHdr/><w:text/>");
          return [before, blankName, filledDate, ...others].join("");
        })
        .join("");
    }),
  );

  await page.getByLabel("Next round").check();
  await page.getByLabel("Current sub doc").setInputFiles({ name: "round-1.docx", mimeType: "", buffer: r1 });
  await draftPicker(page).setInputFiles({ name: "draft-2.docx", mimeType: "", buffer: draft });

  const batch = page.getByRole("region", { name: "Assign CC and QC" });
  const row = batch.locator("tbody tr").first();
  await expect(row).toContainText("assigning a name marks it done");

  // Leave both CC and QC checked (default) — only QC is open.
  await row.getByRole("checkbox").check();
  await batch.getByRole("button", { name: "Leave unassigned" }).click();
  await expect(batch.locator("#batch-message")).toContainText("Left QC unassigned for 1 row.");
  await expect(batch.locator("#batch-message")).not.toContainText("CC");
  await expect(row).not.toContainText("will count as done");
  await expect(row).toContainText("Has date “Oct 6, 2026”");
});

test("UI reports per-job counts truthfully when selected rows have different open jobs, and supports assigning both and Select none", async ({ page }) => {
  const doe = "Jane Doe, Lamps, 5 Inv. L. Rev. 4, 9 (1801)";
  const roe = "Ruth Roe, Glass and Oil 88 (1850)";
  const draft = Buffer.from(
    buildDraft({
      body: p(t("Lamps glow."), fn(1)) + p(t("Oils burn."), fn(2)),
      footnotes: { 1: `${doe}.`, 2: `${roe}.` },
    }),
  );
  const r1Raw = createSubDoc({
    draft,
    cc: [{ person: "Ana Lark", footnotes: "1-2" }],
    qc: [{ person: "Ben Moss", footnotes: "1-2" }],
  }).subDoc;
  // FN 1: CC open, QC done. FN 2: CC done, QC open.
  const r1 = Buffer.from(
    editEntries(r1Raw, (xml) => {
      let nth = -1;
      return xml
        .split(/(?=<w:tr><w:tc><w:tcPr><w:tcW w:w="1008")/)
        .map((line) => {
          if (!/<w:t xml:space="preserve">(?:CC|QC)<\/w:t>/.test(line.slice(0, 900))) return line;
          nth++;
          if (nth === 1 || nth === 2) {
            const [before, nameControl, dateControl, ...others] = line.split(/(?=<w:sdt>)/);
            const filledDate = dateControl!
              .replace("<w:showingPlcHdr/>", "")
              .replace("<w:date>", '<w:date w:fullDate="2026-10-06T00:00:00Z">')
              .replace(/<w:sdtContent>.*?<\/w:sdtContent>/, () => `<w:sdtContent>${t("Oct 6, 2026")}</w:sdtContent>`);
            return [before, nameControl, filledDate, ...others].join("");
          }
          return line;
        })
        .join("");
    }),
  );

  await page.getByLabel("Next round").check();
  await page.getByLabel("Current sub doc").setInputFiles({ name: "round-1.docx", mimeType: "", buffer: r1 });
  await draftPicker(page).setInputFiles({ name: "draft-2.docx", mimeType: "", buffer: draft });

  const batch = page.getByRole("region", { name: "Assign CC and QC" });
  await batch.getByRole("button", { name: "Select all" }).click();
  await batch.getByRole("button", { name: "Select none" }).click();
  await expect(batch.locator("tbody input[type=checkbox]:checked")).toHaveCount(0);

  await batch.getByRole("button", { name: "Select all" }).click();
  await batch.getByLabel("Person").fill("Cy Fenn");
  await batch.getByRole("button", { name: "Assign to selected" }).click();
  await expect(batch.locator("#batch-message")).toHaveText(
    "Assigned CC (1 row) and QC (1 row) to Cy Fenn. Finished or unavailable sign-offs were left unchanged.",
  );
});
