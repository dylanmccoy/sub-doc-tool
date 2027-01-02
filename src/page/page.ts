import { isNobody, type Job } from "../assignments";
import type { BatchAssignment, JobSlot, SignOffItem } from "../batch-assignments";
import { checkSettings, createSubDoc, type CreateSubDocInput, type CreateSubDocResult, type SettingsCheck, type UnsurePair } from "../create-sub-doc";
import { LABEL_COLORS, type Label } from "../labels";
import { LeadError } from "../lead-error";
import { tidyName } from "../typed-text";

const form = document.querySelector("form")!;
const progress = document.querySelector<HTMLElement>("#progress")!;
const input = document.querySelector<HTMLInputElement>("#draft")!;
const isNextRound = document.querySelector<HTMLInputElement>("#next-round")!;
const subDocInput = document.querySelector<HTMLInputElement>("#sub-doc")!;
const current = document.querySelector<HTMLElement>("#current")!;
const fileHeading = document.querySelector("#file-heading")!;
const draftLabel = document.querySelector("#draft-label")!;
const dropError = document.querySelector("#drop-error")!;
const resetNotice = document.querySelector("#reset-notice")!;
const firstRoundOnly = document.querySelector<HTMLElement>("#first-round-only")!;
const nextRoundOnly = document.querySelector<HTMLElement>("#next-round-only")!;
const fullSentence = document.querySelector<HTMLInputElement>("#full-sentence")!;
const customFields = document.querySelector<HTMLTextAreaElement>("#custom-fields")!;
const lineTemplate = document.querySelector("template")!;
const assignmentCheck = document.querySelector("#assignment-check")!;
const messages = document.querySelector("#messages")!;
const decision = document.querySelector<HTMLElement>("#decision")!;
const goOn = document.querySelector<HTMLButtonElement>("#go-on")!;
const cancel = document.querySelector<HTMLButtonElement>("#cancel")!;
const batchSection = document.querySelector<HTMLElement>("#batch-assignments")!;
const batchSummary = document.querySelector<HTMLElement>("#batch-summary")!;
const batchBody = document.querySelector<HTMLElement>("#batch-body")!;
const batchPerson = document.querySelector<HTMLInputElement>("#batch-person")!;
const knownPeopleList = document.querySelector<HTMLDataListElement>("#known-people")!;
const batchCc = document.querySelector<HTMLInputElement>("#batch-cc")!;
const batchQc = document.querySelector<HTMLInputElement>("#batch-qc")!;
const batchApply = document.querySelector<HTMLButtonElement>("#batch-apply")!;
const batchClear = document.querySelector<HTMLButtonElement>("#batch-clear")!;
const batchSelectAll = document.querySelector<HTMLButtonElement>("#batch-select-all")!;
const batchSelectNone = document.querySelector<HTMLButtonElement>("#batch-select-none")!;
const batchMessage = document.querySelector<HTMLElement>("#batch-message")!;
const batchRows = document.querySelector<HTMLTableSectionElement>("#batch-rows")!;

const element = (tag: string, text: string) => Object.assign(document.createElement(tag), { textContent: text });

function show(...lines: string[]) {
  decision.hidden = true;
  messages.replaceChildren(...lines.map((line) => element("p", line)));
}

/** Sets up the lines for one job, and returns a function that reads what the lead typed in them. */
function setUpJob(job: Job) {
  const fieldset = document.querySelector(`#${job.toLowerCase()}`)!;
  const lines = fieldset.querySelector(".lines")!;
  const addButton = fieldset.querySelector<HTMLButtonElement>(":scope > button")!;
  const inputs = (line: Element) => ({
    person: line.querySelector<HTMLInputElement>(".person")!,
    footnotes: line.querySelector<HTMLInputElement>(".footnotes")!,
  });

  const addLine = () => {
    const line = (lineTemplate.content.cloneNode(true) as DocumentFragment).firstElementChild!;
    const { person, footnotes } = inputs(line);
    person.setAttribute("aria-label", `${job} person`);
    footnotes.setAttribute("aria-label", `${job} footnotes`);
    line.querySelector("button")!.addEventListener("click", () => {
      line.remove();
      addButton.focus();
      settingsChanged();
    });
    lines.append(line);
    return person;
  };
  addLine();
  addButton.addEventListener("click", () => addLine().focus());

  return () =>
    Array.from(lines.children, (line) => {
      const { person, footnotes } = inputs(line);
      return { person: person.value, footnotes: footnotes.value };
    });
}

const readCc = setUpJob("CC");
const readQc = setUpJob("QC");

function download(bytes: Uint8Array, name: string) {
  const type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
  const url = URL.createObjectURL(new Blob([bytes as Uint8Array<ArrayBuffer>], { type }));
  Object.assign(document.createElement("a"), { href: url, download: name }).click();
  setTimeout(() => URL.revokeObjectURL(url), 60_000);
}

async function readFile(file: File): Promise<Uint8Array> {
  try {
    return new Uint8Array(await file.arrayBuffer());
  } catch {
    throw new LeadError(
      "The browser couldn't read this file. It may have been moved or changed since you selected it. Select it again.",
    );
  }
}

/** The files the lead selected, or what is still missing. */
function selectedFiles(): { draft: File; subDoc?: File } | { missing: string } {
  const [draft, subDoc] = [input.files?.[0], subDocInput.files?.[0]];
  if (isNextRound.checked && !subDoc) return { missing: "Select the current sub doc first." };
  if (!draft) return { missing: "Select an article draft first." };
  return isNextRound.checked ? { draft, subDoc } : { draft };
}

let batchItems: SignOffItem[] = [];
let knownPeople: string[] = [];
let lastPair: { draft?: File; subDoc?: File } = {};
const pendingAssignments = new Map<string, { cc?: string; qc?: string }>();
const selectedKeys = new Set<string>();

function batchAssignmentList(): BatchAssignment[] {
  return batchItems.flatMap(({ key, previewKey }) => {
    const choice = pendingAssignments.get(previewKey);
    return choice ? [{ key, ...choice }] : [];
  });
}

function resetBatch() {
  const cleared = [];
  if (choices.size) cleared.push("match choices");
  if (pendingAssignments.size) cleared.push("batch assignments");
  // Selecting the other file as well must not remove a notice that the lead may not have seen.
  if (cleared.length) {
    resetNotice.textContent = `Your previous ${cleared.join(" and ")} were cleared when you selected a file. Check whether to make them again before creating the sub doc.`;
  }
  showPairs([]);
  batchItems = [];
  knownPeople = [];
  pendingAssignments.clear();
  selectedKeys.clear();
  batchPerson.value = "";
  batchCc.checked = true;
  batchQc.checked = true;
  batchMessage.textContent = "";
  batchSection.hidden = true;
  batchRows.replaceChildren();
  knownPeopleList.replaceChildren();
}

function renderKnownPeople() {
  knownPeopleList.replaceChildren(...knownPeople.map((name) => Object.assign(document.createElement("option"), { value: name })));
}

function addKnownPerson(name: string) {
  if (!name || knownPeople.some((one) => one.toLowerCase() === name.toLowerCase())) return;
  knownPeople = [...knownPeople, name].sort((a, b) => a.localeCompare(b, "en"));
  renderKnownPeople();
}

function appendOpenNotes(td: HTMLElement, slot: JobSlot, pending: string | undefined) {
  if (slot.round) td.append(Object.assign(element("span", `Round ${slot.round}`), { className: "batch-note" }));
  if (slot.date) {
    const suffix = pending === undefined
      ? slot.wouldFinish ? " — assigning a name marks it done" : ""
      : slot.wouldFinish && pending !== "" ? " — will count as done" : "";
    td.append(Object.assign(element("span", `Has date “${slot.date}”${suffix}`), { className: "batch-note" }));
  }
  if (slot.newerDone) {
    const where = slot.newerDone.round ? `round ${slot.newerDone.round}` : "a later round";
    td.append(Object.assign(element("span", `Newer ${where} finished: ${slot.newerDone.name} (${slot.newerDone.date})`), { className: "batch-note" }));
  }
}

function renderSlot(slot: JobSlot, pending: string | undefined): HTMLElement {
  const td = document.createElement("td");
  if (pending !== undefined && slot.open) {
    td.append(element("strong", pending || "Unassigned"));
    appendOpenNotes(td, slot, pending);
    return td;
  }
  if (slot.open) {
    td.append(element("span", slot.name || "Unassigned"));
    appendOpenNotes(td, slot, undefined);
    return td;
  }
  if (slot.done) {
    td.className = "batch-done";
    td.append(element("span", `Done: ${slot.name}`));
    if (slot.finishedDate) {
      const detail = slot.round ? `${slot.finishedDate} (round ${slot.round})` : slot.finishedDate;
      td.append(Object.assign(element("span", detail), { className: "batch-note" }));
    }
    return td;
  }
  if (slot.date) {
    td.append(element("span", slot.name || "Unassigned"));
    const label = slot.round ? `Round ${slot.round}, dated “${slot.date}” (separate row)` : `Dated “${slot.date}” (separate row)`;
    td.append(Object.assign(element("span", label), { className: "batch-note" }));
    return td;
  }
  td.textContent = "–";
  return td;
}

function renderBatch() {
  if (!isNextRound.checked || !lastPair.draft || !lastPair.subDoc) {
    batchSection.hidden = true;
    return;
  }
  batchSection.hidden = false;
  if (batchItems.length === 0) {
    batchSummary.textContent = "Every source has finished sign-offs. Nothing needs assigning.";
    batchBody.hidden = true;
    return;
  }
  batchBody.hidden = false;
  const count = batchItems.length === 1 ? "1 row needs" : `${batchItems.length} rows need`;
  batchSummary.textContent = `${count} sign-offs. Assigning is optional: leave blank to create the sub doc with current assignments, or select rows below to assign CC, QC, or both.`;
  renderKnownPeople();
  batchRows.replaceChildren(
    ...batchItems.map((item) => {
      const tr = document.createElement("tr");
      const checkTd = document.createElement("td");
      const checkbox = Object.assign(document.createElement("input"), { type: "checkbox", checked: selectedKeys.has(item.previewKey) });
      const openJobs = [...(item.cc.open ? ["CC"] : []), ...(item.qc.open ? ["QC"] : [])].join(" and ");
      const details = [item.round ? `round ${item.round}` : "", item.hasDate ? "dated" : "", openJobs].filter(Boolean).join(", ");
      checkbox.setAttribute("aria-label", `Select ${item.footnote}${details ? ` (${details})` : ""}: ${item.source.slice(0, 60)}`);
      checkbox.addEventListener("change", () => {
        if (checkbox.checked) selectedKeys.add(item.previewKey);
        else selectedKeys.delete(item.previewKey);
      });
      checkTd.append(checkbox);

      const fnTd = element("td", item.footnote);
      const labelTd = document.createElement("td");
      const badge = Object.assign(element("span", item.label), { className: "batch-label" });
      badge.style.color = `#${LABEL_COLORS[item.label].text}`;
      badge.style.backgroundColor = `#${LABEL_COLORS[item.label].background}`;
      labelTd.append(badge);

      const citeTd = Object.assign(element("td", item.source), { className: "batch-source" });
      if (item.hasDate) {
        citeTd.append(Object.assign(element("span", "Earlier unfinished sign-off with a date — select individually to change who is assigned."), { className: "batch-note" }));
      }
      const pending = pendingAssignments.get(item.previewKey);
      tr.append(checkTd, fnTd, labelTd, citeTd, renderSlot(item.cc, pending?.cc), renderSlot(item.qc, pending?.qc));
      return tr;
    }),
  );
}

function applyBatch(clear: boolean) {
  const chosen = batchItems.filter((item) => selectedKeys.has(item.previewKey));
  if (chosen.length === 0) {
    batchMessage.textContent = "Select at least one row first.";
    return;
  }
  const jobs = [...(batchCc.checked ? (["CC"] as const) : []), ...(batchQc.checked ? (["QC"] as const) : [])];
  if (jobs.length === 0) {
    batchMessage.textContent = "Check CC, QC, or both.";
    return;
  }
  let name = "";
  if (!clear) {
    const clean = tidyName(batchPerson.value);
    if (!clean) {
      batchMessage.textContent = "Enter a person's name, or click Leave unassigned.";
      return;
    }
    name = isNobody(clean) ? "" : clean;
  }
  let updatedRows = 0;
  let skippedDone = 0;
  const counts: Record<Job, number> = { CC: 0, QC: 0 };
  for (const item of chosen) {
    const openJobs = jobs.filter((job) => (job === "CC" ? item.cc.open : item.qc.open));
    if (openJobs.length < jobs.length) skippedDone++;
    if (openJobs.length === 0) continue;
    const entry = pendingAssignments.get(item.previewKey) ?? {};
    for (const job of openJobs) {
      counts[job]++;
      if (job === "CC") entry.cc = name;
      else entry.qc = name;
    }
    pendingAssignments.set(item.previewKey, entry);
    updatedRows++;
  }
  if (updatedRows) resetNotice.textContent = "";
  if (name) addKnownPerson(name);
  selectedKeys.clear();
  renderBatch();
  const rowWord = (n: number) => (n === 1 ? "1 row" : `${n} rows`);
  const updatedJobs = (["CC", "QC"] as const).filter((job) => counts[job] > 0);
  const note = skippedDone > 0 ? " Finished or unavailable sign-offs were left unchanged." : "";
  if (updatedRows === 0) {
    batchMessage.textContent = `No selected rows had an open ${jobs.join(" and ")} sign-off to change.${note}`;
  } else if (updatedJobs.length === 1 || (counts.CC === updatedRows && counts.QC === updatedRows)) {
    const jobLabel = updatedJobs.join(" and ");
    batchMessage.textContent = name
      ? `Assigned ${jobLabel} to ${name} for ${rowWord(updatedRows)}.${note}`
      : `Left ${jobLabel} unassigned for ${rowWord(updatedRows)}.${note}`;
  } else {
    const jobLabel = updatedJobs.map((job) => `${job} (${rowWord(counts[job])})`).join(" and ");
    batchMessage.textContent = name ? `Assigned ${jobLabel} to ${name}.${note}` : `Left ${jobLabel} unassigned.${note}`;
  }
}

async function readInput({ draft, subDoc }: { draft: File; subDoc?: File }): Promise<CreateSubDocInput> {
  if (subDoc) return { draft: await readFile(draft), previousSubDoc: await readFile(subDoc), batchAssignments: batchAssignmentList() };
  return {
    draft: await readFile(draft),
    cc: readCc(),
    qc: readQc(),
    showFullSentence: fullSentence.checked,
    customFields: customFields.value.split("\n"),
  };
}

const review = document.querySelector<HTMLDetailsElement>("#unsure")!;
const pairs = document.querySelector("#pairs")!;
const choices = new Map<number, "same" | "new">();
const skip = document.querySelector<HTMLButtonElement>("#skip")!;

function showPairs(found: UnsurePair[], input?: CreateSubDocInput) {
  choices.clear();
  review.hidden = found.length === 0;
  review.open = false;
  review.querySelector("summary")!.textContent = `Review ${found.length} Unsure ${found.length === 1 ? "entry" : "entries"} (optional)`;
  pairs.replaceChildren();
  skip.onclick = null;
  if (!input || !found.length) return;
  const refresh = () => updateBatch(checkSettings({ ...input, choices, batchAssignments: [] }));
  skip.onclick = () => {
    choices.clear();
    for (const radio of pairs.querySelectorAll<HTMLInputElement>('input[value="unsure"]')) radio.checked = true;
    refresh();
    form.requestSubmit();
  };
  for (const { position, old, current } of found) {
    const group = document.createElement("fieldset");
    group.append(element("legend", `FN ${current.number} and old FN ${old.number}`));
    for (const [name, note] of [["Previous", old], ["Current", current]] as const) {
      group.append(element("strong", name), element("p", `ATL  ${note.atl}\nBTL  ${note.btl}`));
    }
    for (const [choice, name] of [["unsure", "Leave Unsure"], ["same", "Same footnote"], ["new", "New footnote"]] as const) {
      const label = document.createElement("label");
      label.className = "option";
      const radio = Object.assign(document.createElement("input"), { type: "radio", name: `pair-${position}`, value: choice, checked: choice === "unsure" });
      radio.addEventListener("change", () => {
        if (choice === "unsure") choices.delete(position);
        else choices.set(position, choice);
        resetNotice.textContent = "";
        refresh();
        show();
      });
      label.append(radio, " " + name);
      group.append(label);
    }
    pairs.append(group);
  }
}

function updateBatch({ signOffsToAssign = [], knownPeople: people = [] }: SettingsCheck) {
  // The same position may need different sign-offs after a match changes.
  const next = new Map(signOffsToAssign.map((item) => [item.previewKey, item]));
  let cleared = false;
  for (const old of batchItems) {
    const row = next.get(old.previewKey);
    if (row && row.footnote === old.footnote && row.source === old.source &&
        (row.label === "New") === (old.label === "New") &&
        row.cc.open === old.cc.open && row.cc.round === old.cc.round &&
        row.qc.open === old.qc.open && row.qc.round === old.qc.round) continue;
    selectedKeys.delete(old.previewKey);
    if (pendingAssignments.delete(old.previewKey)) cleared = true;
  }
  if (cleared) batchMessage.textContent = "Some rows changed and their assignments were cleared. Review the assignments below.";
  batchItems = signOffsToAssign;
  const extras = knownPeople.filter((name) => !people.some((one) => one.toLowerCase() === name.toLowerCase()));
  knownPeople = [...people, ...extras].sort((a, b) => a.localeCompare(b, "en"));
  renderBatch();
}

let latestCheck = 0;

/** Shows gaps, overlaps and problems while the lead fills in the page. */
async function check() {
  const thisCheck = ++latestCheck;
  const files = selectedFiles();
  if ("draft" in files && files.subDoc) {
    if (files.draft !== lastPair.draft || files.subDoc !== lastPair.subDoc) {
      resetBatch();
      lastPair = { draft: files.draft, subDoc: files.subDoc };
    } else if (!batchSection.hidden) {
      // Returning from round 1 with the same files. Keep the choices and their matching assignments together.
      assignmentCheck.replaceChildren();
      return;
    }
  } else if (isNextRound.checked) {
    resetBatch();
    lastPair = {};
  }
  let found: Node[] = [];
  let nextBatch: SettingsCheck | undefined;
  try {
    if ("draft" in files) {
      const input = await readInput(files);
      if (thisCheck !== latestCheck) return;
      const settings = checkSettings(input);
      if (settings.unsure) showPairs(settings.unsure, input);
      if (files.subDoc) nextBatch = settings;
      else found = describe(settings);
    }
  } catch (error) {
    if (error instanceof LeadError) found = [element("p", error.message)];
    else console.error(error);
  }
  if (thisCheck !== latestCheck) return;
  assignmentCheck.replaceChildren(...found);
  if (nextBatch) {
    updateBatch(nextBatch);
  } else if (isNextRound.checked) {
    batchSection.hidden = true;
  }
}

function list(items: string[]): Node {
  const ul = document.createElement("ul");
  ul.append(...items.map((item) => element("li", item)));
  return ul;
}

function describe({ problems, assignmentWarnings }: Pick<SettingsCheck, "problems" | "assignmentWarnings">): Node[] {
  const found: Node[] = [];
  if (problems.length > 0) found.push(element("h2", "Fix before creating the sub doc"), list(problems));
  if (assignmentWarnings.length > 0) {
    found.push(
      element("h2", "Check the assignments"),
      list(assignmentWarnings),
      element(
        "p",
        "These don't stop you from creating the sub doc. An entry with nobody says Unassigned, and one with several " +
          "people lists them all.",
      ),
    );
  }
  return found.length > 0 ? found : [element("p", "Every footnote has one person for CC and one person for QC.")];
}

/** What the new sub doc has, in a sentence. */
function summarize({ round, entryCount, deletedEarlier, labels, newComments }: CreateSubDocResult): string {
  const entries = entryCount === 1 ? "1 entry" : `${entryCount} entries`;
  if (round === 1) return `Sub doc created with ${entries}, one per numbered footnote.`;
  const counts = (Object.keys(LABEL_COLORS) as Label[]).flatMap((label) => (labels[label] ? [`${labels[label]} ${label}`] : []));
  const comments = newComments === 1 ? "1 article comment or reply that is or may be new or edited" : `${newComments} article comments and replies that are or may be new or edited`;
  const listed = newComments > 0 ? ` Its index lists ${comments}.` : "";
  if (deletedEarlier > 0) counts.push(`${deletedEarlier} deleted in an earlier round`);
  return `Round ${round} sub doc created with ${entries}: ${counts.join(", ")}.${listed}`;
}

const createButton = form.querySelector<HTMLButtonElement>("button[type=submit]")!;
let wasAsked = false;

/** Asks the lead whether to go on with a current sub doc that has something wrong with it. */
function ask(found: string[]): Promise<boolean> {
  messages.replaceChildren(
    element("h2", "Check the current sub doc first"),
    list(found),
    element("p", "No new sub doc has been made yet, and the current one is never changed. You can cancel, fix it in Word, and select it again."),
  );
  decision.hidden = false;
  cancel.focus();
  wasAsked = true;
  return new Promise((decide) => {
    goOn.onclick = () => decide(true);
    cancel.onclick = () => decide(false);
  });
}

async function create(files: { draft: File; subDoc?: File }) {
  latestCheck++; // A check that is still running must not replace what this shows.
  try {
    const input = await readInput(files);
    if (files.subDoc) input.choices = choices;
    const found = files.subDoc ? checkSettings(input).previousWarnings : [];
    if (found.length > 0) {
      if (!(await ask(found))) return show("Canceled. No sub doc was made.");
      await showProgress();
    }
    const result = createSubDoc(input);
    assignmentCheck.replaceChildren(...(files.subDoc ? [] : describe({ ...result, problems: [] })));
    const name = `${files.draft.name.replace(/\.[^.]*$/, "")} - sub doc, round ${result.round}.docx`;
    download(result.subDoc, name);
    if (files.subDoc) resetNotice.textContent = "";
    show(
      `${summarize(result)} Your browser is saving it as “${name}”. If you already have a file with that name, the new one ` +
        "usually gets a number.",
      ...(files.subDoc ? ["It isn't ready for real use. Keep the current sub doc, because the sourcing of an edited footnote can be under “Deleted footnotes”."] : []),
      ...result.warnings,
    );
  } catch (error) {
    assignmentCheck.replaceChildren();
    if (error instanceof LeadError) return show(...error.message.split("\n"));
    console.error(error);
    show("Something went wrong in the tool, so no sub doc was made. Your files weren't changed.");
  }
}

async function showProgress() {
  show("Creating the sub doc…");
  await new Promise((painted) => setTimeout(painted, 50));
}

function settingsChanged() {
  show();
  void check();
}

function setDisabled(disabled: boolean) {
  for (const control of form.elements) (control as HTMLInputElement).disabled = disabled;
}

for (const picker of [input, subDocInput]) {
  const target = picker.closest("label")!;
  const filename = target.querySelector(".filename")!;
  const choose = target.querySelector(".choose")!;
  picker.addEventListener("change", () => {
    const file = picker.files?.[0];
    filename.textContent = file ? file.name : "Drop a .docx or .docm here";
    choose.textContent = file ? "Replace file" : "Choose file";
  });
  target.addEventListener("dragover", (event) => event.preventDefault());
  target.addEventListener("drop", (event) => {
    event.preventDefault();
    const files = event.dataTransfer?.files;
    if (picker.disabled || !files?.length) return;
    if (files.length !== 1 || !/\.doc[xm]$/i.test(files[0]!.name)) {
      dropError.textContent = "Drop a .docx or .docm file, one at a time. Your selection hasn't changed.";
      return;
    }
    picker.files = files;
    picker.dispatchEvent(new Event("change", { bubbles: true }));
  });
}

function showRound() {
  dropError.textContent = "";
  firstRoundOnly.hidden = isNextRound.checked;
  nextRoundOnly.hidden = !isNextRound.checked;
  current.hidden = !isNextRound.checked;
  fileHeading.textContent = isNextRound.checked ? "Add the current sub doc and new draft" : "Add the article draft";
  draftLabel.textContent = isNextRound.checked ? "New article draft" : "Word draft";
  const complete = "draft" in selectedFiles();
  const text = `${complete ? 2 : 1} of 2 required steps complete`;
  if (progress.textContent !== text) progress.textContent = text;
  form.classList.toggle("files-selected", complete);
}

batchApply.addEventListener("click", () => applyBatch(false));
batchClear.addEventListener("click", () => applyBatch(true));
batchSelectAll.addEventListener("click", () => {
  selectedKeys.clear();
  for (const item of batchItems) if (!item.hasDate) selectedKeys.add(item.previewKey);
  const hasDated = batchItems.some((item) => item.hasDate);
  batchMessage.textContent = hasDated ? "Selected all unworked rows. Dated unfinished rows must be selected individually." : "";
  renderBatch();
});
batchSelectNone.addEventListener("click", () => {
  selectedKeys.clear();
  batchMessage.textContent = "";
  renderBatch();
});

showRound(); // A browser can keep the choice when the page is loaded again.
form.addEventListener("change", (event) => {
  if (batchSection.contains(event.target as Node)) return;
  showRound();
  settingsChanged();
});
review.addEventListener("change", (event) => event.stopPropagation());
form.addEventListener("keydown", (event) => {
  if (event.key !== "Enter" || (event.target as HTMLInputElement).type !== "text") return;
  event.preventDefault(); // Otherwise the browser would create the sub doc while the lead is still filling in names.
  if (batchSection.contains(event.target as Node)) return;
  settingsChanged();
});
form.addEventListener("submit", async (event) => {
  event.preventDefault();
  const files = selectedFiles();
  if ("missing" in files) return show(files.missing);
  setDisabled(true);
  wasAsked = false;
  await showProgress();
  await create(files);
  setDisabled(false);
  if (wasAsked) createButton.focus(); // The button that had the focus is gone.
});
