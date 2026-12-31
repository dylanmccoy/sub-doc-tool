import type { Job } from "../assignments";
import { checkSettings, createSubDoc, type CreateSubDocInput, type CreateSubDocResult, type SettingsCheck, type UnsurePair } from "../create-sub-doc";
import { LABEL_COLORS, type Label } from "../labels";
import { LeadError } from "../lead-error";

const form = document.querySelector("form")!;
const input = document.querySelector<HTMLInputElement>("#draft")!;
const isNextRound = document.querySelector<HTMLInputElement>("#next-round")!;
const subDocInput = document.querySelector<HTMLInputElement>("#sub-doc")!;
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

async function readInput({ draft, subDoc }: { draft: File; subDoc?: File }): Promise<CreateSubDocInput> {
  if (subDoc) return { draft: await readFile(draft), previousSubDoc: await readFile(subDoc) };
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

function showPairs(found: UnsurePair[]) {
  choices.clear();
  review.hidden = found.length === 0;
  review.open = false;
  review.querySelector("summary")!.textContent = `Review ${found.length} Unsure ${found.length === 1 ? "entry" : "entries"} (optional)`;
  pairs.replaceChildren();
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
        show();
      });
      label.append(radio, " " + name);
      group.append(label);
    }
    pairs.append(group);
  }
}

document.querySelector("#skip")!.addEventListener("click", () => {
  choices.clear();
  for (const radio of pairs.querySelectorAll<HTMLInputElement>('input[value="unsure"]')) radio.checked = true;
  form.requestSubmit();
});

let latestCheck = 0;

/** Shows gaps, overlaps and problems while the lead fills in the page. */
async function check() {
  const thisCheck = ++latestCheck;
  showPairs([]);
  const files = selectedFiles();
  let found: Node[] = [];
  try {
    if ("draft" in files) {
      const settings = checkSettings(await readInput(files));
      if (thisCheck === latestCheck && settings.unsure) showPairs(settings.unsure);
      found = files.subDoc ? [] : describe(settings);
    }
  } catch (error) {
    if (error instanceof LeadError) found = [element("p", error.message)];
    else console.error(error);
  }
  if (thisCheck === latestCheck) assignmentCheck.replaceChildren(...found);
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

function showRound() {
  firstRoundOnly.hidden = isNextRound.checked;
  nextRoundOnly.hidden = !isNextRound.checked;
}

showRound(); // A browser can keep the choice when the page is loaded again.
form.addEventListener("change", () => {
  showRound();
  settingsChanged();
});
review.addEventListener("change", (event) => event.stopPropagation());
form.addEventListener("keydown", (event) => {
  if (event.key !== "Enter" || (event.target as HTMLInputElement).type !== "text") return;
  event.preventDefault(); // Otherwise the browser would create the sub doc while the lead is still filling in names.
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
