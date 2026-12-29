import type { Job } from "../assignments";
import { checkSettings, createSubDoc, type CreateSubDocInput, type SettingsCheck } from "../create-sub-doc";
import { LeadError } from "../lead-error";

const form = document.querySelector("form")!;
const input = document.querySelector<HTMLInputElement>("#draft")!;
const fullSentence = document.querySelector<HTMLInputElement>("#full-sentence")!;
const customFields = document.querySelector<HTMLTextAreaElement>("#custom-fields")!;
const lineTemplate = document.querySelector("template")!;
const assignmentCheck = document.querySelector("#assignment-check")!;
const messages = document.querySelector("#messages")!;

const element = (tag: string, text: string) => Object.assign(document.createElement(tag), { textContent: text });

function show(...lines: string[]) {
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

const readInput = async (file: File): Promise<CreateSubDocInput> => ({
  draft: await readFile(file),
  cc: readCc(),
  qc: readQc(),
  showFullSentence: fullSentence.checked,
  customFields: customFields.value.split("\n"),
});

let latestCheck = 0;

/** Shows gaps, overlaps and problems while the lead fills in the page. */
async function check() {
  const thisCheck = ++latestCheck;
  const file = input.files?.[0];
  let found: Node[] = [];
  try {
    if (file) found = describe(checkSettings(await readInput(file)));
  } catch (error) {
    if (error instanceof LeadError) found = [element("p", error.message)];
    else console.error(error);
  }
  if (thisCheck === latestCheck) assignmentCheck.replaceChildren(...found);
}

function describe({ problems, assignmentWarnings }: SettingsCheck): Node[] {
  const list = (items: string[]) => {
    const ul = document.createElement("ul");
    ul.append(...items.map((item) => element("li", item)));
    return ul;
  };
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

async function create(file: File) {
  latestCheck++; // A check that is still running must not replace what this shows.
  try {
    const result = createSubDoc(await readInput(file));
    assignmentCheck.replaceChildren(...describe({ ...result, problems: [] }));
    const name = `${file.name.replace(/\.[^.]*$/, "")} - sub doc, round 1.docx`;
    download(result.subDoc, name);
    const entries = result.entryCount === 1 ? "1 entry" : `${result.entryCount} entries`;
    show(
      `Sub doc created with ${entries}, one per numbered footnote. Your browser is saving it as “${name}”. If you ` +
        "already have a file with that name, the new one usually gets a number.",
      ...result.warnings,
    );
  } catch (error) {
    assignmentCheck.replaceChildren();
    if (error instanceof LeadError) return show(...error.message.split("\n"));
    console.error(error);
    show("Something went wrong in the tool, so no sub doc was made. Your draft wasn't changed.");
  }
}

function settingsChanged() {
  show();
  void check();
}

function setDisabled(disabled: boolean) {
  for (const control of form.elements) (control as HTMLInputElement).disabled = disabled;
}

form.addEventListener("change", settingsChanged);
form.addEventListener("keydown", (event) => {
  if (event.key !== "Enter" || (event.target as HTMLInputElement).type !== "text") return;
  event.preventDefault(); // Otherwise the browser would create the sub doc while the lead is still filling in names.
  settingsChanged();
});
form.addEventListener("submit", async (event) => {
  event.preventDefault();
  const file = input.files?.[0];
  if (!file) return show("Select an article draft first.");
  setDisabled(true);
  show("Creating the sub doc…");
  await new Promise((painted) => setTimeout(painted, 50));
  await create(file);
  setDisabled(false);
});
