import { createSubDoc } from "../create-sub-doc";
import { LeadError } from "../lead-error";

const form = document.querySelector("form")!;
const input = document.querySelector<HTMLInputElement>("#draft")!;
const fullSentence = document.querySelector<HTMLInputElement>("#full-sentence")!;
const button = document.querySelector("button")!;
const messages = document.querySelector("#messages")!;

function show(...lines: string[]) {
  messages.replaceChildren(
    ...lines.map((line) => Object.assign(document.createElement("p"), { textContent: line })),
  );
}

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

async function create(file: File) {
  try {
    const { subDoc, entryCount, warnings } = createSubDoc({ draft: await readFile(file), showFullSentence: fullSentence.checked });
    const name = `${file.name.replace(/\.[^.]*$/, "")} - sub doc, round 1.docx`;
    download(subDoc, name);
    const entries = entryCount === 1 ? "1 entry" : `${entryCount} entries`;
    show(
      `Sub doc created with ${entries}, one per numbered footnote. Your browser is saving it as “${name}”. If you ` +
        "already have a file with that name, the new one usually gets a number.",
      ...warnings,
    );
  } catch (error) {
    if (error instanceof LeadError) return show(error.message);
    console.error(error);
    show("Something went wrong in the tool, so no sub doc was made. Your draft wasn't changed.");
  }
}

form.addEventListener("change", () => show());
form.addEventListener("submit", async (event) => {
  event.preventDefault();
  const file = input.files?.[0];
  if (!file) return show("Select an article draft first.");
  input.disabled = fullSentence.disabled = button.disabled = true;
  show("Creating the sub doc…");
  await new Promise((painted) => setTimeout(painted, 50));
  await create(file);
  input.disabled = fullSentence.disabled = button.disabled = false;
});
