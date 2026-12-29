import { expect, test } from "@playwright/test";
import { checkSettings, createSubDoc, type CreateSubDocInput } from "../src/create-sub-doc";
import { LeadError } from "../src/lead-error";
import { buildDraft, fn, p, t } from "./fixtures/draft";
import { readBack, whoDoes } from "./support/read-back";

const NOBODY = "[Unassigned: type a name]";

/** A made-up draft with footnotes 1 to `count`. */
const draftWith = (count: number, settings?: string) => {
  const ids = Array.from({ length: count }, (_, i) => i + 1);
  return buildDraft({
    body: ids.map((id) => p(t(`Lantern ${id} glows.`), fn(id))).join(""),
    footnotes: Object.fromEntries(ids.map((id) => [id, `Note ${id}.`])),
    settings,
  });
};

const create = (count: number, input: Omit<CreateSubDocInput, "draft"> = {}) => {
  const result = createSubDoc({ draft: draftWith(count), ...input });
  return { ...result, entries: readBack(result.subDoc) };
};

test("each entry shows its CC and QC people, or Unassigned", () => {
  const { entries } = create(4, {
    cc: [
      { person: "Ana Lark", footnotes: "1-2" },
      { person: "Ben Moss", footnotes: "2, 4" },
    ],
    qc: [{ person: "Cy Fenn", footnotes: "1, 3-4" }],
  });
  expect(entries.map((entry) => [entry.heading, whoDoes("CC", entry), whoDoes("QC", entry)])).toEqual([
    ["FN 1", [["Ana Lark"]], [["Cy Fenn"]]],
    ["FN 2", [["Ana Lark", "Ben Moss"]], [[NOBODY]]],
    ["FN 3", [[NOBODY]], [["Cy Fenn"]]],
    ["FN 4", [["Ben Moss"]], [["Cy Fenn"]]],
  ]);
});

test("custom fields appear blank in every entry, in the order entered", () => {
  const { entries } = create(2, { customFields: ["Pages & notes", "Bluebook rule", "Another check"] });
  for (const { fields } of entries) {
    expect(Object.entries(fields).slice(-4)).toEqual([
      ["Pages & notes", [""]],
      ["Bluebook rule", [""]],
      ["Another check", [""]],
      ["Notes", [""]],
    ]);
  }
});

/** The footnotes one person gets from what the lead typed, or the message when the tool can't read it. */
const read = (footnotes: string) => {
  try {
    const { entries } = create(12, { cc: [{ person: "Ana", footnotes }] });
    return entries.flatMap((entry, i) => (whoDoes("CC", entry)[0]![0] === "Ana" ? [i + 1] : []));
  } catch (error) {
    if (error instanceof LeadError) return error.message;
    throw error;
  }
};

test.describe("reading footnote numbers and ranges", () => {
  const readable: [typed: string, footnotes: number[]][] = [
    ["3", [3]],
    ["1-3", [1, 2, 3]],
    ["1-3, 7", [1, 2, 3, 7]],
    ["7,1-3", [1, 2, 3, 7]],
    ["  1 - 3 ;  7  ", [1, 2, 3, 7]],
    ["1–3", [1, 2, 3]], // En dash
    ["1—3", [1, 2, 3]], // Em dash
    ["1‑3", [1, 2, 3]], // Non-breaking hyphen
    ["1−3", [1, 2, 3]], // Minus sign
    ["1\u00a0-\u00a03", [1, 2, 3]], // Non-breaking spaces
    ["1-3,", [1, 2, 3]],
    ["\u200e1-3\u200b", [1, 2, 3]], // Invisible marks around a range
    ["1-3, 2-4, 3", [1, 2, 3, 4]],
    ["4-4", [4]],
    ["10-999999999999", [10, 11, 12]],
  ];
  for (const [typed, footnotes] of readable) {
    test(`“${typed}”`, () => expect(read(typed)).toEqual(footnotes));
  }

  const unreadable: [typed: string, part: string][] = [
    ["1-4O", "1-4O"], // The letter O
    ["1 3", "1 3"], // Could be a list or a range
    ["1-3 7", "1-3 7"],
    ["1\u00ad3", "1 3"], // A soft hyphen, which is invisible, must not turn 1 and 3 into 13
    ["1\u200b3", "1 3"], // Zero-width space
    ["1\u20603", "1 3"], // Word joiner
    ["1-3-7", "1-3-7"],
    ["9-3", "9-3"],
    ["110-12", "110-12"], // Legal style for 110 to 112
    ["1-", "1-"],
    ["-3", "-3"],
    ["0", "0"],
    ["0-3", "0-3"],
    ["1,000", "000"],
    ["1.5", "1.5"],
    ["1e1", "1e1"],
    ["all", "all"],
    ["1-3, rest", "rest"],
    ["1-3 and 7", "1-3 and 7"],
    ["١-٣", "١-٣"], // Digits from another script
  ];
  for (const [typed, part] of unreadable) {
    test(`“${typed}” can't be read, so no sub doc is made`, () =>
      expect(read(typed)).toBe(
        `“${part}”, entered for Ana under CC, isn't a footnote number or range. Use numbers such as 1-40, 75, ` +
          "with the lower number first.",
      ));
  }
});

const messageFor = (input: Omit<CreateSubDocInput, "draft">) => {
  try {
    create(3, input);
  } catch (error) {
    if (error instanceof LeadError) return error.message;
    throw error;
  }
  return "No message";
};

test("a half-filled line stops with a message instead of losing what was typed", () => {
  expect(messageFor({ qc: [{ person: "Ana", footnotes: " " }] })).toBe(
    "Ana has no footnotes under QC. Enter some, such as 1-40, 75, or clear the name.",
  );
  expect(messageFor({ qc: [{ person: "Ana", footnotes: "," }] })).toBe(
    "Ana has no footnotes under QC. Enter some, such as 1-40, 75, or clear the name.",
  );
  for (const person of [" ", "\u202a"]) {
    expect(messageFor({ cc: [{ person, footnotes: "1-2" }] })).toBe(
      "Footnotes 1-2 have no name under CC. Enter a name, or clear the footnotes.",
    );
  }
});

test("blank lines are ignored", () => {
  const blank = { person: " ", footnotes: "" };
  const { entries } = create(1, { cc: [blank, { person: "Ana", footnotes: "1" }], qc: [blank], customFields: ["", "Topic", " "] });
  expect(Object.keys(entries[0]!.fields)).toEqual(["ATL", "BTL", "Source 1 of 1", "Topic", "Notes"]);
  expect([whoDoes("CC", entries[0]!), whoDoes("QC", entries[0]!)]).toEqual([[["Ana"]], [[NOBODY]]]);
});

test("extra spaces and characters that Word files can't hold are taken out of names", () => {
  const { entries } = create(1, {
    cc: [
      { person: "  Ana\t Lark ", footnotes: "1" },
      { person: "Ana Lark", footnotes: "1" },
      { person: "Zoë\u0000\u000b\uffff O'Dell <z&z>", footnotes: "1" },
      { person: "Zoe\u0308 O'Dell <z&z>", footnotes: "1" },
      { person: "\u200eAna La\u00adrk\u2060", footnotes: "1" },
      { person: "\u202aAna Lark\u202c", footnotes: "1" },
    ],
    customFields: [" Topic\u0001  area "],
  });
  expect(whoDoes("CC", entries[0]!)).toEqual([["Ana Lark", "Zoë O'Dell <z&z>"]]);
  expect(entries[0]!.fields["Topic area"]).toEqual([""]);
});

test("two fields in an entry can't share a name", () => {
  expect(messageFor({ customFields: ["Topic", "Theme", "topic "] })).toBe(
    "The custom field “topic” is listed more than once. Give each custom field a different name.",
  );
  for (const name of ["ATL", "btl", "Full Sentence", "Citation", "CC", "QC", "Notes", "Sourcing", "Source", "Source 1 of 2", "FN 3 ATL", "Was"]) {
    expect(messageFor({ customFields: [name] })).toBe(
      `The tool reserves the name “${name}”. Give the custom field a different name.`,
    );
  }
});

test.describe("footnotes with nobody or more than one person are listed, and the sub doc is still made", () => {
  const ana = (footnotes: string) => ({ person: "Ana", footnotes });
  const ben = (footnotes: string) => ({ person: "Ben", footnotes });
  const cy = (footnotes: string) => ({ person: "Cy", footnotes });
  const cases: [name: string, input: Omit<CreateSubDocInput, "draft">, listed: string[]][] = [
    ["everyone has one of each", { cc: [ana("1-12")], qc: [ben("1-6"), cy("7-12")] }, []],
    ["nobody at all", {}, ["CC: nobody for 1-12.", "QC: nobody for 1-12."]],
    ["gaps", { cc: [ana("2-4, 7"), ben("9-11")], qc: [cy("1-12")] }, ["CC: nobody for 1, 5-6, 8, 12."]],
    [
      "overlaps, for each group of people",
      { cc: [ana("1-12")], qc: [ana("1-8"), ben("7-12, 1"), cy("8")] },
      ["QC: more than one person for 1, 7: Ana; Ben.", "QC: more than one person for 8: Ana; Ben; Cy."],
    ],
    ["the same person twice is one person", { cc: [ana("1-8"), ana("5-12")], qc: [ana("1-12, 3")] }, []],
    ["capitals don't make a different person", { cc: [ana("1-8"), { person: "ANA", footnotes: "5-12" }], qc: [ana("1-12")] }, []],
    [
      "words that mean nobody aren't people",
      {
        cc: ["Unassigned", "not assigned", "nobody", "No one", "no-one", "none", "TBD", "tba", "N/A", "?", "--"].map((person, i) => ({
          person,
          footnotes: `${i + 1}`,
        })),
        qc: [ana("1-12"), { person: "UNASSIGNED", footnotes: "3" }],
      },
      ["CC: nobody for 1-12."],
    ],
    [
      "a name that could be several people",
      {
        cc: ["Ana, Ben", "Ana & Ben", "Ana/Ben", "Ana and Ben", "Ana; Ben", "Ana + Ben"].map((person, i) => ({ person, footnotes: `${i + 1}` })),
        qc: [{ person: "Sandy Anderson", footnotes: "1-12" }],
      },
      [
        "CC: nobody for 7-12.",
        ...["Ana, Ben", "Ana & Ben", "Ana/Ben", "Ana and Ben", "Ana; Ben", "Ana + Ben"].map(
          (name) => `CC: “${name}” counts as one person. If it's more than one, give each a separate line.`,
        ),
      ],
    ],
    [
      "numbers the draft doesn't have",
      { cc: [ana("1-120")], qc: [ben("1-12, 13"), cy("99999999999999999999999")] },
      [
        "CC: Ana has 1-120, but this draft's footnotes are 1-12.",
        "QC: Ben has 13, but this draft's footnotes are 1-12.",
        "QC: Cy has 99999999999999999999999, but this draft's footnotes are 1-12.",
      ],
    ],
  ];
  for (const [name, input, listed] of cases) {
    test(name, () => {
      const { assignmentWarnings, warnings, entries } = create(12, input);
      expect(assignmentWarnings).toEqual(listed);
      expect(warnings).toEqual([]);
      expect(entries).toHaveLength(12);
    });
  }

  test("a draft whose footnotes don't start at 1", () => {
    const draft = draftWith(3, '<w:footnotePr><w:numStart w:val="5"/></w:footnotePr>');
    const { assignmentWarnings, subDoc } = createSubDoc({ draft, cc: [ana("5-6")], qc: [ben("1-7")] });
    expect(assignmentWarnings).toEqual(["CC: nobody for 7.", "QC: Ben has 1-7, but this draft's footnotes are 5-7."]);
    expect(readBack(subDoc).map((entry) => [entry.heading, ...whoDoes("CC", entry).flat()])).toEqual([
      ["FN 5", "Ana"],
      ["FN 6", "Ana"],
      ["FN 7", NOBODY],
    ]);
  });
});

test("the check lists every problem along with the gaps, and creating stops with the same problems", () => {
  const input = {
    draft: draftWith(5),
    cc: [
      { person: "Ana", footnotes: "1, 2-x" },
      { person: "Ben", footnotes: "" },
    ],
    qc: [{ person: "Cy", footnotes: "1-5" }],
    customFields: ["BTL"],
  };
  const { problems, assignmentWarnings } = checkSettings(input);
  expect(problems).toEqual([
    "“2-x”, entered for Ana under CC, isn't a footnote number or range. Use numbers such as 1-40, 75, with the lower number first.",
    "Ben has no footnotes under CC. Enter some, such as 1-40, 75, or clear the name.",
    "The tool reserves the name “BTL”. Give the custom field a different name.",
  ]);
  expect(assignmentWarnings).toEqual(["CC: nobody for 2-5."]);
  expect(() => createSubDoc(input)).toThrow(new LeadError(problems.join("\n")));
});
