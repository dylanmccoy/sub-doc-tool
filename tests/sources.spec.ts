import { expect, test } from "@playwright/test";
import { readDraft } from "../src/draft-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";

/** The sources of a draft's only footnote, exactly as they are cut. */
const cut = (note: string) =>
  readDraft(buildDraft({ body: p(t("Lamps glow."), fn(1)), footnotes: { 1: note } })).footnotes[0]!.sources;

/** Each text has a "|" where a new source must start, and nowhere else. */
const check = (cases: string[]) => {
  for (const marked of cases) {
    test(marked, () => {
      const parts = marked.split("|");
      expect(cut(p(t(parts.join("")))).map(({ text }) => text)).toEqual(parts);
    });
  }
};

test.describe("citations separated by semicolons are separate sources", () => {
  check([
    "Lamp v. Oil, 12 Inv. Rep. 34, 36 (1804); |Wick v. Glass, 13 Inv. Rep. 90 (1805).",
    "See Doe, Lamps 4 (1802); |Roe, Oils 5 (1803); |Poe, Wicks 6 (1804).",
    "12 Lamp Code § 5; |13 Oil Regs. § 7.",
    "U.S. Const. art. I; |Lamp Const. amend. V.",
    "Id. at 5; |Lamp, supra note 3, at 7; |infra note 9.",
    "Lamp (n 3) 4; |ibid 5; |Wick (n 5) paras 6–7, 9.",
    "Doe, ‘Why Tax Lamps?’ (1802) 4 Inv LJ 5, 6; |Roe and Poe, Oils (2nd edn, Lamp Press 1803) 7.",
    "Case C-1/02 Lamp v Oil [1802] ECLI:EU:C:1802:1 [4–5]; |Wick v Glass (App no 12/34) 5 May 1803 [6].",
    "Doe, ‘Lamps’ (1 May 1802) <https://lamps.example/a;b> accessed 2 June 1803; |Roe, Oils 5 (1803).",
    "Lamp v. Oil, 1 Inv. Rep. 2 (1801), aff’d, 3 Inv. Rep. 4 (1802); |Wick v. Glass, 5 Inv. Rep. 6 (1803).",
    "Letter from Inspector A to the Mayor (May 1, 1807); |Roe, Oil Report 7 (1804); |Poe, Daybook 36 (1807).",
    "See Doe, Lamps 4 (1802);\n|Roe, Oils 5 (1803).",
    "See Lamp v. Oil, 41 L.S. 13, 20 (1803); |Wick v. Glass, 50 L.S. 33 (1804) (plurality opinion); |id. at 40 (Doe, J., dissenting).",
    "Lamp, 41 L.S. at 20; |In re Glass, 3 L.R. 4 (D. Inv. 1805); |Ex parte Tin, 4 L.S. 5 (1800).",
    "Lamp v. Oil, 1 L.S. 2 (1801), cert. denied, 3 L.S. 4 (1802); |Wick v. Glass, No. 12-345, 1803 IL 6789, at *3 (D. Inv. May 1, 1803).",
    "Lamp Act of 1802, Pub. L. No. 8-3, 7 Stat. 2; |I.R. Rep. No. 8-9, at 5 (1803); |12 Fed. Reg. 34 (May 1, 1804).",
    "Fed. R. Lamp P. 12(b)(6); |Fed. R. Oil 4.",
    "Lamp Comm’n Doc. No. 5; |Oil Order No. 6.",
    "1 Doe, Lamps § 2:3 (5th ed. 1820); |2 Roe & Poe, Oils ¶ 45 (3d ed. 1819).",
    "See infra Part II.B; |supra notes 12–15 and accompanying text; |Restatement (Second) of Lamps § 4A (Lamp L. Inst. 1805).",
    "Interview with Jane Doe, Mayor, Lamp Town (May 1, 1802); |Letter from John Roe to author (May 2, 1802) (on file with author).",
    "Jane Doe, Lamps, Lamp Times (May 1, 1802), https://lamps.example/a; |John Roe, Oils, Lamp Post, May 2, 1802, at A1.",
    // Shapes found in a full-length draft, with everything in them invented.
    "Lamp Bureau, History of Wicks (1802); |Doe, supra note 7, at 4.",
    "Doe, supra note 7, at 4; |see Harbor’s Lamp Code 12.3-456(B) (requiring oil).",
    "Doe, Lamps, https://lamps.example/a (calling them “bright); |Roe, Oil, https://oil.example/b (quoting “dim”).",
    "Doe, Lamps, https://lamps.example/a (calling them “bright; Oil Act § 5); |Wick Act § 6.",
    "Doe, “Lamps (1802); Oil Act § 5”, 3 Inv. L.J. 4 (1803).",
    "Lamp Bureau, History of Wicks (1802); Harbor Town, Ohio (1803).",
    "Doe, 'Lamps' (1802) 4 Inv LJ 5, 6; |Roe, Oils (n 3) 7; |Poe, 'Wicks' (1803) 8 Inv LJ 9. For the towns' view see Moe, 'Wax' (1804).",
    "Doe, 'The Lamp Act's \"Glow\" Rule: Do Lamps Glow? Did They Ever?' (1802) 4 Inv LJ 5; |Roe, 'Oils' in Poe (ed), Wicks (Lamp Press 1803) 5–6.",
    "Lamp v Oil (dec) (App no 12/34) ICT 5 May 1802 [6, 7]; |Joined Cases C-1/02 & C-2/02 Wick [1803] ECLI:EU:C:1803:2 [8]; |Glass (n 7) para 9 a contrario; |Wax (n 8) paras 1–2 & dissenting opinions.",
    "ibid; |Lamp (n 3).",
    "Id.; |Roe, Oils 5 (1803); |supra note 3; |Ibid.; |Poe, Wicks 6 (1804).",
    "See Doe, Lamps (1802); |Roe, Oils (2d ed. 1803); |see also Poe, Wicks (1804).",
    "See, for example, Lamp v. Oil, 1 L.S. 2 (1801), rev’d on other grounds, 3 L.S. 4 (1802); |Wick v. Glass, No. 12-345, slip op. at 5 (D. Inv. 1803); |Oil Act § 6.",
    "L.C.C. § 2-207; |Inv. Lamp Code Ann. § 19.02 (Lamp Press 1820); |Lamp Act 1802, s 4; |see also Doe, Lamps § 2:3 (5th ed. 1820).",
    "47 L.F.R. pt. 73 (1820); |47 L.F.R. pt. 6 (1820); |see Roe, Oils 5 (1803).",
    "Doe, Lamps 4 (1802); |accord, e.g., Roe, Oils 5 (1803); |contra Poe, Wicks 6 (1804).",
    "Jane Doe, Lamps 4 (1802); |see also Rick Roe, Oils 5 (1803).",
    // A certain citation shows that the names and dates after it are citations too.
    "Lamp v. Oil, 12 Inv. Rep. 34 (1804); |Doe, Lamps 4 (1802); |Roe, Oils 5 (1803).",
    "Doe, Lamps (Lamp Press 1802) 4; |Roe, Oils 5 (1803).",
    "Doe, ‘Lamps’ (1802) 4 Journal of Lamps 5; |Roe, Oils 5 (1803).",
    "1 Doe, Lamps § 2:3 (5th ed. 1820); |Roe, Oils 5 (1803).",
    // A signal in lowercase can't be in a title.
    "Lamp Act § 5; |see Oil Standards, 12 Fed. Reg. 34 (May 1, 1804); |Wick v. Glass, 13 Inv. Rep. 90 (1805).",
    "Lamp Act § 5; |Oil Act § 6; |Wick v. Glass, 13 Inv. Rep. 90 (1805).",
    "Jane Doe, The Lamp Accord, 12 Inv. L. Rev. 4 (1816); |John Roe, How Lamps Compare, 13 Inv. L.J. 5 (1817); |Poe, Wicks 6 (1818).",
  ]);
});

test.describe("a new sentence that starts with a signal starts a new source", () => {
  check([
    "Lamp v. Oil, 12 Inv. Rep. 34 (1804). |See also Wick v. Glass, 13 Inv. Rep. 90 (1805).",
    "Id. at 4. |But see Lamp, supra note 3, at 7. |Cf. Doe, Lamps 4 (1802).",
    "Lamp (n 3) [16]. |cf Wick (n 5) 41.",
    "eg Lamp (n 3) 4. |See, eg Wick (n 5) 6; |Glass (n 7).",
    "Doe, Lamps 4 (1802). |See generally Roe, Oils (1803). |Accord Poe, Wicks 6 (1804). |Contra id. at 9.",
    "Doe, Lamps 4 (1802) (“They glow.”). |See, e.g., Roe, Oils 5 (1803).",
    "Lamp v. Oil, 1 Inv. Rep. 2 (1801), aff’g Lamp v. Oil Co. |See Wick v. Glass Co., 2 Inv. Rep. 3 (1802).",
    "Id. |See also Roe, Oils 5 (1803). |But see Lamp v. Oil, 1 Inv.3d 2 (2d Cir. 1802).",
    "Doe, Lamps 4 (1802). |Contra, e.g., Roe, Oils 5 (1803). |See in particular Poe, Wicks 6 (1804).",
    "Jane Doe, Lamps 4 (1802). |See also Lamp v. Oil, 12 L.S. 34 (1804).",
    "Jane Doe, Lamps 4 (1802). |But see 42 L.S.C. § 5.",
    "Lamp Standards, 5 Fed. Reg. 6 (May 1, 1820). |See also 42 L.S.C. § 5.",
  ]);
});

test.describe("semicolons inside brackets, quotations and explanatory text don't split a source", () => {
  check([
    "Lamp Act, ch. 4, § 1 (1802) (defining lantern; Excluding Candles 5 (1803)).",
    "Lamp v. Oil [Oil 1 (1801); Wax 2 (1802)] 3 (1804).",
    "Doe, “Lamps 1 (1801); Wicks 2 (1802),” 3 Inv. L.J. 4 (1803); |Roe, Oils 5 (1804).",
    "See Doe, 'Lamps 1 (1801); Wicks 2 (1802)' (1803) 4; |Roe, Oils 5 (1804).",
    "See Doe, ‘Lamps 1 (1801); Wicks 2 (1802)’ (1803) 4; |Roe, Oils 5 (1804).",
    "Doe, 'Others' Lamps 1 (1801); Wicks 2 (1802)' (1803) 4.",
    "Doe, Lamps 4 (1802) (discussing 1) the Lamp Act § 4; Oil Act § 5; and 2) Wick Act § 6).",
    "Doe, «Lamps 1 (1801); Wicks 2 (1802)» 4 (1803).",
    "Doe, „Lamps 1 (1801); Wicks 2 (1802)“ 4 (1803).",
    "Lamps glowed; Congress taxed them. See Lamp Act (n 3) 4.",
    "Lamps glowed in Lamp (n 3); and dimmed in Wick (n 5).",
    "Lamps glowed in Lamp (n 3); Congress dimmed them in the Wick Act (n 5).",
    "Lamp Act (n 3) 4; which was later repealed.",
    "Lamp Act (n 3) 4; emphasis added.",
    "Lamps glowed in two ways: (a) brightly (Wick (n 5)); (b) dimly (Oil (n 6)).",
  ]);
});

test.describe("signals and explanatory text stay with the citation they belong to", () => {
  check([
    "See Lamp (n 3) 4; |see also Wick (n 5) 6; |but see Glass (n 7) 8.",
    "Lamps glowed. See Wick (n 5) 6.",
    "Lamps glowed. They were taxed. See Wick (n 5) 6; |Glass (n 7) 8.",
    "On lamps see Lamp (n 3); |Wick (n 5).",
    "See Doe, Lamps 4 (1802) (explaining the tax); |Roe, Oils 5 (1803) (same). This was later disputed.",
    "This is called glowing; see Doe, Lamps 4 (1802).",
    "Doe, Lamps 4 (1802). This was later disputed. See Roe, Oils 5 (1803).",
  ]);
});

test.describe("a footnote with no citation is one source with its whole text", () => {
  check([
    "The author thanks the lamp makers.",
    "Lamps glowed; oils burned; wicks lasted. Nobody knew why.",
    "Emphasis added.",
    // Dates in brackets don't make a list of places, people or events a list of sources.
    "Mill Town (1802); Harbor Town (1803); New Town (1804).",
    "The Mayors: Doe (1802–05); Roe (1805–09); Poe (1809–12).",
    "The lamp acts were passed in this order. Mill Town (1802); Harbor Town (1803).",
    "Lamp Justices Doe (appointed 1802); Roe (appointed 1803); Poe (appointed 1804).",
    "Mill Town, 5 (1802); Harbor Town, 6 (1803).",
    "The counts are as follows. Alabama 12 (1802); Ohio 14 (1803).",
    "Class 5 (1802); Class 6 (1803).",
    "Mill Town, Alabama 12 (1802); Harbor Town, Ohio 14 (1803).",
    "Doe, Mayor (Lamp Party 1802); Roe, Mayor (Oil Party 1806).",
    "Doe, “Lamp Song” (1802); Roe, “Oil Song” (1803).",
    "Mill Town v. Harbor Town, 5 Nov. 1802; Oil Town v. Wax Town, 6 Nov. 1803.",
    "Lamp Act Votes 12; Oil Act Votes 14.",
    "Letter Carriers 12 (1802); Letter Sorters 14 (1803).",
    "Brief Strikes 12 (1802); Brief Lockouts 14 (1803).",
    "Doe, Editor (Mill Town Press 1802–05); Roe, Editor (Harbor Town Press 1805–09).",
  ]);

  test("even when it has no text", () => expect(cut(p(t(" ")))).toEqual([{ text: "", formats: [] }]));
});

test.describe("sources are kept together when it isn't certain where one ends", () => {
  check([
    "Lamp Act 1802 (n 3) § 4; § 5; Schedule 2 (1803).",
    // A title that isn't in quotation marks, with a semicolon in it.
    "Jane Doe, The Great Lamp Fire of 1802; Its Causes and Legacy, 12 Inv. L. Rev. 4 (1850).",
    "Jane Doe, Lamp Reform After 1808; Lessons for Oil Markets, 12 Inv. L. Rev. 4 (1850).",
    "Jane Doe, Lamps at 50; Oils at 10, 12 Inv. L. Rev. 4 (1850).",
    "Jane Doe, Lamp v. Oil; The Long Glow, 12 Inv. L. Rev. 4 (1850).",
    "Jane Doe, Lamp Act § 5; Its Causes and Legacy, 12 Inv. L. Rev. 4 (1850).",
    "Jane Doe, Lamps Under § 5; A Study, 12 Inv. L. Rev. 4 (1850).",
    "Jane Doe, Lamps Under 12 L.S.C. § 5; Lessons for Oil, Wax, and Wicks, 12 Inv. L. Rev. 4 (1850).",
    "Jane Doe, Lamp v. Oil (1802); A Look Back, 12 Inv. L. Rev. 4 (1850).",
    "LAMPS FROM 1802 TO 1810; A HISTORY 5 (1850).",
    // Titles in the Federal Register often have one.
    "Lamp Program; Oil Rates for 1820; Wax Reports, 5 Fed. Reg. 6 (May 1, 1819).",
    "1820 Lamp Rates 1821; Wax Reports, 5 Fed. Reg. 6 (May 1, 1819).",
    "Lamp Plan; Mill Town 1812 LM2.5 Plan; Second Plan, 5 Fed. Reg. 6 (May 1, 1820).",
    "Lamp Standards (1820); Final Rule, 5 Fed. Reg. 6 (May 1, 1820).",
    "Lamp Standards, 42 L.F.R. pt. 5; Final Rule, 5 Fed. Reg. 6 (May 1, 1820).",
    "Lamp Standards Under 42 L.S.C. § 5; Oil Standards, 5 Fed. Reg. 6 (May 1, 1820).",
    "Lamp Order No. 5; Oil Order No. 6; Final Rule, 5 Fed. Reg. 6 (May 1, 1820).",
    "Lamp Act § 5 (1802); Oil Act § 6 (1803); Final Rule, 5 Inv. Bull. 6 (May 1, 1820).",
    "Lamp Act § 5; Wax, Wick, and Tallow Rates, 5 Inv. Reg. 6 (May 1, 1820).",
    "Lamp v. Oil Co., No. 5; Wick v. Oil Co., No. 6; Proposed Judgments, 5 Fed. Reg. 6 (May 1, 1820).",
    "Lamp Order No. 5; Lamp Act § 5, 5 Fed. Reg. 6 (May 1, 1820).",
    "See Lamp Order No. 5; Oil Order No. 6; A History 12 (1850).",
    "Lamp Order No. 5; Oil Order No. 6, 84 Federal Register 5 (May 1, 1820).",
    "Lamp Order No. 5; Oil Order No. 6, https://lamps.example/a.",
    // The same in the title of an article or a book.
    "Jane Doe, 12 L.S.C. § 5; Lamp Act § 6; A Study, 12 Inv. L. Rev. 4 (1850).",
    "Jane Doe, Lamp v. Oil, 12 Inv. Rep. 34 (1804); A Look Back, 12 Inv. L. Rev. 4 (1850).",
    "See Jane Doe, Lamp v. Oil (1802); Oils, Wax, and Wicks, 12 Inv. L. Rev. 4 (1850).",
    "See Jane Doe, Lamps, Oil (1802); Oils, Wax (1803); A Study, 12 Inv. L. Rev. 4 (1850).",
    // Without a signal or another citation, a book looks like a place with a number and a year.
    "Doe, Lamps 4 (1802); Roe, Oils 5 (1803).",
    "Mill Town, Alabama 12 (1802); Harbor Town, Ohio 14 (1803). See Doe, Lamps 4 (1802).",
    "Mill Town (1802). See Doe, Lamps 4 (1802).",
    "Doe, Mayor of Mill Town (1802–05). See Doe, Lamps 4 (1802).",
    // Another part of the same source.
    "Lamp Act of 1802, 12 Stat. 3. See especially § 5.",
    "Lamp Act of 1802, 12 Stat. 3. See § 5 of that Act.",
    "Lamp Act of 1802, 12 Stat. 3. See in particular the text of § 5.",
    "Lamp Act of 1802, 12 Stat. 3. Compare that reasoning with § 5.",
    "Restatement (Second) of Lamps § 4 (Lamp L. Inst. 1805); Illustration 2; Reporter’s Note 3 (1806).",
    "Lamp Act § 4 (1802); Subsection 5; Proviso (b) to § 5.",
    "L.C.C. § 2-207; Official Comment ¶ 1; Official Comment 2 (1803).",
    "Lamp Act, 42 L.S.C. § 5; Subch. II, § 7; Subtitle B, § 5; Tit. VI, § 7; Division B, § 5.",
    "Restatement (Second) of Lamps § 4; Introductory Note (1805).",
    "Lamp v. Oil, 12 L.S. 34, 36 (1804); Doe, J., dissenting, at 40.",
    "Lamp v. Oil, 12 L.S. 34 (1804); Cert. denied, 13 L.S. 5 (1805).",
    "Lamp v. Oil, 12 L.S. 34 (1804); Rehearing Denied, 13 L.S. 5 (1805).",
    "Lamp v. Oil, 12 L.S. 34 (1804); Appeal Dismissed, No. 5 (1805).",
    "Lamp v. Oil, 12 L.S. 34 (1804); Affirmed, Harbor Court (1805).",
    "Lamp v. Oil, 12 L.S. 34 (1804); Affirmed, Harbor Court 5 (1805).",
    "Doe, Lamps (Lamp Press 1802); Reprinted, Oil Press (1803).",
    "Doe, Lamps (Lamp Press 1802); Reprinted in Roe, Oils 5 (Oil Press 1803).",
    "Lamp v. Oil, 12 L.S. 34 (1804); Reversed, Wick v. Glass, 13 L.S. 5 (1805).",
    "Lamp v. Oil, 12 L.S. 34 (1804); Reh’g, Wick v. Glass, 13 L.S. 5 (1805).",
    "Lamp v. Oil, 12 L.S. 34 (1804); Rehearing, Lamp v. Oil, 13 L.S. 5 (1805).",
    "Lamp v. Oil, 12 L.S. 34 (1804); Appeal from Wick v. Glass, 13 L.S. 5 (1805).",
    "Lamp v. Oil, 12 L.S. 34 (1804); Modified, Wick v. Glass, 13 L.S. 5 (1805).",
    "Lamp v. Oil, 12 L.S. 34 (1804); Superseded, Wick v. Glass, 13 L.S. 5 (1805).",
    "Lamp Act § 4; Amended by Oil Act § 5.",
    "Lamp Act § 4; Repealed by Oil Act § 5.",
    "Lamp Act of 1802, 12 Stat. 3; Codified in Lamp Code § 5.",
    "Doe, Lamps (Lamp Press 1802); Translated, Roe, Oils 5 (Oil Press 1803).",
    // About a person or a place in the source.
    "Lamp v. Oil, 12 L.S. 34 (1804); Doe, Mayor of Mill Town (1802–05).",
    // The same case in two reporters.
    "Lamp v. Oil, 1 Inv.3d 2; 3 L.S. 4 (1803).",
    "The three acts are the Lamp Act (1802); the Oil Act (1803); and the Wax Act (1804).",
    "Lamps cost the towns: Mill Town, $5 (1802); Harbor Town, $6 (1803).",
    "Compare Lamp (n 3) 4; Wick (n 5) 6, with Glass (n 7) 8; Oil (n 9) 10.",
    "Lamp (n 3) 4, citing Wick (n 5) 6; Glass (n 7) 8.",
    "Lamp (n 3; Wick (n 5) 6; Glass (n 7) 8.",
    "Doe, “Lamps (1802) 4; Wick (n 5) 6.",
    "For oil see Lamp (n 3); Wick (n 5) and for wax see Glass (n 7); |Oil (n 9).",
    "Lamp (n 3) 4. See above.",
    // The first sentence could be about the case it names, or what the next one supports.
    "In Lamp v. Oil, 1 Inv. Rep. 2 (1801), the court taxed oil. See also Wick (n 5) 6.",
    "Lamp (n 3) 4; or, more fully, Wick (n 5) 6.",
    "1) Lamp (n 3) 4; 2) Wick (n 5) 6.",
  ]);
});

test("the sources put back together are exactly the BTL, with its formatting", () => {
  const f = (format: string, text: string) => `<w:r><w:rPr>${format}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
  // One run in italics crosses from the first source into the second.
  const note = p(t(" "), f("<w:i/>", "See"), t(" Lamp (n 3) "), f("<w:i/>", "4;  see also"), f("<w:smallCaps/>", " Wick"), t(" (n 5) 6;")) + p(t("Glass (n 7) 8. "));
  const draft = readDraft(buildDraft({ body: p(t("Lamps glow."), fn(1)), footnotes: { 1: note } }));
  const { btl, formats, sources } = draft.footnotes[0]!;
  expect(sources.map(({ text }) => text)).toEqual(["See Lamp (n 3) 4;  ", "see also Wick (n 5) 6;\n", "Glass (n 7) 8."]);
  expect(sources.map((source) => source.formats)).toEqual([
    [{ start: 0, end: 3, format: { italic: true } }, { start: 15, end: 19, format: { italic: true } }],
    [{ start: 0, end: 8, format: { italic: true } }, { start: 8, end: 13, format: { smallCaps: true } }],
    [],
  ]);
  expect(sources.map(({ text }) => text).join("")).toBe(btl);
  expect(formats.btl).toHaveLength(3);
});

test("a long run of abbreviations doesn't slow it down", () => {
  const started = Date.now();
  expect(cut(p(t(`12 ${"L.".repeat(400)} ${"LAMP ".repeat(400)}; Doe, Lamps 4 (1802).`)))).toHaveLength(1);
  expect(Date.now() - started).toBeLessThan(2000);
});
