import { expect, test } from "@playwright/test";
import { readDraft } from "../src/draft-reader";
import { buildDraft, customFn, fn, p, t } from "./fixtures/draft";

/** Reads one paragraph, where each "^" is a footnote mark, as [ATL, full sentence] for each footnote. */
function read(text: string): [atl: string, fullSentence: string][] {
  const pieces = text.split("^");
  const body = p(...pieces.flatMap((piece, i) => (i === 0 ? [t(piece)] : [fn(i), t(piece)])));
  const footnotes = Object.fromEntries(pieces.slice(1).map((_, i) => [i + 1, "Id."]));
  return readDraft(buildDraft({ body, footnotes })).footnotes.map((note) => [note.atl, note.fullSentence]);
}

test.describe("the ATL is the part of the sentence after the previous footnote", () => {
  // Every ATL in order. The full sentence is the same for all of them.
  const cases: [text: string, fullSentence: string, atls: string[]][] = [
    ["Lamps glow.^", "Lamps glow.", ["Lamps glow."]],
    ["Lamps glow at night,^ but they dim at dawn.^", "Lamps glow at night, but they dim at dawn.", ["Lamps glow at night,", "but they dim at dawn."]],
    ["Lamps glow^ and dim^ at dawn.", "Lamps glow and dim at dawn.", ["Lamps glow", "and dim"]],
    ["Lamps,^ oils^ and wicks^ burn.^", "Lamps, oils and wicks burn.", ["Lamps,", "oils", "and wicks", "burn."]],
    ["Oil burned.^ Lamps glow^ here.^ Wicks last.", "Lamps glow here.", ["Oil burned.", "Lamps glow", "here."]],
  ];
  for (const [text, fullSentence, atls] of cases) {
    test(text, () => {
      const seen = read(text);
      expect(seen.map(([atl]) => atl)).toEqual(atls);
      expect(seen.at(-1)![1]).toBe(fullSentence);
    });
  }
});

test.describe("marks beside punctuation, quotation marks and each other", () => {
  // The last sentence's ATLs, in order, then its full sentence.
  const cases: [text: string, atls: string[], fullSentence: string][] = [
    ["Lamps glow^.", ["Lamps glow."], "Lamps glow."],
    ["Lamps glow^, but they dim^.", ["Lamps glow,", "but they dim."], "Lamps glow, but they dim."],
    ["Lamps glow;^ oils^; wicks^: all burn?^", ["Lamps glow;", "oils;", "wicks:", "all burn?"], "Lamps glow; oils; wicks: all burn?"],
    ["He said “stop.”^", ["He said “stop.”"], "He said “stop.”"],
    ["He said “stop.^”", ["He said “stop.”"], "He said “stop.”"],
    ["He said “stop^.”", ["He said “stop.”"], "He said “stop.”"],
    ["He said “stop”^.", ["He said “stop”."], "He said “stop”."],
    ['He said "stop^."', ['He said "stop."'], 'He said "stop."'],
    ["He said ‘stop^’, then left.^", ["He said ‘stop’,", "then left."], "He said ‘stop’, then left."],
    ["He said^ “stop”^ and left.", ["He said", "“stop”"], "He said “stop” and left."],
    ['He said^ "stop"^ and left.', ["He said", '"stop"'], 'He said "stop" and left.'],
    ["Lamps (new^ and old^) glow.^", ["Lamps (new", "and old)", "glow."], "Lamps (new and old) glow."],
    ["Lamps (new^ and old^), like oils, glow.^", ["Lamps (new", "and old),", "like oils, glow."], "Lamps (new and old), like oils, glow."],
    ["Lamps^ (new and old) glow.^", ["Lamps", "(new and old) glow."], "Lamps (new and old) glow."],
    ["Lamps glow^—but dim.^", ["Lamps glow", "—but dim."], "Lamps glow—but dim."],
    ["Lamps glow. ^", ["Lamps glow."], "Lamps glow."],
    // Marks with no words between them cover the same words.
    ["Lamps glow.^^", ["Lamps glow.", "Lamps glow."], "Lamps glow."],
    ["Lamps glow.^ ^ ^", ["Lamps glow.", "Lamps glow.", "Lamps glow."], "Lamps glow."],
    ["Lamps glow^.^", ["Lamps glow.", "Lamps glow."], "Lamps glow."],
    ["Lamps glow^,^ but they dim.^", ["Lamps glow,", "Lamps glow,", "but they dim."], "Lamps glow, but they dim."],
    ["Lamps^, ^oils^ burn.", ["Lamps,", "Lamps,", "oils"], "Lamps, oils burn."],
    // Nothing comes before these marks in their paragraph.
    ["^Lamps glow.", [""], "Lamps glow."],
    ["^^Lamps glow.^", ["", "", "Lamps glow."], "Lamps glow."],
  ];
  for (const [text, atls, fullSentence] of cases) {
    test(text, () => {
      expect(read(text)).toEqual(atls.map((atl) => [atl, fullSentence]));
    });
  }

  test("a mark typed by the author doesn't end an ATL, because it has no entry", () => {
    const body = p(t("Lamps"), customFn(1), t(" glow."), fn(2));
    expect(readDraft(buildDraft({ body, footnotes: { 1: "Note.", 2: "Id." } })).footnotes[0]!.atl).toBe("Lamps glow.");
  });
});

test.describe("where a sentence starts and ends", () => {
  /** Each text has one mark, "^", and its sentence is expected in full. */
  const check = (cases: [text: string, fullSentence: string][]) => {
    for (const [text, fullSentence] of cases) {
      test(text, () => expect(read(text)[0]![1]).toBe(fullSentence));
    }
  };

  test.describe("a period in an abbreviation or citation doesn't end it", () => {
    check([
      ["It ended. The case of Lamp v. Oil changed that.^", "The case of Lamp v. Oil changed that."],
      ["It ended. The case of Lamp v. The Oil Trust changed that.^", "The case of Lamp v. The Oil Trust changed that."],
      ["It ended. The U.S. Lamp Court sat.^", "The U.S. Lamp Court sat."],
      ["It ended. The U. S. Lamp Court sat.^", "The U. S. Lamp Court sat."],
      ["It ended. Id. at 7 applies, as does Id. Part II.^", "Id. at 7 applies, as does Id. Part II."],
      ["It ended. Lamp Act No. 5 and Docket No. LV-12 apply.^", "Lamp Act No. 5 and Docket No. LV-12 apply."],
      ["It ended. Under U.S. Const. art. IV and amend. XIV lamps glow.^", "Under U.S. Const. art. IV and amend. XIV lamps glow."],
      ["It ended. Under U.S. CONST. AMEND. XIV lamps glow.^", "Under U.S. CONST. AMEND. XIV lamps glow."],
      ["It ended. In Lamp v. Oil, 12 F. Supp. 2d 34, 56 (D. Mass. 1999), it glowed.^", "In Lamp v. Oil, 12 F. Supp. 2d 34, 56 (D. Mass. 1999), it glowed."],
      ["It ended. In 9 Minn. J. Int’l L. 1 and 8 Va. Env’t L.J. 2 it glowed.^", "In 9 Minn. J. Int’l L. 1 and 8 Va. Env’t L.J. 2 it glowed."],
      ["It ended. In 12 Zorb. Lamprep. 34 it glowed.^", "In 12 Zorb. Lamprep. 34 it glowed."],
      ["It ended. Acme Mfg. Co. and Lamp Indus. Inc. and Oil Grp. Ltd. agreed.^", "Acme Mfg. Co. and Lamp Indus. Inc. and Oil Grp. Ltd. agreed."],
      ["It ended. See 5 Lamp Code app. A and pt. B and ch. 3.^", "See 5 Lamp Code app. A and pt. B and ch. 3."],
      ["It ended. Many colors, e.g. The Red Lamp, i.e. Red, cf. Blue, glow.^", "Many colors, e.g. The Red Lamp, i.e. Red, cf. Blue, glow."],
      ["It ended. Dr. He and Prof. J.R. Lamp Jr. and Sen. Oil met on Sept. 5.^", "Dr. He and Prof. J.R. Lamp Jr. and Sen. Oil met on Sept. 5."],
      ["It ended. By Lamp et al. Oil glows at 5 p.m. Eastern time.^", "By Lamp et al. Oil glows at 5 p.m. Eastern time."],
      ["It ended. Lamp v. Oil Labs. Sales and Wick Prods. Liab. and Glow Cnty. Sheriff agreed.^", "Lamp v. Oil Labs. Sales and Wick Prods. Liab. and Glow Cnty. Sheriff agreed."],
      ["It ended. The Lamp Comm’rs. Board and the Opp’n. Brief glow.^", "The Lamp Comm’rs. Board and the Opp’n. Brief glow."],
      ["It ended. Lamp Zorbs. Corp. and Oil Quills. Indus. glow.^", "Lamp Zorbs. Corp. and Oil Quills. Indus. glow."],
      ["It ended. In State ex rel. Wick, aff’d sub nom. Glass, see illus. 2 and col. 4 and subd. 3.^", "In State ex rel. Wick, aff’d sub nom. Glass, see illus. 2 and col. 4 and subd. 3."],
      ["It ended. See Cong. Rec. S12 and Rev. Rul. 99-7 and U.N. Doc. A/12 and H.R. Con. Res. 5.^", "See Cong. Rec. S12 and Rev. Rul. 99-7 and U.N. Doc. A/12 and H.R. Con. Res. 5."],
      ["It ended. The rule in Cal. Assemb. B. 5 and Zorb. 99-7 and Lamp Code Ann. § 5 glows.^", "The rule in Cal. Assemb. B. 5 and Zorb. 99-7 and Lamp Code Ann. § 5 glows."],
      ["It ended. Lt. Col. Wick and Maj. Glass filed a Mot. Summ. J. in June.^", "Lt. Col. Wick and Maj. Glass filed a Mot. Summ. J. in June."],
      ["It ended. The Dep’t of Just. Manual and Op. Att’y Gen. Lamp agree.^", "The Dep’t of Just. Manual and Op. Att’y Gen. Lamp agree."],
      ["It ended. In re Lamp Sec. Litig. and the Lamp Ch. Ct. and Cl. Ct. and Commw. Ct. agree.^", "In re Lamp Sec. Litig. and the Lamp Ch. Ct. and Cl. Ct. and Commw. Ct. agree."],
      ["It ended. The Mass. App. Ct. and N.Y. App. Div. and Sec. Dealers Ass’n agree.^", "The Mass. App. Ct. and N.Y. App. Div. and Sec. Dealers Ass’n agree."],
      ["It ended. Sens. Lamp and Oil and Profs. Wick and Glass agree.^", "Sens. Lamp and Oil and Profs. Wick and Glass agree."],
      ["It ended. Under LAMP CODE SEC. 5 oils burn.^", "Under LAMP CODE SEC. 5 oils burn."],
      ["It ended. Under LAMP CODE SEC. § 5 oils burn.^", "Under LAMP CODE SEC. § 5 oils burn."],
      ["It ended. Under LAMP CODE SEC. IV oils burn.^", "Under LAMP CODE SEC. IV oils burn."],
      ["It ended. Under LAMP CODE SEC. B oils burn.^", "Under LAMP CODE SEC. B oils burn."],
      ["It ended. Under LAMP CODE SEC. A oils burn.^", "Under LAMP CODE SEC. A oils burn."],
      ["It ended. In re LAMP SEC. LITIG. it glowed.^", "In re LAMP SEC. LITIG. it glowed."],
      ["It ended. In re LAMP SEC. Dealers glows.^", "In re LAMP SEC. Dealers glows."],
      ["It ended. In LAMP ZORBS. CORP. it glowed.^", "In LAMP ZORBS. CORP. it glowed."],
      ["It ended. The LAMP INS. Board met.^", "The LAMP INS. Board met."],
      ["It ended. The 2d. Cir. held so.^", "The 2d. Cir. held so."],
      ["It ended. In Lamp, 12 F.2d. 34, it glowed.^", "In Lamp, 12 F.2d. 34, it glowed."],
      ["It ended. In 12 F. Supp. 2d. 34 it glowed.^", "In 12 F. Supp. 2d. 34 it glowed."],
      ["It ended. See PP. 5 and 6.^", "See PP. 5 and 6."],
      ["It ended. See Lamp Code art. B and art. I and subch. II on oil.^", "See Lamp Code art. B and art. I and subch. II on oil."],
      ["It ended. See Figs. A and B and Pts. I and II and Sched. B on oil.^", "See Figs. A and B and Pts. I and II and Sched. B on oil."],
      ["It ended. Under Reg. A oils burn.^", "Under Reg. A oils burn."],
      ["It ended. Under CAL. WATER CODE § 5 oils burn.^", "Under CAL. WATER CODE § 5 oils burn."],
      ["It ended. The U.S. Most Favored Lamp rule glows.^", "The U.S. Most Favored Lamp rule glows."],
      // Shapes found in full-length drafts, with everything in them invented.
      ["It ended. Lamp et al. (1901) and Oil (1902, p. 11; 1903, pp. 8–9) agree.^", "Lamp et al. (1901) and Oil (1902, p. 11; 1903, pp. 8–9) agree."],
      ["It ended. Pat Q. Lamp Jr.’s lamps (Permit No. Q/7) glow.^", "Pat Q. Lamp Jr.’s lamps (Permit No. Q/7) glow."],
      ["It ended. Glow Works, Inc. v. Oil and Wick Admin. was right (U.S. Lamp Office, 1904).^", "Glow Works, Inc. v. Oil and Wick Admin. was right (U.S. Lamp Office, 1904)."],
      ["It ended. It cites Lamp Co. In re Oil also applies.^", "It cites Lamp Co. In re Oil also applies."],
    ]);
  });

  test.describe("an abbreviation or a short word can also be the last word", () => {
    check([
      ["He moved to the U.S. The lamps glowed.^", "The lamps glowed."],
      ["He sued Lamp Co. In 1911 it closed.^", "In 1911 it closed."],
      ["He sued Lamp Co. It closed.^", "It closed."],
      ["He sold oil, wicks, etc. However, lamps glowed.^", "However, lamps glowed."],
      ["He sued Lamp Co. See Oil Act.^", "See Oil Act."],
      ["He saw Exhibit A. A lamp glowed.^", "A lamp glowed."],
      ["He lit it in Part I. Lamps glowed.^", "Lamps glowed."],
      ["He wrote to the FTC. Lamps glowed.^", "Lamps glowed."],
      ["He left at 5 p.m. She stayed.^", "She stayed."],
      ["The answer was no. Lamps glowed.^", "Lamps glowed."],
      ["It was a work of art. Lamps glowed.^", "Lamps glowed."],
      ["Oil sued me. Lamps glowed.^", "Lamps glowed."],
      ["He could not see. Lamps glowed.^", "Lamps glowed."],
      ["He lit it in Part IV. Lamps glowed.^", "Lamps glowed."],
      ["He joined the Lamp Corps. Dr. Oil left.^", "Dr. Oil left."],
      ["It glowed in Ohio. 42 U.S.C. § 5 bans that.^", "42 U.S.C. § 5 bans that."],
      ["Lamps cost much. § 5 covers them.^", "§ 5 covers them."],
      ["Lamps cost much. $5 million was spent.^", "$5 million was spent."],
      ["Lamps cost much. eBay sells them.^", "eBay sells them."],
      ["He wrote to the SEC. Lamps glowed.^", "Lamps glowed."],
      ["He made an app. Lamps glowed.^", "Lamps glowed."],
      ["It began in the 1990s. Lamps glowed.^", "Lamps glowed."],
      ["It began on May 5th. Lamps glowed.^", "Lamps glowed."],
      ["He cited Rule 10b. Lamps glowed.^", "Lamps glowed."],
      ["He wrote to the SEC. A lamp glowed.^", "A lamp glowed."],
      ["He wrote to the U.S. SEC. Lamps glowed.^", "Lamps glowed."],
      ["He wrote to the INS. Lamps glowed.^", "Lamps glowed."],
      ["He moved to LA. Lamps glowed.^", "Lamps glowed."],
      ["He left at 5 AM. Lamps glowed.^", "Lamps glowed."],
      ["He wrote to the FTC. 12 lamps glowed.^", "12 lamps glowed."],
      ["It began in the 1990s. 12 lamps glowed.^", "12 lamps glowed."],
      ["It began on May 5th. 42 U.S.C. § 5 bans that.^", "42 U.S.C. § 5 bans that."],
      ["He left Ohio. COVID-19 spread.^", "COVID-19 spread."],
      ["He left Ohio. $5 million was spent.^", "$5 million was spent."],
      ["The answer was no. I left.^", "I left."],
      ["He made an app. U.S. lamps glowed.^", "U.S. lamps glowed."],
      ["He used apps. A lamp glowed.^", "A lamp glowed."],
      ["He sued Lamp Co. Most lamps glowed.^", "Most lamps glowed."],
      ["He moved to the U.S. Now, lamps glow.^", "Now, lamps glow."],
      ["He moved to the U.S. Many, however, left.^", "Many, however, left."],
      ["He moved to the U.S. Some 50 lamps glow.^", "Some 50 lamps glow."],
      ["He moved to the U.S. Such “lamps” glow.^", "Such “lamps” glow."],
      ["It passed in 1911. Lamps glowed.^", "Lamps glowed."],
      ["He cited Lamp v. Oil, 12 F.3d 34 (1st Cir. 1999). Lamps glowed.^", "Lamps glowed."],
    ]);
  });

  test.describe("a quotation or a bracket is not cut in the middle", () => {
    check([
      ["It ended. The act says “Lamps glow. Oils burn.”^ Wicks last.", "The act says “Lamps glow. Oils burn.”"],
      ["It ended. The act says “Lamps glow.^ Oils burn.” Wicks last.", "The act says “Lamps glow. Oils burn.”"],
      ['It ended. The act says "Lamps glow. Oils burn."^ Wicks last.', 'The act says "Lamps glow. Oils burn."'],
      ["It ended. The act says ‘Lamps glow. Oil’s hot.’^ Wicks last.", "The act says ‘Lamps glow. Oil’s hot.’"],
      ["It ended. The act (passed in May. Repealed in June.) glows.^", "The act (passed in May. Repealed in June.) glows."],
      ["The act says “Lamps glow. Oils burn.” Wicks last.^", "Wicks last."],
      ["The act says “Lamps glow.” (Oils burn.) Wicks last.^", "Wicks last."],
      ["“Lamps glow. Oils burn. Wicks last.^", "Wicks last."],
      ["Lamps glow.” Oils burn. Wicks last.^", "Wicks last."],
      ["“Lamps glow. Oils burn. The act says “Wicks last.”^", "The act says “Wicks last.”"],
      ["It ended. “Why glow?” Justice Lamp asked.^", "“Why glow?” Justice Lamp asked."],
      ["He asked “why glow?” Justice Lamp left.^", "Justice Lamp left."],
      ["Lamps of the ‘90s were dim. Oil was cheap. The parents’ lamps glowed.^", "The parents’ lamps glowed."],
      ["Did he break the Clean Lamp Act? The Oil Court left it open.^", "The Oil Court left it open."],
      ["Think of the Clean Lamp Act! Congress acted.^", "Congress acted."],
      ["It ended. He sued Glow! Inc. and won.^", "He sued Glow! Inc. and won."],
    ]);
  });

  test.describe("words left out of a quotation", () => {
    check([
      ["It ended. Lamps . . . Oil . . . glow.^", "Lamps . . . Oil . . . glow."],
      ["It ended. Lamps ... Oil … Wicks glow.^", "Lamps ... Oil … Wicks glow."],
      ["Lamps glow. . . . Oils burn.^", "Oils burn."],
      ["He wrote “lamps glow . . .” Oils burned.^", "Oils burned."],
      ["He wrote “lamps glow . . . . ” Oils burned.^", "Oils burned."],
      ["Lamps glow.... Oils burn.^", "Oils burn."],
    ]);
  });

  test.describe("a mark can stand where the space should be", () => {
    check([
      ["Lamps glow.^Oils burn.", "Lamps glow."],
      ["Lamps glow.”^Oils burn.", "Lamps glow.”"],
      ["The U.S.^Lamp Act glows.", "The U.S.Lamp Act glows."],
      ["Lamps glow.^ [O]ils burn.", "Lamps glow."],
    ]);
  });
});
