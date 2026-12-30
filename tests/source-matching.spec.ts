import { expect, test } from "@playwright/test";
import { compare } from "../src/comparer";
import { readDraft } from "../src/draft-reader";
import { buildDraft, fn, p, t } from "./fixtures/draft";

/** A draft with one paragraph and footnote for each "sentence | BTL". */
const footnotes = (...all: string[]) => {
  const parts = all.map((one) => one.split(" | ") as [string, string]);
  return readDraft(buildDraft({ body: parts.map(([sentence], i) => p(t(sentence), fn(i + 1))).join(""), footnotes: Object.fromEntries(parts.map(([, btl], i) => [i + 1, btl])) })).footnotes;
};

const DOE = "Jane Doe, Lamps, 5 Inv. L. Rev. 4, 9 (1801)";
const SMITH = "Smith v. Jones, 12 F.3d 45, 47 (2d Cir. 1999)";
const ROE = "Ruth Roe, Glass and Oil 88 (1850)";
const MOSS = "Carl Moss, Wax 7 (1805)";
const CASE = "Smith v. Jones, 500 U.S. 1, 5 (1991)";
const BARGE = "Amber Barge v. Dock Fund, 500 U.S. 45, 47 (1991)";

/**
 * Each case: the BTL before and now, then each row of the new one as "old part > new part", and what became of the old parts without a
 * row. A "*" means that the citation changed. Footnotes before it can be given too.
 */
type Case = [name: string, before: string, now: string, expected: string[], others?: { before?: string[]; now?: string[] }];

const SAME: Case[] = [
  ["a page of an article", `See ${DOE}; ${SMITH}.`, `See ${DOE.replace("9 (", "12 (")}; ${SMITH}.`, ["1* > 1", "2 > 2"]],
  ["a page of a brief", "See Brief for Petitioner at 5, Smith v. Jones, 500 U.S. 1 (1991).", "See Brief for Petitioner at 9, Smith v. Jones, 500 U.S. 1 (1991).", ["1* > 1"]],
  ["a page after a page with a comma", "See Final Rule, 81 Lamp Reg. 12,345, 12,350 (Mar. 1, 2016).", "See Final Rule, 81 Lamp Reg. 12,345, 12,361 (Mar. 1, 2016).", ["1* > 1"]],
  ["a page of a short case", `See ${ROE}; Smith, 12 F.3d at 47.`, `See ${ROE}; Smith, 12 F.3d at 49.`, ["1 > 1", "2* > 2"], { before: [`${SMITH}.`], now: [`${SMITH}.`] }],
  ["a comparison with a short case", `See ${ROE}. Compare Smith, 12 F.3d at 47, with ${DOE}.`, `See ${ROE}. Compare Smith, 12 F.3d at 47, with ${DOE}.`.replace("See Ruth", "See also Ruth"), ["1* > 1", "2 > 2"], { before: [`${SMITH}.`], now: [`${SMITH}.`] }],
  ["one page of a comparison", `Compare ${SMITH}, with ${DOE}.`, `Compare ${SMITH.replace("47", "49")}, with ${DOE}.`, ["1* > 1"]],
  ["a signal", `See ${DOE}; ${SMITH}.`, `But see ${DOE}; ${SMITH}.`, ["1* > 1", "2 > 2"]],
  ["the order", `See ${DOE}; ${SMITH}; ${MOSS}.`, `See ${MOSS}; ${DOE}; ${SMITH}.`, ["3* > 1", "1* > 2", "2 > 3"]],
  ["a source added in front", `See ${DOE}; ${SMITH}.`, `See ${ROE}; ${DOE}; ${SMITH}.`, ["- > 1", "1* > 2", "2 > 3"]],
  ["a source added between two", `See ${DOE}; ${SMITH}.`, `See ${DOE}; ${ROE}; ${SMITH}.`, ["1 > 1", "- > 2", "2 > 3"]],
  ["a full citation to supra", `See ${DOE}; ${SMITH}.`, `See Doe, supra note 1, at 9; ${SMITH}.`, ["1* > 1", "2 > 2"], { now: [`${DOE}.`] }],
  ["supra to a full citation", `See Doe, supra note 1, at 9; ${SMITH}.`, `See ${DOE}; ${SMITH}.`, ["1* > 1", "2 > 2"], { before: [`${DOE}.`] }],
  ["a full citation to Id.", `See ${DOE}; ${SMITH}.`, `See id. at 9; ${SMITH}.`, ["1* > 1", "2 > 2"], { now: [`${DOE}.`] }],
  ["a full case to a short one", `See ${SMITH}; ${ROE}.`, `See Smith, 12 F.3d at 47; ${ROE}.`, ["1* > 1", "2 > 2"], { now: [`${SMITH}.`] }],
  ["an author's full name and another page", `${DOE}.`, `J. Doe, Lamps, 5 Inv. L. Rev. 4, 11 (1801).`, ["1* > 1"]],
  ["an explanation", `See ${DOE}; ${SMITH}.`, `See ${DOE}; ${SMITH} (holding that lamps are goods; citing nothing).`, ["1 > 1", "2* > 2"]],
  ["another explanation", `See ${DOE} (on file); ${SMITH}.`, `See ${DOE} (arguing that oil burns); ${SMITH}.`, ["1* > 1", "2 > 2"]],
  ["only the number of the note", `See ${SMITH}; Doe, supra note 1, at 9.`, `See ${SMITH}; Doe, supra note 2, at 9.`, ["1 > 1", "2 > 2"], { before: [`${DOE}.`], now: [`${MOSS}.`, `${DOE}.`] }],
  ["two different pages of one book, cited in the other order", `See ${ROE}; ${ROE.replace("88", "91")}.`, `See ${ROE.replace("88", "91")}; ${ROE}.`, ["2* > 1", "1* > 2"]],
];

/** These have a number where only a page can be. */
const PAGES = [
  ["Smith v. Jones, 5 F. Supp. 2d 12, 14 (D.N.J. 1975)", "14 (", "15 ("],
  ["Smith v. Jones, 141 S. Ct. 45, 47 (1999)", "47 (", "49 ("],
  ["Smith v. Jones, 5 Cal. 4th 45, 47 (1999)", "47 (", "49 ("],
  ["Smith v. Jones, 2013 WL 111, at *3 (S.D.N.Y. 2013)", "*3", "*7"],
  ["Jane Doe, Lamps, 12 Yale J.L. & Tech. 45, 47 (2010)", "47 (", "49 ("],
  ["Ruth Roe, Glass and Oil, at 88 (1850)", "88", "91"],
  ["Ruth Roe, Glass and Oil, p. 88 (1850)", "88", "91"],
  ["Ruth Roe, Glass and Oil (Lamp Press 1850) 88", "88", "91"],
  ["Smith v. Jones, 500 B.R. 45, 47 (1999)", "47 (", "49 ("],
  ["Smith v. Jones, 5 F. App'x 45, 47 (2d Cir. 1999)", "47 (", "49 ("],
  ["Smith v. Jones, 5 Fed. Cl. 45, 47 (1999)", "47 (", "49 ("],
  ["Smith v. Jones, 5 Mass. 45, 47 (1999)", "47 (", "49 ("],
  ["In re Lanterns, 5 I. & N. Dec. 45, 47 (1999)", "47 (", "49 ("],
  ["Jane Doe, The Lamp Code, 5 Inv. L. Rev. 4, 9 (1801)", "9 (", "12 ("],
  ["Jane Doe, The Lamp Code and Its Critics, 5 Inv. L. Rev. 4, 9 (1801)", "9 (", "12 ("],
  ["Jane Doe, The Lamp Code’s Safe Harbor, 5 Inv. L. Rev. 4, 9 (1801)", "9 (", "12 ("],
  ["Jane Doe, The Code of Lamps, 5 Inv. L. Rev. 4, 9 (1801)", "9 (", "12 ("],
  ["Jane Doe, The Lamp Code: A History, 5 Inv. L. Rev. 4, 9 (1801)", "9 (", "12 ("],
  ["Jane Doe, Cracking the Code?, 5 Inv. L. Rev. 4, 9 (1801)", "9 (", "12 ("],
  ["Smith v. Code Lamps, 12 F.3d 45, 47 (2d Cir. 1999)", "47 (", "49 ("],
  ["Jane Doe, Lamps, N.Y. Times, May 2, 1999, at A1", "A1", "A7"],
  ["Jane Doe, Lamps, in Oils 40, 47 (Ruth Roe ed., 1999)", "47 (", "49 ("],
  ["Jane Doe, Lamps, in Oils and Wicks 40, 47–48 (Ruth Roe & Carl Moss eds., 2d ed. 1999)", "47–48", "49"],
  ["Jane Doe, Lamps, 5 Inv. L. Rev. 40, 47 & n.3 (1999)", "47 &", "49 &"],
  ["Smith v. Jones, 500 U.S. 1, 5–6 & n.3 (1991)", "5–6 &", "9 &"],
  ["Jane Doe, Lamps, 5 Inv. L. Rev. 40, 47–49 (1999)", "47–49", "47–51"],
  ...["Foreign Aff.", "Bus. Law.", "Const. Comment.", "Judicature", "Lab. Law.", "Antitrust Bull.", "Cong. Rec."].map((journal) => [`Jane Doe, Lamps, 5 ${journal} 40, 47 (1999)`, "47 (", "49 ("] as const),
  ["Jane Doe, Lamps, 12 Law & Contemp. Probs. 45, 47 (2010)", "47 (", "49 ("],
] as const;
SAME.push(
  ...PAGES.map(([citation, page, another]): Case => [`the page in ${citation}`, `${citation}.`, `${citation.replace(page, another)}.`, ["1* > 1"]]),
  ["an Id. behind the source whose page changed", `See ${DOE}; id. at 12.`, `See ${DOE.replace("9 (", "11 (")}; id. at 12.`, ["1* > 1", "2 > 2"]],
  ["an Id. without a page behind the source whose page changed", `See ${DOE}; accord id.`, `See ${DOE.replace("9 (", "11 (")}; accord id.`, ["1* > 1", "2* > 2"]],
  // The next "id." still means the same source.
  ...["§ 6", "¶ 6", "at 8, 9", "at 8 n.3", "art. 6"].map((place): Case => [`another source, after two times Id.: ${place}`, `See Lamp Act § 5; id. ${place}; id. § 7; ${SMITH}.`, `See Lamp Act § 5; id. ${place}; id. § 7; ${SMITH.replace("47", "49")}.`, ["1 > 1", "2 > 2", "3 > 3", "4* > 4"]]),
  ["another source, after an Id. in the footnote before", `See id. § 7; ${SMITH}.`, `See id. § 7; ${SMITH.replace("47", "49")}.`, ["1 > 1", "2* > 2"], { before: ["42 U.S.C. § 5.", "Id. § 6."], now: ["42 U.S.C. § 5.", "Id. § 6."] }],
);

const LISTS: Case[] = [
  // The tool keeps "A; B" without a signal in one row.
  ["a list in another order", `${ROE}; ${MOSS}.`, `${MOSS}; ${ROE}.`, ["1 > 1"]],
  ["a source added after a list", `${ROE}; ${MOSS}.`, `${ROE}; ${MOSS}; Nina Hale, Ice 9 (1807).`, ["1 > 1", "- > 2"]],
  ["a source added in a list", `${ROE}; ${MOSS}.`, `${ROE}; Nina Hale, Ice 9 (1807); ${MOSS}.`, ["1* > 1"]],
  ["a source added in a list that can't be divided", "Ship Lamp Act § 1 (1820); Harbor Rules 8 (1821).", "Ship Lamp Act § 1 (1820); Lamp Book 44 (1820); Harbor Rules 8 (1821).", ["1* > 1"]],
  ["two sources that would be one row now", `See ${ROE}; ${MOSS}.`, `${ROE}; ${MOSS}.`, ["1* > 1", "2 > 2"]],
  ["a list that is two rows now", `${ROE}; ${MOSS}.`, `See ${ROE}; ${MOSS}.`, ["- > 1", "- > 2", "1 to place"]],
  ["a source gone from a list", `${ROE}; ${MOSS}; Nina Hale, Ice 9 (1807).`, `${ROE}; Nina Hale, Ice 9 (1807).`, ["- > 1", "1 to place"]],
  ["a list that starts like a title", "Lamp Order No. 5.", "Lamp Order No. 5; Oil Order No. 6; Final Rule, 34 Lamp Reg. 5.", ["- > 1", "1 to place"]],
];

const NOT_SAME: Case[] = [
  ["another work by the same author", `See ${DOE}; ${SMITH}.`, `See Jane Doe, Oils, 8 Inv. L. Rev. 70 (1809); ${SMITH}.`, ["- > 1", "2 > 2", "1 to place"]],
  // Nothing shows that the number after a title is a page.
  ["the number after a title", `See ${ROE}; ${SMITH}.`, `See ${ROE.replace("88", "91")}; ${SMITH}.`, ["- > 1", "2 > 2", "1 to place"]],
  ["the number after a title, and an Id. behind it", `See ${ROE}; id. at 90.`, `See ${ROE.replace("88", "89")}; id. at 90.`, ["- > 1", "- > 2", "1 to place", "2 to place"]],
  ["the number after a title in a list", `${ROE}; ${MOSS}.`, `${ROE}; ${MOSS.replace("7", "8")}.`, ["- > 1", "1 to place"]],
  ["a similar title", `See Doe, Lamps 5 (1801); ${SMITH}.`, `See Doe, Lamps and Oils 5 (1801); ${SMITH}.`, ["- > 1", "2 > 2", "1 to place"]],
  ["another year", `See Doe, Lamps 5 (1801); ${SMITH}.`, `See Doe, Lamps 5 (1802); ${SMITH}.`, ["- > 1", "2 > 2", "1 to place"]],
  ["another case in the same reporter volume", `See ${DOE}; Smith v. Jones, 12 F.3d 45 (2d Cir. 1999).`, `See ${DOE}; Smith v. Brown, 12 F.3d 99 (2d Cir. 1999).`, ["1 > 1", "- > 2", "2 to place"]],
  ["another short case on the same page", `See ${DOE}; Smith v. Jones, 12 U.S. 45 (1804).`, `See ${DOE}; Smith v. Brown, 12 U.S. 45 (1804).`, ["1 > 1", "- > 2", "2 to place"]],
  ["another section", "See Lamp Act § 5; Oil Act § 6.", "See Lamp Act § 7; Oil Act § 6.", ["- > 1", "2 > 2", "1 to place"]],
  ["a rule with the same numbers", "See Fed. R. Evid. 401; Fed. R. Evid. 402.", "See Fed. R. Evid. 402; Fed. R. Evid. 403.", ["2* > 1", "- > 2", "1 to place"]],
  ["another report in a series", `See Oil Commission, Lamp Report 5 (1801); ${SMITH}.`, `See Oil Commission, Lamp Report 6 (1801); ${SMITH}.`, ["- > 1", "2 > 2", "1 to place"]],
  ["one of two pages of a book gone, and another added", `See ${ROE}; ${ROE.replace("88", "91")}.`, `See ${ROE.replace("88", "91")}; ${ROE.replace("88", "95")}.`, ["2* > 1", "- > 2", "1 to place"]],
  ["the same words in other places, so that Id. means another source", `See ${DOE}; id. at 5; ${SMITH}; id. at 5.`, `See ${SMITH}; id. at 5; ${DOE}; id. at 5.`, ["3* > 1", "4 > 2", "1* > 3", "2 > 4"]],
  ["an Id. behind another source", `See ${DOE}; id. at 5.`, `See ${SMITH}; id. at 5.`, ["- > 1", "- > 2", "1 to place", "2 to place"]],
  ["an Id. whose source moved away", `See ${DOE}; id. at 5; ${SMITH}.`, `See ${SMITH}; id. at 5; ${DOE}.`, ["3* > 1", "- > 2", "1* > 3", "2 to place"]],
  ["a supra that nobody updated", `See ${SMITH}; Doe, supra note 1, at 9.`, `But see ${SMITH}; Doe, supra note 1, at 9.`, ["1* > 1", "- > 2", "2 to place"], { before: [`${DOE}.`], now: [`${MOSS}.`, `${DOE}.`] }],
  ["a supra to a note with two sources by that name", `See ${DOE}; ${SMITH}.`, `See Doe, supra note 1, at 9; ${SMITH}.`, ["- > 1", "2 > 2", "1 to place"], { now: [`See ${DOE}; Carl Doe, Oils, 6 Inv. L. Rev. 8 (1802).`] }],
  ["a supra with another name to a note with only that source", `See ${DOE}; ${SMITH}.`, `See Roe, supra note 1, at 9; ${SMITH}.`, ["- > 1", "2 > 2", "1 to place"], { now: [`${DOE}.`] }],
  ["a short case that two cases fit", `See ${SMITH}; ${ROE}.`, `See Smith, 12 F.3d at 47; ${ROE}.`, ["- > 1", "2 > 2", "1 to place"], { now: [`${SMITH}.`, "Smith v. Brown, 12 F.3d 99 (2d Cir. 1999)."] }],
  ["words that refer to a source without a way to follow them", `See ${SMITH}; Doe, op. cit., at 5.`, `But see ${SMITH}; Doe, op. cit., at 5.`, ["- > 1", "1 to place"]],
  ["another page of a register with commas in its numbers", "See Lamp Order No. 2,345, 18 Lamp Reg. 21,735 (May 3, 1903).", "See Lamp Order No. 2,346, 18 Lamp Reg. 21,925 (June 4, 1903).", ["- > 1", "1 to place"]],
  ["another rule in the same volume of a register", `See Final Rule, 81 Lamp Reg. 12,345 (Mar. 1, 2016); ${ROE}.`, `See Final Rule, 81 Lamp Reg. 12,999 (Mar. 8, 2016); ${ROE}.`, ["- > 1", "2 > 2", "1 to place"]],
  ["another order in the same case", "See Smith v. Jones, No. 12 Civ. 345, 2013 WL 111, at *3 (S.D.N.Y. Jan. 5, 2013).", "See Smith v. Jones, No. 12 Civ. 345, 2014 WL 999, at *7 (S.D.N.Y. Mar. 9, 2014).", ["- > 1", "1 to place"]],
  ["another order with only the number of the court's file", "See Smith v. Jones, 12 Civ. 345 (S.D.N.Y. Jan. 5, 2013).", "See Smith v. Jones, 12 Civ. 345 (S.D.N.Y. Mar. 9, 2014).", ["- > 1", "1 to place"]],
  ["another paper in the same case", "See Brief for Petitioner at 5, Smith v. Jones, 500 U.S. 1 (1991).", "See Reply Brief for Petitioner at 9, Smith v. Jones, 500 U.S. 1 (1991).", ["- > 1", "1 to place"]],
  ["a paper in a case, and the case", "See Smith v. Jones, 500 U.S. 1 (1991).", "See Transcript of Oral Argument at 9, Smith v. Jones, 500 U.S. 1 (1991).", ["- > 1", "1 to place"]],
  ...["Cal. Proposition", "Lamp Accord, Annex", "Lamp Charter, Amendment", "Lamp Code, Schedule"].map((what): Case => [`another number of ${what}`, `See ${what} 8 (2008).`, `See ${what} 9 (2008).`, ["- > 1", "1 to place"]]),
  ...(
    [
      // Two works that only one mark could tell apart.
      [`Compare ${SMITH}, with ${MOSS}.`, `Compare ${SMITH}, with Nina Hale, Ice 9 (1807).`],
      [`See ${SMITH}, and ${MOSS}.`, `See ${SMITH}.`],
      [`${SMITH}. ${MOSS}.`, `${SMITH}. ${ROE}.`],
      // Another section of one law.
      ["Clean Lamp Act, Pub. L. No. 94-5, § 3, 90 Stat. 45, 46 (1976).", "Clean Lamp Act, Pub. L. No. 94-5, § 7, 90 Stat. 45, 48 (1976)."],
      ...["15 U.S.C.", "15 U.S.C.A.", "Lamp Act, 15 U.S.C.A.", "50 U.S.C. App.", "12 C.F.R. App.", "12 Lamp Code App.", "12 Lamp Code Ann."].map((code) => [`${code} 78, 79 (1976).`, `${code} 78, 91 (1976).`]),
      ...["Lamp Code,", "Lamp Code Ann.", "Lamp Code App.", "735 ILCS", "5 V.I. Code Ann.", "15 USCA", "15 U.S.C.S.", "Lamp Act, 12 Lamp Code Ann. tit."].map((code) => [`${code} 78, 79 (1976).`, `${code} 78, 91 (1976).`]),
      ...["10 V.S.A.", "22 M.R.S.A.", "5 N.J.S.A.", "17 A.R.S.", "35 P.S.", "2 O.C.G.A.", "40 R.I. Gen. L.", "2 Fed. R. Civ. P.", "Fed. R. Crim. P.", "26 Treas. Reg."].map((code) => [`${code} 78, 79 (1976).`, `${code} 78, 91 (1976).`]),
      // These look like the pages that the tool knows, but can be numbers of something else.
      ["Lamp Office, Primers 12–13 (1975).", "Lamp Office, Primers 12–14 (1975)."],
      ["U.N. Doc. at A1 (1999).", "U.N. Doc. at A7 (1999)."],
      ["Lamp Office Memorandum, May 2, 1999, at A1.", "Lamp Office Memorandum, May 2, 1999, at A7."],
      ["N.Y. Times, May 2, 1999, at A1.", "N.Y. Times, May 2, 1999, at A7."],
      ["Jane Doe, Lamps, in Lamp Rules 12, 14 (Ruth Roe ed., 1999).", "Jane Doe, Lamps, in Lamp Rules 12, 15 (Ruth Roe ed., 1999)."],
      ["Jane Doe, Lamps, in Oils 40, 47 (Ruth Roe ed., 1999).", "Jane Doe, Lamps, in Oils 60, 67 (Ruth Roe ed., 1999)."],
      ["Lamp Rules 12 & n.3 (1999).", "Lamp Rules 14 & n.3 (1999)."],
      ["5 Lamp Rules 12, 14 & n.3 (1999).", "5 Lamp Rules 12, 15 & n.3 (1999)."],
      ["5 Tax Notes 40 (1999).", "5 Tax Notes 49 (1999)."],
      ["Smith v. Jones, 12 Civ. 345, 346 (1999).", "Smith v. Jones, 12 Civ. 345, 399 (1999)."],
      // A number that can be one of a series.
      ...["Interview with Participant", "General Comment", "Policy Brief", "Lamp Office, Primer", "Oil Bank, Lamp Outlook", "Statement", "Ruling", "Harbor Fire", "Unlit, Lamps", "Cato Lamp Inst., Policy Analysis", "Lamp Comm'n, Primer", "Lamp Dep’t, Primer", "Solar Watch, Primer", "Jane Doe, Notebook", "Glow & Sachs, Lamp Outlook"].map((what) => [`${what} 12 (1975).`, `${what} 13 (1975).`]),
      ["Lamps at 50 (2014).", "Lamps at 60 (2014)."],
      ["Lamp Office, Glow Norm 9001 (5th ed. 2015).", "Lamp Office, Glow Norm 9002 (5th ed. 2015)."],
      ["Lamp Rules (Oil Board 1975) 12.", "Lamp Rules (Oil Board 1975) 13."],
      ["Jane Doe, Lamps at 50, Lamp Post (2014).", "Jane Doe, Lamps at 60, Lamp Post (2014)."],
      ["42 Inv. Cons. Stat. 5521, 5524 (1976).", "42 Inv. Cons. Stat. 5521, 5530 (1976)."],
      ["5 Lamp Rules 12, 14 (1975).", "5 Lamp Rules 12, 15 (1975)."],
      ["Harbor Order, 5 Lamp Regs. 12, 14 (1975).", "Harbor Order, 5 Lamp Regs. 12, 15 (1975)."],
      [`Compare ${SMITH}, with 5 Lamp Rules 12, 14 (1975).`, `Compare ${SMITH}, with 5 Lamp Rules 12, 15 (1975).`],
      ["LCT, 32 I.L.M. 41 (1931).", "Coastal Lamp Concord, 32 I.L.M. 605 (1931)."],
      // Several cases can start on one page.
      ["Smith v. Reed, 500 U.S. 901 (1991).", "Smith, 500 U.S. 901 (1991)."],
      ["Smith v. United States, 500 U.S. 901 (1991).", "Smith v. Jones, 500 U.S. 901 (1991)."],
      ["State v. Hill, 500 P.2d 100 (1972).", "Hill v. Baker, 500 P.2d 100 (1972)."],
      ["Smith, 12 F.3d at 47.", "Smith, 12 F.3d at 101."],
      // Words in brackets that aren't an explanation.
      ["Minutes 5 (1801) (meeting of Mar. 1).", "Minutes 5 (1801) (meeting of June 9)."],
      ["Lamp Hearing (1801) (morning session).", "Lamp Hearing (1801) (evening session)."],
      ["Minutes 5 (ruling of Mar. 1, 2016).", "Minutes 5 (ruling of June 9, 2016)."],
      ["Lamp Hearing 5 (1801) (questioning by Judge Hill).", "Lamp Hearing 5 (1801) (questioning by Judge Reed)."],
      ["Smith v. Jones, No. 12 Civ. 345 (S.D.N.Y. 2013) (denying stay).", "Smith v. Jones, No. 12 Civ. 345 (S.D.N.Y. 2013) (granting stay)."],
      ["Letter from Doe to Roe (1801) (discussing lamps).", "Letter from Doe to Roe (1801) (discussing oil)."],
      // One case in two reporters, by its initials or an abbreviation.
      ["ABC v. DEF, 593 U.S. 67 (2021).", "Amber Barge v. Dock Fund, 141 S. Ct. 1341 (2021)."],
      ["Nat'l Lamp Bd. v. Gen. Oil, 465 U.S. 822 (1984).", "National Lamp Board v. General Oil, 104 S. Ct. 1505 (1984)."],
      ["Harbor Pact, Annex 5 (1997).", "Coastal Lamp Concord, Schedule 5 (1998)."],
      // A treaty can be cited by its short name, or in another series.
      ["LTC, 41 L.N.T.S. 27 (1931).", "Agreement on Lamp Trade, 7 I.L.M. 52 (1931)."],
    ] as [string, string][]
  ).map(([before, now]): Case => [`${before} > ${now}`, before, now, ["- > 1", "1 to place"]]),
  ["a short case whose full citation is another one now", `See ${ROE}; Smith, 12 F.3d at 47.`, `But see ${ROE}; Smith, 12 F.3d at 47.`, ["1* > 1", "- > 2", "2 to place"], { before: ["Smith v. Jones, 12 F.3d 45 (2d Cir. 1999)."], now: ["Smith v. Brown, 12 F.3d 99 (2d Cir. 1999)."] }],
  ["a comparison that is now only its first case", `Compare Smith, 12 F.3d at 47, with ${MOSS}.`, "See Smith, 12 F.3d at 47.", ["- > 1", "1 to place"], { before: [`${SMITH}.`], now: [`${SMITH}.`] }],
  ["a short case that is only cited in the brackets of another one", `See ${ROE}; ${BARGE}.`, `See ${ROE}; Smith, 12 F.3d at 47.`, ["1 > 1", "- > 2", "2 to place"], { now: [`${BARGE} (citing ${SMITH}).`] }],
  ["an Id. that leads to a comparison of two sources", `See ${ROE}; ${DOE}.`, `See ${ROE}; id. at 9.`, ["1 > 1", "- > 2", "2 to place"], { now: [`Compare ${MOSS}, with ${DOE}.`] }],
  ["a supra that leads to a comparison of two works by that name", `See ${DOE}; ${ROE}.`, `See Doe, supra note 1, at 9; ${ROE}.`, ["- > 1", "2 > 2", "1 to place"], { now: [`Compare ${DOE}, with Jane Doe, Oils 6 (1802).`] }],
  ["a name and a page whose full citation is another one now", `See ${ROE}; Smith at 47.`, `But see ${ROE}; Smith at 47.`, ["- > 1", "1 to place"], { before: [`${SMITH}.`], now: ["Smith v. Brown, 14 F.3d 99 (2d Cir. 2001)."] }],
  ["a case that is quoted by its initials now", `See ${DOE}; Amber Barge v. Dock Fund, 141 S. Ct. 1341 (2021).`, `See ${DOE} (quoting ABC v. DEF, 593 U.S. 67 (2021)).`, ["1* > 1", "2 to place"]],
  ["one source written as two", `${ROE}, and ${MOSS}.`, `See ${ROE}; ${MOSS}.`, ["- > 1", "- > 2", "1 to place"]],
  ["two sources written as one", `See ${SMITH}; ${MOSS}.`, `${SMITH}, and ${MOSS}.`, ["- > 1", "1 to place", "2 to place"]],
];

const REMOVED: Case[] = [
  ["the last one", `See ${DOE}; ${SMITH}.`, `See ${DOE}.`, ["1 > 1", "2 removed"]],
  ["the first one", `See ${DOE}; ${SMITH}.`, `See ${SMITH}.`, ["2* > 1", "1 removed"]],
  ["the middle one", `See ${DOE}; ${SMITH}; ${MOSS}.`, `See ${DOE}; ${MOSS}.`, ["1 > 1", "3 > 2", "2 removed"]],
  ["one while a different one was added", `See ${DOE}; ${SMITH}.`, `See ${DOE}; ${MOSS}.`, ["1 > 1", "- > 2", "2 removed"]],
  // It is still cited in the brackets of another source.
  ...[
    `See Doe v. Roe, 520 U.S. 99, 101 (1997) (quoting ${BARGE}); ${DOE}.`,
    `See Doe v. Roe, 520 U.S. 99, 101 (1997) (quoting Amber Barge, 500 U.S. at 47); ${DOE}.`,
    `See Doe v. Roe, 520 U.S. 99, 101 (1997) (quoting ABC v. DEF, 111 S. Ct. 5, 7 (1991)); ${DOE}.`,
    `See Doe v. Roe, 520 U.S. 99, 101 (1997) (Reed, J., dissenting) (citing Hill v. Vale, 510 U.S. 5 (1994) (quoting ABC, 500 U.S. at 47)); ${DOE}.`,
    `See Doe v. Roe, 520 U.S. 99, 101 (1997), overruling ${BARGE}; ${DOE}.`,
    `See ${DOE} (quoting ${BARGE}).`,
  ].map((now): Case => [`one that is quoted now: ${now}`, `See ${BARGE}; ${DOE}.`, now, now.includes("overruling") ? ["- > 1", "1 to place", "2 to place"] : now.startsWith("See Doe v") ? ["- > 1", "2 > 2", "1 to place"] : ["2* > 1", "1 to place"]]),
  ["the only one, quoted by another one now", `See ${BARGE}.`, `See Doe v. Roe, 520 U.S. 99, 101 (1997) (quoting ${BARGE}).`, ["- > 1", "1 to place"]],
  ["one that a short case quotes now", `See ${BARGE}; ${DOE}.`, `See Doe, 520 U.S. at 101 (quoting ${BARGE}); ${DOE}.`, ["- > 1", "2 > 2", "1 to place"], { before: ["Doe v. Roe, 520 U.S. 99 (1997)."], now: ["Doe v. Roe, 520 U.S. 99 (1997)."] }],
  ["one that the source beside it always quoted", `See ${BARGE}; Doe v. Roe, 520 U.S. 99, 101 (1997) (quoting ${BARGE}).`, `See Doe v. Roe, 520 U.S. 99, 101 (1997) (quoting ${BARGE}).`, ["2* > 1", "1 to place"]],
  ["one that a short case beside it can mean", `See ${BARGE}; ${DOE}; Barge, 500 U.S. at 50.`, `See ${DOE}; Barge, 500 U.S. at 50.`, ["2* > 1", "3 > 2", "1 to place"], { before: ["Barge v. Hill, 500 U.S. 90 (1991)."], now: ["Barge v. Hill, 500 U.S. 90 (1991); Amber Barge v. Dock Fund, 500 U.S. 45 (1991)."] }],
  ["one that an Id. beside it quotes", `See ${BARGE}; ${DOE}; id. at 12 (quoting Barge, 500 U.S. at 47).`, `See ${DOE}; id. at 12 (quoting Barge, 500 U.S. at 47).`, ["2* > 1", "3 > 2", "1 to place"]],
  // The same case is still cited, without the other opinion or its history.
  ...["dissenting", "concurring"].flatMap((how): Case[] => {
    const other = `Smith v. Jones, 500 U.S. 1, 9 (1991) (Roe, J., ${how})`;
    return [
      [`a ${how} opinion in a case that is still cited`, `See ${CASE}; ${other}; ${DOE}.`, `See ${CASE}; ${DOE}.`, ["1 > 1", "3 > 2", "2 to place"]],
      [`a case whose ${how} opinion is still cited`, `See ${CASE}; ${DOE}; ${other}.`, `See ${DOE}; ${other}.`, ["2* > 1", "3 > 2", "1 to place"]],
      [`a ${how} opinion in a short case that is still cited`, `See Doe v. Roe, 520 U.S. 99, 101 (1997); Smith, 500 U.S. at 5; Smith, 500 U.S. at 9 (Roe, J., ${how}).`, "See Doe v. Roe, 520 U.S. 99, 101 (1997); Smith, 500 U.S. at 5.", ["1 > 1", "2 > 2", "3 to place"], { before: [`${CASE}.`], now: [`${CASE}.`] }],
    ];
  }),
  ["a case with its history, which is still cited without it", `See ${CASE}; ${CASE}, aff'g 12 F.3d 5 (2d Cir. 1989); ${DOE}.`, `See ${CASE}; ${DOE}.`, ["1 > 1", "3 > 2", "2 to place"]],
  ["one that an Id. beside it still means", `See ${CASE}; ${DOE}; id. at 12.`, `See ${CASE}; id. at 7.`, ["1 > 1", "- > 2", "2 to place", "3 to place"]],
  // A law, a rule or a name in the brackets of a source that stays.
  ...(
    [
      ["42 U.S.C. § 1983", `${CASE} (applying 42 U.S.C. § 1983)`],
      ["42 U.S.C. § 1983 (2012)", `${DOE} (discussing 42 U.S.C. § 1983)`],
      ["42 U.S.C. § 1983 (2012)", `${CASE} (applying § 1983)`],
      ["40 C.F.R. § 60.5 (2012)", `${CASE} (upholding 40 C.F.R. § 60.5)`],
      ["42 U.S.C. § 1983 (2012)", `${CASE} (construing the Civil Rights Act)`],
      ["Fed. R. Civ. P. 12", `${CASE} (applying Rule 12)`],
      ["Nat'l Lamp Bd. v. Gen. Oil, 465 U.S. 822 (1984)", `${DOE} (criticizing NLB)`],
      ["Nat'l Lamp Bd. v. Gen. Oil, 465 U.S. 822 (1984)", `${DOE} (criticizing N.L.B.)`],
      ["NLB v. DEF, 465 U.S. 822 (1984)", `${DOE} (criticizing the National Lamp Board)`],
      ["Carl Moss, Wax 7 (1805)", `${DOE} (criticizing Moss)`],
      ["Li v. Wu, 465 U.S. 822 (1984)", `${DOE} (criticizing Li)`],
    ] as [string, string][]
  ).flatMap(([one, other]): Case[] => [
    // The tool keeps a law and an article behind it in one row.
    [`${one}, first, beside: ${other}`, `See ${one}; ${other}.`, `See ${other}.`, one.includes("U.S.C.") && other.startsWith("Jane") ? ["- > 1", "1 to place"] : ["2* > 1", "1 to place"]],
    [`${one}, last, beside: ${other}`, `See ${other}; ${one}.`, `See ${other}.`, ["1 > 1", "2 to place"]],
  ]),
  ["a law that is named in the history of a case now", `See ${DOE}; 42 U.S.C. § 1988 (2012).`, `See ${DOE}; Doe v. Roe, 520 U.S. 99, 101 (1997), superseded by statute, 42 U.S.C. § 1988.`, ["- > 1", "1 to place", "2 to place"]],
  ["a law beside a case that shares nothing with it", `See 42 U.S.C. § 1983; ${CASE}.`, `See ${CASE}.`, ["2* > 1", "1 removed"]],
  ["one that another one names in full", "See Nat'l Lamp Bd. v. Gen. Oil, 465 U.S. 822 (1984); Jane Doe, Wax, 5 Inv. L. Rev. 4 (1801) (criticizing the National Board).", "See Jane Doe, Wax, 5 Inv. L. Rev. 4 (1801) (criticizing the National Board).", ["2* > 1", "1 to place"]],
  ["one while a source that quotes something else stays", `See ${BARGE}; ${DOE} (quoting Hill v. Vale, 510 U.S. 5, 6 (1994)); Nina Hale, Ice, 8 Inv. L. Rev. 70 (1809) (arguing that Congress erred).`, `See ${DOE} (quoting Hill v. Vale, 510 U.S. 5, 6 (1994)); Nina Hale, Ice, 8 Inv. L. Rev. 70 (1809) (arguing that Congress erred).`, ["2* > 1", "3 > 2", "1 removed"]],
  ["one while a case in the same reporter that quotes another was added", `See ${BARGE}; ${DOE}.`, `See Doe v. Roe, 520 U.S. 99, 101 (1997) (quoting Hill v. Vale, 510 U.S. 5, 6 (1994)); ${DOE}.`, ["- > 1", "2 > 2", "1 removed"]],
  ["a book while another one was added", `See ${DOE}; ${MOSS}.`, `See ${DOE}; Nina Hale, Ice 9 (1807).`, ["1 > 1", "- > 2", "2 to place"]],
  ["one while a similar one was added", `See ${DOE}; ${SMITH}.`, `See ${DOE}; Smith v. Brown, 14 F.3d 9 (2d Cir. 2001).`, ["1 > 1", "- > 2", "2 to place"]],
  ["a law while another source was added, which could be another way to cite it", "See 42 U.S.C. § 1983; Oil Act § 6.", "See Civil Rights Act of 1871 § 1; Oil Act § 6.", ["- > 1", "2 > 2", "1 to place"]],
  ["one of two pages of a book, which is still cited", `See ${ROE}; ${ROE.replace("88", "91")}.`, `See ${ROE}.`, ["1 > 1", "2 to place"]],
  ["an Id. for a source that is still cited", `See ${ROE}; id. at 90.`, `See ${ROE}.`, ["1 > 1", "2 to place"]],
  ["an Id. for a source that is gone too", `See ${DOE}; ${ROE}; id. at 90.`, `See ${DOE}.`, ["1 > 1", "2 removed", "3 removed"]],
];

/** What became of the sources of the last footnote. */
function seen([, before, now, , others = {}]: Case): string[] {
  const draft = (btls: string[] = [], btl: string) => footnotes(...btls.map((one, i) => `Oils burn in ${["shops", "mills", "barns"][i]}. | ${one}`), `Lamps glow in every town. | ${btl}`);
  const [old, current] = [draft(others.before, before), draft(others.now, now)];
  const { previous, sources: found } = compare(old, current, 1).footnotes.at(-1)!;
  expect(previous).toBe(old.length - 1);
  const { sources, removed } = found!;
  expect(sources.map(({ text }) => text).join("")).toBe(current.at(-1)!.btl);
  const rows = sources.map((one, i) => `${one.previous === undefined ? "-" : `${one.previous + 1}${one.isEdited ? "*" : ""}`} > ${i + 1}`);
  const kept = sources.map((one) => one.previous);
  return [...rows, ...old.at(-1)!.sources.flatMap((_, i) => (kept.includes(i) ? [] : [`${i + 1} ${removed.has(i) ? "removed" : "to place"}`]))];
}

for (const [title, cases] of Object.entries({ "a source is the same when this changed": SAME, "several sources in one row": LISTS, "nothing is certain about": NOT_SAME, "a source that was removed": REMOVED })) {
  test.describe(title, () => {
    for (const one of cases) test(one[0], () => expect(seen(one)).toEqual(one[3]));
  });
}
