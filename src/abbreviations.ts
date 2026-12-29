const setOf = (words: string) => new Set(words.split(/\s+/));

/** Something always follows these, so the period never ends a sentence. */
const NEVER_LAST = setOf(
  "v vs cf Cf e.g E.g i.e I.e Mr Mrs Ms Dr Prof Profs Messrs Hon Sen Sens Gov Capt Lt Sgt Col Maj Cmdr Supt Amb St rel nom",
);

/** These are abbreviations in front of a number or letter, as in "No. 5" or "art. IV". Several are also ordinary words. */
const REFERENCE = setOf(
  "no nos art arts sec secs ch chs cl cls pt pts para paras fig figs vol vols app ex exs tit bk amend amends " +
    "pp n nn illus col cols subd subds reg regs sched scheds div subch subpt subsec",
);

/** These can be the last word of a sentence too. Mostly from legal citations: courts, places, journals, companies. */
const SOMETIMES_LAST = setOf(
  "al etc id Id ibid Ibid supp cert approx est ca ed eds dept rev trans ser cit viz esp Jr Sr " +
    "Jan Feb Mar Apr Jun Jul Aug Sept Oct Nov Dec " +
    "Ala Ariz Ark Cal Colo Conn Del Fla Ga Haw Ill Ind Kan Ky La Me Mass Md Mich Minn Miss Mo Mont Neb Nev Okla Or Pa " +
    "Tenn Tex Va Vt Wash Wis Wyo " +
    "Acad Admin Advert Agric Am Ann Arg Assemb Assoc Atl Atty Auth Auto Ave Bankr Bd Behav Bhd Bldg Blvd Br Brit Bros Bus " +
    "Cas Cath Cent Chem Chron Cir Civ Cmty Cnty Co Colum Com Comm Comp Compl Comput Conf Cong Consol Const Constr " +
    "Coop Corp Corr Cos Crim Ct Ctr Cty Def Dept Det Dev Dig Dir Dist Distrib Div Doc Econ Ed Eds Educ Elec " +
    "Emp Eng Enter Envtl Equip Est Eur Evid Exch Exec Exp Fam Fed Fid Fin Found Gen Glob Grp Guar " +
    "Harv Hist Hosp Hous Hum Immigr Inc Indem Indep Indus Info Inj Ins Inst Inv Jud Just Juv Lab Legis Liab Lib Litig " +
    "Ltd Mach Mag Mech Med Mem Merch Metro Mfg Mfr Mgmt Mkt Mktg Mortg Mot Mun Mut Nat Ne Nw Op Ord Org Pac Pat Pers Persp Pharm " +
    "Phil Phys Pol Prac Pres Priv Prob Proc Prod Prop Prot Psych Pub Rec Reg Regs Regul Rel Rels Rep Reps Res " +
    "Resol Resp Ret Rev Rts Rul Ry Sav Sch Sci Serv Sess Soc Sol Stan Stat Std Subcomm Summ Sup Supp Sur Surv Sys Tech Tel Tr Transp Treas " +
    "Twp Univ Util Wkly " +
    "Acct Adver Annot App Arb Ch Chas Cl Commw Cust Devs Ecol Emer Ent Fac Geo Hwy Indust Intell Interdisc Jurid Juris " +
    "Loc Mar Mil Min Mod Nav Nucl Pen Perf Perm Petrol Prelim Procur Refin Sec Semin Spec Subst Surr Telecomm Tpk Unif Urb " +
    "Veh Vet Welf",
);

/** Words that start a new sentence after an abbreviation, because they are rarely part of a name. */
const STARTER = new RegExp(
  "^(?:" +
    "(?:The|This|These|Those|That|There|It|Its|He|She|They|We|You|His|Her|Their|Our|But|And|Yet|So|Also|If|On|At|As|For|" +
    "From|To|By|With|When|While|Where|Whether|What|Who|Why|How|After|Although|Because|Before|During|Since|Though|Through|" +
    "Until|Upon|Once|Unless|Despite|However|Moreover|Thus|Therefore|Then|Indeed|Instead|Nor|Not|See|Accord|Compare|" +
    "Contra)(?![\\p{L}\\p{N}'’-])|" +
    "In(?!\\s+re\\b)(?![\\p{L}\\p{N}'’-])|" +
    "(?:Id|Cf)\\.|" +
    // Before a capital these are often part of a name, as in "U.S. Most Favored Nation".
    "(?:Now|Here|Such|Some|Most|Many|Several|Each|Every|Another|Only|Even)(?![\\p{L}\\p{N}'’-]|\\s+\\p{Lu})|" +
    "(?:A|An|I|Under)\\s+\\p{Ll}|" +
    "(?:First|Second|Third|Finally|Additionally|Accordingly|Consequently|Similarly|Conversely|Nevertheless|Nonetheless|" +
    "Furthermore|Meanwhile),)",
  "u",
);

/** Names a part of something by letter, as in "Exhibit A", so the letter isn't an initial. */
const LETTERED = /(?:Part|Exhibit|Appendix|Section|Article|Title|Chapter|Class|Type|Model|Phase|Group|Table|Figure)\s+\p{L}$/u;

/** A number or letter that a reference points to: "§ 5", "LV-12", "IV" or "B", but not the "U" of "U.S.". */
const POINTS_TO = /^(?:§|\S*\d|(?:[IVXLC]+|\p{Lu})(?![\p{L}'’]|\.\p{Lu}))/u;
/** "The answer was no. I left" and "a work of art. A lamp glowed" are ordinary sentence ends. */
const ORDINARY_END = /(?<![\p{L}\p{N}])(?:no\. [AI]|arts?\. A)\s+\p{Ll}/iu;

/** Short capitals after an ordinary word are an acronym, as in "the INS" or "5 AM". "SEC" is one unless a word in capitals is before it. */
const ACRONYM = /(?<![\p{L}\p{N}'’.])(?:\p{Ll}[\p{L}'’-]*\s+\p{Lu}{2,4}|\d+\s+AM|(?<!\p{Lu}{2}\s+)SEC)$/u;

const titleCase = (word: string) => (/^[\p{Lu}']{2,}$/u.test(word) ? word[0] + word.slice(1).toLowerCase() : word);

/** Includes plurals, such as "Labs". */
const canBeLast = (word: string) =>
  SOMETIMES_LAST.has(word) || (/^\p{Lu}.{2,}s$/u.test(word) && word !== "Corps" && SOMETIMES_LAST.has(word.slice(0, -1)));

/** Whether the next word is itself an abbreviation that can't start a sentence, as in "Zorbs. Corp." */
function abbreviationFollows(after: string): boolean {
  const next = /^(\p{Lu}[\p{L}'’]+)\./u.exec(after)?.[1];
  return next !== undefined && canBeLast(titleCase(next)) && !/^(?:Id|Ibid|Gen|Rep|Rev)$/i.test(next);
}

/**
 * Whether the period between these two pieces of text belongs to an abbreviation instead of ending a sentence. What
 * follows decides which question to ask about the word. Each answer can only keep the sentence whole, so a word that
 * looks ordinary in one place never hides a citation in another.
 */
export function isAbbreviation(before: string, after: string): boolean {
  const written = /[\p{L}\p{M}\p{N}.'’]*$/u.exec(before)![0].replaceAll("’", "'").replace(/^['.]+/, "");
  const word = titleCase(written);
  if (NEVER_LAST.has(word)) return true;

  const isAcronym = ACRONYM.test(before);

  // Before a number or letter: "SEC. 5", "art. IV", "app. B"
  const isOrdinaryEnd = ORDINARY_END.test(`${written}. ${after}`) || (isAcronym && STARTER.test(after)); // "the SEC. A court"
  if (REFERENCE.has(written.toLowerCase()) && POINTS_TO.test(after) && !isOrdinaryEnd) return true;

  // An unknown name, or the "2d" in "2d. Cir.", is most likely part of a citation before another abbreviation or a
  // number, because sentences rarely start with those. One that starts with a volume, as in "42 U.S.C.", is the exception.
  const isOrdinal = /\d(?:st|nd|rd|d|th)$/i.test(written);
  if ((/^\p{Lu}\p{L}/u.test(written) || isOrdinal) && abbreviationFollows(after)) return true;
  const isName = /^\p{Lu}\p{Ll}/u.test(written) || (word !== written && !isAcronym);
  if ((isName || isOrdinal) && /^[§\d]/.test(after) && !/^\d+\s+\p{Lu}/u.test(after)) return true;

  // Before anything else, only a known abbreviation or the shape of one counts.
  if (STARTER.test(after) || /\d/.test(written) || (isAcronym && /^\p{Lu}\p{Ll}/u.test(after))) return false;
  return (
    canBeLast(word) ||
    // Initials, "U.S." and "p.m."
    (/(?:^|\.)\p{L}$/u.test(word) && !LETTERED.test(before)) ||
    // Shortened in the middle, as in "Int'l" and "Comm'rs", but not "Lamp's" or "Can't"
    /^\p{Lu}\p{Ll}*(?!n't)\p{Ll}'(?!(?:s|re|ve|ll|d|m)$)\p{Ll}+$/u.test(word) ||
    // No vowels, as in "Mfg.", but not "FTC".
    (word === written && /^[b-df-hj-np-tv-xz]{2,}$/i.test(word))
  );
}
