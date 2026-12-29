const setOf = (words: string) => new Set(words.split(/\s+/));

/** Something always follows these, so the period never ends a sentence. */
const NEVER_LAST = setOf(
  "v vs cf Cf e.g E.g i.e I.e Mr Mrs Ms Dr Prof Profs Messrs Hon Sen Sens Gov Capt Lt Sgt Col Maj Cmdr Supt Amb St rel nom",
);

/** These are abbreviations in front of a number, as in "No. 5" or "art. IV". Several are also ordinary words. */
const BEFORE_NUMBER = setOf(
  "no No nos Nos art Art arts Arts sec Sec secs Secs ch Ch chs cl Cl cls pt Pt pts para Para paras fig Fig figs " +
    "vol Vol vols app App ex Ex tit Tit bk Bk amend Amend amends pp n nn illus col cols " +
    "subd subds reg regs sched scheds div subsec",
);
/** Of those, the ones that come before a number but never before a letter, as in "art. A". */
const NOT_BEFORE_LETTER = setOf("no No nos Nos art Art arts Arts");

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
    "Until|Upon|Once|Unless|Despite|However|Moreover|Thus|Therefore|Then|Indeed|Instead|Nor|Not|Now|Here|Such|Some|Most|" +
    "Many|Several|Each|Every|Another|Only|Even|See|Accord|Compare|Contra)(?![\\p{L}\\p{N}'’-])|" +
    "In(?!\\s+re\\b)(?![\\p{L}\\p{N}'’-])|" +
    "(?:Id|Cf)\\.|" +
    "(?:A|An|I|Under)\\s+\\p{Ll}|" +
    "(?:First|Second|Third|Finally|Additionally|Accordingly|Consequently|Similarly|Conversely|Nevertheless|Nonetheless|" +
    "Furthermore|Meanwhile),)",
  "u",
);

/** Names a part of something by letter, as in "Exhibit A", so the letter isn't an initial. */
const LETTERED = /(?:Part|Exhibit|Appendix|Section|Article|Title|Chapter|Class|Type|Model|Phase|Group|Table|Figure)\s+\p{L}$/u;

const NUMBER_FOLLOWS = /^(?:§|\S*\d)/;

/** Includes plurals, such as "Labs". */
const canBeLast = (word: string) =>
  SOMETIMES_LAST.has(word) || (/^\p{Lu}.{2,}s$/u.test(word) && word !== "Corps" && SOMETIMES_LAST.has(word.slice(0, -1)));

/** Whether the next word is itself an abbreviation that can't start a sentence, as in "Zorbs. Corp." */
function abbreviationFollows(after: string): boolean {
  const next = /^(\p{Lu}[\p{L}'’]+)\./u.exec(after)?.[1];
  return next !== undefined && canBeLast(next) && !/^(?:Id|Ibid|Gen|Rep|Rev)$/.test(next);
}

/** Whether the period between these two pieces of text belongs to an abbreviation instead of ending a sentence. */
export function isAbbreviation(before: string, after: string): boolean {
  const written = /[\p{L}\p{M}\p{N}.'’]*$/u.exec(before)![0].replaceAll("’", "'").replace(/^['.]+/, "");
  if (/\d/.test(written)) return false; // "1990s", "5th" and "10b" are not shortened.
  const inCapitals = written.length > 1 && /^[\p{Lu}']+$/u.test(written); // "CONST."
  const word = inCapitals && written !== "SEC" ? written[0] + written.slice(1).toLowerCase() : written;

  if (NEVER_LAST.has(word)) return true;
  if (BEFORE_NUMBER.has(word)) {
    if (NUMBER_FOLLOWS.test(after) || /^[IVXLC]+(?![\p{L}'’])/u.test(after)) return true;
    if (!NOT_BEFORE_LETTER.has(word) && /^\p{Lu}(?![\p{L}'’])/u.test(after)) return true;
  }
  const abbreviated =
    canBeLast(word) ||
    // Initials, "U.S." and "p.m."
    (/(?:^|\.)\p{L}$/u.test(word) && !LETTERED.test(before)) ||
    // Shortened in the middle, as in "Int'l" and "Comm'rs", but not "Lamp's" or "Can't"
    /^\p{Lu}\p{Ll}*(?!n't)\p{Ll}'(?!(?:s|re|ve|ll|d|m)$)\p{Ll}+$/u.test(word) ||
    // No vowels, as in "Mfg.", but not "FTC".
    (!inCapitals && /^[b-df-hj-np-tv-xz]{2,}$/i.test(word));
  if (abbreviated) return !STARTER.test(after);

  // An unknown name in front of a number is most likely a citation, because sentences rarely start with a number. One
  // that starts with a volume, as in "42 U.S.C.", is the exception.
  const isName = /^\p{Lu}\p{Ll}/u.test(written);
  return isName && (abbreviationFollows(after) || (NUMBER_FOLLOWS.test(after) && !/^\d+\s+\p{Lu}/u.test(after)));
}
