const words = (list: string) => new Set(list.split(/\s+/));

/** Something always follows these, so the period never ends a sentence. */
const NEVER_LAST = words("v vs cf Cf e.g E.g i.e I.e Mr Mrs Ms Dr Prof Messrs Hon Sen Gov Capt Lt Sgt St");

/** These are abbreviations only in front of a number, as in "No. 5" or "art. IV". Several are also ordinary words. */
const BEFORE_NUMBER = words(
  "no No nos Nos art Art arts Arts sec Sec secs Secs ch Ch chs cl Cl cls pt Pt pts para Para paras fig Fig figs " +
    "vol Vol vols app App ex Ex tit Tit bk Bk amend Amend amends pp n nn",
);
/** Of those, the ones that come before a number but never before a letter, as in "art. A". */
const NOT_BEFORE_LETTER = words("no No nos Nos art Art arts Arts");

/** These can be the last word of a sentence too. Mostly from legal citations: courts, places, journals, companies. */
const SOMETIMES_LAST = words(
  "al etc id Id ibid Ibid supp cert approx est ca ed eds dept rev trans ser cit viz esp Jr Sr " +
    "Jan Feb Mar Apr Jun Jul Aug Sept Oct Nov Dec " +
    "Ala Ariz Ark Cal Colo Conn Del Fla Ga Haw Ill Ind Kan Ky La Me Mass Md Mich Minn Miss Mo Mont Neb Nev Okla Or Pa " +
    "Tenn Tex Va Vt Wash Wis Wyo " +
    "Acad Adm'r Admin Advert Agric Am Ass'n Assoc Assocs Atl Auth Auto Ave Bankr Bd Behav Bhd Bldg Blvd Bros Bus " +
    "Cas Cath Cent Chem Chron Cir Civ Cmty Co Colum Com Comm Comm'n Comm'r Comp Comput Conf Cong Consol Const Constr " +
    "Cont'l Coop Corp Corr Cos Crim Ct Ctr Cty Def Dep't Dept Det Dev Dig Dir Dist Distrib Div Econ Ed Eds Educ Elec " +
    "Emp Eng'g Eng Enter Env't Envtl Equip Est Eur Evid Exch Exec Exp Fam Fed Fid Fin Found Gen Glob Gov't Grp Guar " +
    "Harv Hist Hosp Hous Hum Immigr Inc Indem Indep Indus Info Inj Ins Inst Int'l Inv Jud Juv Lab Legis Liab Lib Litig " +
    "Ltd Mach Mag Mech Med Mem Merch Metro Mfg Mfr Mgmt Mkt Mktg Mortg Mun Mut Nat Nat'l Ne Nw Org Pac Pat Pers Pharm " +
    "Phil Phys Pol Pol'y Prac Pres Priv Prob Proc Prod Prop Prot Psych Pub Publ'g Reg Regs Regul Rel Rels Rep Reps Res " +
    "Resol Resp Rev Rts Sav Sch Sci Serv Sess Soc Stan Stat Std Sup Supp Sur Surv Sys Tech Tel Tr Transp Treas " +
    "Twp Univ Util Wkly",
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

/** Whether the period between these two pieces of text belongs to an abbreviation instead of ending a sentence. */
export function isAbbreviation(before: string, after: string): boolean {
  const written = /[\p{L}\p{M}.'’]*$/u.exec(before)![0].replaceAll("’", "'").replace(/^['.]+/, "");
  const inCapitals = written.length > 1 && /^[\p{Lu}']+$/u.test(written); // "CONST."
  const word = inCapitals ? written[0] + written.slice(1).toLowerCase() : written;

  if (NEVER_LAST.has(word)) return true;
  if (BEFORE_NUMBER.has(word)) {
    if (/^(?:\S*\d|[IVXLC]+(?![\p{L}'’]))/u.test(after)) return true;
    return !NOT_BEFORE_LETTER.has(word) && /^\p{Lu}(?![\p{L}'’])/u.test(after);
  }
  const abbreviated =
    SOMETIMES_LAST.has(word) ||
    // Initials, "U.S." and "p.m."
    (/(?:^|\.)\p{L}$/u.test(word) && !LETTERED.test(before)) ||
    // No vowels, as in "Mfg.", but not "FTC".
    (!inCapitals && /^[b-df-hj-np-tv-xz]{2,}$/i.test(word));
  return abbreviated && !STARTER.test(after);
}
