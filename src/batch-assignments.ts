import { isNobody, type Job } from "./assignments";
import { addedRowsOf, notesOf, signOffsOf, type AddedRow, type Entry } from "./entry";
import { headingParts } from "./entry-fields";
import { isDeleted, type Label } from "./labels";
import { currentSources } from "./record";
import { isDone, JOBS, type SignOff } from "./sign-offs";
import { tidyName } from "./typed-text";

/** State of CC or QC on one assignable row. */
export interface JobSlot {
  /** Whether this row has an unfinished sign-off for this job that can be changed here. */
  open: boolean;
  /** Current name ("" if unassigned) for an open slot, or the finished/other-row person's name. */
  name: string;
  /** All names when several unworked sign-offs overlap on the same job and round. */
  names?: string[];
  /** Non-empty when an unfinished sign-off already has a date typed in it. */
  date?: string;
  /** True when this job is finished in the latest round and cannot be changed here. */
  done: boolean;
  /** True if entering a name on this dated sign-off would make it count as finished. */
  wouldFinish?: boolean;
  /** The round of this sign-off, such as "1" or "2". */
  round?: string;
  /** The date of a finished sign-off, when shown for context. */
  finishedDate?: string;
  /** When this slot is an earlier unfinished sign-off behind a newer finished one on the same job. */
  newerDone?: { name: string; round: string; date: string };
}

/** One source or added row with unfinished sign-offs in a later round. */
export interface SignOffItem {
  /** Matches this row between checkSettings and createSubDoc with the same choices. */
  key: string;
  /** Position in the draft and sign-off group. Generated source IDs can shift when another match changes. */
  previewKey: string;
  /** Entry heading name, such as "FN 2" or "FN 2 (was 1)". */
  footnote: string;
  label: Label;
  /** Source text (or description of an added row). */
  source: string;
  /** The latest round represented among this item's open sign-offs. */
  round: string;
  /** True when this row is for an unfinished sign-off that already has a date entered. */
  hasDate: boolean;
  cc: JobSlot;
  qc: JobSlot;
}

/** One assignment choice supplied for a later round. */
export interface BatchAssignment {
  /** Matches {@link SignOffItem.key}. */
  key: string;
  /** New name for CC, if changing it. Empty string leaves it unassigned. */
  cc?: string;
  /** New name for QC, if changing it. Empty string leaves it unassigned. */
  qc?: string;
}

const isUnworked = (one: SignOff) => !isDone(one) && one.date === "";
const isDatedUnfinished = (one: SignOff) => !isDone(one) && one.date !== "";
const roundNumber = ({ round }: SignOff) => Number(round) || 0;
const datedKey = (baseKey: string, job: Job, round: string, idx: number) => `${baseKey}:dated:${job}:${round}:${idx}`;
const CLOSED_SLOT: JobSlot = { open: false, done: false, name: "" };

function openSlotFrom(rows: SignOff[], round: string): JobSlot {
  const names = rows.map(({ name }) => name);
  return {
    open: true,
    done: false,
    name: names.length === 1 ? names[0]! : names.map((one) => one || "Unassigned").join("; "),
    names,
    round,
  };
}

function latestRound(signOffs: SignOff[]): SignOff[] {
  if (signOffs.length === 0) return [];
  const target = [...signOffs].sort((a, b) => roundNumber(b) - roundNumber(a))[0]!.round;
  return signOffs.filter((one) => one.round === target);
}

function doneSummary(rows: SignOff[]): { name: string; round: string; date: string } {
  const last = rows.at(-1)!;
  const names = [...new Set(rows.map(({ name }) => name))];
  return { name: names.join("; "), round: last.round, date: last.date };
}

function normalizeName(raw: string): string {
  const clean = tidyName(raw);
  return isNobody(clean) ? "" : clean;
}

function collectPeople(entries: Entry[], round: number): string[] {
  const people = new Map<string, string>();
  const add = (raw: string) => {
    const clean = tidyName(raw);
    if (!clean || isNobody(clean)) return;
    const key = clean.toLowerCase();
    if (!people.has(key)) people.set(key, clean);
  };
  for (const entry of entries) {
    for (const source of entry.sources) {
      for (const one of signOffsOf(entry, source, round)) add(one.name);
    }
    for (const row of addedRowsOf(entry)) {
      for (const one of row.signOffs) add(one.name);
    }
  }
  return [...people.values()].sort((a, b) => a.localeCompare(b, "en"));
}

function addedSource(row: AddedRow, allSources: Map<string, string>): string {
  for (const { sourceId } of row.shown) {
    const text = allSources.get(sourceId)?.trim();
    if (text) return `Added row: ${text}`;
  }
  const firstNote = notesOf(row.content)[0];
  return firstNote ? `Added row: ${firstNote}` : "Added row";
}

function describeJob(signOffs: SignOff[], job: Job): JobSlot {
  const own = signOffs.filter((one) => one.job === job);
  const unworked = latestRound(own.filter(isUnworked));
  const done = latestRound(own.filter(isDone));
  if (done.length > 0 && (unworked.length === 0 || roundNumber(done[0]!) > roundNumber(unworked[0]!))) {
    const summary = doneSummary(done);
    return { open: false, done: true, name: summary.name, round: summary.round, finishedDate: summary.date };
  }
  if (unworked.length > 0) return openSlotFrom(unworked, unworked[0]!.round);
  const dated = latestRound(own.filter(isDatedUnfinished));
  if (dated.length > 0) {
    const last = dated.at(-1)!;
    return { open: false, done: false, name: last.name, round: last.round, date: last.date };
  }
  return CLOSED_SLOT;
}

function itemsFor(baseKey: string, previewKey: string, footnote: string, label: Label, source: string, signOffs: SignOff[]): SignOffItem[] {
  const items: SignOffItem[] = [];
  const cc = describeJob(signOffs, "CC");
  const qc = describeJob(signOffs, "QC");
  const newerDoneFor = (job: Job, round: string) => {
    const done = latestRound(signOffs.filter((one) => one.job === job && isDone(one)));
    if (done.length === 0 || roundNumber(done[0]!) <= (Number(round) || 0)) return undefined;
    return doneSummary(done);
  };
  if (cc.open || qc.open) {
    const round = [cc, qc]
      .filter((slot) => slot.open && slot.round !== undefined)
      .sort((a, b) => (Number(b.round) || 0) - (Number(a.round) || 0))[0]?.round ?? "";
    items.push({ key: baseKey, previewKey, footnote, label, source, round, hasDate: false, cc, qc });
  }
  const earlierGroups = new Map<string, { job: Job; round: string; rows: SignOff[] }>();
  for (const one of signOffs) {
    if (!isUnworked(one)) continue;
    const mainRound = one.job === "CC" ? (cc.open ? cc.round : undefined) : (qc.open ? qc.round : undefined);
    if (one.round === mainRound) continue;
    const tag = `${one.job}:${one.round}`;
    const group = earlierGroups.get(tag) ?? { job: one.job, round: one.round, rows: [] };
    group.rows.push(one);
    earlierGroups.set(tag, group);
  }
  for (const [tag, { job, round, rows }] of earlierGroups) {
    const newerDone = newerDoneFor(job, round);
    const openSlot: JobSlot = { ...openSlotFrom(rows, round), ...(newerDone && { newerDone }) };
    items.push({
      key: `${baseKey}:earlier:${tag}`,
      previewKey: `${previewKey}:earlier:${tag}`,
      footnote,
      label,
      source,
      round,
      hasDate: false,
      cc: job === "CC" ? openSlot : CLOSED_SLOT,
      qc: job === "QC" ? openSlot : CLOSED_SLOT,
    });
  }
  const seen = new Map<string, number>();
  for (const one of signOffs) {
    if (!isDatedUnfinished(one)) continue;
    const tag = `${one.job}:${one.round}`;
    const idx = seen.get(tag) ?? 0;
    seen.set(tag, idx + 1);
    const newerDone = newerDoneFor(one.job, one.round);
    const openSlot: JobSlot = {
      open: true,
      done: false,
      name: one.name,
      date: one.date,
      round: one.round,
      ...(one.name === "" && isDone({ ...one, name: "Anyone" }) && { wouldFinish: true }),
      ...(newerDone && { newerDone }),
    };
    items.push({
      key: datedKey(baseKey, one.job, one.round, idx),
      previewKey: datedKey(previewKey, one.job, one.round, idx),
      footnote,
      label,
      source,
      round: one.round,
      hasDate: true,
      cc: one.job === "CC" ? openSlot : CLOSED_SLOT,
      qc: one.job === "QC" ? openSlot : CLOSED_SLOT,
    });
  }
  return items;
}

/**
 * Lists every current source (and added row) in non-deleted entries that has unfinished sign-offs
 * to assign or reassign in a later round, plus all people who have appeared in any sign-off so far.
 */
export function listSignOffsToAssign(entries: Entry[], round: number): { items: SignOffItem[]; people: string[] } {
  const allSources = new Map(entries.flatMap((entry) => entry.sources.map((source) => [source.id, source.text] as const)));
  const items: SignOffItem[] = [];
  for (const [position, entry] of entries.entries()) {
    if (isDeleted(entry)) continue;
    const footnote = headingParts(entry)[0];
    const label: Label = entry.change?.label ?? "New";
    const current = currentSources(entry.sources);
    // A manual split can shift later row numbers without changing their text positions.
    let start = 0;
    for (const source of current) {
      const end = start + source.text.length;
      items.push(...itemsFor(source.id, `${position}:${start}:${end}`, footnote, label, source.text.trim(), signOffsOf(entry, source, round)));
      start = end;
    }
    let addedIndex = 0;
    for (const parent of [entry, ...current]) {
      parent.added?.forEach((row, index) => {
        const key = `added:${entry.id}:${addedIndex++}`;
        const previewKey = `added:${parent.id}:${index}`;
        items.push(...itemsFor(key, previewKey, footnote, label, addedSource(row, allSources), row.signOffs));
      });
    }
  }
  return { items, people: collectPeople(entries, round) };
}

function mergeAssignments(assignments: BatchAssignment[]): Map<string, BatchAssignment> {
  const byKey = new Map<string, BatchAssignment>();
  for (const one of assignments) {
    const prev = byKey.get(one.key);
    byKey.set(one.key, prev ? { key: one.key, cc: one.cc ?? prev.cc, qc: one.qc ?? prev.qc } : one);
  }
  return byKey;
}

function updateSignOffs(baseKey: string, signOffs: SignOff[], byKey: Map<string, BatchAssignment>): SignOff[] | undefined {
  // Apply dated unfinished updates first so array indices match the original signOffs 1:1.
  let datedChanged = false;
  const seen = new Map<string, number>();
  const withDated = signOffs.map((one) => {
    if (!isDatedUnfinished(one)) return one;
    const tag = `${one.job}:${one.round}`;
    const idx = seen.get(tag) ?? 0;
    seen.set(tag, idx + 1);
    const dated = byKey.get(datedKey(baseKey, one.job, one.round, idx));
    if (!dated) return one;
    const requested = one.job === "CC" ? dated.cc : dated.qc;
    if (requested === undefined) return one;
    datedChanged = true;
    return { ...one, name: normalizeName(requested) };
  });
  let current = datedChanged ? withDated : signOffs;
  let updated: SignOff[] | undefined = datedChanged ? withDated : undefined;

  const replaceUnworked = (job: Job, targetRound: string, requested: string) => {
    const matching = current.filter((one) => one.job === job && isUnworked(one) && one.round === targetRound);
    if (matching.length === 0) return;
    const name = normalizeName(requested);
    const next: SignOff[] = [];
    let replaced = false;
    for (const one of current) {
      if (one.job === job && isUnworked(one) && one.round === targetRound) {
        if (!replaced) {
          next.push(matching.length === 1 ? { ...one, name } : { round: targetRound, job, name, date: "" });
          replaced = true;
        }
        continue;
      }
      next.push(one);
    }
    current = next;
    updated = next;
  };

  const main = byKey.get(baseKey);
  if (main) {
    for (const job of JOBS) {
      const requested = job === "CC" ? main.cc : main.qc;
      if (requested === undefined) continue;
      const unworked = latestRound(current.filter((one) => one.job === job && isUnworked(one)));
      if (unworked.length > 0) replaceUnworked(job, unworked[0]!.round, requested);
    }
  }

  const earlierTargets = new Map<string, { job: Job; round: string; requested: string }>();
  for (const one of current) {
    if (!isUnworked(one)) continue;
    const key = `${baseKey}:earlier:${one.job}:${one.round}`;
    const earlier = byKey.get(key);
    if (!earlier) continue;
    const requested = one.job === "CC" ? earlier.cc : earlier.qc;
    if (requested !== undefined) earlierTargets.set(key, { job: one.job, round: one.round, requested });
  }
  for (const { job, round, requested } of earlierTargets.values()) replaceUnworked(job, round, requested);

  return updated;
}

/**
 * Returns a copy of entries with batch assignments applied to unfinished sign-offs only.
 * Finished sign-offs, deleted footnotes, old parts, and unknown keys are never changed.
 */
export function applyBatchAssignments(entries: Entry[], round: number, assignments: BatchAssignment[] = []): Entry[] {
  if (assignments.length === 0) return entries;
  const byKey = mergeAssignments(assignments);
  return entries.map((entry) => {
    if (isDeleted(entry)) return entry;
    let changed = false;
    let addedIndex = 0;

    const mapAdded = (rows: AddedRow[] | undefined) => {
      if (!rows) return rows;
      let rowsChanged = false;
      const mapped = rows.map((row) => {
        const next = updateSignOffs(`added:${entry.id}:${addedIndex++}`, row.signOffs, byKey);
        if (!next) return row;
        rowsChanged = true;
        changed = true;
        return { ...row, signOffs: next };
      });
      return rowsChanged ? mapped : rows;
    };

    const entryAdded = mapAdded(entry.added);
    const sources = entry.sources.map((source) => {
      if (source.oldPart) return source;
      const nextSignOffs = updateSignOffs(source.id, signOffsOf(entry, source, round), byKey);
      const nextAdded = mapAdded(source.added);
      if (!nextSignOffs && nextAdded === source.added) return source;
      changed = true;
      return {
        ...source,
        ...(nextSignOffs && { signOffs: nextSignOffs }),
        ...(nextAdded !== source.added && { added: nextAdded }),
      };
    });

    return changed ? { ...entry, ...(entryAdded !== entry.added && { added: entryAdded }), sources } : entry;
  });
}
