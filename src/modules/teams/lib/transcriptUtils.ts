/**
 * Transcript helpers shared by the isolated content script and the page-world
 * transcript scripts (port of TeamsChatExport/transcriptUtils.js).
 *
 * Every bundle in the same JS world shares one instance through
 * `globalThis.__tceTranscript`: `getTranscriptUtils()` returns the installed
 * object, installing it first if it is missing.
 */

/** speaker cue id → display name. Created with a null prototype. */
export type SpeakerMap = Record<string, string>;

export interface SpeakerCoverage {
  total: number;
  named: number;
}

/** A transcript entry (JSON / React-state transcripts). Loose: Microsoft payload. */
export interface TranscriptEntry {
  speakerDisplayName?: unknown;
  speakerName?: unknown;
  displayName?: unknown;
  userDisplayName?: unknown;
  speaker?: unknown;
  speakerId?: unknown;
  userId?: unknown;
  id?: unknown;
  [key: string]: unknown;
}

export interface UnnamedDescription {
  unnamed: number;
  total: number;
  keys: string[];
  withSpeakerId: number;
}

export interface TranscriptUtils {
  speakerMap(vtt: unknown): SpeakerMap;
  speakerNames(vtt: unknown): string[];
  enrichVtt(vtt: unknown, speakers?: Record<string, unknown>): string;
  convertVttToTxt(vtt: unknown): string;
  speakerCoverage(vtt: unknown): SpeakerCoverage;
  isUnknownName(name: unknown): boolean;
  entryName(e: unknown): string;
  entrySpeakerId(e: unknown): string;
  rosterFrom(data: unknown): SpeakerMap;
  /** Non-object entries are passed through unchanged. */
  resolveSpeakers<T>(entries: T[] | unknown, roster?: Record<string, unknown> | null): T[];
  describeUnnamed(entries: unknown[] | null | undefined): UnnamedDescription | null;
}

declare global {
  // eslint-disable-next-line no-var
  var __tceTranscript: TranscriptUtils | undefined;
}

interface Cue {
  lines: string[];
  timingIndex: number;
  id: string;
  payload: string;
}

const isObj = (v: unknown): v is Record<string, unknown> => !!v && typeof v === "object";

function createTranscriptUtils(): TranscriptUtils {
  const decode = (s: string): string =>
    s.replace(/&(amp|lt|gt|nbsp);/g, (_, key: string) => ({ amp: "&", lt: "<", gt: ">", nbsp: " " })[key as "amp"]);
  const escape = (s: unknown): string => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const blocks = (vtt: unknown): string[] =>
    String(vtt || "")
      .replace(/^﻿/, "")
      .split(/\r?\n\s*\r?\n/);
  const cue = (block: string): Cue | null => {
    const lines = block.split(/\r?\n/);
    if (/^(WEBVTT|NOTE|STYLE|REGION)(?:\s|$)/.test(lines[0])) return null;
    const timingIndex = lines[0]?.includes("-->") ? 0 : 1;
    if (!/^\d{2,}:\d{2}(?::\d{2})?\.\d{3}\s+-->/.test(lines[timingIndex] || "")) return null;
    return { lines, timingIndex, id: timingIndex ? lines[0] : "", payload: lines.slice(timingIndex + 1).join("\n") };
  };
  const voice = (payload: string): RegExpMatchArray | null => payload.match(/<v(?:\.[^\s>]+)*\s+([^>]+)>/);
  const speakerMap = (vtt: unknown): SpeakerMap => {
    const result: SpeakerMap = Object.create(null);
    for (const block of blocks(vtt)) {
      const c = cue(block);
      const name = c && voice(c.payload);
      if (c?.id && name && !/^Unknown(?: speaker)?$/i.test(name[1])) result[c.id] = decode(name[1]);
    }
    return result;
  };
  const speakerNames = (vtt: unknown): string[] => [
    ...new Set(
      blocks(vtt).flatMap((block) => {
        const parsed = cue(block);
        const name = parsed && voice(parsed.payload)?.[1]?.trim();
        return name && !/^Unknown(?: speaker)?$/i.test(name) ? [decode(name)] : [];
      })
    )
  ];
  // Stream splits entry GUID/9 into GUID/9-0, GUID/9-1, etc. Match only
  // these exact IDs; timestamps and overlapping speaker ranges are ambiguous.
  const enrichVtt = (vtt: unknown, speakers: Record<string, unknown> = {}): string =>
    String(vtt || "")
      .split(/(\r?\n\s*\r?\n)/)
      .map((block, i) => {
        if (i % 2) return block;
        const c = cue(block);
        if (!c || voice(c.payload)) return block;
        const parentId = c.id.replace(/(\/\d+)-\d+$/, "$1");
        const name = Object.hasOwn(speakers, c.id) ? speakers[c.id] : Object.hasOwn(speakers, parentId) ? speakers[parentId] : null;
        if (typeof name !== "string" || !name.trim()) return block;
        const eol = block.includes("\r\n") ? "\r\n" : "\n";
        const lines = block.split(eol);
        lines[c.timingIndex + 1] = `<v ${escape(name).replace(/[\r\n]+/g, " ")}>${lines[c.timingIndex + 1]}`;
        // Close before trailing blank lines, preserving the original newline style.
        let end = lines.length - 1;
        while (end > c.timingIndex && !lines[end]) end--;
        lines[end] += "</v>";
        return lines.join(eol);
      })
      .join("");
  const convertVttToTxt = (vtt: unknown): string =>
    blocks(vtt)
      .flatMap((block) => {
        const c = cue(block);
        if (!c) return [];
        const name = voice(c.payload);
        const text = decode(c.payload.replace(/<[^>]*>/g, "")).trim();
        const timestamp = c.lines[c.timingIndex].split("-->")[0].trim().split(".")[0];
        return text ? [`[${timestamp}] ${name ? decode(name[1]) + ": " : ""}${text}`] : [];
      })
      .join("\n");
  const speakerCoverage = (vtt: unknown): SpeakerCoverage => {
    const cues = blocks(vtt)
      .map(cue)
      .filter((c): c is Cue => Boolean(c));
    return { total: cues.length, named: cues.filter((c) => voice(c.payload)).length };
  };
  // --- Entry-level speaker resolution (JSON / React-state transcripts) ---
  // Teams leaves speakerDisplayName empty on some entries (seen with guests and
  // people from other organisations) while still giving their speakerId. Names
  // are only ever copied between entries with the same speakerId, or taken from
  // a roster Teams itself supplied for that ID, so nothing is guessed.
  const isUnknownName = (name: unknown): boolean =>
    typeof name !== "string" || !name.trim() || /^Unknown(?: speaker)?$/i.test(name.trim());
  const entryName = (e: unknown): string => {
    if (!isObj(e)) return "";
    const s = e.speaker;
    const candidates: unknown[] = [
      e.speakerDisplayName,
      e.speakerName,
      e.displayName,
      e.userDisplayName,
      isObj(s) ? s.displayName || s.name : s
    ];
    return (candidates.find((n) => !isUnknownName(n)) as string | undefined)?.trim() || "";
  };
  const entrySpeakerId = (e: unknown): string => {
    if (!isObj(e)) return "";
    const s = e.speaker;
    const id = e.speakerId || e.userId || (isObj(s) ? s.id || s.userId : "");
    return typeof id === "string" ? id : "";
  };
  // Roster from a transcript JSON document: events (join/leave) and any
  // speakers/participants list, mapped speakerId -> display name.
  const rosterFrom = (data: unknown): SpeakerMap => {
    const roster: SpeakerMap = Object.create(null);
    if (!isObj(data) || Array.isArray(data)) return roster;
    for (const key of ["events", "speakers", "participants", "attendees"]) {
      const value = data[key];
      const list: unknown[] = Array.isArray(value) ? value : [];
      for (const item of list) {
        const itemId = isObj(item) ? item.id : undefined;
        const id = entrySpeakerId(item) || (typeof itemId === "string" && key !== "events" ? itemId : "");
        const name = entryName(item);
        if (id && name && !roster[id]) roster[id] = name;
      }
    }
    return roster;
  };
  const resolveSpeakers = <T>(entries: T[] | unknown, roster: Record<string, unknown> | null = {}): T[] => {
    if (!Array.isArray(entries)) return [];
    const byId: Record<string, string> = Object.create(null);
    for (const [id, name] of Object.entries(roster || {})) if (!isUnknownName(name)) byId[id] = name as string;
    for (const e of entries) {
      const id = entrySpeakerId(e),
        name = entryName(e);
      if (id && name && !byId[id]) byId[id] = name;
    }
    return (entries as T[]).map((e) => {
      if (!isObj(e)) return e;
      const name = entryName(e) || byId[entrySpeakerId(e)] || "";
      return name === e.speakerDisplayName ? e : ({ ...e, speakerDisplayName: name || e.speakerDisplayName } as T);
    });
  };
  // Key names only (never transcript text or names) to help diagnose missing speakers.
  const describeUnnamed = (entries: unknown[] | null | undefined): UnnamedDescription | null => {
    const unnamed = (entries || []).filter((e): e is Record<string, unknown> => isObj(e) && !entryName(e));
    if (!unnamed.length) return null;
    return {
      unnamed: unnamed.length,
      total: (entries as unknown[]).length,
      keys: Object.keys(unnamed[0]).sort(),
      withSpeakerId: unnamed.filter((e) => entrySpeakerId(e)).length
    };
  };
  return {
    speakerMap,
    speakerNames,
    enrichVtt,
    convertVttToTxt,
    speakerCoverage,
    isUnknownName,
    entryName,
    entrySpeakerId,
    rosterFrom,
    resolveSpeakers,
    describeUnnamed
  };
}

/**
 * The shared transcript helpers for this JS world. Installs
 * `globalThis.__tceTranscript` if it is missing.
 */
export function getTranscriptUtils(): TranscriptUtils {
  if (!globalThis.__tceTranscript) globalThis.__tceTranscript = createTranscriptUtils();
  return globalThis.__tceTranscript;
}

/**
 * Installs a fresh copy unconditionally, as the original classic script did
 * (it overwrote any previous `__tceTranscript`). Used by the page entry.
 */
export function installTranscriptUtils(): TranscriptUtils {
  globalThis.__tceTranscript = createTranscriptUtils();
  return globalThis.__tceTranscript;
}
