export type Service = "csa" | "chatsvc" | "mt" | "substrate";
export interface MessageKey { id: string | null; time: string | null }
export interface Message extends MessageKey {
  id: string;
  text: string;
  from: { name: string | null; mri: string | null };
  files?: { name: string | null; url: string | null }[];
  replies?: Message[];
}
export interface Channel { id: string; name: string | null }
export interface Team { id: string; name: string | null; channels: Channel[] }
export interface Chat {
  id: string;
  title: string | null;
  kind: string;
  unread?: boolean;
  members: string[];
  memberNames?: string[];
  lastMessage: { from: string | null; time: string | null; preview: string } | null;
}
export interface Meeting {
  id: string;
  title: string | null;
  start: string | null;
  organizer: string | null;
  hasTranscript?: boolean;
  lastActivity: string | null;
}
export interface Occurrence {
  callId: string;
  subject: string | null;
  start: string | null;
  end: string | null;
  minutes: number | null;
  attendees: string[];
  recording: string | null;
  transcript: boolean;
  transcriptUrl: string | null;
}
export interface Person {
  mri: string | null;
  name: string | null;
  email: string | null;
  department?: string;
  jobTitle?: string;
  office?: string;
  company?: string;
  principalName?: string;
  relation?: "organization" | "contact";
}
export interface SearchHit {
  conversationId: string | null;
  messageId: string | null;
  time: string | null;
  from: string | null;
  text: string;
  topic?: string;
  channel?: string;
}
export function serviceOf(url: string): { service: Service; base: string; oid?: string } | null;
export function pickHeaders(headers: chrome.webRequest.HttpHeader[] | undefined): Record<string, string> | null;
export function tokenOid(headers: Record<string, string>): string | null;
export function tokenIssuedAt(headers: Record<string, string>): number | null;
export function retryAfterMs(value: string | null): number;
export function matchesWords(text: unknown, query: string): boolean;
export function parseTeams(data: unknown): Team[];
export function parseCsaChats(data: unknown): Chat[];
export function parseCsaMeetings(data: unknown): Meeting[];
export function parseProfiles(data: unknown): Person[];
export function parseSuggestions(data: unknown): Person[];
export function chatTitle(chat: Chat, names: Map<string, string>, me: string): string | null;
export function resolveConversation(query: string, catalog: { teams: Team[]; chats: Chat[] }): { id: string; title: string | null; kind: string | null };
export function parseSearch(data: unknown): { total: number; results: SearchHit[] };
export function messageKey(data: unknown): MessageKey;
export function compareMessageKeys(a: MessageKey, b: MessageKey): number;
export function newestEntries(data: unknown[], options: { limit: number; channel: boolean; includeSystem?: boolean }): { messages: Message[]; more: boolean; oldest: MessageKey | null };
export function capText(messages: Message[], maxLength: number): Message[];
export function cutAt(text: string, maxLength: number): string;
export function meetingSessions(data: unknown[]): Occurrence[];
export function searchTranscript(data: unknown, query: string): { line: string; before?: string }[];
