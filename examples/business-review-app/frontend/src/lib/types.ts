/** The shapes ADK's API sends (camelCase JSON), limited to the fields this app reads. */

export interface FunctionCall {
  id?: string;
  name: string;
  args?: Record<string, unknown>;
}

export interface FunctionResponse {
  id?: string;
  name: string;
  response?: Record<string, unknown>;
}

export interface Part {
  text?: string;
  thought?: boolean;
  functionCall?: FunctionCall;
  functionResponse?: FunctionResponse;
}

export interface Content {
  role?: string;
  parts?: Part[];
}

export interface EventActions {
  artifactDelta?: Record<string, number>;
  transferToAgent?: string | null;
  escalate?: boolean | null;
}

export interface AdkEvent {
  id?: string;
  author: string;
  timestamp: number;
  invocationId?: string;
  partial?: boolean | null;
  errorCode?: string | null;
  errorMessage?: string | null;
  content?: Content | null;
  actions?: EventActions | null;
}

export interface Session {
  id: string;
  appName?: string;
  userId?: string;
  lastUpdateTime: number;
  events?: AdkEvent[];
}

export interface TableDataset {
  name: string;
  kind: "table";
  description: string;
  columns: string[];
  rows: number;
  preview: string[][];
}

export interface NoteDataset {
  name: string;
  kind: "note";
  title: string;
  description: string;
  words: number;
}

export type Dataset = TableDataset | NoteDataset;
