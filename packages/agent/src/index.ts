export type { ChangeInfo, ResolveOptions } from "./changes.js";
export type { CommentInfo } from "./comments.js";
export type { FormatOptions, TextFormat, TextLook } from "./formatting.js";
export {
  type ContentControlKind,
  type InsertItem,
  type InsertItemOptions,
  imageInfo,
  type PictureItem,
} from "./inserts.js";
export type { ListFormat } from "./lists.js";
export type { LookChange } from "./look.js";
export type { ObjectChange } from "./objects.js";
export type { Changed, CommentOptions, NewParagraph, ReplaceOptions } from "./operations.js";
export type { PageSetup, StorySetup, WatermarkSetup } from "./pages.js";
export type { ParagraphFormat } from "./paragraphs.js";
export { type Block, formatBlocks } from "./read.js";
export type { Ok, Refusal, Result } from "./result.js";
export { invalid, type JsonSchema, type JsonSchemaOrAny } from "./schema.js";
export {
  type Checkpoint,
  openSession,
  PROTECTED,
  type ReadOptions,
  type ReadResult,
  type Session,
  type SessionOptions,
} from "./session.js";
export type { StyleChange, StyleItem } from "./styles.js";
export type {
  CellBorders,
  CellPlace,
  CellText,
  InsertTableOptions,
  ShadeOptions,
  SortBy,
  SortTableOptions,
  TableFormat,
} from "./tables.js";
export type {
  Control,
  ControlPropertiesChange,
  Unfilled,
  UpdateFieldsOptions,
} from "./templates.js";
export {
  AGENT_TOOLS,
  type AgentTool,
  agentTools,
  INSTRUCTIONS,
  READ_LIMIT,
  type ScriptMethod,
  type ToolAnswer,
  type ToolDefinition,
  type ToolHost,
  toolsFor,
} from "./tools.js";
