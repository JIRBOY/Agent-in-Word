// ============================================================
// Claude-in-Word 通信协议与数据类型定义
// ============================================================

// ---------- WebSocket 消息协议 ----------

/** 用户发送给 bridge 的聊天消息 */
export interface UserMessage {
  type: 'chat';
  content: string;
  agent?: 'claude' | 'codex';
}

/** Bridge 流式返回给前端的消息 */
export type StreamMessage =
  | { type: 'text_delta'; delta: string; agent?: string }
  | { type: 'command'; command: DocCommand }
  | { type: 'error'; error: string }
  | { type: 'done'; agent?: string };

// ---------- 文档操作指令 ----------

export type DocCommand =
  | InsertTextCommand
  | ReplaceTextCommand
  | SetStyleCommand
  | SetParagraphFormatCommand
  | SetFontCommand
  | MoveParagraphsCommand
  | DeleteParagraphsCommand
  | InsertParagraphCommand
  | GetDocumentContentCommand
  | CustomCommand;

export interface InsertTextCommand {
  action: 'insertText';
  location: 'start' | 'end' | { paragraphIndex: number; offset: number };
  text: string;
}

export interface ReplaceTextCommand {
  action: 'replaceText';
  search: string;
  replace: string;
}

export interface SetStyleCommand {
  action: 'setStyle';
  paragraphIndices: number[];
  style: string;
}

export interface SetParagraphFormatCommand {
  action: 'setParagraphFormat';
  paragraphIndices: number[];
  alignment?: 'Left' | 'Center' | 'Right' | 'Justified';
  spacing?: {
    before?: number;
    after?: number;
    line?: number;
  };
}

export interface SetFontCommand {
  action: 'setFont';
  paragraphIndices: number[];
  fontName?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
}

export interface MoveParagraphsCommand {
  action: 'moveParagraphs';
  fromIndices: number[];
  toIndex: number;
}

export interface DeleteParagraphsCommand {
  action: 'deleteParagraphs';
  indices: number[];
}

export interface InsertParagraphCommand {
  action: 'insertParagraph';
  index: number;
  text: string;
  style?: string;
}

export interface GetDocumentContentCommand {
  action: 'getDocumentContent';
}

export interface CustomCommand {
  action: 'custom';
  vba?: string;
  description: string;
}

// ---------- 文档快照 ----------

/** 文档内容快照（传给 AI 分析用） */
export interface DocumentSnapshot {
  /** 全文纯文本 */
  fullText: string;
  /** 段落信息数组 */
  paragraphs: ParagraphInfo[];
}

/** 段落元信息 */
export interface ParagraphInfo {
  index: number;
  text: string;
  style: string;
  alignment?: string;
  isListItem?: boolean;
}

// ---------- CLI 事件 ----------

/** CLI 输出事件（bridge 内部使用） */
export interface CLIEvent {
  type: 'text' | 'tool_use' | 'result' | 'error';
  content: string;
}

// ---------- 聊天消息（前端使用） ----------

export interface ChatMessage {
  role: 'user' | 'assistant';
  content: string;
  agent?: string;
  timestamp?: number;
}
