/* global Word, Office */

import type { DocCommand, DocumentSnapshot, ParagraphInfo } from '../../types';

/**
 * 读取当前文档内容，返回结构化快照
 */
export async function getDocumentContent(): Promise<DocumentSnapshot> {
  return Word.run(async (context) => {
    const body = context.document.body;
    const paragraphs = body.paragraphs;
    paragraphs.load(['text', 'styleBuiltIn', 'style']);
    await context.sync();

    const infos: ParagraphInfo[] = [];
    for (let i = 0; i < paragraphs.items.length; i++) {
      const p = paragraphs.items[i];
      infos.push({
        index: i,
        text: p.text,
        style: p.styleBuiltIn || p.style || 'Normal',
      });
    }

    return {
      fullText: body.text,
      paragraphs: infos,
    };
  });
}

/**
 * 将文档快照格式化为可读文本，用于拼入 prompt
 */
export function formatSnapshotForPrompt(snapshot: DocumentSnapshot): string {
  const lines = snapshot.paragraphs.map(
    (p) => `[${p.index}] (${p.style}) ${p.text.substring(0, 200)}`
  );
  return lines.join('\n');
}

/**
 * 执行一组文档操作指令
 */
export async function executeDocCommands(commands: DocCommand[]): Promise<void> {
  for (const cmd of commands) {
    await executeOneCommand(cmd);
  }
}

async function executeOneCommand(cmd: DocCommand): Promise<void> {
  switch (cmd.action) {
    case 'replaceText':
      return replaceText(cmd.search, cmd.replace);

    case 'setStyle':
      return setStyle(cmd.paragraphIndices, cmd.style);

    case 'setParagraphFormat':
      return setParagraphFormat(cmd.paragraphIndices, cmd);

    case 'setFont':
      return setFont(cmd.paragraphIndices, cmd);

    case 'insertText':
      return insertText(cmd.location, cmd.text);

    case 'moveParagraphs':
      return moveParagraphs(cmd.fromIndices, cmd.toIndex);

    case 'deleteParagraphs':
      return deleteParagraphs(cmd.indices);

    case 'insertParagraph':
      return insertParagraph(cmd.index, cmd.text, cmd.style);

    case 'custom':
      // VBA 宏暂不支持，提示用户
      console.warn('[doc-ops] custom VBA 指令暂不支持:', cmd.description);
      break;

    case 'getDocumentContent':
      // 这个在 bridge 层处理
      break;
  }
}

async function replaceText(search: string, replace: string) {
  return Word.run(async (context) => {
    const body = context.document.body;
    const results = body.search(search, { matchCase: false });
    results.load('items');
    await context.sync();

    for (const range of results.items) {
      range.insertText(replace, 'Replace');
    }
    await context.sync();
  });
}

async function setStyle(indices: number[], styleName: string) {
  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items');
    await context.sync();

    for (const idx of indices) {
      if (idx < paragraphs.items.length) {
        paragraphs.items[idx].styleBuiltIn = styleName as Word.BuiltInStyleName;
      }
    }
    await context.sync();
  });
}

async function setParagraphFormat(
  indices: number[],
  opts: { alignment?: string; spacing?: { before?: number; after?: number; line?: number } }
) {
  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items');
    await context.sync();

    for (const idx of indices) {
      if (idx >= paragraphs.items.length) continue;
      const p = paragraphs.items[idx];

      if (opts.alignment) {
        p.alignment = opts.alignment as Word.Alignment;
      }
      if (opts.spacing) {
        if (opts.spacing.before !== undefined) p.spaceBefore = opts.spacing.before;
        if (opts.spacing.after !== undefined) p.spaceAfter = opts.spacing.after;
        if (opts.spacing.line !== undefined) p.lineSpacing = opts.spacing.line;
      }
    }
    await context.sync();
  });
}

async function setFont(
  indices: number[],
  opts: { fontName?: string; fontSize?: number; bold?: boolean; italic?: boolean }
) {
  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items');
    await context.sync();

    for (const idx of indices) {
      if (idx >= paragraphs.items.length) continue;
      const font = paragraphs.items[idx].font;
      if (opts.fontName) font.name = opts.fontName;
      if (opts.fontSize !== undefined) font.size = opts.fontSize;
      if (opts.bold !== undefined) font.bold = opts.bold;
      if (opts.italic !== undefined) font.italic = opts.italic;
    }
    await context.sync();
  });
}

async function insertText(
  location: 'start' | 'end' | { paragraphIndex: number; offset: number },
  text: string
) {
  return Word.run(async (context) => {
    if (location === 'start') {
      context.document.body.insertText(text, Word.InsertLocation.start);
    } else if (location === 'end') {
      context.document.body.insertText(text, Word.InsertLocation.end);
    } else {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load('items');
      await context.sync();
      if (location.paragraphIndex < paragraphs.items.length) {
        paragraphs.items[location.paragraphIndex].insertText(text, Word.InsertLocation.end);
      }
    }
    await context.sync();
  });
}

async function moveParagraphs(fromIndices: number[], toIndex: number) {
  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load(['text', 'items']);
    await context.sync();

    // 收集要移动的段落文本
    const textsToMove = fromIndices
      .filter((i) => i < paragraphs.items.length)
      .map((i) => paragraphs.items[i].text);

    // 从后往前删除，避免索引偏移
    const sortedDesc = [...fromIndices].sort((a, b) => b - a);
    for (const idx of sortedDesc) {
      if (idx < paragraphs.items.length) {
        paragraphs.items[idx].delete();
      }
    }
    await context.sync();

    // 重新加载段落后插入
    paragraphs.load('items');
    await context.sync();

    // 在目标位置插入
    const insertIdx = Math.min(toIndex, paragraphs.items.length);
    const target = paragraphs.items[insertIdx] || paragraphs.items[paragraphs.items.length - 1];

    for (const text of textsToMove) {
      target.insertParagraph(text, Word.InsertLocation.after);
    }
    await context.sync();
  });
}

async function deleteParagraphs(indices: number[]) {
  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items');
    await context.sync();

    // 从后往前删除
    const sortedDesc = [...indices].sort((a, b) => b - a);
    for (const idx of sortedDesc) {
      if (idx < paragraphs.items.length) {
        paragraphs.items[idx].delete();
      }
    }
    await context.sync();
  });
}

async function insertParagraph(index: number, text: string, style?: string) {
  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items');
    await context.sync();

    const idx = Math.min(index, paragraphs.items.length);
    const target = idx < paragraphs.items.length
      ? paragraphs.items[idx]
      : paragraphs.items[paragraphs.items.length - 1];

    const newPara = target.insertParagraph(text, Word.InsertLocation.before);
    if (style) {
      newPara.styleBuiltIn = style as Word.BuiltInStyleName;
    }
    await context.sync();
  });
}
