/* global Word */

// formatting.ts - 高级排版服务


/**
 * 文档格式检查与操作服务
 * 提供更高级的排版相关功能
 */

// ==================== 格式检查 ====================

/**
 * 检查所有标题的层级连续性
 * @returns 跳级的标题列表（如从 Heading 1 直接跳到 Heading 3）
 */
export async function checkHeadingHierarchy(): Promise<{
  valid: boolean;
  issues: { index: number; text: string; fromLevel: number; toLevel: number }[];
}> {
  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load(['text', 'styleBuiltIn']);
    await context.sync();

    const issues: { index: number; text: string; fromLevel: number; toLevel: number }[] = [];
    let lastLevel = 0;

    for (let i = 0; i < paragraphs.items.length; i++) {
      const p = paragraphs.items[i];
      const style = String(p.styleBuiltIn || '');
      const match = style.match(/Heading (\d+)/);
      if (match) {
        const level = parseInt(match[1], 10);
        if (lastLevel > 0 && level > lastLevel + 1) {
          issues.push({
            index: i,
            text: p.text.substring(0, 50),
            fromLevel: lastLevel,
            toLevel: level,
          });
        }
        lastLevel = level;
      }
    }

    return { valid: issues.length === 0, issues };
  });
}

/**
 * 检查段落编号/列表的连续性
 */
export async function checkListContinuity(): Promise<{
  valid: boolean;
  breaks: { index: number; text: string; expectedNumber: number; actualNumber: number }[];
}> {
  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load(['text', 'listItemOrNullObject', 'listLevelOrNullObject']);
    await context.sync();

    const breaks: { index: number; text: string; expectedNumber: number; actualNumber: number }[] = [];

    // 简单检查：基于文本中的数字编号模式
    const numPattern = /^(\d+)[.、)）]\s/;
    let lastNum = 0;

    for (let i = 0; i < paragraphs.items.length; i++) {
      const p = paragraphs.items[i];
      const match = p.text.trim().match(numPattern);
      if (match) {
        const num = parseInt(match[1], 10);
        if (lastNum > 0 && num !== lastNum + 1 && num !== 1) {
          breaks.push({
            index: i,
            text: p.text.substring(0, 50),
            expectedNumber: lastNum + 1,
            actualNumber: num,
          });
        }
        lastNum = num;
      } else if (!p.text.trim()) {
        // 空行不重置计数
      } else {
        // 非列表、非编号段落重置计数
        lastNum = 0;
      }
    }

    return { valid: breaks.length === 0, breaks };
  });
}

/**
 * 检查字体一致性
 */
export async function checkFontConsistency(): Promise<{
  valid: boolean;
  fonts: Record<string, number>;
  sizes: Record<number, number>;
}> {
  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items');
    await context.sync();

    for (let i = 0; i < paragraphs.items.length; i++) {
      paragraphs.items[i].font.load(['name', 'size']);
    }
    await context.sync();

    const fonts: Record<string, number> = {};
    const sizes: Record<number, number> = {};

    for (let i = 0; i < paragraphs.items.length; i++) {
      const font = paragraphs.items[i].font;
      if (font.name) {
        fonts[font.name] = (fonts[font.name] || 0) + 1;
      }
      if (font.size) {
        sizes[font.size] = (sizes[font.size] || 0) + 1;
      }
    }

    const valid = Object.keys(fonts).length <= 2;
    return { valid, fonts, sizes };
  });
}

// ==================== 格式操作 ====================

/**
 * 应用整套文档样式预设
 * @param preset 预设名称（如 'academic-paper', 'report', 'memo'）
 */
export async function applyStylePreset(preset: string): Promise<void> {
  const presets: Record<string, {
    bodyFont: string;
    bodySize: number;
    headingFont: string;
    lineSpacing: number;
    firstLineIndent: number;
  }> = {
    'academic-paper': {
      bodyFont: '宋体',
      bodySize: 12,
      headingFont: '黑体',
      lineSpacing: 1.5,
      firstLineIndent: 24, // 2字符 ≈ 24磅 (12pt * 2)
    },
    'report': {
      bodyFont: '微软雅黑',
      bodySize: 11,
      headingFont: '微软雅黑',
      lineSpacing: 1.35,
      firstLineIndent: 22,
    },
    'memo': {
      bodyFont: '等线',
      bodySize: 11,
      headingFont: '等线',
      lineSpacing: 1.2,
      firstLineIndent: 0,
    },
  };

  const config = presets[preset] || presets['academic-paper'];

  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load(['items', 'styleBuiltIn']);
    await context.sync();

    for (let i = 0; i < paragraphs.items.length; i++) {
      const p = paragraphs.items[i];
      const style = String(p.styleBuiltIn || p.style || '');
      const font = p.font;

      if (style.startsWith('Heading')) {
        font.name = config.headingFont;
      } else {
        font.name = config.bodyFont;
        font.size = config.bodySize;
        p.lineSpacing = config.lineSpacing;
        if (config.firstLineIndent > 0 && style === 'Normal') {
          p.firstLineIndent = config.firstLineIndent;
        }
      }
    }
    await context.sync();
  });
}

/**
 * 统一全文行距
 */
export async function setLineSpacing(spacing: number): Promise<void> {
  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items');
    await context.sync();

    for (let i = 0; i < paragraphs.items.length; i++) {
      paragraphs.items[i].lineSpacing = spacing;
    }
    await context.sync();
  });
}

/**
 * 统一段落首行缩进
 * @param indentPt 缩进磅值（通常小四号字 2字符 ≈ 24pt）
 */
export async function setFirstLineIndent(indentPt: number): Promise<void> {
  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load(['items', 'styleBuiltIn']);
    await context.sync();

    for (let i = 0; i < paragraphs.items.length; i++) {
      const p = paragraphs.items[i];
      const style = String(p.styleBuiltIn || p.style || '');
      // 只对正文段落设置首行缩进，跳过标题、列表等
      if (style === 'Normal') {
        p.firstLineIndent = indentPt;
      }
    }
    await context.sync();
  });
}

/**
 * 清理多余空行
 */
export async function removeExtraBlankLines(): Promise<number> {
  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items');
    await context.sync();

    let removed = 0;
    // 从后往前遍历，避免索引偏移
    for (let i = paragraphs.items.length - 1; i > 0; i--) {
      const current = paragraphs.items[i];
      const prev = paragraphs.items[i - 1];
      // 两个连续空段落 -> 删除后一个
      if (!current.text.trim() && !prev.text.trim()) {
        current.delete();
        removed++;
      }
    }
    await context.sync();
    return removed;
  });
}

/**
 * 智能首行缩进
 * 根据当前字体大小计算 2 字符缩进
 */
export async function smartFirstLineIndent(): Promise<void> {
  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load(['items', 'styleBuiltIn']);
    await context.sync();

    for (let i = 0; i < paragraphs.items.length; i++) {
      paragraphs.items[i].font.load('size');
    }
    await context.sync();

    // 找到第一个正文段落的字号
    let fontSize = 12; // 默认小四
    for (let i = 0; i < paragraphs.items.length; i++) {
      const p = paragraphs.items[i];
      const style = String(p.styleBuiltIn || p.style || '');
      if (style === 'Normal' && p.font.size) {
        fontSize = p.font.size;
        break;
      }
    }

    const indentPt = fontSize * 2; // 2字符缩进

    for (let i = 0; i < paragraphs.items.length; i++) {
      const p = paragraphs.items[i];
      const style = String(p.styleBuiltIn || p.style || '');
      if (style === 'Normal') {
        p.firstLineIndent = indentPt;
      }
    }
    await context.sync();
  });
}

// ==================== 参考文献相关 ====================

/**
 * 检测文档中的参考文献部分
 */
export async function detectReferencesSection(): Promise<{
  found: boolean;
  startIndex: number;
  endIndex: number;
  references: string[];
}> {
  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load(['text', 'styleBuiltIn']);
    await context.sync();

    let startIndex = -1;
    let endIndex = -1;
    const references: string[] = [];

    const refHeadingPattern = /^(参考文献|References|Bibliography)\s*$/i;

    for (let i = 0; i < paragraphs.items.length; i++) {
      const text = paragraphs.items[i].text.trim();
      const style = String(paragraphs.items[i].styleBuiltIn || paragraphs.items[i].style || '');

      if (startIndex === -1 && refHeadingPattern.test(text)) {
        startIndex = i;
        continue;
      }

      if (startIndex !== -1) {
        // 遇到下一个标题或文档末尾，结束参考文献区
        if (style.startsWith('Heading') && i > startIndex + 1) {
          endIndex = i - 1;
          break;
        }
        if (text) {
          references.push(text);
        }
      }
    }

    if (startIndex !== -1 && endIndex === -1) {
      endIndex = paragraphs.items.length - 1;
    }

    return {
      found: startIndex !== -1,
      startIndex,
      endIndex,
      references,
    };
  });
}

/**
 * 提取正文中标注的引用编号（如 [1]、[2-5] 等）
 */
export async function extractCitations(): Promise<string[]> {
  return Word.run(async (context) => {
    const body = context.document.body;
    body.load('text');
    await context.sync();

    const text = body.text;
    const citations: string[] = [];
    const regex = /\[(\d+(?:[-,]\d+)*)\]/g;
    let match;

    while ((match = regex.exec(text)) !== null) {
      citations.push(match[1]);
    }

    return [...new Set(citations)];
  });
}

// ==================== 页面设置 ====================

/**
 * 设置页面边距（单位：磅，1cm ≈ 28.35 磅）
 */
export async function setPageMargins(
  margins: { top?: number; bottom?: number; left?: number; right?: number }
): Promise<void> {
  return Word.run(async (context) => {
    const sections = context.document.sections;
    sections.load('items');
    await context.sync();

    for (let i = 0; i < sections.items.length; i++) {
      const pageSetup = sections.items[i].pageSetup;
      if (margins.top !== undefined) pageSetup.topMargin = margins.top;
      if (margins.bottom !== undefined) pageSetup.bottomMargin = margins.bottom;
      if (margins.left !== undefined) pageSetup.leftMargin = margins.left;
      if (margins.right !== undefined) pageSetup.rightMargin = margins.right;
    }
    await context.sync();
  });
}

/**
 * A4 标准页面设置（上下 2.54cm，左右 3.17cm）
 */
export async function setA4StandardMargins(): Promise<void> {
  // 2.54cm = 72pt, 3.17cm ≈ 90pt
  return setPageMargins({
    top: 72,
    bottom: 72,
    left: 90,
    right: 90,
  });
}
