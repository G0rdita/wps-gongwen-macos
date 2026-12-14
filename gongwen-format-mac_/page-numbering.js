'use strict';

const pageField = 33;
const totalPagesField = 26;
const alignToMargin = 0;
const pageNumberTag = '公文排版自动页码：';
const pageNumberHeight = 24;
// WPS places inline and floating numbers at different offsets from FooterDistance.
// Use the reference report's baseline as rendered by desktop WPS.
const reportFooterDistance = {inline: 71.8, floating: 76.3};
const pageStyles = {
  gongwenPagesOutside: {label: '横线外侧', text: '— @ —', left: -999993, alignment: 1, width: 84},
  gongwenPagesCenter: {label: '横线居中', text: '— @ —', left: -999995, alignment: 1, width: 84},
  gongwenPagesRight: {label: '横线居右', text: '— @ —', left: -999996, alignment: 2, width: 84},
  gongwenPagesLeft: {label: '横线居左', text: '— @ —', left: -999998, alignment: 0, width: 84},
  gongwenPagesPlain: {label: '数字居中', text: '@', left: -999995, alignment: 1, width: 84},
  gongwenPagesChinese: {label: '第 X 页', text: '第 @ 页', left: -999995, alignment: 1, width: 110},
  gongwenPagesTotal: {label: '第 X 页 / 共 Y 页', text: '第 @ 页 / 共 % 页', left: -999995, alignment: 1, width: 180},
};

function classifyPageRange(range) {
  const fields = range.Fields;
  let pages = 0;
  let totals = 0;
  for (let i = 1; i <= fields.Count; i++) {
    const field = fields.Item(i).Type;
    if (field === pageField) pages++;
    if (field === totalPagesField) totals++;
  }
  return {pages, totals, fieldCount: fields.Count};
}

function pageNumberText(range) {
  return range.Text.replace(/\u0013[^\u0014\u0015]*(?:\u0014|\u0015)/g, '').replace(/\u0015/g, '').trim();
}

function isPageNumberParagraph(range, fields) {
  if (fields.pages !== 1 || fields.totals > 1 || fields.fieldCount !== 1 + fields.totals ||
      range.InlineShapes.Count || range.Tables.Count) return false;
  return /^(?:\d+|[—–-]\s*\d+\s*[—–-]|第\s*\d+\s*页(?:\s*[/／]\s*共\s*\d+\s*页)?)$/.test(pageNumberText(range));
}

function inspectInlinePageNumber(range) {
  const paragraphs = range.Paragraphs;
  let number = null;
  let hasOtherContent = false;
  for (let index = 1; index <= paragraphs.Count; index++) {
    const paragraph = paragraphs.Item(index).Range;
    const fields = classifyPageRange(paragraph);
    if (isPageNumberParagraph(paragraph, fields)) number = paragraph;
    else if (paragraph.Text.trim() || fields.fieldCount || paragraph.InlineShapes.Count || paragraph.Tables.Count) {
      hasOtherContent = true;
    }
  }
  return number ? {number, hasOtherContent} : null;
}

function inspectPageLocation(footer) {
  const range = footer.Range;
  const inline = classifyPageRange(range);
  let pages = inline.pages;
  const shapes = footer.Shapes;
  const anchored = [];
  for (let i = 1; i <= shapes.Count; i++) {
    const shape = shapes.Item(i);
    const anchor = shape.Anchor;
    if (anchor.StoryType !== range.StoryType || anchor.Start < range.Start || anchor.Start >= range.End) continue;
    const frame = shape.TextFrame;
    let content = null;
    if (frame && frame.HasText) {
      const text = frame.TextRange;
      const fields = classifyPageRange(text);
      pages += fields.pages;
      if (fields.pages === 1 && fields.fieldCount === 1 + fields.totals && fields.totals <= 1) {
        const names = Object.values(pageStyles);
        const labelled = names.find((entry) => shape.AlternativeText === pageNumberTag + entry.label);
        const found = /^—\s*\d+\s*—$/.test(pageNumberText(text));
        const equivalent = found && shape.RelativeHorizontalPosition === alignToMargin ?
          names.find((entry) => entry.text === '— @ —' && shape.Left === entry.left) : null;
        content = labelled || equivalent || null;
      }
    }
    anchored.push({shape, content});
  }

  const clearText = !range.Text.trim() && !inline.fieldCount &&
    !range.InlineShapes.Count && !range.Tables.Count;
  const current = clearText && anchored.length === 1 ? anchored[0].content : null;
  return {
    footer, pages, current, currentShape: current ? anchored[0].shape : null, anchored,
    inlineNumber: inline.pages === 1 ? inspectInlinePageNumber(range) : null,
    empty: clearText && anchored.length === 0,
  };
}

function inspectPageLocations(doc) {
  const list = [];
  for (let i = 1; i <= doc.Sections.Count; i++) {
    const section = doc.Sections.Item(i);
    const setup = section.PageSetup;
    const oddEven = !!setup.OddAndEvenPagesHeaderFooter;
    const kinds = [[1, '常规']];
    if (setup.DifferentFirstPageHeaderFooter) kinds.push([2, '首页']);
    if (oddEven) kinds.push([3, '偶数页']);
    for (const [kind, name] of kinds) {
      const footer = section.Footers.Item(kind);
      list.push({section: i, kind, name, oddEven, linked: i > 1 && !!footer.LinkToPrevious,
        ...inspectPageLocation(footer)});
    }
  }
  return list;
}

function CheckGongwenPageNumbers() {
  documentAction('检查页码', (_app, doc) => {
    const total = doc.ComputeStatistics(2);
    const contents = inspectPageLocations(doc);
    const summaries = contents.slice(0, 14).map((entry) => {
      const value = entry.current ? entry.current.label :
        entry.pages ? entry.pages + ' 个自动页码域' : entry.empty ? '空白' : '有内容，未检出自动页码';
      return '第 ' + entry.section + ' 节 · ' + entry.name + '页脚　' + value + (entry.linked ? '（同前节）' : '');
    });
    if (contents.length > summaries.length) summaries.push('另有 ' + (contents.length - summaries.length) + ' 个页脚。');
    alert('共 ' + total + ' 页，' + doc.Sections.Count + ' 节。\n' + summaries.join('\n'));
  });
}

function setPageNumberSpacing(format) {
  format.LineSpacingRule = 0;
  format.DisableLineHeightGrid = true;
  format.SpaceBeforeAuto = false;
  format.SpaceAfterAuto = false;
  format.LineUnitBefore = 0;
  format.LineUnitAfter = 0;
  format.SpaceBefore = 0;
  format.SpaceAfter = 0;
}

function clearPageNumberIndents(format) {
  format.CharacterUnitLeftIndent = 0;
  format.CharacterUnitRightIndent = 0;
  format.CharacterUnitFirstLineIndent = 0;
  format.LeftIndent = 0;
  format.RightIndent = 0;
  format.FirstLineIndent = 0;
}

function repairInlinePageNumber(entry) {
  const {number, hasOtherContent} = entry.inlineNumber;
  const footerRange = entry.footer.Range;
  if (hasOtherContent || entry.anchored.length || footerRange.Paragraphs.Count === 1) {
    clearPageNumberIndents(number.ParagraphFormat);
    setPageNumberSpacing(number.ParagraphFormat);
    return;
  }
  const {Start: start, End: end} = number;
  const formatting = number.ParagraphFormat.Duplicate;
  if (end < footerRange.End) {
    const trailing = footerRange.Duplicate;
    trailing.SetRange(end - 1, footerRange.End - 1);
    trailing.Delete();
  }
  if (start > footerRange.Start) {
    const leading = footerRange.Duplicate;
    leading.SetRange(footerRange.Start, start);
    leading.Delete();
  }
  // Deleting extra paragraphs can inherit the last paragraph's alignment.
  const paragraph = entry.footer.Range.Paragraphs.Item(1).Range;
  paragraph.ParagraphFormat = formatting;
  clearPageNumberIndents(paragraph.ParagraphFormat);
  setPageNumberSpacing(paragraph.ParagraphFormat);
}

function formatPageNumberBox(box, style) {
  const frame = box.TextFrame;
  frame.AutoSize = 0;
  frame.MarginLeft = 0;
  frame.MarginRight = 0;
  frame.MarginTop = 0;
  frame.MarginBottom = 0;
  box.Width = style.width;
  box.Height = pageNumberHeight;
  // Width changes can reset WPS's horizontal position.
  box.RelativeHorizontalPosition = alignToMargin;
  box.Left = style.left;
  const text = frame.TextRange;
  text.Font.Name = '宋体';
  text.Font.NameFarEast = '宋体';
  text.Font.Size = 14;
  const format = text.ParagraphFormat;
  clearPageNumberIndents(format);
  format.Alignment = style.alignment;
  setPageNumberSpacing(format);
}

function styleAtPageEdge(style, entry, pageDigits, doc) {
  if (style !== pageStyles.gongwenPagesOutside) return style;
  if (entry.oddEven || entry.kind === 2) {
    let even = entry.kind === 3;
    if (entry.kind === 2) {
      const start = doc.Sections.Item(entry.section).Range.Duplicate;
      start.Collapse(word.collapseStart);
      even = start.Information(1) % 2 === 0;
    }
    const side = even ? pageStyles.gongwenPagesLeft : pageStyles.gongwenPagesRight;
    return {...style, left: side.left, alignment: side.alignment};
  }
  // At 14 pt the two dashes and the intervening spaces occupy about 35 pt.
  // A compact outside-anchored box avoids the inset of a wide, centered box.
  return {...style, width: 36 + 7 * pageDigits};
}

function printedPageDigits(doc) {
  let highest = Math.max(1, doc.ComputeStatistics(2));
  for (let index = 1; index <= doc.Sections.Count; index++) {
    const end = doc.Sections.Item(index).Range.Duplicate;
    end.SetRange(end.End - 1, end.End - 1);
    const number = end.Information(1);
    if (typeof number === 'number' && number < 9999999) highest = Math.max(highest, number);
  }
  return String(highest).length;
}

function stagePageNumber(footer, style, anchorLast = false) {
  const range = footer.Range;
  const point = (anchorLast ? range.Paragraphs.Item(range.Paragraphs.Count).Range : range).Duplicate;
  point.Collapse(word.collapseStart);
  const box = footer.Shapes.AddTextbox(1, 0, 0, style.width, pageNumberHeight, point);
  try {
    box.RelativeHorizontalPosition = alignToMargin;
    box.Left = style.left;
    box.RelativeVerticalPosition = 2;
    box.Top = 0;
    box.WrapFormat.Type = 5;
    box.Fill.Visible = 0;
    box.Line.Visible = 0;
    box.AlternativeText = pageNumberTag + style.label;
    const frame = box.TextFrame;
    frame.TextRange.Text = style.text;
    // Replace the later field placeholder first so its length cannot shift PAGE.
    for (const [token, type] of [['%', totalPagesField], ['@', pageField]]) {
      const index = style.text.indexOf(token);
      if (index < 0) continue;
      const text = frame.TextRange.Duplicate;
      text.SetRange(text.Start + index, text.Start + index + 1);
      if (text.Fields.Add(text, type, '\\* Arabic', true).Type !== type) {
        throw new Error('WPS 未创建有效的自动页码域。');
      }
    }
    formatPageNumberBox(box, style);
    if (box.Anchor.StoryType !== point.StoryType || box.Left !== style.left) {
      throw new Error('WPS 未应用要求的页码位置。');
    }
    return box;
  } catch (error) {
    box.Delete();
    throw error;
  }
}

function RepairGongwenPageNumbers() {
  const result = runEdit('修复页码显示', (_app, doc) => {
    let repaired = 0;
    const digits = printedPageDigits(doc);
    for (const entry of inspectPageLocations(doc)) {
      if (entry.linked) continue;
      if (entry.inlineNumber) {
        repairInlinePageNumber(entry);
        repaired++;
      }
      for (const {shape, content} of entry.anchored) {
        if (!content) continue;
        formatPageNumberBox(shape, styleAtPageEdge(content, entry, digits, doc));
        repaired++;
      }
    }
    return repaired;
  });
  if (result.ok && !result.value) alert('没有找到可以自动修复的页码。可以先用「检查页码」查看。');
  return result;
}

function pageOnlyFooterType(entry) {
  if (entry.empty) return 'empty';
  if (entry.inlineNumber && !entry.inlineNumber.hasOtherContent && !entry.anchored.length) return 'inline';
  return entry.currentShape ? 'floating' : 'other';
}

function formatEmptyPageAnchor(footer) {
  const range = footer.Range;
  if (range.Text.trim() || range.Paragraphs.Count !== 1) return;
  range.Font.Size = 14;
  setFixedSpacing(range.ParagraphFormat, 14);
}

function pageFooterSections(doc) {
  const bySection = Array.from({length: doc.Sections.Count}, () => []);
  const lastByKind = new Map();
  for (const entry of inspectPageLocations(doc)) {
    if (!entry.linked || !lastByKind.has(entry.kind)) lastByKind.set(entry.kind, entry);
    bySection[entry.section - 1].push(lastByKind.get(entry.kind));
  }
  return bySection;
}

function replacePageFooterStyles(doc, entries, style) {
  const plans = [];
  const digits = printedPageDigits(doc);
  let skipped = 0;
  for (const entry of new Set(entries)) {
    const previous = entry.anchored.filter(item => item.content);
    if (entry.pages > previous.length + (entry.inlineNumber ? 1 : 0)) {
      skipped++;
      continue;
    }
    const clearFooter = pageOnlyFooterType(entry) === 'inline';
    plans.push({entry, previous, clearFooter});
  }
  const staged = [];
  try {
    for (const plan of plans) {
      const local = styleAtPageEdge(style, plan.entry, digits, doc);
      staged.push(stagePageNumber(plan.entry.footer, local, plan.clearFooter));
    }
  } catch (error) {
    for (const box of staged) box.Delete();
    throw error;
  }
  for (const {entry, previous, clearFooter} of plans) {
    if (entry.inlineNumber) {
      const range = (clearFooter ? entry.footer.Range : entry.inlineNumber.number).Duplicate;
      range.End -= 1;
      if (range.End > range.Start) range.Delete();
    }
    for (const {shape} of previous) shape.Delete();
    if (clearFooter || entry.empty || entry.currentShape) formatEmptyPageAnchor(entry.footer);
  }
  return {applied: plans.length, skipped};
}

function MatchGongwenReportPageHeight() {
  const result = runEdit('统一页码高度', (_app, doc) => {
    let sections = pageFooterSections(doc);
    const missing = sections.flatMap(entries => {
      const types = new Set(entries.map(pageOnlyFooterType));
      if (types.has('other')) return [];
      return types.has('empty') || types.size > 1 ? entries : [];
    });
    if (missing.length) {
      replacePageFooterStyles(doc, missing, pageStyles.gongwenPagesOutside);
      sections = pageFooterSections(doc);
    }
    const repaired = new Set();
    const digits = printedPageDigits(doc);
    let adjusted = 0, skipped = 0;
    for (let index = 1; index <= doc.Sections.Count; index++) {
      const page = doc.Sections.Item(index).PageSetup;
      const entries = sections[index - 1];
      const types = new Set(entries.map(pageOnlyFooterType));
      types.delete('empty');
      if (!types.size) continue;
      if (types.size !== 1 || types.has('other')) {
        skipped++;
        continue;
      }
      const [type] = types;
      for (const entry of entries) {
        if (repaired.has(entry) || pageOnlyFooterType(entry) === 'empty') continue;
        if (type === 'inline') repairInlinePageNumber(entry);
        else {
          formatEmptyPageAnchor(entry.footer);
          formatPageNumberBox(entry.currentShape, styleAtPageEdge(entry.current, entry, digits, doc));
        }
        repaired.add(entry);
      }
      if (page.Orientation === word.landscape) {
        const limit = page.BottomMargin - mmToPoints(landscapeFooterClearance);
        if (limit >= 0 && page.FooterDistance > limit) {
          page.FooterDistance = Math.min(limit, mmToPoints(currentLayout().landscapeFooter));
        }
      } else {
        page.FooterDistance = reportFooterDistance[type];
        adjusted++;
      }
    }
    return {adjusted, skipped};
  });
  if (result.ok && result.value.skipped) {
    alert('有 ' + result.value.skipped + ' 个节的页码和其他页脚内容混排，已保留原设置。');
  }
  return result;
}

function ApplyGongwenPageNumber(control) {
  const style = pageStyles[control.Id];
  if (!style) return;
  const result = runEdit('套用页码', (_app, doc) => replacePageFooterStyles(doc, pageFooterSections(doc).flat(), style));
  if (result.ok && result.value.skipped) {
    alert('有 ' + result.value.skipped + ' 个页脚中的旧页码无法单独识别，已保留。');
  }
  return result;
}

function UpdateGongwenToc() {
  const result = runEdit('更新目录页码', (_app, doc) => {
    const toc = doc.TablesOfContents;
    for (let i = 1; i <= toc.Count; i++) toc.Item(i).UpdatePageNumbers();
    return toc.Count;
  });
  if (result.ok) alert(result.value ? '已更新 ' + result.value + ' 个目录的页码。' : '当前文档没有自动目录。');
}
