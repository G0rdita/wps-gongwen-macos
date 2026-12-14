'use strict';

const findStop = 0;
const replaceAll = 2;

function editingScope(app, doc, label, requireSelection = false) {
  const selected = bodySelection(app);
  if (selected.Start !== selected.End) return selected;
  if (requireSelection) throw new Error('请先选中需要处理的文字。');
  return confirm('未选择文字。是否对全文执行「' + label + '」？') ? doc.Content : null;
}

function replaceMatches(doc, scope, pairs, wildcard) {
  let end = scope.End;
  const start = scope.Start;
  for (const [from, to] of pairs) {
    const totalBefore = doc.Content.End;
    const region = doc.Range(start, end);
    const find = region.Find;
    find.ClearFormatting();
    find.Replacement.ClearFormatting();
    find.Execute(from, false, false, wildcard, false, false, true, findStop, false, to, replaceAll);
    end += doc.Content.End - totalBefore;
  }
}

function replaceStraightDoubleQuotes(doc, scope) {
  // Replace only the quote characters so mixed formatting inside a pair survives.
  const paragraphs = scope.Paragraphs;
  for (let index = 1; index <= paragraphs.Count; index++) {
    const range = paragraphs.Item(index).Range;
    const start = Math.max(scope.Start, range.Start);
    const end = Math.min(scope.End, range.End);
    if (start >= end) continue;
    const text = doc.Range(start, end).Text;
    for (const pair of text.matchAll(/"[^"\r\n\v\f\u0007]*"/g)) {
      const open = start + pair.index;
      const close = open + pair[0].length - 1;
      const left = doc.Range(open, open + 1);
      const right = doc.Range(close, close + 1);
      if (left.Text !== '"' || right.Text !== '"') continue;
      right.Text = '”';
      left.Text = '“';
    }
  }
}

const cleaners = {
  gongwenJoin: ['断行重排', [['([!。！？：.!?:])^13@([!^13])', '\\1\\2']], true],
  gongwenSoft: ['换行符转回车', [['^l', '^p']], false],
  gongwenWhitespace: ['删除所有空白', [['^w', ''], ['　', '']], false],
  gongwenSpacesSelected: ['删除半角空格', [[' ', '']], false],
  gongwenEnglishSpace: ['中英文之间加空格', [
    ['([A-Za-z])([㐀-﨩])', '\\1 \\2'], ['([㐀-﨩])([A-Za-z])', '\\1 \\2'],
  ], true],
  gongwenPunctChinese: ['英文标点转中文', [], false],
  gongwenPunctEnglish: ['中文标点转英文', [], false],
  gongwenBracketSquare: ['中括号转六角括号', [['\\[([0-9]{1,4})\\]', '〔\\1〕']], true],
  gongwenBracketBlack: ['黑括号转六角括号', [['【([0-9]{1,4})】', '〔\\1〕']], true],
};
const punctuation = [
  [',', '，'], [';', '；'], [':', '：'], ['?', '？'], ['!', '！'], ['-', '—'],
  ['~', '～'], ['(', '（'], [')', '）'], ['[', '［'], [']', '］'],
];

function CleanGongwenText(control) {
  const id = control.Id;
  const [label, pairs, wildcard] = cleaners[id];
  runEdit(label, (app, doc) => {
    const scope = editingScope(app, doc, label, id === 'gongwenSpacesSelected');
    if (!scope) return;
    if (id === 'gongwenPunctChinese') {
      const region = scope.Duplicate;
      replaceStraightDoubleQuotes(doc, region);
      replaceMatches(doc, region, [['([!0-9])\\.([!0-9])', '\\1。\\2']], true);
      replaceMatches(doc, region, punctuation, false);
    } else if (id === 'gongwenPunctEnglish') {
      const reverse = punctuation.map(([a, b]) => [b, a]);
      replaceMatches(doc, scope, [['。', '.'], ['“', '"'], ['”', '"'], ['‘', "'"], ['’', "'"], ...reverse], false);
    } else {
      // Don't merge text across section breaks or table-cell marks.
      if (id === 'gongwenJoin' && (scope.Sections.Count > 1 || scope.Tables.Count)) {
        throw new Error('请在一个节的表格外选择要合并的文字。');
      }
      replaceMatches(doc, scope, pairs, wildcard);
    }
  });
}

function RemoveGongwenEmptyLines() {
  const label = '删除空行';
  runEdit(label, (app, doc) => {
    const scope = editingScope(app, doc, label);
    if (!scope) return;
    const paragraphs = scope.Paragraphs;
    const sectionEnds = new Set();
    for (let i = 1; i <= doc.Sections.Count; i++) sectionEnds.add(doc.Sections.Item(i).Range.End);
    for (let i = paragraphs.Count; i > 0; i--) {
      const range = paragraphs.Item(i).Range;
      if (range.Start >= scope.Start && range.End <= scope.End && !sectionEnds.has(range.End) &&
          !range.Text.trim() && !range.Fields.Count && !range.InlineShapes.Count &&
          !range.ShapeRange.Count && !range.Information(word.withinTable) &&
          !range.Text.includes('\f')) range.Delete();
    }
  });
}

function RemoveGongwenObjects(control) {
  const links = control.Id === 'gongwenRemoveLinks';
  const label = links ? '删除超链接' : '删除图片图表';
  runEdit(label, (app, doc) => {
    const scope = editingScope(app, doc, label);
    if (!scope) return;
    const objects = links ? scope.Hyperlinks : scope.InlineShapes;
    // Deleting a hyperlink keeps its visible text. Inline object types exclude form controls.
    for (let i = objects.Count; i > 0; i--) {
      const item = objects.Item(i);
      if (links || [3, 4, 12, 13, 14, 15].includes(item.Type)) item.Delete();
    }
    if (!links) {
      const shapes = doc.Shapes;
      for (let i = shapes.Count; i > 0; i--) {
        const shape = shapes.Item(i), anchor = shape.Anchor;
        if (anchor.Start >= scope.Start && anchor.Start < scope.End &&
            [3, 11, 13, 24].includes(shape.Type)) shape.Delete();
      }
    }
  });
}

function ConvertGongwenNumbers() {
  runEdit('编号转文字', (app, doc) => {
    const scope = editingScope(app, doc, '编号转文字');
    if (scope) scope.ListFormat.ConvertNumbersToText(3);
  });
}

const fontReplacements = {
  gongwenFontFS1: ['仿宋_GB2312', '仿宋'],
  gongwenFontFS2: ['仿宋', '仿宋_GB2312'],
  gongwenFontKT1: ['楷体_GB2312', '楷体'],
  gongwenFontKT2: ['楷体', '楷体_GB2312'],
  gongwenFontHT: ['方正小标宋简体', '黑体'],
  gongwenFontBZ: ['黑体', '方正小标宋简体'],
};

function replaceFont(from, to) {
  return runEdit('替换字体', (app, doc) => {
    if (!from || !to || from === to) throw new Error('请选择两种不同的字体。');
    const scope = editingScope(app, doc, '替换字体');
    if (!scope) return;
    const find = scope.Find;
    find.ClearFormatting();
    find.Replacement.ClearFormatting();
    find.Font.NameFarEast = from;
    find.Replacement.Font.NameFarEast = to;
    try { find.Execute('', false, false, false, false, false, true, findStop, true, '', replaceAll); }
    finally { find.ClearFormatting(); find.Replacement.ClearFormatting(); }
  });
}

function ReplaceGongwenFont(control) { replaceFont(...fontReplacements[control.Id]); }

function FormatGongwenText(control) {
  const id = control.Id;
  runEdit('设置文字格式', (app) => {
    const range = selectedCharacters(app);
    const font = range.Font;
    if (id === 'gongwenHidden') {
      font.Hidden = font.Hidden !== -1 && font.Hidden !== true;
    } else if (id === 'gongwenEmphasis') {
      font.EmphasisMark = font.EmphasisMark === 1 ? 0 : 1;
    } else {
      const family = id === 'gongwenSizeHei' ? 'hei' : id === 'gongwenSizeKai' ? 'kai' : 'fang';
      writeFont(font, effectiveFont(availableFonts(app), family), id === 'gongwenSizeFang' ? 14 : 16, false);
    }
  });
}

function GenerateGongwenStyles(control) {
  const rebuild = control.Id === 'gongwenRebuildStyles';
  if (rebuild && !confirm('重新写入当前文档中的公文样式定义？已应用这些样式的段落会随之更新。')) return;
  runEdit('生成公文样式', (app, doc) => {
    const installed = availableFonts(app), overrides = getSetting(fontSettingsKey, {});
    const styles = doc.Styles;
    for (const [identity, preset] of Object.entries(presets)) {
      const name = '公文·' + preset.label;
      let style;
      try { style = styles.Item(name); } catch (_error) {}
      if (style && !rebuild) continue;
      if (!style) style = styles.Add(name, 1);
      const format = presetFormat(preset, identity, installed, overrides);
      writeFont(style.Font, format.name, format.size, true, preset.bold);
      // WPS otherwise treats zero values as inherited values on named styles.
      const paragraph = style.ParagraphFormat.Duplicate;
      configureParagraph(paragraph, identity, preset);
      style.ParagraphFormat = paragraph;
      if (preset.number) style.LinkToListTemplate(makeNumbering(doc, preset, 1, format), 1);
    }
  });
}

function PasteGongwenText() {
  runEdit('纯文本粘贴', (app) => {
    bodySelection(app);
    app.Selection.PasteSpecial(null, false, 0, false, 2);
  });
}

function CheckGongwenLayout() {
  documentAction('检查版式', (_app, doc) => {
    const expected = currentLayout();
    const sections = doc.Sections;
    const measure = (p) => Math.round(p * 25.4 / 72 * 10) / 10;
    const sizeNear = (points, mm) => Math.abs(points - mmToPoints(mm)) < 0.4;
    const result = [];
    for (let i = 1; i <= sections.Count; i++) {
      const p = sections.Item(i).PageSetup;
      const landscape = p.Orientation === word.landscape;
      const dimensions = pageDimensions(expected, landscape);
      const a4 = sizeNear(p.PageWidth, dimensions.PageWidth) && sizeNear(p.PageHeight, dimensions.PageHeight);
      const lines = ['第 ' + i + ' 节　' + (a4 ? 'A4 ' : '纸张尺寸不同 · ') + (landscape ? '横向' : '纵向')];
      const reportDimensions = (label, properties) => {
        const values = properties.map(property => p[property]);
        const matches = values.every((points, index) => sizeNear(points, dimensions[properties[index]]));
        lines.push('  ' + label + ' ' + values.map(measure).join(' / ') + ' 毫米' +
          (matches ? '' : '　与预设不同'));
      };
      reportDimensions('边距（上 / 下 / 左 / 右）', ['TopMargin', 'BottomMargin', 'LeftMargin', 'RightMargin']);
      reportDimensions('页眉 / 页脚 / 装订线', ['HeaderDistance', 'FooterDistance', 'Gutter']);
      const grid = p.LayoutMode === word.layoutGrid;
      const gridMatches = expected.grid
        ? grid && p.LinesPage === expected.lines && p.CharsLine === expected.characters
        : p.LayoutMode === word.layoutLineGrid;
      const gridLabel = grid ? '网格 ' + p.LinesPage + ' 行 × ' + p.CharsLine + ' 字'
        : p.LayoutMode === word.layoutLineGrid ? '仅行网格' : '其他网格设置';
      lines.push('  ' + gridLabel + (gridMatches ? '' : '　与预设不同'));
      result.push(lines.join('\n'));
    }
    const preview = result.slice(0,6);
    if (result.length > preview.length) preview.push('另有 ' + (result.length - preview.length) + ' 节。');
    alert('共 ' + doc.ComputeStatistics(2) + ' 页，' + sections.Count + ' 节。\n\n' + preview.join('\n\n'));
  });
}
