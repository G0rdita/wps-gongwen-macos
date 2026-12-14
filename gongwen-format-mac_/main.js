'use strict';

const word = {
  mainText: 1, noProtection: -1, landscape: 1, layoutGrid: 1, layoutLineGrid: 2, lineExactly: 4,
  alignLeft: 0, alignCenter: 1, alignJustify: 3, outlineBody: 10,
  borderTop: -1, borderBottom: -3, borderHorizontal: -5,
  borderSingle: 1, borderWidth075pt: 6, borderWidth100pt: 8, borderWidth225pt: 18,
  red: 255, collapseStart: 1, collapseEnd: 0, withinTable: 12,
};
const fontChoices = {
  title: ['方正小标宋简体', '方正小标宋简', 'FZXiaoBiaoSong-B05S', '宋体-简', 'Songti SC'],
  hei: ['黑体', 'SimHei', '黑体-简', 'Heiti SC', '苹方-简', 'PingFang SC'],
  kai: ['楷体_GB2312', '楷体', 'KaiTi', '楷体-简', 'Kaiti SC'],
  fang: ['仿宋_GB2312', '仿宋', 'FangSong', '华文仿宋', 'STFangsong', '宋体-简', 'Songti SC'],
};
const presets = {
  gongwenTitle:    { label: '公文大标题', family: 'title', size: 22, outline: 10 },
  gongwenHeading1: { label: '一级标题', family: 'hei', defaultFont: '黑体', size: 16, outline: 1, number: '%1、' },
  gongwenHeading2: { label: '二级标题', family: 'kai', size: 16, outline: 2, number: '（%1）' },
  gongwenHeading3: { label: '三级标题', family: 'fang', size: 16, outline: 3, number: '%1．', bold: true },
  gongwenHeading4: { label: '四级标题', family: 'fang', size: 16, outline: 4, number: '（%1）' },
  gongwenBody:     { label: '正文', family: 'fang', size: 16, outline: 10 },
};
const layoutSettingsKey = 'layout-template-v1';
const fontSettingsKey = 'fonts-template-v1';
const titleSpacing = 32;
const landscapeFooterClearance = 7;
const layoutDefaults = {
  top: 34, bottom: 35, left: 26, right: 25,
  landscapeTop: 26, landscapeBottom: 25, landscapeLeft: 35, landscapeRight: 34,
  header: 15, footer: 27, landscapeFooter: 18, gutter: 0,
  grid: false, lines: 22, characters: 28, fixed: true, spacing: 28, embed: false,
};

function getApp() { return window.Application; }

function documentAction(label, action) {
  try {
    const app = getApp();
    const doc = app.ActiveDocument;
    if (!doc) throw new Error('请先打开一份文字文档。');
    return {ok: true, value: action(app, doc)};
  } catch (error) {
    const message = label + '未完成。\n' + (error.message || String(error));
    if (typeof window.gongwenDialogError === 'function') window.gongwenDialogError(message);
    else alert(message);
    return {ok: false};
  }
}

function runEdit(label, action) {
  return documentAction(label, (app, doc) => {
    if (doc.ReadOnly || doc.ProtectionType !== word.noProtection) {
      throw new Error('请先打开可编辑的文档。');
    }
    const undo = app.UndoRecord;
    undo.StartCustomRecord(label);
    try { return action(app, doc); }
    finally { undo.EndCustomRecord(); }
  });
}

function getSetting(name, fallback) {
  const app = getApp();
  try {
    const raw = app.FileSystem.readFileString('gongwen-' + name + '.json');
    if (raw) return JSON.parse(raw);
  } catch (_error) {}
  try {
    const cached = app.PluginStorage.getItem(name);
    return cached ? JSON.parse(cached) : fallback;
  } catch (_error) { return fallback; }
}

function setSetting(name, value) {
  const app = getApp();
  const raw = JSON.stringify(value);
  if (app.FileSystem.writeFileString('gongwen-' + name + '.json', raw) !== true) {
    throw new Error('WPS 未能保存设置。');
  }
  app.PluginStorage.setItem(name, raw);
}

function currentLayout() {
  return Object.assign({}, layoutDefaults, getSetting(layoutSettingsKey, {}));
}

function GongwenIcon(control) {
  const icons = {
    gongwenPageLayout: 'layout', gongwenLayoutMenu: 'settings', gongwenClean: 'clean',
    gongwenPlainPaste: 'paste', gongwenTitle: 'title', gongwenBody: 'body', gongwenParagraphs: 'heading',
    gongwenPages: 'number', gongwenComponents: 'insert',
    gongwenPictureSizeAll: 'picture-size', gongwenPictureBorderAll: 'picture-border',
    gongwenPictureMenu: 'image-tools', gongwenPictureCenterAll: 'picture-center', gongwenCopies: 'copies', gongwenDocumentTools: 'tools',
  };
  return 'icons/' + icons[control.Id] + '.png';
}

function mmToPoints(mm) { return mm * 72 / 25.4; }

function pageDimensions(options, landscape) {
  return {
    PageWidth: landscape ? 297 : 210,
    PageHeight: landscape ? 210 : 297,
    TopMargin: landscape ? options.landscapeTop : options.top,
    BottomMargin: landscape ? options.landscapeBottom : options.bottom,
    LeftMargin: landscape ? options.landscapeLeft : options.left,
    RightMargin: landscape ? options.landscapeRight : options.right,
    HeaderDistance: options.header,
    FooterDistance: landscape ? options.landscapeFooter : options.footer,
    Gutter: options.gutter,
  };
}

function configurePageSetup(setup, options) {
  const landscape = setup.Orientation === word.landscape;
  for (const [property, mm] of Object.entries(pageDimensions(options, landscape))) {
    setup[property] = mmToPoints(mm);
  }
  setup.LayoutMode = options.grid ? word.layoutGrid : word.layoutLineGrid;
  if (options.grid) {
    setup.LinesPage = options.lines;
    setup.CharsLine = options.characters;
  }
}

function setFixedSpacing(form, spacing) {
  form.LineSpacingRule = word.lineExactly;
  form.LineSpacing = spacing;
  form.DisableLineHeightGrid = true;
  form.SpaceBeforeAuto = false;
  form.SpaceAfterAuto = false;
  form.LineUnitBefore = 0;
  form.LineUnitAfter = 0;
  form.SpaceBefore = 0;
  form.SpaceAfter = 0;
}

function applySectionSpacing(doc, sectionRange, spacing) {
  const paragraphs = sectionRange.Paragraphs;
  let start = sectionRange.Start;
  const applyThrough = (end) => {
    if (end > start) setFixedSpacing(doc.Range(start, end).ParagraphFormat, spacing);
  };
  for (let index = 1; index <= paragraphs.Count; index++) {
    const range = paragraphs.Item(index).Range;
    const form = range.ParagraphFormat;
    const title = form.Alignment === word.alignCenter &&
      (range.Font.Size === presets.gongwenTitle.size ||
        (form.LineSpacingRule === word.lineExactly && form.LineSpacing === titleSpacing));
    // Exact text spacing can crop inline pictures and change the height of table rows.
    const skip = range.InlineShapes.Count || range.Information(word.withinTable);
    if (skip || title) {
      applyThrough(range.Start);
      if (!skip) setFixedSpacing(form, titleSpacing);
      start = range.End;
    }
  }
  applyThrough(sectionRange.End);
}

function applyPageLayout(options) {
  return runEdit('套用公文页面版式', (_app, doc) => {
    const sections = doc.Sections;
    for (let index = 1; index <= sections.Count; index++) {
      const section = sections.Item(index);
      configurePageSetup(section.PageSetup, options);
      if (options.fixed) applySectionSpacing(doc, section.Range, options.spacing);
    }
    if (options.embed) {
      doc.EmbedTrueTypeFonts = true;
      doc.SaveSubsetFonts = true;
    }
  });
}

function ApplyGongwenPageLayout() { applyPageLayout(currentLayout()); }

function AdjustGongwenLandscapeFooter() {
  const result = runEdit('调整横向页脚', (_app, doc) => {
    const configured = mmToPoints(currentLayout().landscapeFooter);
    const clearance = mmToPoints(landscapeFooterClearance);
    let landscape = 0, adjusted = 0, skipped = 0;
    const sections = doc.Sections;
    for (let index = 1; index <= sections.Count; index++) {
      const setup = sections.Item(index).PageSetup;
      if (setup.Orientation !== word.landscape) continue;
      landscape++;
      // Keep room for the page-number text box below the body.
      const limit = setup.BottomMargin - clearance;
      if (limit < 0) {
        skipped++;
        continue;
      }
      const distance = Math.min(configured, limit);
      if (setup.FooterDistance - distance > 0.05) {
        setup.FooterDistance = distance;
        adjusted++;
      }
    }
    return {landscape, adjusted, skipped};
  });
  if (!result.ok) return;
  const {landscape, adjusted, skipped} = result.value;
  if (!landscape) {
    alert('当前文档没有横向节。');
    return;
  }
  const message = adjusted ? '已下移 ' + adjusted + ' 个横向节的页脚。' :
    '已检查 ' + landscape + ' 个横向节，调整了 0 个。';
  alert(skipped ? message + '\n有 ' + skipped + ' 个横向节的下边距不足 ' +
    landscapeFooterClearance + ' 毫米，已跳过。' : message);
}

function bodySelection(app) {
  const range = app.Selection.Range;
  if (range.StoryType !== word.mainText) {
    throw new Error('请在文档正文中放置光标或选择内容。');
  }
  return range;
}

function paragraphsAtSelection(app) {
  const picked = bodySelection(app);
  const paragraphs = picked.Paragraphs;
  const first = paragraphs.Item(1).Range;
  let last = paragraphs.Item(paragraphs.Count).Range;
  if (paragraphs.Count > 1 && last.Start === picked.End) {
    last = paragraphs.Item(paragraphs.Count - 1).Range;
  }
  return {first, last};
}

function selectedParagraphRange(app) {
  const {first, last} = paragraphsAtSelection(app);
  const range = first.Duplicate;
  range.SetRange(first.Start, last.End);
  return range;
}

function selectedCharacters(app) {
  const selected = bodySelection(app);
  return selected.Start === selected.End ? selectedParagraphRange(app) : selected.Duplicate;
}

function availableFonts(app) {
  const result = new Map();
  const names = app.FontNames;
  const count = names.Count;
  for (let index = 1; index <= count; index++) {
    const name = names.Item(index);
    if (typeof name === 'string') result.set(name.toLowerCase(), name);
  }
  return result;
}

function effectiveFont(installed, family, preferred) {
  for (const name of [preferred, ...fontChoices[family]]) {
    if (name && installed.has(name.toLowerCase())) return installed.get(name.toLowerCase());
  }
  return preferred || fontChoices[family][0];
}

function writeFont(font, name, size, resetStyle, bold = false) {
  font.Name = 'Times New Roman';
  font.NameFarEast = name;
  font.Size = size;
  if (resetStyle) {
    font.NameAscii = 'Times New Roman';
    font.NameOther = 'Times New Roman';
    font.Color = 0;
    font.Bold = bold;
    font.Italic = false;
  }
}

function presetFormat(preset, identity, installed, overrides) {
  const override = overrides[identity] || {};
  return {
    name: !override.font && preset.defaultFont
      ? preset.defaultFont
      : effectiveFont(installed, preset.family, override.font),
    size: override.size || preset.size,
  };
}

function configureParagraph(form, identity, preset, options = currentLayout()) {
  const title = identity === 'gongwenTitle';
  const heading = !!preset.number;
  form.Alignment = title ? word.alignCenter : word.alignJustify;
  form.CharacterUnitLeftIndent = 0;
  form.CharacterUnitRightIndent = 0;
  form.LeftIndent = 0;
  form.RightIndent = 0;
  form.CharacterUnitFirstLineIndent = title ? 0 : 2;
  if (title || options.fixed) setFixedSpacing(form, title ? titleSpacing : options.spacing);
  form.KeepWithNext = title || heading;
  if (form.OutlineLevel !== preset.outline) {
    // Built-in Heading styles may own the outline level.
    try { form.OutlineLevel = preset.outline; } catch (_error) {}
  }
}

function ApplyGongwenIndent() {
  runEdit('首行缩进', (app) => {
    selectedParagraphRange(app).ParagraphFormat.CharacterUnitFirstLineIndent = 2;
  });
}
function TopAlignGongwenParagraph() {
  runEdit('段落顶格', (app) => {
    const form = selectedParagraphRange(app).ParagraphFormat;
    form.FirstLineIndent = 0;
    form.LeftIndent = 0;
    form.CharacterUnitLeftIndent = 0;
    form.CharacterUnitFirstLineIndent = 0;
  });
}
function RemoveGongwenHeaderLine() {
  runEdit('删除页眉横线', (_app, doc) => {
    for (let i = 1; i <= doc.Sections.Count; i++) {
      const section = doc.Sections.Item(i);
      for (const kind of [1, 2, 3]) {
        const header = section.Headers.Item(kind);
        if (header.Exists) header.Range.ParagraphFormat.Borders.Item(word.borderBottom).LineStyle = 0;
      }
    }
  });
}

function ApplyGongwenRedLine() {
  runEdit('插入红线', (app) => {
    const {last} = paragraphsAtSelection(app);
    if (last.Information(word.withinTable)) throw new Error('请把光标移到表格外的段落。');
    const border = last.ParagraphFormat.Borders.Item(word.borderBottom);
    border.LineStyle = word.borderSingle;
    border.LineWidth = word.borderWidth225pt;
    border.Color = word.red;
  });
}

function OpenGongwenDialog(control) {
  const modes = {
    gongwenPageSettings: 'layout', gongwenNumberStart: 'number', gongwenFontSettings: 'fonts',
    gongwenTitleFont: 'title', gongwenFontCustom: 'replace',
    gongwenPictureSizeSettings: 'picture-size', gongwenPictureBorderSettings: 'picture-border',
  };
  const mode = modes[control.Id];
  if (!mode) return;
  const base = new URL('dialog.html', document.location.href);
  base.hash = mode;
  let height = 510;
  if (mode === 'layout') height = 670;
  else if (mode.startsWith('picture-')) height = 340;
  else if (['number', 'title', 'replace'].includes(mode)) height = 285;
  getApp().ShowDialog(base.href, '公文排版', 480, height, true);
}
