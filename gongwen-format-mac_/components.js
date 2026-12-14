'use strict';

const componentFiles = {
  gongwenHeadSingle: 'single', gongwenHeadJoint: 'joint', gongwenLetterTop: 'letter-top',
  gongwenLetterBottom: 'letter-bottom', gongwenBinding: 'binding',
};

function InsertGongwenComponent(control) {
  runEdit('插入公文部件', (app) => {
    const selection = bodySelection(app);
    if (selection.Information(word.withinTable)) throw new Error('请在表格外插入公文部件。');
    const filename = componentFiles[control.Id] + '.docx';
    const url = new URL('components/' + filename, document.location.href);
    if (url.protocol !== 'file:') throw new Error('请使用本机安装的公文排版加载项。');
    const point = selection.Duplicate;
    point.Collapse(word.collapseEnd);
    point.InsertFile(decodeURIComponent(url.pathname), null, false, false, false);
  });
}

function InsertGongwenImprint(control) {
  const rows = control.Id === 'gongwenImprintDouble' ? 2 : 1;
  runEdit('插入版记', (app, doc) => {
    const point = bodySelection(app).Duplicate;
    if (point.Information(word.withinTable)) throw new Error('请在表格外插入版记。');
    point.Collapse(word.collapseEnd);
    const table = doc.Tables.Add(point, rows, 1);
    table.Borders.Enable = false;
    const borders = table.Borders;
    for (const kind of [word.borderTop, word.borderBottom]) {
      const border = borders.Item(kind);
      border.LineStyle = word.borderSingle;
      border.LineWidth = word.borderWidth100pt;
    }
    if (rows > 1) {
      const separator = borders.Item(word.borderHorizontal);
      separator.LineStyle = word.borderSingle;
      separator.LineWidth = word.borderWidth075pt;
    }
    table.Rows.Height = 28.5;
    table.Rows.Alignment = 0;
    const paper = table.Range.Sections.Item(1).PageSetup;
    table.PreferredWidthType = 3;
    table.PreferredWidth = paper.PageWidth - paper.LeftMargin - paper.RightMargin;
    table.Range.Cells.VerticalAlignment = 1;
    writeFont(table.Range.Font, effectiveFont(availableFonts(app), 'fang'), 14, false);
    table.Cell(1, 1).Range.Select();
  });
}

function InsertGongwenLandscape() {
  runEdit('插入横页', (app, doc) => {
    const {last} = paragraphsAtSelection(app);
    if (last.Information(word.withinTable)) throw new Error('请在表格外插入横页。');
    const original = last.Sections.Item(1).PageSetup.Orientation;
    // Put the landscape page after the selected paragraph, then resume the original orientation.
    const position = Math.min(last.End, doc.Content.End - 1);
    const point = doc.Range(position, position);
    point.InsertBreak(2);
    const blank = doc.Range(position + 1, position + 1);
    blank.InsertBreak(2);
    const insertAt = doc.Range(position + 1, position + 1);
    const tail = doc.Range(position + 2, position + 2);
    const setup = insertAt.Sections.Item(1).PageSetup;
    setup.Orientation = word.landscape;
    tail.Sections.Item(1).PageSetup.Orientation = original;
    configurePageSetup(setup, currentLayout());
    insertAt.Select();
  });
}

function insertText(app, doc, text) {
  const range = bodySelection(app).Duplicate;
  range.Collapse(word.collapseEnd);
  const at = range.Start;
  range.InsertAfter(text);
  doc.Range(at + text.length, at + text.length).Select();
}

function InsertGongwenDate() {
  runEdit('插入日期', (app, doc) => {
    const now = new Date();
    insertText(app, doc, now.getFullYear() + '年' + (now.getMonth() + 1) + '月' + now.getDate() + '日');
  });
}

const symbols = Array.from('㎡‰℃·、～＋－×÷①②③④⑤⑥⑦⑧⑨⑩□★').concat(
  ['m³', '……', '——', '〔〕', '《》', '〈〉'],
);

function InsertGongwenSymbol(control) {
  const symbol = symbols[Number(control.Id.replace('gongwenSymbol', ''))];
  if (symbol !== undefined) runEdit('插入符号', (app, doc) => insertText(app, doc, symbol));
}

function CircleGongwenNumber() {
  runEdit('转换带圈序号', (app, doc) => {
    const selection = bodySelection(app).Duplicate;
    const raw = selection.Text;
    const match = /^(\s*)([1-9]|1[0-9]|20)(\s*)$/.exec(raw);
    if (!match || !raw.trim() || /[\r\n]/.test(raw)) throw new Error('请选择一个 1 到 20 的整数。');
    const at = selection.Start + match[1].length;
    doc.Range(at, at + match[2].length).Text = String.fromCodePoint(0x245f + Number(match[2]));
  });
}

function InsertGongwenStamp(control) {
  const linked = control.Id === 'gongwenStampLink';
  runEdit(linked ? '链接公章图片' : '嵌入公章图片', (app) => {
    const point = bodySelection(app).Duplicate;
    point.Collapse(word.collapseEnd);
    const picker = app.FileDialog(3);
    picker.AllowMultiSelect = false;
    picker.Title = '选择已有的公章图片';
    if (picker.Show() !== -1) return;
    const picked = picker.SelectedItems.Item(1);
    if (!/\.(png|jpe?g|gif|tiff?|bmp|webp)$/i.test(picked)) {
      throw new Error('请选择 PNG、JPEG、GIF、TIFF、BMP 或 WebP 图片。');
    }
    const photo = point.InlineShapes.AddPicture(picked, linked, !linked, point);
    const shape = photo.ConvertToShape();
    shape.WrapFormat.Type = 6;
  });
}
