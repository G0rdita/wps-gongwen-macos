'use strict';

const ui = Object.fromEntries(['title','intro','form','fields','message','reset','close','apply']
  .map((id) => [id, document.getElementById(id)]));
const key = location.hash.slice(1);
const inputs = {};
let submitStep;

window.gongwenDialogError = (message) => { ui.message.textContent = message; };
function setDescription(title, intro, submit = '应用') {
  ui.title.textContent = title;
  ui.intro.textContent = intro;
  ui.apply.textContent = submit;
}
function field(label, input, scope = ui.fields) {
  const row = document.createElement('label');
  row.append(label, input);
  scope.append(row);
  return row;
}
function numberField(label, name, value, min, max, step = 1, scope) {
  const input = document.createElement('input');
  Object.assign(input, {type: 'number', value, min, max, step, required: true});
  input.setAttribute('aria-label', label);
  if (scope) scope.append(input);
  else field(label, input);
  inputs[name] = input;
}
function toggleField(label, name, on, wide = false) {
  const input = document.createElement('input');
  input.type = 'checkbox';
  input.checked = on;
  const row = field('', input);
  row.className = wide ? 'check wide' : 'check';
  row.append(label);
  inputs[name] = input;
}
function fontPicker(selected = '') {
  const picker = document.createElement('select');
  picker.add(new Option(selected ? '按可用字体自动选择' : '请选择字体', ''));
  const names = [...availableFonts(getApp()).values()].sort((a, b) => a.localeCompare(b, 'zh-CN'));
  for (const name of names) picker.add(new Option(name, name));
  if (selected && !names.includes(selected)) picker.add(new Option(selected, selected));
  picker.value = selected;
  return picker;
}
function closeDialog() { window.close(); }
function applyLayoutForm() {
  setDescription('页面设置', '按各节原有方向应用 A4 版式。边距、页眉、页脚和装订线以毫米为单位。', '保存并应用');
  const config = currentLayout();
  numberField('纵向上边距', 'top', config.top, 5, 100, 0.1);
  numberField('横向上边距', 'landscapeTop', config.landscapeTop, 5, 100, 0.1);
  numberField('纵向下边距', 'bottom', config.bottom, 5, 100, 0.1);
  numberField('横向下边距', 'landscapeBottom', config.landscapeBottom, 5, 100, 0.1);
  numberField('纵向左边距', 'left', config.left, 5, 100, 0.1);
  numberField('横向左边距', 'landscapeLeft', config.landscapeLeft, 5, 100, 0.1);
  numberField('纵向右边距', 'right', config.right, 5, 100, 0.1);
  numberField('横向右边距', 'landscapeRight', config.landscapeRight, 5, 100, 0.1);
  numberField('纵向页脚距底端', 'footer', config.footer, 0, 100, 0.1);
  numberField('横向页脚距底端', 'landscapeFooter', config.landscapeFooter, 0, 100, 0.1);
  numberField('页眉距顶端', 'header', config.header, 0, 100, 0.1);
  numberField('装订线', 'gutter', config.gutter, 0, 30, 0.1);
  toggleField('设置正文固定行距', 'fixed', config.fixed);
  numberField('正文行距（磅）', 'spacing', config.spacing, 8, 80, 0.1);
  toggleField('指定行数和字数', 'grid', config.grid);
  toggleField('随文档嵌入用到的字体', 'embed', config.embed);
  numberField('每页行数', 'lines', config.lines, 5, 80);
  numberField('每行字数', 'characters', config.characters, 5, 90);
  const updateFields = () => {
    inputs.spacing.disabled = !inputs.fixed.checked;
    inputs.lines.disabled = inputs.characters.disabled = !inputs.grid.checked;
  };
  inputs.fixed.addEventListener('change', updateFields);
  inputs.grid.addEventListener('change', updateFields);
  updateFields();
  ui.reset.hidden = false;
  ui.reset.addEventListener('click', () => {
    for (const [name, input] of Object.entries(inputs)) {
      if (input.type === 'checkbox') input.checked = layoutDefaults[name];
      else input.value = layoutDefaults[name];
    }
    updateFields();
  });
  submitStep = () => {
    const settings = Object.fromEntries(Object.entries(inputs).map(([key, input]) =>
      [key, input.type === 'checkbox' ? input.checked : input.valueAsNumber]));
    const applied = applyPageLayout(settings);
    if (applied.ok) setSetting(layoutSettingsKey, settings);
    return applied.ok;
  };
}
function applyNumberForm() {
  setDescription('标题起始编号', '设置没有手写编号的当前段落或所选段落的自动起始编号。');
  const levels = document.createElement('select');
  for (const [id, preset] of Object.entries(presets)) {
    if (preset.number) levels.add(new Option(preset.label, id));
  }
  field('标题级别', levels);
  numberField('起始编号', 'start', 1, 1, 999);
  submitStep = () => applyHeading(levels.value, inputs.start.valueAsNumber).ok;
}
function applyFontsForm() {
  setDescription('公文字体及字号', '设置后用于之后套用的格式和新生成的公文样式。', '保存设置');
  const saved = getSetting(fontSettingsKey, {});
  const fonts = availableFonts(getApp());
  const installed = [...fonts.values()].sort((a,b) => a.localeCompare(b, 'zh-CN'));
  const fontInputs = {};
  for (const [id, preset] of Object.entries(presets)) {
    const row = document.createElement('div');
    row.className = 'wide font-row';
    const label = document.createElement('span');
    label.textContent = preset.label;
    const chosen = saved[id] || {};
    const picker = document.createElement('select');
    picker.setAttribute('aria-label', preset.label + '字体');
    const defaultFont = presetFormat(preset, id, fonts, {}).name;
    picker.add(new Option((preset.defaultFont ? '默认 · ' : '自动 · ') + defaultFont, ''));
    for (const name of installed) picker.add(new Option(name, name));
    if (chosen.font && !fonts.has(chosen.font.toLowerCase())) picker.add(new Option(chosen.font, chosen.font));
    picker.value = chosen.font || '';
    row.append(label, picker);
    numberField(preset.label + '字号', id, chosen.size || preset.size, 6, 96, 0.5, row);
    ui.fields.append(row);
    fontInputs[id] = picker;
  }
  ui.reset.hidden = false;
  ui.reset.addEventListener('click', () => {
    for (const [id,preset] of Object.entries(presets)) {
      fontInputs[id].value = '';
      inputs[id].value = preset.size;
    }
  });
  submitStep = () => {
    const settings = Object.fromEntries(Object.entries(presets)
      .map(([id]) => [id, {font: fontInputs[id].value, size: inputs[id].valueAsNumber}]));
    setSetting(fontSettingsKey, settings);
    return true;
  };
}
function applyTitleFontForm() {
  setDescription('二号标题字体', '用所选字体将当前段落或所选段落设为二号居中标题。');
  const picker = fontPicker(effectiveFont(availableFonts(getApp()), 'title'));
  field('标题字体', picker).className = 'wide';
  submitStep = () => runEdit('设置二号标题', (app) => {
    const range = selectedParagraphRange(app);
    writeFont(range.Font, picker.value || effectiveFont(availableFonts(app), 'title'), 22, true);
    configureParagraph(range.ParagraphFormat, 'gongwenTitle', presets.gongwenTitle);
  }).ok;
}
function applyReplacementForm() {
  setDescription('指定字体替换', '替换当前选区中的字体。未选中文字时，可以确认后替换全文。');
  const original = fontPicker(), replacement = fontPicker();
  original.required = replacement.required = true;
  field('原字体', original).className = 'wide';
  field('替换为', replacement).className = 'wide';
  submitStep = () => replaceFont(original.value, replacement.value).ok;
}
function pictureScopeField(includeSelected) {
  const picker = document.createElement('select');
  picker.add(new Option('只保存设置', 'save'));
  if (includeSelected) picker.add(new Option('应用到所选图片', 'selected'));
  picker.add(new Option('应用到全文图片', 'all'));
  field('使用范围', picker).className = 'wide';
  picker.addEventListener('change', () => {
    ui.apply.textContent = picker.value === 'save' ? '保存设置' : '保存并应用';
  });
  return picker;
}
function pictureSizeForm() {
  setDescription('图片尺寸设置', '尺寸以厘米为单位。锁定比例时，按宽度等比例缩放。', '保存设置');
  const settings = getSetting('picture-size-v2', pictureSizeDefaults);
  numberField('宽度（厘米）', 'width', settings.width, 0.1, 50, 0.1);
  numberField('高度（厘米）', 'height', settings.height, 0.1, 50, 0.1);
  toggleField('保持纵横比', 'lock', settings.lock, true);
  const update = () => { inputs.height.disabled = inputs.lock.checked; };
  inputs.lock.addEventListener('change', update);
  update();
  const scope = pictureScopeField(false);
  submitStep = () => {
    const size = {width: inputs.width.valueAsNumber, height: inputs.height.valueAsNumber || pictureSizeDefaults.height, lock: inputs.lock.checked};
    if (scope.value !== 'save' && !applyGongwenPictureSize(size, scope.value).ok) return false;
    setSetting('picture-size-v2', size);
    return true;
  };
}
function pictureBorderForm() {
  setDescription('图片边框设置', '默认使用黑色 1 磅。可保存自己的颜色和粗细。', '保存设置');
  const settings = getSetting('picture-border-v2', pictureBorderDefaults);
  const color = document.createElement('input');
  color.type = 'color';
  color.value = settings.color;
  field('边框颜色', color);
  numberField('边框粗细（磅）', 'weight', settings.weight, 0.25, 12, 0.25);
  const scope = pictureScopeField(true);
  ui.reset.hidden = false;
  ui.reset.addEventListener('click', () => {
    color.value = pictureBorderDefaults.color;
    inputs.weight.value = pictureBorderDefaults.weight;
  });
  submitStep = () => {
    const border = {color: color.value, weight: inputs.weight.valueAsNumber};
    if (scope.value !== 'save' && !applyGongwenPictureBorder(border, scope.value).ok) return false;
    setSetting('picture-border-v2', border);
    return true;
  };
}
const forms = {layout:applyLayoutForm, number:applyNumberForm, fonts:applyFontsForm, title:applyTitleFontForm,
  replace:applyReplacementForm, 'picture-size':pictureSizeForm, 'picture-border':pictureBorderForm};
ui.close.addEventListener('click', closeDialog);
ui.form.addEventListener('submit', (event) => {
  event.preventDefault();
  ui.message.textContent = '';
  try { if (submitStep && submitStep()) closeDialog(); }
  catch (err) { window.gongwenDialogError(err.message || err); }
});
if (forms[key]) {
  try { forms[key](); }
  catch (err) { window.gongwenDialogError(err.message || err); }
}
