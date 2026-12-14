'use strict';

function makeNumbering(doc, preset, start, format) {
  const template = doc.ListTemplates.Add(false);
  const level = template.ListLevels.Item(1);
  level.NumberStyle = preset.outline <= 2 ? 39 : 0;
  level.NumberFormat = preset.number;
  level.StartAt = start;
  level.TrailingCharacter = 2;
  level.NumberPosition = 0;
  level.TextPosition = 0;
  writeFont(level.Font, format.name, format.size, true, preset.bold);
  return template;
}

const headingNumberPrefixes = [
  /^[ \t　]*([零〇一二两三四五六七八九十百千]{1,9})[、．][ \t　]*/,
  /^[ \t　]*[（(]([零〇一二两三四五六七八九十百千]{1,9})[）)][ \t　]*/,
  /^[ \t　]*([0-9０-９]{1,4})[.．、](?![0-9０-９])[ \t　]*/,
  /^[ \t　]*[（(]([0-9０-９]{1,4})[）)][ \t　]*/,
];
const chineseNumberDigits = {'零': 0, '〇': 0, '一': 1, '二': 2, '两': 2, '三': 3,
  '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9};
const chineseNumberUnits = {'十': 10, '百': 100, '千': 1000};

function headingNumberValue(text) {
  const digits = text.normalize('NFKC');
  if (/^\d+$/.test(digits)) return Number(digits);
  if (!/[十百千]/.test(digits)) return Number(Array.from(digits, digit => chineseNumberDigits[digit]).join(''));
  let total = 0;
  let digit;
  let lastUnit = 10000;
  for (const character of digits) {
    const unit = chineseNumberUnits[character];
    if (!unit) {
      digit = chineseNumberDigits[character];
      continue;
    }
    if (unit >= lastUnit) return 0;
    total += (digit ?? 1) * unit;
    digit = undefined;
    lastUnit = unit;
  }
  return total + (digit ?? 0);
}

function manualHeadingNumber(text) {
  for (let index = 0; index < headingNumberPrefixes.length; index++) {
    const match = headingNumberPrefixes[index].exec(text);
    if (!match) continue;
    const value = headingNumberValue(match[1]);
    return value > 0 ? {level: index + 1, prefix: match[0], value} : null;
  }
  return null;
}

function previousHeadingNumber(doc, range, outline) {
  const start = doc.Content.Start;
  if (range.Start <= start) return null;
  const paragraphs = doc.Range(start, range.Start).Paragraphs;
  for (let index = paragraphs.Count; index >= 1; index--) {
    const previous = paragraphs.Item(index).Range;
    if (previous.Start >= range.Start || previous.Information(word.withinTable)) continue;
    const manual = manualHeadingNumber(previous.Text);
    const list = previous.ListFormat;
    const numbered = [3, 4].includes(list.ListType) && list.ListValue > 0;
    const native = numbered ? manualHeadingNumber(list.ListString || '') : null;
    const level = manual?.level || native?.level || previous.ParagraphFormat.OutlineLevel;
    if (level < outline) break;
    if (level !== outline) continue;
    if (manual) return {value: manual.value};
    if (numbered) return {value: list.ListValue, list};
  }
  return null;
}

function applyHeadingNumber(doc, range, preset, format, start, continueExact = false) {
  const previous = start === undefined || continueExact ? previousHeadingNumber(doc, range, preset.outline) : null;
  const firstNumber = start ?? (previous ? previous.value + 1 : 1);
  const previousList = previous?.list;
  if (previousList && previous.value + 1 === firstNumber && previousList.ListLevelNumber === 1) {
    try {
      const template = previousList.ListTemplate;
      if (template && !template.OutlineNumbered) {
        const level = template.ListLevels.Item(1);
        if (level.NumberFormat === preset.number && level.NumberStyle === (preset.outline <= 2 ? 39 : 0) &&
            level.Font.NameFarEast === format.name && level.Font.Size === format.size) {
          range.ListFormat.ApplyListTemplate(template, true, 2, 1);
          if (range.ListFormat.ListValue === firstNumber) return;
        }
      }
    } catch (_error) { /* Imported lists can expose the numeric value without a reusable template. */ }
  }
  range.ListFormat.ApplyListTemplate(makeNumbering(doc, preset, firstNumber, format), false, 2, 1);
}

function applyHeading(identity, start) {
  const preset = presets[identity];
  if (!preset) return {ok: false};
  return runEdit('套用' + preset.label, (app, doc) => {
    const range = selectedParagraphRange(app);
    const format = presetFormat(preset, identity, availableFonts(app), getSetting(fontSettingsKey, {}));
    if (!preset.number) {
      if (identity === 'gongwenBody') range.ListFormat.RemoveNumbers(3);
      writeFont(range.Font, format.name, format.size, true, preset.bold);
      configureParagraph(range.ParagraphFormat, identity, preset);
      return;
    }

    const paragraphs = range.Paragraphs;
    let next = start;
    for (let index = 1; index <= paragraphs.Count; index++) {
      const target = paragraphs.Item(index).Range;
      if (target.Start >= range.End) break;
      const manual = manualHeadingNumber(target.Text);
      const list = target.ListFormat;
      if (manual) {
        if (list.ListType > 1) list.RemoveNumbers(1);
      } else {
        const native = [3, 4].includes(list.ListType) && list.ListValue > 0;
        const level = native ? manualHeadingNumber(list.ListString || '')?.level : null;
        if (next !== undefined || !native || (level || target.ParagraphFormat.OutlineLevel) !== preset.outline) {
          applyHeadingNumber(doc, target, preset, format, next, next !== start);
          if (next !== undefined) next++;
        }
      }
      writeFont(target.Font, format.name, format.size, true, preset.bold);
      configureParagraph(target.ParagraphFormat, identity, preset);
    }
  });
}

function ApplyGongwenParagraph(control) { return applyHeading(control.Id); }

function ConvertGongwenManualNumbers() {
  return runEdit('手写编号转自动编号', (app, doc) => {
    const selected = selectedParagraphRange(app);
    const targets = [];
    const paragraphs = selected.Paragraphs;
    for (let index = 1; index <= paragraphs.Count; index++) {
      const range = paragraphs.Item(index).Range;
      if (range.Start >= selected.End) break;
      const text = range.Text;
      const number = manualHeadingNumber(text);
      if (!number || !text.slice(number.prefix.length).trim() || text.length !== range.End - range.Start) continue;
      targets.push({start: range.Start, end: range.End, ...number});
    }

    const fonts = availableFonts(app);
    const overrides = getSetting(fontSettingsKey, {});
    let removed = 0;
    let skipped = 0;
    for (const target of targets) {
      const start = target.start - removed;
      const range = doc.Range(start, target.end - removed);
      const prefix = doc.Range(start, start + target.prefix.length);
      if (prefix.Text !== target.prefix || prefix.Fields.Count) {
        skipped++;
        continue;
      }

      const identity = 'gongwenHeading' + target.level;
      const preset = presets[identity];
      const list = range.ListFormat;
      const existing = list.ListType > 1;
      const format = presetFormat(preset, identity, fonts, overrides);
      const left = range.ParagraphFormat.LeftIndent;
      const firstLine = range.ParagraphFormat.FirstLineIndent;
      if (list.ListValue !== target.value || manualHeadingNumber(list.ListString || '')?.level !== target.level) {
        applyHeadingNumber(doc, range, preset, format, target.value, true);
      }

      // Keep the original marker until WPS reports the requested native list value.
      if (![3, 4].includes(range.ListFormat.ListType) || range.ListFormat.ListValue !== target.value) {
        if (!existing && range.ListFormat.ListType > 1) range.ListFormat.RemoveNumbers(1);
        skipped++;
        continue;
      }
      const endBefore = doc.Content.End;
      prefix.Delete();
      const deleted = endBefore - doc.Content.End;
      removed += deleted;
      const form = doc.Range(start, target.end - removed).ParagraphFormat;
      form.LeftIndent = left;
      form.FirstLineIndent = firstLine;
    }
    if (skipped) throw new Error('有 ' + skipped + ' 处编号未能转换，已保留对应的手写编号。');
  });
}
