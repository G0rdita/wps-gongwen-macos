'use strict';

const bodyHeadingPrefixes = [
  /^\s*(?:[一二三四五六七八九十百〇零]+[、．]|第[一二三四五六七八九十百〇零\d]+[编章节条部分篇][ \t　、：:]?)\s*/,
  /^\s*[（(][一二三四五六七八九十百〇零]{1,6}[）)]\s*/,
  /^\s*[0-9０-９]{1,3}[.．、](?![0-9０-９])\s*/,
  /^\s*[（(][0-9０-９]{1,6}[）)]\s*/,
];
const bodyTitleEnding = /(?:方案|通知|报告|汇报|请示|意见|办法|纪要|通报|决定|公告|讲话|工作计划|工作总结)(?:[（(][^)）]{1,16}[）)])?$/;
const protectedBodyStyle = /^(?:副标题|Subtitle|目录(?:\s*\d+|标题)?|TOC(?:\s*\d+| Heading)?|题注|Caption)$/i;
const bodyTitleStyle = /^(?:公文·公文大标题|标题|Title)$/i;
const standaloneBodyLabel = /^(?:附件[：:]?$|附件[：:]\s*\S|抄送[：:]|印发[：:]|图\s*\d+\s|表\s*\d+\s)/;

function bodyHeadingMarker(text) {
  for (let index = 0; index < bodyHeadingPrefixes.length; index++) {
    const match = bodyHeadingPrefixes[index].exec(text);
    if (match) return {level: index + 1, length: match[0].length};
  }
  return null;
}

function bodyLineRole(text, context) {
  const line = text.trim();
  if (standaloneBodyLabel.test(line)) return {protect: true};
  if (context.title) return {heading: 'gongwenTitle'};
  const marker = bodyHeadingMarker(text);
  const level = marker?.level || context.listLevel || context.outline;
  if (!level) return {};
  const length = marker?.length || 0;
  const identity = 'gongwenHeading' + level;
  const lead = /^[^。！？；\v]{1,30}[。！？]/.exec(text.slice(length));
  if (lead && (marker || context.boldLead) && text.slice(length + lead[0].length).trim()) {
    return {lead: length + lead[0].length, leadStyle: identity};
  }
  return (line.length <= 56 && !/[。！？；]/.test(line)) || (context.outline && !marker)
    ? {heading: identity}
    : {lead: length};
}

function bodyParagraphPlan(text, context, canSplit) {
  let offset = 0;
  const lines = text.split('\v').map((line, index) => {
    const start = offset;
    offset += line.length + 1;
    return {start, end: offset - 1, ...bodyLineRole(line, index === 0 ? context : {})};
  });
  if (!canSplit) return {breaks: [], groups: [{...lines[0], end: text.length}]};
  const breaks = [];
  const groups = [{...lines[0]}];
  for (let index = 1; index < lines.length; index++) {
    const line = lines[index];
    const previous = lines[index - 1];
    if (previous.heading || previous.protect || line.heading || line.protect || line.lead || line.leadStyle) {
      breaks.push(line.start - 1);
      groups.push({...line});
    } else {
      groups[groups.length - 1].end = line.end;
    }
  }
  return {breaks, groups};
}

function OrganizeGongwenBody() {
  return runEdit('全文整理正文', (app, doc) => {
    const installed = availableFonts(app);
    const overrides = getSetting(fontSettingsKey, {});
    const formats = new Map(Object.entries(presets).map(([id, preset]) => [
      id, presetFormat(preset, id, installed, overrides),
    ]));
    // The fixed-spacing switch in Page Setup only governs the separate Apply Layout command.
    const options = {...currentLayout(), fixed: true};
    const anchors = [];
    for (let index = 1; index <= doc.Shapes.Count; index++) {
      const anchor = doc.Shapes.Item(index).Anchor;
      if (anchor.StoryType === word.mainText) anchors.push(anchor.Start);
    }

    const paragraphs = doc.Content.Paragraphs;
    const changes = [];
    let first = true;
    for (let index = 1; index <= paragraphs.Count; index++) {
      const paragraph = paragraphs.Item(index);
      const range = paragraph.Range;
      const start = range.Start;
      const raw = range.Text;
      const text = raw.replace(/\r$/, '');
      if (!text.trim()) continue;
      const firstParagraph = first;
      first = false;
      const form = range.ParagraphFormat;
      const style = paragraph.Style;
      const name = typeof style === 'string' ? style : style?.NameLocal || '';
      if (raw.length !== range.End - start || protectedBodyStyle.test(name) ||
          range.Information(word.withinTable) || range.InlineShapes.Count || range.Fields.Count ||
          /[\f\u0007]/.test(text) || anchors.some(position => position >= start && position < range.End)) continue;

      const list = range.ListFormat;
      const numbered = list.ListType > 0;
      const listLevel = numbered ? bodyHeadingMarker(list.ListString || '')?.level : undefined;
      const outline = form.OutlineLevel >= 1 && form.OutlineLevel <= 4 ? form.OutlineLevel : undefined;
      const firstLine = text.split('\v', 1)[0].trim();
      const size = firstParagraph && firstLine ? doc.Range(start, start + 1).Font.Size : 0;
      const title = !numbered && (bodyTitleStyle.test(name) ||
        (firstParagraph && firstLine.length <= 110 && !/[。！？；]/.test(firstLine) &&
         !bodyHeadingMarker(firstLine) && (bodyTitleEnding.test(firstLine) || (size >= 19 && size < 100))));
      if (!title && !outline && !numbered && text.length <= 70 &&
          (form.Alignment === word.alignCenter || form.Alignment === 2) && !bodyHeadingMarker(text)) continue;

      const lead = numbered ? /^\s*[^。！？；\v]{1,30}[。！？]/.exec(text) : null;
      const boldLead = lead && [true, -1].includes(doc.Range(start, start + lead[0].length).Font.Bold);
      const plan = bodyParagraphPlan(text, {title, outline, listLevel, boldLead}, !numbered);
      if (plan.breaks.some(offset => doc.Range(start + offset, start + offset + 1).Text !== '\v')) continue;
      if (plan.groups.some(group => !group.protect && text.slice(group.start, group.end).trim())) {
        changes.push({start, text, numbered, ...plan});
      }
    }

    // A soft break and a paragraph mark each occupy one document character.
    for (const change of changes) {
      for (const offset of change.breaks) {
        const at = change.start + offset;
        doc.Range(at, at + 1).InsertParagraph();
      }
    }
    for (const change of changes) {
      for (const group of change.groups) {
        if (group.protect || !change.text.slice(group.start, group.end).trim()) continue;
        const identity = group.heading || 'gongwenBody';
        const preset = presets[identity];
        const start = change.start + group.start;
        const end = change.start + group.end;
        const prefixEnd = start + (group.lead || 0);
        if (group.leadStyle) {
          const lead = formats.get(group.leadStyle);
          writeFont(doc.Range(start, prefixEnd).Font, lead.name, lead.size, true, presets[group.leadStyle].bold);
        }
        const range = doc.Range(group.heading ? start : prefixEnd, end);
        const format = formats.get(identity);
        writeFont(range.Font, format.name, format.size, !!group.heading, preset.bold);
        if (!group.heading) range.Font.Color = 0;
        if (change.numbered) {
          // Keep automatic list identity, value and indentation.
          setFixedSpacing(range.ParagraphFormat, options.spacing);
          if (group.heading) range.ParagraphFormat.KeepWithNext = true;
        } else {
          configureParagraph(range.ParagraphFormat, identity, preset, options);
        }
      }
    }
  });
}
