'use strict';

const pictureSizeDefaults = {width: 12, height: 8, lock: true};
const pictureBorderDefaults = {color: '#000000', weight: 1};
const inlinePictureTypes = [3, 4];
const floatingPictureTypes = [11, 13, 28, 29];

function isImageGroup(shape) {
  if (floatingPictureTypes.includes(shape.Type)) return true;
  if (shape.Type !== 6) return false;
  const members = shape.GroupItems;
  if (!members.Count) return false;
  for (let i = 1; i <= members.Count; i++) {
    if (!isImageGroup(members.Item(i))) return false;
  }
  return true;
}

function collectImages(collection, images, floating, center = false) {
  const types = floating ? floatingPictureTypes : inlinePictureTypes;
  for (let i = 1; i <= collection.Count; i++) {
    const item = collection.Item(i);
    if (types.includes(item.Type)) images.push(item);
    else if (floating && item.Type === 6) {
      if (!center) collectImages(item.GroupItems, images, true);
      else if (isImageGroup(item)) images.push(item);
    }
  }
}

function selectedGongwenPictures(app) {
  const selection = app.Selection;
  const images = [];
  // Anchored objects must be explicitly selected in shape mode.
  const floating = selection.Type === 8;
  collectImages(floating ? selection.ShapeRange : selection.InlineShapes, images, floating);
  return images;
}

function collectStoryImages(range, images, center) {
  collectImages(range.InlineShapes, images, false);
  collectImages(range.ShapeRange, images, true, center);
}

function allGongwenPictures(doc, center = false) {
  const images = [];
  collectImages(doc.InlineShapes, images, false);
  collectImages(doc.Shapes, images, true, center);

  for (let index = 1; index <= doc.Sections.Count; index++) {
    const section = doc.Sections.Item(index);
    for (const collection of [section.Headers, section.Footers]) {
      for (const kind of [1, 2, 3]) {
        const story = collection.Item(kind);
        if (story.Exists && (index === 1 || !story.LinkToPrevious)) {
          collectStoryImages(story.Range, images, center);
        }
      }
    }
  }

  // The other stories cover notes, annotations and text frames.
  const stories = doc.StoryRanges;
  if (stories) {
    for (const kind of [2, 3, 4, 5, 12, 13, 14, 15, 16, 17]) {
      let story;
      try { story = stories.Item(kind); } catch (_error) { continue; }
      const visited = new Set();
      while (story) {
        const key = story.Start + ':' + story.End;
        if (visited.has(key)) break;
        visited.add(key);
        collectStoryImages(story, images, center);
        story = story.NextStoryRange;
      }
    }
  }
  return images;
}

function getPictures(app, doc, scope) {
  const all = scope === 'all';
  const images = all ? allGongwenPictures(doc) : selectedGongwenPictures(app);
  if (!images.length) {
    throw new Error(all ? '当前文档没有可设置的图片。' : '请先选中一张图片，或选择包含多张嵌入型图片的文字范围。');
  }
  return images;
}

function modifyGongwenPictures(label, scope, change) {
  return runEdit(label, (app, doc) => {
    const pictures = getPictures(app, doc, scope);
    const failures = [];
    for (const picture of pictures) {
      try { change(picture); }
      catch (error) { failures.push(error.message || String(error)); }
    }
    if (failures.length) {
      const changed = pictures.length - failures.length;
      throw new Error('已处理 ' + changed + ' 张，' + failures.length + ' 张无法处理。\n' + failures[0]);
    }
    return pictures.length;
  });
}

function applyGongwenPictureSize(options, scope) {
  return modifyGongwenPictures('调整图片尺寸', scope, (picture) => {
    picture.LockAspectRatio = options.lock ? -1 : 0;
    picture.Width = mmToPoints(options.width * 10);
    if (!options.lock) picture.Height = mmToPoints(options.height * 10);
  });
}

function applyGongwenPictureBorder(options, scope) {
  const hex = options.color.slice(1);
  const rgb = parseInt(hex.slice(0, 2), 16) + 256 * parseInt(hex.slice(2, 4), 16)
    + 65536 * parseInt(hex.slice(4, 6), 16);
  return modifyGongwenPictures('添加图片边框', scope, (picture) => {
    const line = picture.Line;
    line.Visible = -1;
    line.Style = 1;
    line.DashStyle = 1;
    line.ForeColor.RGB = rgb;
    line.Weight = options.weight;
  });
}

function SizeGongwenPicture() {
  const result = applyGongwenPictureSize(getSetting('picture-size-v2', pictureSizeDefaults), 'all');
  if (result.ok) alert('已统一调整全文 ' + result.value + ' 张图片的尺寸。');
}
function BorderGongwenPicture(control) {
  const all = control.Id === 'gongwenPictureBorderAll';
  const result = applyGongwenPictureBorder(getSetting('picture-border-v2', pictureBorderDefaults), all ? 'all' : 'selected');
  if (all && result.ok) alert('已为 ' + result.value + ' 张图片添加边框。');
}


function onlyPicturesInParagraph(paragraph) {
  if (paragraph.Fields.Count) return false;
  const inline = paragraph.InlineShapes;
  const segment = paragraph.Duplicate;
  let start = paragraph.Start;
  for (let i = 1; i <= inline.Count; i++) {
    const picture = inline.Item(i);
    if (!inlinePictureTypes.includes(picture.Type)) return false;
    const imageRange = picture.Range;
    if (start < imageRange.Start) {
      segment.SetRange(start, imageRange.Start);
      if (segment.Text.trim()) return false;
    }
    start = imageRange.End;
  }
  if (start >= paragraph.End) return true;
  segment.SetRange(start, paragraph.End);
  return !segment.Text.replace(/\u0007/g, '').trim();
}

function CenterGongwenPictures() {
  const result = runEdit('全文图片居中', (_app, doc) => {
    const images = allGongwenPictures(doc, true);
    if (!images.length) throw new Error('当前文档没有可居中的独立图片。');
    let centered = 0;
    let skipped = 0;
    const failed = [];
    for (const picture of images) {
      try {
        if (inlinePictureTypes.includes(picture.Type)) {
          const paragraph = picture.Range.Paragraphs.Item(1).Range;
          if (!onlyPicturesInParagraph(paragraph)) {
            skipped++;
            continue;
          }
          paragraph.ParagraphFormat.Alignment = word.alignCenter;
        } else {
          picture.RelativeHorizontalPosition = 0;
          picture.Left = -999995;
        }
        centered++;
      } catch (error) {
        failed.push(error.message || String(error));
      }
    }
    if (failed.length) {
      throw new Error('已居中 ' + centered + ' 项，' + failed.length + ' 项设置失败。\n' + failed[0]);
    }
    return {centered, skipped};
  });
  if (result.ok) {
    const {centered, skipped} = result.value;
    alert('已居中 ' + centered + ' 项。' +
      (skipped ? '\n有 ' + skipped + ' 张图片与文字同行，已保留所在段落的对齐。' : ''));
  }
}
