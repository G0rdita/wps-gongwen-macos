'use strict';

const nativeCommands = {
  gongwenPictureCopy: 'FileSaveAsPicture',
  gongwenProtect: 'ReviewRestrictFormatting',
  gongwenEncrypt: 'FileEncrypt',
  gongwenSummary: 'FileProperties',
};
function OpenGongwenNativeCommand(control) {
  const name = nativeCommands[control.Id];
  documentAction(control.Id === 'gongwenPictureCopy' ? '输出为图片' : '打开 WPS 命令', (app) => {
    if (app.CommandBars.GetEnabledMso(name) !== true) {
      throw new Error('当前文档或 WPS 版本未启用此命令。');
    }
    app.CommandBars.ExecuteMso(name);
  });
}

function nextCopyPath(app, doc, extension) {
  if (!doc.Path || !doc.Path.startsWith('/')) return null;
  const base = doc.Name.replace(/\.[^.]+$/, '') + ' - 副本';
  let attempt = 1;
  let filename;
  do {
    filename = doc.Path.replace(/\/$/, '') + '/' + base + (attempt === 1 ? '' : ' (' + attempt + ')') + '.' + extension;
    attempt++;
  } while (app.FileSystem.Exists(filename));
  return filename;
}

function ExportGongwenCopy(control) {
  const pdf = control.Id === 'gongwenPdfCopy';
  documentAction(pdf ? '导出 PDF 副本' : '导出 DOC 副本', (app, doc) => {
    if (!pdf) {
      app.CommandBars.ExecuteMso('FileSaveAsDoc');
      return;
    }
    const path = nextCopyPath(app, doc, 'pdf');
    if (!path) {
      app.CommandBars.ExecuteMso('FileSaveAsPdfOrXps');
      return;
    }
    doc.ExportAsFixedFormat(path, 17, false);
    if (!app.FileSystem.Exists(path)) throw new Error('WPS 没有在原文档目录生成副本。');
    alert('已生成副本。\n' + path);
  });
}

function ClearGongwenPassword(control) {
  const write = control.Id === 'gongwenClearWritePassword';
  documentAction('清除文档密码', (_app, doc) => {
    if (doc.ReadOnly) throw new Error('请先用可编辑权限打开文档。');
    if (!confirm('清除当前文档的' + (write ? '修改' : '打开') + '密码？保存后生效。')) return;
    if (write) doc.WritePassword = '';
    else doc.Password = '';
    alert('已清除密码设置。保存文档后生效。');
  });
}

let gongwenSpeech = null;
function SpeakGongwenSelection() {
  documentAction('朗读', (app) => {
    const engine = window.speechSynthesis;
    if (!engine || !window.SpeechSynthesisUtterance) throw new Error('此 WPS 版本未提供朗读服务。');
    if (gongwenSpeech) {
      engine.cancel();
      gongwenSpeech = null;
      return;
    }
    const content = selectedCharacters(app).Text.trim();
    if (!content) throw new Error('请先选择要朗读的文字。');
    const voices = engine.getVoices();
    const voice = voices.find((item) => item.localService && /^zh[-_](CN|Hans)/i.test(item.lang)) ||
      voices.find((item) => item.localService && /^zh/i.test(item.lang));
    if (!voice) throw new Error('此 WPS 内未找到本地中文语音。可从 macOS 的“编辑 → 语音”朗读所选文字。');
    const utterance = new SpeechSynthesisUtterance(content);
    utterance.voice = voice;
    utterance.lang = voice.lang;
    utterance.onend = () => { if (gongwenSpeech === utterance) gongwenSpeech = null; };
    utterance.onerror = (event) => {
      if (gongwenSpeech !== utterance) return;
      gongwenSpeech = null;
      if (event.error !== 'canceled' && event.error !== 'interrupted') alert('WPS 本地朗读未能启动。');
    };
    gongwenSpeech = utterance;
    engine.speak(utterance);
  });
}
