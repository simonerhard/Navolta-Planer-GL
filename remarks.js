const formatMarker = '<!--navolta-bemerkung:v1-->\n';
const tags = new Map([
  ['DIV', 'div'], ['P', 'p'], ['BR', 'br'], ['UL', 'ul'], ['OL', 'ol'], ['LI', 'li'],
  ['B', 'strong'], ['STRONG', 'strong'], ['I', 'em'], ['EM', 'em']
]);
const fontSizes = new Set(['2', '3', '4', '5']);
export const remarkLimit = 4000;

function copyNote(source, target) {
  for (const item of source.childNodes) {
    if (item.nodeType === Node.TEXT_NODE) {
      target.append(document.createTextNode(item.data));
      continue;
    }
    if (item.nodeType !== Node.ELEMENT_NODE || ['SCRIPT', 'STYLE', 'TEMPLATE'].includes(item.tagName)) continue;
    const tag = tags.get(item.tagName);
    const size = item.tagName === 'FONT' ? item.getAttribute('size') : item.getAttribute('data-size');
    const output = tag ? document.createElement(tag) :
      fontSizes.has(size) && ['FONT', 'SPAN'].includes(item.tagName) ? document.createElement('span') : null;
    if (output) {
      if (!tag) output.dataset.size = size;
      copyNote(item, output);
      target.append(output);
    } else {
      copyNote(item, target);
    }
  }
}

export function showRemark(editor, value = '') {
  if (!value.startsWith(formatMarker)) {
    editor.textContent = value;
    return;
  }
  const template = document.createElement('template');
  template.innerHTML = value.slice(formatMarker.length);
  editor.replaceChildren();
  copyNote(template.content, editor);
}

export function readRemark(editor) {
  const plain = editor.innerText;
  if (!plain.trim()) return '';
  const clean = document.createElement('div');
  copyNote(editor, clean);
  return clean.querySelector('strong, em, ul, ol, span[data-size]:not([data-size="3"])') || plain.startsWith(formatMarker)
    ? formatMarker + clean.innerHTML
    : plain;
}

export function wireRemark(editor, tools, sizeControl, onInput) {
  let selection;
  function rememberSelection() {
    const current = document.getSelection();
    if (current.rangeCount && editor.contains(current.getRangeAt(0).commonAncestorContainer)) {
      selection = current.getRangeAt(0).cloneRange();
    }
  }
  function format(command, value = null) {
    if (!editor.isContentEditable) return;
    editor.focus();
    if (selection && editor.contains(selection.commonAncestorContainer)) {
      const current = document.getSelection();
      current.removeAllRanges();
      current.addRange(selection);
    }
    document.execCommand(command, false, value);
    rememberSelection();
    onInput();
  }
  document.addEventListener('selectionchange', rememberSelection);
  tools.addEventListener('mousedown', event => {
    if (event.target.closest('button')) event.preventDefault();
  });
  tools.addEventListener('click', event => {
    const button = event.target.closest('[data-format]');
    if (button) format(button.dataset.format);
  });
  sizeControl.addEventListener('change', () => {
    format('fontSize', sizeControl.value);
    sizeControl.value = '';
  });
  editor.addEventListener('input', onInput);
  editor.addEventListener('paste', event => {
    event.preventDefault();
    document.execCommand('insertText', false, event.clipboardData.getData('text/plain'));
  });
  editor.addEventListener('drop', event => event.preventDefault());
  return () => { selection = null; };
}
