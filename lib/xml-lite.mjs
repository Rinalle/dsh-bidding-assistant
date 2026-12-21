// A tiny, dependency-free XML reader for OOXML parts.
// It keeps element order, attributes (local names), and text nodes; it is
// deliberately not a general-purpose validating XML processor.

function localName(name) {
  const i = name.indexOf(':');
  return i === -1 ? name : name.slice(i + 1);
}

function decodeEntities(input) {
  if (!input || input.indexOf('&') === -1) return input || '';
  return input.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (whole, body) => {
    if (body[0] === '#') {
      const cp = body[1] === 'x' || body[1] === 'X'
        ? parseInt(body.slice(2), 16)
        : parseInt(body.slice(1), 10);
      if (Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff) {
        try { return String.fromCodePoint(cp); } catch { return whole; }
      }
      return whole;
    }
    switch (body) {
      case 'amp': return '&';
      case 'lt': return '<';
      case 'gt': return '>';
      case 'quot': return '"';
      case 'apos': return "'";
      default: return whole;
    }
  });
}

function parseAttributes(source) {
  const attrs = {};
  const re = /([^\s=]+)\s*=\s*("([^"]*)"|'([^']*)')/g;
  let m;
  while ((m = re.exec(source))) {
    const rawKey = m[1];
    const key = localName(rawKey);
    const value = decodeEntities(m[3] !== undefined ? m[3] : m[4]);
    // Keep the qualified spelling too: an element such as <p:sldId id="256"
    // r:id="rId2"> carries two different "id" attributes in different
    // namespaces. Local aliases keep ordinary lookups convenient.
    if (!(rawKey in attrs)) attrs[rawKey] = value;
    if (!(key in attrs)) attrs[key] = value;
  }
  return attrs;
}

/**
 * Parse an XML string into a lightweight tree.
 * Node shape: { name, attrs, children, text }.
 */
export function parseXml(xml) {
  const document = { name: '#document', attrs: {}, children: [], text: '' };
  const stack = [document];
  const len = xml.length;
  let i = 0;

  const addText = (value) => {
    if (!value) return;
    stack[stack.length - 1].text += decodeEntities(value);
  };

  while (i < len) {
    const lt = xml.indexOf('<', i);
    if (lt === -1) { addText(xml.slice(i)); break; }
    if (lt > i) addText(xml.slice(i, lt));

    if (xml.startsWith('<?', lt)) {
      const end = xml.indexOf('?>', lt + 2);
      if (end === -1) throw new Error('XML 不完整：处理指令未闭合');
      i = end + 2;
      continue;
    }
    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4);
      if (end === -1) throw new Error('XML 不完整：注释未闭合');
      i = end + 3;
      continue;
    }
    if (xml.startsWith('<![CDATA[', lt)) {
      const end = xml.indexOf(']]>', lt + 9);
      if (end === -1) throw new Error('XML 不完整：CDATA 未闭合');
      stack[stack.length - 1].text += xml.slice(lt + 9, end);
      i = end + 3;
      continue;
    }
    if (xml.startsWith('<!', lt)) {
      // DOCTYPE / ENTITY declaration: skip to the matching > accounting for
      // an internal subset in square brackets.
      let bracket = 0;
      let j = lt + 2;
      for (; j < len; j++) {
        const c = xml[j];
        if (c === '[') bracket++;
        else if (c === ']') bracket = Math.max(0, bracket - 1);
        else if (c === '>' && bracket === 0) break;
      }
      if (j >= len) throw new Error('XML 不完整：声明未闭合');
      i = j + 1;
      continue;
    }

    // Find the end of this tag, respecting quoted attribute values.
    let j = lt + 1;
    let quote = '';
    for (; j < len; j++) {
      const c = xml[j];
      if (quote) { if (c === quote) quote = ''; }
      else if (c === '"' || c === "'") quote = c;
      else if (c === '>') break;
    }
    if (j >= len) throw new Error(`XML 不完整：标签未闭合（位置 ${lt}）`);
    const raw = xml.slice(lt + 1, j);
    i = j + 1;
    if (raw.startsWith('/')) {
      const closing = localName(raw.slice(1).trim());
      const open = stack[stack.length - 1];
      if (stack.length === 1) throw new Error(`XML 标签不匹配：多余的闭合标签 </${closing}>`);
      if (open.name !== closing) throw new Error(`XML 标签不匹配：期望 </${open.name}>，实际 </${closing}>`);
      stack.pop();
      continue;
    }
    const selfClosing = /\/\s*$/.test(raw);
    const body = selfClosing ? raw.replace(/\/\s*$/, '') : raw;
    const tagMatch = /^([^\s>]+)([\s\S]*)$/.exec(body);
    if (!tagMatch) continue;
    const node = {
      name: localName(tagMatch[1]),
      attrs: parseAttributes(tagMatch[2]),
      children: [],
      text: '',
    };
    stack[stack.length - 1].children.push(node);
    if (!selfClosing) stack.push(node);
  }
  if (stack.length > 1) {
    throw new Error(`XML 不完整：<${stack[stack.length - 1].name}> 等标签没有闭合`);
  }
  // Return the document element (the first element child) so callers can use
  // firstChild(root, 'body')-style navigation directly. Empty input yields the
  // pseudo document node.
  return document.children.length ? document.children[0] : document;
}

export function childrenOf(node, name) {
  if (!node) return [];
  return name ? node.children.filter((c) => c.name === name) : node.children.slice();
}

export function firstChild(node, name) {
  if (!node) return undefined;
  return node.children.find((c) => c.name === name);
}

export function firstDescendant(node, name) {
  if (!node) return undefined;
  const stack = node.children.slice().reverse();
  while (stack.length) {
    const cur = stack.pop();
    if (cur.name === name) return cur;
    for (let k = cur.children.length - 1; k >= 0; k--) stack.push(cur.children[k]);
  }
  return undefined;
}

export function descendants(node, name, out = []) {
  if (!node) return out;
  for (const child of node.children) {
    if (child.name === name) out.push(child);
    descendants(child, name, out);
  }
  return out;
}

export function textContent(node) {
  if (!node) return '';
  let out = node.text || '';
  for (const child of node.children) out += textContent(child);
  return out;
}

export function attrNumber(node, attr, fallback = null) {
  if (!node) return fallback;
  const raw = node.attrs[attr];
  if (raw === undefined || raw === '') return fallback;
  const value = Number(raw);
  return Number.isFinite(value) ? value : fallback;
}
