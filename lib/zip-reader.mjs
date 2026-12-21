// Minimal read-only ZIP reader for Office Open XML packages.
// Supports stored and deflated entries (the only methods OOXML uses) and
// returns entries lazily so large workbooks are not inflated up front.

import zlib from 'node:zlib';

const EOCD = 0x06054b50;
const CENTRAL = 0x02014b50;
const LOCAL = 0x04034b50;

function fail(message) {
  throw new Error(`无法读取 Office 文件：${message}`);
}

function findEndOfCentralDirectory(buf) {
  const min = Math.max(0, buf.length - 22 - 0xffff);
  for (let i = buf.length - 22; i >= min; i--) {
    if (buf.length >= i + 22 && buf.readUInt32LE(i) === EOCD) {
      // A valid EOCD ends exactly at the end of the archive (after the
      // archive comment). Checking commentLen avoids mistaking the EOCD
      // signature bytes inside a comment for the real directory.
      const commentLen = buf.readUInt16LE(i + 20);
      if (i + 22 + commentLen === buf.length) return i;
    }
  }
  return -1;
}

function parseZip64Extra(extra, want) {
  // Returns requested 64-bit values (in order: uncompressed, compressed,
  // local header offset, disk start) when the ZIP64 extra field exists.
  let o = 0;
  while (o + 4 <= extra.length) {
    const id = extra.readUInt16LE(o);
    const size = extra.readUInt16LE(o + 2);
    if (id === 0x0001) {
      const out = [];
      let q = o + 4;
      const end = Math.min(extra.length, q + size);
      while (q + 8 <= end && out.length < 4) { out.push(Number(extra.readBigUInt64LE(q))); q += 8; }
      // A disk-start field may be 4 bytes in some writers; the first three
      // fields are always 8 bytes.
      return out.length ? out : want;
    }
    o += 4 + size;
  }
  return want;
}

export function openZip(input) {
  const buf = Buffer.isBuffer(input) ? input : Buffer.from(input);
  if (buf.length < 22) fail('文件过小，不是有效的 ZIP/OOXML');
  const eocd = findEndOfCentralDirectory(buf);
  if (eocd < 0) fail('找不到 ZIP 尾目录（文件可能损坏或不是 OOXML）');

  let count = buf.readUInt16LE(eocd + 10);
  let cdSize = buf.readUInt32LE(eocd + 12);
  let cdOffset = buf.readUInt32LE(eocd + 16);
  if (count === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) {
    // ZIP64 locator sits immediately before the EOCD record.
    const loc = eocd - 20;
    if (loc >= 0 && buf.readUInt32LE(loc) === 0x07064b50) {
      const z64 = Number(buf.readBigUInt64LE(loc + 8));
      if (z64 + 56 <= buf.length && buf.readUInt32LE(z64) === 0x06064b50) {
        count = Number(buf.readBigUInt64LE(z64 + 32));
        cdSize = Number(buf.readBigUInt64LE(z64 + 40));
        cdOffset = Number(buf.readBigUInt64LE(z64 + 48));
      }
    }
  }
  if (cdOffset + 4 > buf.length) fail('ZIP 中央目录偏移无效');
  if (count > 200000) fail('ZIP 条目异常过多');

  const entries = new Map();
  let p = cdOffset;
  for (let n = 0; n < count; n++) {
    if (p + 46 > buf.length || buf.readUInt32LE(p) !== CENTRAL) fail('ZIP 中央目录损坏');
    const flags = buf.readUInt16LE(p + 8);
    const method = buf.readUInt16LE(p + 10);
    let compressedSize = buf.readUInt32LE(p + 20);
    let size = buf.readUInt32LE(p + 24);
    const nameLen = buf.readUInt16LE(p + 28);
    const extraLen = buf.readUInt16LE(p + 30);
    const commentLen = buf.readUInt16LE(p + 32);
    let localOffset = buf.readUInt32LE(p + 42);
    const nameBuf = buf.subarray(p + 46, p + 46 + nameLen);
    const name = nameBuf.toString('utf8');
    if (compressedSize === 0xffffffff || size === 0xffffffff || localOffset === 0xffffffff) {
      const extra = buf.subarray(p + 46 + nameLen, p + 46 + nameLen + extraLen);
      const vals = parseZip64Extra(extra, []);
      let v = 0;
      if (size === 0xffffffff && vals[v] !== undefined) size = vals[v++];
      if (compressedSize === 0xffffffff && vals[v] !== undefined) compressedSize = vals[v++];
      if (localOffset === 0xffffffff && vals[v] !== undefined) localOffset = vals[v++];
    }
    entries.set(name, { name, flags, method, size, compressedSize, localOffset });
    p += 46 + nameLen + extraLen + commentLen;
  }

  const cache = new Map();
  // Bounds against zip bombs: the declared central-directory size is not
  // trusted; inflate receives maxOutputLength, and the total decompressed
  // bytes used by this audit are capped too.
  const maxEntryBytes = 64 * 1024 * 1024;
  const maxTotalBytes = 192 * 1024 * 1024;
  let totalOut = 0;

  function read(name) {
    if (cache.has(name)) return cache.get(name);
    const e = entries.get(name);
    if (!e) fail(`缺少部件 ${name}`);
    if (e.flags & 1) fail(`部件 ${name} 已加密，无法读取`);
    if (e.size > maxEntryBytes) fail(`部件 ${name} 解压后过大（${e.size} 字节）`);
    if (totalOut >= maxTotalBytes) fail('工作簿/文档解压后的部件总量超过审计上限（192 MB），无法继续');
    if (e.localOffset + 30 > buf.length || buf.readUInt32LE(e.localOffset) !== LOCAL) fail(`部件 ${name} 的本地头损坏`);
    const nl = buf.readUInt16LE(e.localOffset + 26);
    const el = buf.readUInt16LE(e.localOffset + 28);
    const start = e.localOffset + 30 + nl + el;
    const end = start + e.compressedSize;
    if (end > buf.length) fail(`部件 ${name} 数据越界`);
    const compressed = buf.subarray(start, end);
    let data;
    if (e.method === 0) data = Buffer.from(compressed);
    else if (e.method === 8) {
      const limit = Math.max(1, Math.min(e.size + 1, maxEntryBytes, maxTotalBytes - totalOut));
      try {
        data = zlib.inflateRawSync(compressed, { maxOutputLength: limit });
      } catch (err) {
        fail(`部件 ${name} 解压失败或超过安全上限（${limit} 字节）：${err && err.message ? err.message : String(err)}`);
      }
    } else fail(`部件 ${name} 使用了不支持的压缩方式 ${e.method}`);
    if (data.length !== e.size) fail(`部件 ${name} 大小校验失败（应为 ${e.size}，实为 ${data.length}）`);
    totalOut += data.length;
    if (totalOut > maxTotalBytes) fail('文档解压后的部件总量超过审计上限（192 MB），无法继续');
    cache.set(name, data);
    return data;
  }

  return {
    entries,
    names: () => [...entries.keys()],
    has: (name) => entries.has(name),
    read,
    text: (name) => read(name).toString('utf8'),
  };
}

/** Resolve an OOXML relationship target relative to its source part. */
export function resolvePartTarget(sourcePart, target) {
  if (!target) return target;
  const clean = target.replace(/\\/g, '/');
  if (clean.startsWith('/')) return clean.slice(1);
  const parts = sourcePart.split('/').slice(0, -1);
  for (const seg of clean.split('/')) {
    if (seg === '.' || seg === '') continue;
    if (seg === '..') parts.pop();
    else parts.push(seg);
  }
  return parts.join('/');
}

/** Read an OOXML .rels part into a Map(id -> {type, target}). */
export function readRels(zip, ownerPart) {
  const slash = ownerPart.lastIndexOf('/');
  const dir = slash === -1 ? '' : ownerPart.slice(0, slash + 1);
  const base = ownerPart.slice(slash + 1);
  const relsPath = `${dir}_rels/${base}.rels`;
  if (!zip.has(relsPath)) return new Map();
  const xml = zip.text(relsPath);
  const out = new Map();
  const re = /<Relationship\b([^>]*?)\/?>/g;
  let m;
  while ((m = re.exec(xml))) {
    const attrs = m[1];
    const get = (key) => {
      const mm = new RegExp(`${key}\\s*=\\s*("([^"]*)"|'([^']*)')`).exec(attrs);
      return mm ? (mm[2] !== undefined ? mm[2] : mm[3]) : '';
    };
    const id = get('Id');
    if (!id) continue;
    out.set(id, { type: get('Type'), target: get('Target'), mode: get('TargetMode') });
  }
  return out;
}
