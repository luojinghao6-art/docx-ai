// 最小 ZIP 读写实现，只用 node:zlib。支持 method 0(stored) / 8(deflate)。
// 不支持 ZIP64、多卷、加密；遇到明确抛错。
import zlib from 'node:zlib';

const SIG_EOCD = 0x06054b50;
const SIG_CENTRAL = 0x02014b50;
const SIG_LOCAL = 0x04034b50;

// 解压硬上限：单条目 64MB、整包累计 128MB。ZIP 炸弹的压缩比可以做到几千倍，
// 不设上限时一个几百 KB 的包能把内存打爆。
const MAX_ENTRY_SIZE = 64 * 1024 * 1024;
const MAX_TOTAL_SIZE = 128 * 1024 * 1024;

// ---- CRC32 ----
const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    table[n] = c >>> 0;
  }
  return table;
})();

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

function asBuffer(buf) {
  if (Buffer.isBuffer(buf)) return buf;
  if (buf instanceof Uint8Array) return Buffer.from(buf.buffer, buf.byteOffset, buf.byteLength);
  throw new TypeError('zip: expected Uint8Array/Buffer');
}

function decName(bytes, flags, start, end) {
  // 0x800 = UTF-8。没有标志位时按 UTF-8 尝试，失败再退回 latin1。
  const slice = bytes.subarray(start, end);
  if (flags & 0x800) return slice.toString('utf8');
  const s = slice.toString('utf8');
  return s.includes('�') ? slice.toString('latin1') : s;
}

export function unzip(buf) {
  const b = asBuffer(buf);
  if (b.length < 22) throw new Error('ZIP: file too small');

  // 从尾部找 EOCD（注释最长 65535）
  let eocd = -1;
  const minPos = Math.max(0, b.length - 22 - 0xffff);
  for (let i = b.length - 22; i >= minPos; i--) {
    if (b.readUInt32LE(i) === SIG_EOCD) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('ZIP: end of central directory record not found');

  const diskNo = b.readUInt16LE(eocd + 4);
  const cdDisk = b.readUInt16LE(eocd + 6);
  const entriesOnDisk = b.readUInt16LE(eocd + 8);
  const totalEntries = b.readUInt16LE(eocd + 10);
  const cdSize = b.readUInt32LE(eocd + 12);
  const cdOffset = b.readUInt32LE(eocd + 16);

  if (diskNo !== 0 || cdDisk !== 0) throw new Error('ZIP: multi-disk archives are not supported');
  if (totalEntries === 0xffff || entriesOnDisk === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) {
    throw new Error('ZIP: ZIP64 archives are not supported');
  }
  if (cdOffset + cdSize > b.length) throw new Error('ZIP: central directory out of range');

  const files = new Map();
  let totalOut = 0;
  let p = cdOffset;
  for (let i = 0; i < totalEntries; i++) {
    if (p + 46 > b.length) throw new Error('ZIP: truncated central directory header');
    if (b.readUInt32LE(p) !== SIG_CENTRAL) throw new Error('ZIP: bad central directory signature at ' + p);
    const flags = b.readUInt16LE(p + 8);
    const method = b.readUInt16LE(p + 10);
    const crc = b.readUInt32LE(p + 16);
    const compSize = b.readUInt32LE(p + 20);
    const uncompSize = b.readUInt32LE(p + 24);
    const nameLen = b.readUInt16LE(p + 28);
    const extraLen = b.readUInt16LE(p + 30);
    const commentLen = b.readUInt16LE(p + 32);
    const localOffset = b.readUInt32LE(p + 42);
    const nameStart = p + 46;
    const nameEnd = nameStart + nameLen;
    if (nameEnd > b.length) throw new Error('ZIP: truncated entry name');

    if (compSize === 0xffffffff || uncompSize === 0xffffffff || localOffset === 0xffffffff) {
      throw new Error('ZIP: ZIP64 entry is not supported');
    }
    if (flags & 0x1) throw new Error('ZIP: encrypted entries are not supported');

    const name = decName(b, flags, nameStart, nameEnd);

    // 中央目录里声明的解压后大小先挡一道，避免白解压一个巨型条目。
    if (uncompSize > MAX_ENTRY_SIZE) {
      throw new Error('ZIP: entry too large (possible zip bomb): ' + name
        + ' declares ' + uncompSize + ' bytes, limit ' + MAX_ENTRY_SIZE);
    }

    // 本地文件头
    if (localOffset + 30 > b.length || b.readUInt32LE(localOffset) !== SIG_LOCAL) {
      throw new Error('ZIP: bad local file header for ' + name);
    }
    const lMethod = b.readUInt16LE(localOffset + 8);
    const lNameLen = b.readUInt16LE(localOffset + 26);
    const lExtraLen = b.readUInt16LE(localOffset + 28);
    const dataStart = localOffset + 30 + lNameLen + lExtraLen;
    const dataEnd = dataStart + compSize;
    if (dataEnd > b.length) throw new Error('ZIP: truncated file data for ' + name);
    // 以中央目录为准。method 0 是合法的 stored，不能用 `||` 回退到本地头，
    // 否则本地头被改成 8 就能把 stored 数据当 deflate 解，绕过大小预检。
    const useMethod = method;

    const raw = b.subarray(dataStart, dataEnd);
    let out;
    if (useMethod === 0) {
      if (raw.length > MAX_ENTRY_SIZE) {
        throw new Error('ZIP: entry too large (possible zip bomb): ' + name
          + ' is ' + raw.length + ' bytes, limit ' + MAX_ENTRY_SIZE);
      }
      out = Buffer.from(raw);
    } else if (useMethod === 8) {
      try {
        // maxOutputLength 是解压时真正的硬闸：即使头里谎报大小也会在超限时抛错。
        out = zlib.inflateRawSync(raw, { maxOutputLength: MAX_ENTRY_SIZE });
      } catch (e) {
        const why = e && e.code === 'ERR_BUFFER_TOO_LARGE'
          ? 'output exceeds ' + MAX_ENTRY_SIZE + ' bytes (possible zip bomb)'
          : (e && e.message) || String(e);
        throw new Error('ZIP: inflate failed for ' + name + ': ' + why);
      }
    } else {
      throw new Error('ZIP: unsupported compression method ' + useMethod + ' for ' + name);
    }
    if (out.length > MAX_ENTRY_SIZE) {
      throw new Error('ZIP: entry too large (possible zip bomb): ' + name
        + ' is ' + out.length + ' bytes, limit ' + MAX_ENTRY_SIZE);
    }
    // CRC 是数据完整性的最后一道：损坏的 docx/xlsx 在解压后立刻暴露，
    // 而不是等到 XML 解析阶段才报看不懂的错误。CRC=0 视为未提供。
    if (crc !== 0) {
      const actual = crc32(out);
      if (actual !== crc) {
        throw new Error('ZIP: CRC mismatch for ' + name
          + '（声明 ' + crc.toString(16) + '，实际 ' + actual.toString(16) + '）');
      }
    }
    totalOut += out.length;
    if (totalOut > MAX_TOTAL_SIZE) {
      throw new Error('ZIP: archive too large (possible zip bomb): total uncompressed '
        + totalOut + ' bytes exceeds ' + MAX_TOTAL_SIZE);
    }
    files.set(name, out);
    p = nameEnd + extraLen + commentLen;
  }
  return files;
}

function dosDateTime(d) {
  let year = d.getFullYear();
  if (year < 1980) year = 1980;
  if (year > 2107) year = 2107;
  const date = ((year - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
  const time = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
  return { date: date & 0xffff, time: time & 0xffff };
}

export function zip(files) {
  const entries = files instanceof Map ? [...files.entries()]
    : files && typeof files === 'object' ? Object.entries(files)
      : null;
  if (!entries) throw new TypeError('zip: expected Map<string, Uint8Array>');
  if (entries.length > 0xffff) throw new Error('ZIP: too many entries');

  const { date, time } = dosDateTime(new Date());
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const [name, value] of entries) {
    if (typeof name !== 'string' || name.length === 0) throw new Error('zip: invalid entry name');
    const data = asBuffer(value);
    const crc = crc32(data);
    const comp = zlib.deflateRawSync(data);
    const nameBuf = Buffer.from(name, 'utf8');
    const flags = 0x800; // UTF-8 filename
    const method = 8;

    const local = Buffer.alloc(30);
    local.writeUInt32LE(SIG_LOCAL, 0);
    local.writeUInt16LE(20, 4);          // version needed
    local.writeUInt16LE(flags, 6);
    local.writeUInt16LE(method, 8);
    local.writeUInt16LE(time, 10);
    local.writeUInt16LE(date, 12);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(comp.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    local.writeUInt16LE(0, 28);          // extra len
    localParts.push(local, nameBuf, comp);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(SIG_CENTRAL, 0);
    central.writeUInt16LE(20, 4);        // version made by
    central.writeUInt16LE(20, 6);        // version needed
    central.writeUInt16LE(flags, 8);
    central.writeUInt16LE(method, 10);
    central.writeUInt16LE(time, 12);
    central.writeUInt16LE(date, 14);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(comp.length, 20);
    central.writeUInt32LE(data.length, 24);
    central.writeUInt16LE(nameBuf.length, 28);
    central.writeUInt16LE(0, 30);        // extra len
    central.writeUInt16LE(0, 32);        // comment len
    central.writeUInt16LE(0, 34);        // disk start
    central.writeUInt16LE(0, 36);        // internal attrs
    central.writeUInt32LE(0, 38);        // external attrs
    central.writeUInt32LE(offset, 42);   // local header offset
    centralParts.push(central, nameBuf);

    offset += 30 + nameBuf.length + comp.length;
  }

  const localBlob = Buffer.concat(localParts);
  const centralBlob = Buffer.concat(centralParts);
  if (localBlob.length !== offset) throw new Error('zip: internal offset mismatch');

  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(SIG_EOCD, 0);
  eocd.writeUInt16LE(0, 4);                 // disk number
  eocd.writeUInt16LE(0, 6);                 // cd start disk
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralBlob.length, 12);
  eocd.writeUInt32LE(localBlob.length, 16);
  eocd.writeUInt16LE(0, 20);                // comment len

  return Buffer.concat([localBlob, centralBlob, eocd]);
}
