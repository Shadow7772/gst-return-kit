/**
 * Minimal ZIP reader/writer used by the GSTR-1 Excel export.
 *
 * The reader extracts the JSON file from a GST portal offline ZIP. The writer
 * builds the XLSX container. Both use the browser's CompressionStream /
 * DecompressionStream when available and fall back to stored (uncompressed)
 * entries, so the extension still works on older Chromium builds.
 *
 * This module is dependency-free and works in the service worker, the popup,
 * and Node's built-in test runner.
 */

const encoder = new TextEncoder();
const decoder = new TextDecoder('utf-8', { fatal: false });

const LOCAL_SIGNATURE = 0x04034b50;
const CENTRAL_SIGNATURE = 0x02014b50;
const EOCD_SIGNATURE = 0x06054b50;

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let index = 0; index < 256; index += 1) {
    let value = index;
    for (let bit = 0; bit < 8; bit += 1) {
      value = value & 1 ? 0xedb88320 ^ (value >>> 1) : value >>> 1;
    }
    table[index] = value >>> 0;
  }
  return table;
})();

export function crc32(bytes) {
  const data = toBytes(bytes);
  let crc = 0xffffffff;
  for (let index = 0; index < data.length; index += 1) {
    crc = CRC_TABLE[(crc ^ data[index]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function toBytes(value) {
  if (value instanceof Uint8Array) return value;
  if (value instanceof ArrayBuffer) return new Uint8Array(value);
  if (ArrayBuffer.isView(value)) {
    return new Uint8Array(value.buffer, value.byteOffset, value.byteLength);
  }
  if (typeof value === 'string') return encoder.encode(value);
  return new Uint8Array(0);
}

function concatBytes(chunks) {
  let total = 0;
  for (const chunk of chunks) total += chunk.length;
  const output = new Uint8Array(total);
  let offset = 0;
  for (const chunk of chunks) {
    output.set(chunk, offset);
    offset += chunk.length;
  }
  return output;
}

function dosDateTime(date = new Date()) {
  const year = Math.max(1980, Math.min(2107, date.getFullYear()));
  const month = date.getMonth() + 1;
  const day = date.getDate();
  const hours = date.getHours();
  const minutes = date.getMinutes();
  const seconds = Math.floor(date.getSeconds() / 2);
  const time = (hours << 11) | (minutes << 5) | seconds;
  const dateValue = ((year - 1980) << 9) | (month << 5) | day;
  return { time, date: dateValue };
}

async function deflateRaw(bytes) {
  if (typeof CompressionStream !== 'function') return null;
  try {
    const stream = new Blob([bytes]).stream().pipeThrough(new CompressionStream('deflate-raw'));
    const buffer = await new Response(stream).arrayBuffer();
    return new Uint8Array(buffer);
  } catch {
    return null;
  }
}

async function inflateRaw(bytes) {
  if (typeof DecompressionStream !== 'function') {
    throw new Error('This browser cannot decompress the portal ZIP file.');
  }
  const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
  const buffer = await new Response(stream).arrayBuffer();
  return new Uint8Array(buffer);
}

function writeU16(view, offset, value) {
  view.setUint16(offset, value & 0xffff, true);
}

function writeU32(view, offset, value) {
  view.setUint32(offset, value >>> 0, true);
}

function readU16(view, offset) {
  return view.getUint16(offset, true);
}

function readU32(view, offset) {
  return view.getUint32(offset, true);
}

/**
 * Write a ZIP archive.
 *
 * @param {Array<{name: string, data: string|Uint8Array|ArrayBuffer}>} entries
 * @param {{date?: Date, compress?: boolean}} [options]
 * @returns {Promise<Uint8Array>}
 */
export async function writeZip(entries, options = {}) {
  const list = Array.isArray(entries) ? entries : [];
  if (!list.length) throw new Error('Cannot create an empty ZIP file.');
  const date = options.date instanceof Date ? options.date : new Date();
  const dos = dosDateTime(date);
  const compress = options.compress !== false;
  const seen = new Set();

  const prepared = [];
  for (const entry of list) {
    const name = String(entry?.name || '').replace(/\\/g, '/');
    if (!name) throw new Error('A ZIP entry is missing its name.');
    if (seen.has(name)) throw new Error('Duplicate ZIP entry: ' + name);
    seen.add(name);
    const data = toBytes(entry.data);
    const deflated = compress ? await deflateRaw(data) : null;
    const method = deflated ? 8 : 0;
    const body = deflated || data;
    prepared.push({
      name,
      nameBytes: encoder.encode(name),
      data,
      body,
      method,
      crc: crc32(data)
    });
  }

  const localChunks = [];
  const centralChunks = [];
  let offset = 0;

  for (const item of prepared) {
    const local = new Uint8Array(30 + item.nameBytes.length);
    const view = new DataView(local.buffer);
    writeU32(view, 0, LOCAL_SIGNATURE);
    writeU16(view, 4, 20);
    writeU16(view, 6, 0x0800);
    writeU16(view, 8, item.method);
    writeU16(view, 10, dos.time);
    writeU16(view, 12, dos.date);
    writeU32(view, 14, item.crc);
    writeU32(view, 18, item.body.length);
    writeU32(view, 22, item.data.length);
    writeU16(view, 26, item.nameBytes.length);
    writeU16(view, 28, 0);
    local.set(item.nameBytes, 30);
    localChunks.push(local, item.body);

    const central = new Uint8Array(46 + item.nameBytes.length);
    const centralView = new DataView(central.buffer);
    writeU32(centralView, 0, CENTRAL_SIGNATURE);
    writeU16(centralView, 4, 20);
    writeU16(centralView, 6, 20);
    writeU16(centralView, 8, 0x0800);
    writeU16(centralView, 10, item.method);
    writeU16(centralView, 12, dos.time);
    writeU16(centralView, 14, dos.date);
    writeU32(centralView, 16, item.crc);
    writeU32(centralView, 20, item.body.length);
    writeU32(centralView, 24, item.data.length);
    writeU16(centralView, 28, item.nameBytes.length);
    writeU16(centralView, 30, 0);
    writeU16(centralView, 32, 0);
    writeU16(centralView, 34, 0);
    writeU16(centralView, 36, 0);
    writeU32(centralView, 38, 0);
    writeU32(centralView, 42, offset);
    central.set(item.nameBytes, 46);
    centralChunks.push(central);

    offset += local.length + item.body.length;
  }

  const centralOffset = offset;
  const centralBytes = concatBytes(centralChunks);
  const eocd = new Uint8Array(22);
  const eocdView = new DataView(eocd.buffer);
  writeU32(eocdView, 0, EOCD_SIGNATURE);
  writeU16(eocdView, 4, 0);
  writeU16(eocdView, 6, 0);
  writeU16(eocdView, 8, prepared.length);
  writeU16(eocdView, 10, prepared.length);
  writeU32(eocdView, 12, centralBytes.length);
  writeU32(eocdView, 16, centralOffset);
  writeU16(eocdView, 20, 0);

  return concatBytes([...localChunks, centralBytes, eocd]);
}

function findEndOfCentralDirectory(view) {
  const minimum = Math.max(0, view.byteLength - 0xffff - 22);
  for (let offset = view.byteLength - 22; offset >= minimum; offset -= 1) {
    if (readU32(view, offset) === EOCD_SIGNATURE) return offset;
  }
  return -1;
}

/**
 * Read the central directory of a ZIP archive.
 *
 * @param {Uint8Array|ArrayBuffer} input
 * @returns {Array<{name, method, crc, compressedSize, uncompressedSize, dataOffset, compressedData}>}
 */
export function readZipEntries(input) {
  const bytes = toBytes(input);
  if (bytes.length < 22) throw new Error('The ZIP file is too small.');
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const eocd = findEndOfCentralDirectory(view);
  if (eocd < 0) throw new Error('The file is not a valid ZIP archive.');

  const entryCount = readU16(view, eocd + 10);
  const centralSize = readU32(view, eocd + 12);
  const centralOffset = readU32(view, eocd + 16);
  if (centralOffset + centralSize > bytes.length) {
    throw new Error('The ZIP central directory is outside the file.');
  }

  const entries = [];
  let offset = centralOffset;
  for (let index = 0; index < entryCount; index += 1) {
    if (offset + 46 > bytes.length || readU32(view, offset) !== CENTRAL_SIGNATURE) {
      throw new Error('The ZIP central directory is damaged.');
    }
    const method = readU16(view, offset + 10);
    const crc = readU32(view, offset + 16);
    const compressedSize = readU32(view, offset + 20);
    const uncompressedSize = readU32(view, offset + 24);
    const nameLength = readU16(view, offset + 28);
    const extraLength = readU16(view, offset + 30);
    const commentLength = readU16(view, offset + 32);
    const localOffset = readU32(view, offset + 42);
    const nameStart = offset + 46;
    const nameEnd = nameStart + nameLength;
    if (nameEnd > bytes.length) throw new Error('The ZIP entry name is damaged.');
    const name = decoder.decode(bytes.subarray(nameStart, nameEnd));

    if (localOffset + 30 > bytes.length || readU32(view, localOffset) !== LOCAL_SIGNATURE) {
      throw new Error('The ZIP local header is damaged for ' + name + '.');
    }
    const localNameLength = readU16(view, localOffset + 26);
    const localExtraLength = readU16(view, localOffset + 28);
    const dataOffset = localOffset + 30 + localNameLength + localExtraLength;
    if (dataOffset + compressedSize > bytes.length) {
      throw new Error('The ZIP entry data is truncated for ' + name + '.');
    }

    entries.push({
      name,
      method,
      crc,
      compressedSize,
      uncompressedSize,
      dataOffset,
      compressedData: bytes.subarray(dataOffset, dataOffset + compressedSize)
    });
    offset = nameEnd + extraLength + commentLength;
  }
  return entries;
}

/**
 * Extract one ZIP entry by name.
 *
 * @param {Uint8Array|ArrayBuffer} input
 * @param {string} name
 * @returns {Promise<Uint8Array|null>}
 */
export async function extractZipEntry(input, name) {
  const entries = readZipEntries(input);
  const entry = entries.find((item) => item.name === name);
  if (!entry) return null;
  if (entry.method === 0) return entry.compressedData.slice();
  if (entry.method === 8) {
    const data = await inflateRaw(entry.compressedData);
    return data;
  }
  throw new Error('Unsupported ZIP compression method ' + entry.method + '.');
}

/**
 * Find and extract the JSON payload from a GST GSTR-1 offline ZIP.
 *
 * GSTR-1 offline ZIPs normally contain one JSON file. If several are present,
 * the one that looks like the return payload is preferred.
 *
 * @param {Uint8Array|ArrayBuffer} input
 * @returns {Promise<{ok: boolean, name: string, data: Uint8Array, text: string, entries: string[], error?: string}>}
 */
export async function extractJsonFromZip(input) {
  const bytes = toBytes(input);
  let entries;
  try {
    entries = readZipEntries(bytes);
  } catch (error) {
    return {
      ok: false,
      name: '',
      data: new Uint8Array(0),
      text: '',
      entries: [],
      error: error && error.message ? error.message : 'The portal ZIP could not be read.'
    };
  }

  const names = entries.map((entry) => entry.name);
  const jsonEntries = entries.filter((entry) => /\.json$/i.test(entry.name));
  if (!jsonEntries.length) {
    return {
      ok: false,
      name: '',
      data: new Uint8Array(0),
      text: '',
      entries: names,
      error: 'The portal ZIP does not contain a JSON file.'
    };
  }

  jsonEntries.sort((left, right) => {
    const score = (entry) => {
      let value = 0;
      if (/gstr[-_]?1|offline|returns?/i.test(entry.name)) value += 4;
      if (/others|b2b/i.test(entry.name)) value += 1;
      return value;
    };
    const difference = score(right) - score(left);
    if (difference) return difference;
    return right.uncompressedSize - left.uncompressedSize;
  });

  const selected = jsonEntries[0];
  let data;
  try {
    if (selected.method === 0) data = selected.compressedData.slice();
    else if (selected.method === 8) data = await inflateRaw(selected.compressedData);
    else throw new Error('Unsupported ZIP compression method ' + selected.method + '.');
  } catch (error) {
    return {
      ok: false,
      name: selected.name,
      data: new Uint8Array(0),
      text: '',
      entries: names,
      error: error && error.message ? error.message : 'The portal JSON could not be extracted.'
    };
  }

  let text = decoder.decode(data);
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  return {
    ok: true,
    name: selected.name,
    data,
    text,
    entries: names
  };
}

export function listZipEntries(input) {
  return readZipEntries(input).map((entry) => entry.name);
}
