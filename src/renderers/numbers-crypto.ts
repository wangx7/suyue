import JSZip from 'jszip';

// Apple Numbers（iWork '13 及以后）格式解析前处理：
// 1. 识别是否加密（存在 104 字节的 .iwpv2 校验块），读取可选的密码提示（.iwph）。
// 2. 使用浏览器原生 Web Crypto（PBKDF2-HMAC-SHA1 + AES-128-CBC）本地解密每个 .iwa 文件，
//    再打包成无加密的最小 ZIP 交给 SheetJS（parse_numbers_iwa）解析。

const VERIFIER_SIZE = 104;
const BLOCK_SIZE = 16;
const TAIL_BYTES = 20;
const MAX_ITERATIONS = 1_000_000;

export class NumbersPasswordError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'NumbersPasswordError';
  }
}

export type NumbersInspection =
  | { kind: 'passthrough' }
  | { kind: 'ready'; buf: ArrayBuffer }
  | { kind: 'encrypted'; hint: string; decrypt(password: string): Promise<ArrayBuffer> };

function isZipHeader(buf: ArrayBuffer): boolean {
  if (buf.byteLength < 4) return false;
  const b = new Uint8Array(buf, 0, 4);
  return b[0] === 0x50 && b[1] === 0x4b && (b[2] === 0x03 || b[2] === 0x05);
}

function bytesInclude(buf: ArrayBuffer, needle: string): boolean {
  const len = Math.min(buf.byteLength, 128 * 1024);
  const head = new TextDecoder('latin1').decode(new Uint8Array(buf, 0, len));
  if (head.includes(needle)) return true;
  if (buf.byteLength <= len) return false;
  const tail = new TextDecoder('latin1').decode(new Uint8Array(buf, buf.byteLength - len, len));
  return tail.includes(needle);
}

/** 快速判断是否是 Numbers（避免普通 xlsx / ods / csv 加载 JSZip） */
export function maybeNumbers(name: string, buf: ArrayBuffer): boolean {
  if (!isZipHeader(buf)) return false;
  if (/\.numbers$/i.test(name)) return true;
  return bytesInclude(buf, '.iwpv2') || bytesInclude(buf, 'Index/Document.iwa') || bytesInclude(buf, 'Index.zip');
}

interface NormalizedEntries {
  files: Map<string, JSZip.JSZipObject>;
  /** 路径小写 → 原始（去掉外层包目录后）路径 */
  lower: Map<string, string>;
  unwrapped: boolean;
}

/** 去掉可能存在的外层 `<name>.numbers/` 目录并忽略 `__MACOSX/` */
function normalizeZip(zip: JSZip): NormalizedEntries {
  const raw = new Map<string, JSZip.JSZipObject>();
  const rawLower = new Map<string, string>();
  zip.forEach((path, file) => {
    if (file.dir) return;
    const clean = path.replace(/^\/+/, '');
    if (!clean || clean.startsWith('__MACOSX/')) return;
    raw.set(clean, file);
    rawLower.set(clean.toLowerCase(), clean);
  });

  if (rawLower.has('.iwpv2') || rawLower.has('index.zip') || rawLower.has('index/document.iwa')) {
    return { files: raw, lower: rawLower, unwrapped: false };
  }

  // 查找单个顶层目录前缀（如 `表.numbers/Index.zip`）
  let prefix = '';
  for (const clean of raw.keys()) {
    const slash = clean.indexOf('/');
    if (slash < 1) continue;
    const rel = clean.slice(slash + 1).toLowerCase();
    if (rel === '.iwpv2' || rel === 'index.zip' || rel === 'index/document.iwa') {
      const p = clean.slice(0, slash + 1);
      if (prefix && prefix !== p) return { files: raw, lower: rawLower, unwrapped: false };
      prefix = p;
    }
  }
  if (!prefix) return { files: raw, lower: rawLower, unwrapped: false };

  const files = new Map<string, JSZip.JSZipObject>();
  const lower = new Map<string, string>();
  for (const [clean, file] of raw) {
    if (!clean.startsWith(prefix) || clean.length <= prefix.length) continue;
    const rel = clean.slice(prefix.length);
    files.set(rel, file);
    lower.set(rel.toLowerCase(), rel);
  }
  return { files, lower, unwrapped: true };
}

function getEntry(norm: NormalizedEntries, target: string): JSZip.JSZipObject | undefined {
  const actual = norm.lower.get(target.toLowerCase());
  return actual ? norm.files.get(actual) : undefined;
}

function hasLegacyIwork09Encryption(norm: NormalizedEntries): boolean {
  for (const key of norm.lower.keys()) {
    if (key.endsWith('.iwencrypted')) return true;
  }
  return false;
}

/** 收集所有 .iwa 条目（兼容直接放在 Index/ 下或嵌套在 Index.zip 内） */
async function collectIwaEntries(norm: NormalizedEntries): Promise<Map<string, JSZip.JSZipObject>> {
  const out = new Map<string, JSZip.JSZipObject>();
  const addIwa = (path: string, file: JSZip.JSZipObject) => {
    const clean = path.replace(/^\/+/, '');
    if (!clean.toLowerCase().endsWith('.iwa')) return;
    // SheetJS 要求路径为 Index/Document.iwa 及 Index/*.iwa
    const dest = /^index\//i.test(clean) ? `Index/${clean.slice(6)}` : `Index/${clean}`;
    out.set(dest, file);
  };

  for (const [path, file] of norm.files) addIwa(path, file);

  const indexZipEntry = getEntry(norm, 'Index.zip');
  if (indexZipEntry) {
    const inner = await JSZip.loadAsync(await indexZipEntry.async('arraybuffer'));
    inner.forEach((path, file) => {
      if (!file.dir) addIwa(path, file);
    });
  }
  return out;
}

/** 从 .iwpv2 推导 AES-128-CBC 密钥并校验密码 */
async function verifyAndDeriveKey(subtle: SubtleCrypto, header: Uint8Array, password: string): Promise<CryptoKey> {
  const view = new DataView(header.buffer, header.byteOffset, header.byteLength);
  const iterations = view.getUint32(4, true);
  const salt = header.slice(8, 24);
  const iv = header.slice(24, 40);
  const encryptedVerifier = header.subarray(40, 104);

  const encoded = new TextEncoder().encode(password);
  let passwordKey: CryptoKey;
  try {
    passwordKey = await subtle.importKey('raw', encoded, 'PBKDF2', false, ['deriveKey']);
  } finally {
    encoded.fill(0);
  }
  const key = await subtle.deriveKey(
    { name: 'PBKDF2', hash: 'SHA-1', salt, iterations },
    passwordKey,
    { name: 'AES-CBC', length: 128 },
    false,
    ['encrypt', 'decrypt'],
  );

  // .iwpv2 中的 64 字节校验块不含 PKCS#7 填充；用末 16 字节密文作 IV 加密空数组拼出合法填充块，供 Web Crypto 解密
  const paddedCipher = new Uint8Array(80);
  paddedCipher.set(encryptedVerifier, 0);
  const padBlock = await subtle.encrypt({ name: 'AES-CBC', iv: header.slice(88, 104) }, key, new Uint8Array(0));
  paddedCipher.set(new Uint8Array(padBlock), 64);

  let decoded: Uint8Array;
  try {
    decoded = new Uint8Array(await subtle.decrypt({ name: 'AES-CBC', iv }, key, paddedCipher));
  } catch {
    throw new NumbersPasswordError('密码不正确，请重试');
  }
  try {
    if (decoded.length !== 64) throw new NumbersPasswordError('密码不正确，请重试');
    const digest = new Uint8Array(await subtle.digest('SHA-256', decoded.slice(0, 32)));
    for (let i = 0; i < 32; i++) {
      if (digest[i] !== decoded[32 + i]) throw new NumbersPasswordError('密码不正确，请重试');
    }
    return key;
  } finally {
    decoded.fill(0);
  }
}

async function decryptIwa(subtle: SubtleCrypto, key: CryptoKey, raw: Uint8Array, name: string): Promise<Uint8Array> {
  const cipherLen = raw.length - BLOCK_SIZE - TAIL_BYTES;
  if (cipherLen < BLOCK_SIZE || cipherLen % BLOCK_SIZE !== 0) {
    throw new Error(`加密的 Numbers 数据已损坏（${name}）`);
  }
  const iv = raw.slice(0, BLOCK_SIZE);
  const ciphertext = raw.slice(BLOCK_SIZE, raw.length - TAIL_BYTES);
  let decoded: Uint8Array;
  try {
    decoded = new Uint8Array(await subtle.decrypt({ name: 'AES-CBC', iv }, key, ciphertext));
  } catch {
    throw new Error(`解密 Numbers 数据失败（${name}）`);
  }
  if (decoded.length < BLOCK_SIZE) throw new Error(`解密后的 Numbers 数据不完整（${name}）`);
  const payload = decoded.slice(BLOCK_SIZE);
  decoded.fill(0);
  return payload;
}

/** 检查 Numbers 压缩包：未加密直接放行（有外层包目录时顺带展平），加密则返回解密句柄 */
export async function inspectNumbers(name: string, buf: ArrayBuffer): Promise<NumbersInspection> {
  if (!maybeNumbers(name, buf)) return { kind: 'passthrough' };

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(buf);
  } catch {
    if (/\.numbers$/i.test(name)) throw new Error('无法读取这个 Numbers 文件，格式可能不受支持或已损坏');
    return { kind: 'passthrough' };
  }

  const norm = normalizeZip(zip);
  if (hasLegacyIwork09Encryption(norm)) {
    throw new Error('暂不支持旧版 Numbers \'09 加密格式，请先用新版 Numbers 重新保存');
  }

  let verifierEntry = getEntry(norm, '.iwpv2');
  let hintEntry = getEntry(norm, '.iwph');
  if (!verifierEntry) {
    // 少数打包方式可能把 .iwpv2 放在 Index.zip 里
    const indexZipEntry = getEntry(norm, 'Index.zip');
    if (indexZipEntry) {
      const inner = await JSZip.loadAsync(await indexZipEntry.async('arraybuffer'));
      const innerNorm = normalizeZip(inner);
      verifierEntry = getEntry(innerNorm, '.iwpv2');
      hintEntry ??= getEntry(innerNorm, '.iwph');
    }
  }

  if (!verifierEntry) {
    if (hintEntry) throw new Error('Numbers 加密校验文件（.iwpv2）缺失，无法打开');
    if (!getEntry(norm, 'Index.zip') && !getEntry(norm, 'Index/Document.iwa')) {
      if (getEntry(norm, 'index.xml') || getEntry(norm, 'index.xml.gz')) {
        throw new Error('暂不支持旧版 Numbers \'08/\'09 格式，请先用新版 Numbers 重新保存');
      }
      return { kind: 'passthrough' };
    }
    if (!norm.unwrapped) return { kind: 'passthrough' };
    // 带外层目录的未加密 Numbers，展平为标准 Index/*.iwa 供 SheetJS 解析
    const iwas = await collectIwaEntries(norm);
    const out = new JSZip();
    for (const [path, file] of iwas) out.file(path, await file.async('uint8array'));
    return { kind: 'ready', buf: await out.generateAsync({ type: 'arraybuffer', compression: 'STORE' }) };
  }

  const header = await verifierEntry.async('uint8array');
  if (header.length !== VERIFIER_SIZE) throw new Error('Numbers 加密校验数据损坏，无法解析');
  const view = new DataView(header.buffer, header.byteOffset, header.byteLength);
  const version = view.getUint16(0, true);
  const format = view.getUint16(2, true);
  const iterations = view.getUint32(4, true);
  if (version !== 2 || format !== 1) {
    throw new Error(`暂不支持此版本的 Numbers 加密格式（v${version}.${format}）`);
  }
  if (!iterations || iterations > MAX_ITERATIONS) {
    throw new Error('Numbers 密钥迭代次数异常，无法解析');
  }

  const hint = hintEntry ? new TextDecoder().decode(await hintEntry.async('uint8array')).trim() : '';

  return {
    kind: 'encrypted',
    hint,
    async decrypt(password: string): Promise<ArrayBuffer> {
      if (!password) throw new NumbersPasswordError('请输入密码');
      const subtle = globalThis.crypto?.subtle;
      if (!subtle) {
        throw new Error('当前环境未开启 Web Crypto（需要 HTTPS 或 localhost），无法在本地解密');
      }
      const key = await verifyAndDeriveKey(subtle, header, password);
      const iwas = await collectIwaEntries(norm);
      if (!iwas.size) throw new Error('Numbers 文件中缺少数据内容（Index/*.iwa）');

      const out = new JSZip();
      await Promise.all(
        [...iwas.entries()].map(async ([path, file]) => {
          const raw = await file.async('uint8array');
          const plain = await decryptIwa(subtle, key, raw, path);
          out.file(path, plain);
        }),
      );
      return out.generateAsync({ type: 'arraybuffer', compression: 'STORE' });
    },
  };
}

function isNeededPackageFile(rel: string): boolean {
  const lower = rel.toLowerCase();
  return (
    lower === '.iwpv2' ||
    lower === '.iwph' ||
    lower === 'index.zip' ||
    lower.endsWith('.iwa') ||
    lower.endsWith('.iwencrypted') ||
    lower === 'index.xml' ||
    lower === 'index.xml.gz'
  );
}

/** 把 macOS 拖入的 `.numbers` 软件包目录打包成内存 ZIP（支持单文件和加密软件包） */
export async function packNumbersDirectory(dir: FileSystemDirectoryHandle): Promise<ArrayBuffer> {
  const out = new JSZip();
  async function walk(handle: FileSystemDirectoryHandle, prefix: string) {
    for await (const [name, child] of handle.entries()) {
      const rel = prefix ? `${prefix}/${name}` : name;
      if (child.kind === 'directory') {
        if (name === '__MACOSX') continue;
        await walk(child as FileSystemDirectoryHandle, rel);
      } else if (isNeededPackageFile(rel)) {
        const file = await (child as FileSystemFileHandle).getFile();
        out.file(rel, await file.arrayBuffer());
      }
    }
  }
  await walk(dir, '');
  return out.generateAsync({ type: 'arraybuffer', compression: 'STORE' });
}

/** Safari 等不支持 getAsFileSystemHandle 的浏览器：用 webkitGetAsEntry 打包 `.numbers` 软件包 */
export async function packNumbersEntry(entry: FileSystemDirectoryEntry): Promise<ArrayBuffer> {
  const out = new JSZip();
  const readAll = (dir: FileSystemDirectoryEntry) =>
    new Promise<FileSystemEntry[]>((resolve, reject) => {
      const reader = dir.createReader();
      const all: FileSystemEntry[] = [];
      const next = () =>
        reader.readEntries((batch) => {
          if (!batch.length) resolve(all);
          else {
            all.push(...batch);
            next();
          }
        }, reject);
      next();
    });
  const readFile = (f: FileSystemFileEntry) => new Promise<File>((resolve, reject) => f.file(resolve, reject));

  async function walk(dir: FileSystemDirectoryEntry, prefix: string) {
    for (const child of await readAll(dir)) {
      const rel = prefix ? `${prefix}/${child.name}` : child.name;
      if (child.isDirectory) {
        if (child.name === '__MACOSX') continue;
        await walk(child as FileSystemDirectoryEntry, rel);
      } else if (child.isFile && isNeededPackageFile(rel)) {
        const file = await readFile(child as FileSystemFileEntry);
        out.file(rel, await file.arrayBuffer());
      }
    }
  }
  await walk(entry, '');
  return out.generateAsync({ type: 'arraybuffer', compression: 'STORE' });
}
