// The `crypto` of Node for the files in dist/. The one of browserify has every cipher and signature, and was a quarter of
// these files. A workbook needs the hash of a password, AES if the whole file has one, and random bytes.
// The browser has these too, but gives them later: with 100,000 in a row, that takes much longer. And a page without
// https does not get them
/* eslint-disable max-classes-per-file, no-bitwise, no-mixed-operators */

// The constants of FIPS 180-4, 64 bits each
const wordsOf = hex => Int32Array.from(hex.match(/.{8}/g), word => parseInt(word, 16));
const K = wordsOf(
  '428a2f98d728ae227137449123ef65cdb5c0fbcfec4d3b2fe9b5dba58189dbbc3956c25bf348b53859f111f1b605d019923f82a4af194f9b' +
  'ab1c5ed5da6d8118d807aa98a303024212835b0145706fbe243185be4ee4b28c550c7dc3d5ffb4e272be5d74f27b896f80deb1fe3b1696b1' +
  '9bdc06a725c71235c19bf174cf692694e49b69c19ef14ad2efbe4786384f25e30fc19dc68b8cd5b5240ca1cc77ac9c652de92c6f592b0275' +
  '4a7484aa6ea6e4835cb0a9dcbd41fbd476f988da831153b5983e5152ee66dfaba831c66d2db43210b00327c898fb213fbf597fc7beef0ee4' +
  'c6e00bf33da88fc2d5a79147930aa72506ca6351e003826f142929670a0e6e7027b70a8546d22ffc2e1b21385c26c9264d2c6dfc5ac42aed' +
  '53380d139d95b3df650a73548baf63de766a0abb3c77b2a881c2c92e47edaee692722c851482353ba2bfe8a14cf10364a81a664bbc423001' +
  'c24b8b70d0f89791c76c51a30654be30d192e819d6ef5218d69906245565a910f40e35855771202a106aa07032bbd1b819a4c116b8d2d0c8' +
  '1e376c085141ab532748774cdf8eeb9934b0bcb5e19b48a8391c0cb3c5c95a634ed8aa4ae3418acb5b9cca4f7763e373682e6ff3d6b2b8a3' +
  '748f82ee5defb2fc78a5636f43172f6084c87814a1f0ab728cc702081a6439ec90befffa23631e28a4506cebde82bde9bef9a3f7b2c67915' +
  'c67178f2e372532bca273eceea26619cd186b8c721c0c207eada7dd6cde0eb1ef57d4f7fee6ed17806f067aa72176fba0a637dc5a2c898a6' +
  '113f9804bef90dae1b710b35131c471b28db77f523047d8432caab7b40c724933c9ebe0a15c9bebc431d67c49c100d4c4cc5d4becb3e42b6' +
  '597f299cfc657e2a5fcb6fab3ad6faec6c44198c4a475817'
);
const START_512 = wordsOf(
  '6a09e667f3bcc908bb67ae8584caa73b3c6ef372fe94f82ba54ff53a5f1d36f1510e527fade682d19b05688c2b3e6c1f1f83d9abfb41bd6b' +
  '5be0cd19137e2179'
);

const START_384 = wordsOf(
  'cbbb9d5dc1059ed8629a292a367cd5079159015a3070dd17152fecd8f70e5939' +
  '67332667ffc00b318eb44a8768581511db0c2e0d64f98fa747b5481dbefa4fa4'
);
// SHA-256 has the first half of each of these, and of the first 64 numbers of K
const highOf = words => words.filter((_, i) => i % 2 === 0);
const START_256 = highOf(START_512);
const K_256 = highOf(K).slice(0, 64);
const START_1 = wordsOf('67452301efcdab8998badcfe10325476c3d2e1f0');


class Hash {
  // `block` and `length` in bytes
  constructor(start, block, length) {
    this.state = start.slice();
    this.block = block;
    this.length = length;
    this.words = new Int32Array(160);
    this.list = [];
  }

  update(bytes) {
    this.list.push(bytes);
    return this;
  }

  digest() {
    const bytes = this.list.length === 1 ? this.list[0] : Buffer.concat(this.list);
    // a one, zeros, and how many bits there were
    const size = Math.ceil((bytes.length + 1 + this.block / 8) / this.block) * this.block;
    const all = new Uint8Array(size);
    all.set(bytes);
    all[bytes.length] = 0x80;
    const view = new DataView(all.buffer);
    view.setUint32(size - 8, Math.floor(bytes.length / 0x20000000));
    view.setUint32(size - 4, bytes.length << 3);
    for (let at = 0; at < size; at += this.block) this.take(view, at);
    const result = Buffer.alloc(this.state.length * 4);
    this.state.forEach((word, i) => result.writeInt32BE(word, i * 4));
    return result.slice(0, this.length);
  }
}

class Sha1 extends Hash {
  take(view, at) {
    const {state, words: w} = this;
    for (let i = 0; i < 16; i++) w[i] = view.getInt32(at + i * 4);
    for (let i = 16; i < 80; i++) {
      const word = w[i - 3] ^ w[i - 8] ^ w[i - 14] ^ w[i - 16];
      w[i] = (word << 1) | (word >>> 31);
    }
    let [a, b, c, d, e] = state;
    for (let i = 0; i < 80; i++) {
      let mix;
      if (i < 20) mix = ((b & c) | (~b & d)) + 0x5a827999;
      else if (i < 40) mix = (b ^ c ^ d) + 0x6ed9eba1;
      else if (i < 60) mix = ((b & c) | (b & d) | (c & d)) + 0x8f1bbcdc;
      else mix = (b ^ c ^ d) + 0xca62c1d6;
      const next = (((a << 5) | (a >>> 27)) + mix + e + w[i]) | 0;
      e = d;
      d = c;
      c = (b << 30) | (b >>> 2);
      b = a;
      a = next;
    }
    [a, b, c, d, e].forEach((word, i) => (state[i] += word));
  }
}

class Sha256 extends Hash {
  take(view, at) {
    const {state, words: w} = this;
    const turn = (x, n) => (x >>> n) | (x << (32 - n));
    for (let i = 0; i < 16; i++) w[i] = view.getInt32(at + i * 4);
    for (let i = 16; i < 64; i++) {
      const [x, y] = [w[i - 15], w[i - 2]];
      w[i] = w[i - 16] + (turn(x, 7) ^ turn(x, 18) ^ (x >>> 3)) + w[i - 7] + (turn(y, 17) ^ turn(y, 19) ^ (y >>> 10));
    }
    let [a, b, c, d, e, f, g, h] = state;
    for (let i = 0; i < 64; i++) {
      const first = (h + (turn(e, 6) ^ turn(e, 11) ^ turn(e, 25)) + ((e & f) ^ (~e & g)) + K_256[i] + w[i]) | 0;
      const second = ((turn(a, 2) ^ turn(a, 13) ^ turn(a, 22)) + ((a & b) ^ (a & c) ^ (b & c))) | 0;
      h = g;
      g = f;
      f = e;
      e = (d + first) | 0;
      d = c;
      c = b;
      b = a;
      a = (first + second) | 0;
    }
    [a, b, c, d, e, f, g, h].forEach((word, i) => (state[i] += word));
  }
}

// A number of 64 bits is two of 32: high, low
class Sha512 extends Hash {
  take(view, at) {
    const {state, words: w} = this;
    for (let i = 0; i < 32; i++) w[i] = view.getInt32(at + i * 4);
    for (let i = 32; i < 160; i += 2) {
      const h15 = w[i - 30];
      const l15 = w[i - 29];
      const h2 = w[i - 4];
      const l2 = w[i - 3];
      const low =
        (w[i - 31] >>> 0) +
        (((l15 >>> 1) ^ (h15 << 31) ^ (l15 >>> 8) ^ (h15 << 24) ^ (l15 >>> 7) ^ (h15 << 25)) >>> 0) +
        (w[i - 13] >>> 0) +
        (((l2 >>> 19) ^ (h2 << 13) ^ (h2 >>> 29) ^ (l2 << 3) ^ (l2 >>> 6) ^ (h2 << 26)) >>> 0);
      w[i + 1] = low;
      w[i] =
        w[i - 32] +
        ((h15 >>> 1) ^ (l15 << 31) ^ (h15 >>> 8) ^ (l15 << 24) ^ (h15 >>> 7)) +
        w[i - 14] +
        ((h2 >>> 19) ^ (l2 << 13) ^ (l2 >>> 29) ^ (h2 << 3) ^ (h2 >>> 6)) +
        Math.floor(low / 0x100000000);
    }
    let [ah, al, bh, bl, ch, cl, dh, dl, eh, el, fh, fl, gh, gl, hh, hl] = state;
    for (let i = 0; i < 160; i += 2) {
      const low1 =
        (hl >>> 0) +
        (((el >>> 14) ^ (eh << 18) ^ (el >>> 18) ^ (eh << 14) ^ (eh >>> 9) ^ (el << 23)) >>> 0) +
        ((gl ^ (el & (fl ^ gl))) >>> 0) +
        (K[i + 1] >>> 0) +
        (w[i + 1] >>> 0);
      const high1 =
        (hh +
          ((eh >>> 14) ^ (el << 18) ^ (eh >>> 18) ^ (el << 14) ^ (el >>> 9) ^ (eh << 23)) +
          (gh ^ (eh & (fh ^ gh))) +
          K[i] +
          w[i] +
          Math.floor(low1 / 0x100000000)) |
        0;
      const low2 =
        (((al >>> 28) ^ (ah << 4) ^ (ah >>> 2) ^ (al << 30) ^ (ah >>> 7) ^ (al << 25)) >>> 0) +
        (((al & bl) | (cl & (al | bl))) >>> 0);
      const high2 =
        ((ah >>> 28) ^ (al << 4) ^ (al >>> 2) ^ (ah << 30) ^ (al >>> 7) ^ (ah << 25)) +
        ((ah & bh) | (ch & (ah | bh))) +
        Math.floor(low2 / 0x100000000);
      hh = gh;
      hl = gl;
      gh = fh;
      gl = fl;
      fh = eh;
      fl = el;
      const low = (dl >>> 0) + ((low1 | 0) >>> 0);
      eh = (dh + high1 + Math.floor(low / 0x100000000)) | 0;
      el = low | 0;
      dh = ch;
      dl = cl;
      ch = bh;
      cl = bl;
      bh = ah;
      bl = al;
      const first = ((low1 | 0) >>> 0) + ((low2 | 0) >>> 0);
      ah = (high1 + high2 + Math.floor(first / 0x100000000)) | 0;
      al = first | 0;
    }
    [ah, al, bh, bl, ch, cl, dh, dl, eh, el, fh, fl, gh, gl, hh, hl].forEach((word, i, all) => {
      if (i % 2) return;
      const low = (state[i + 1] >>> 0) + (all[i + 1] >>> 0);
      state[i] += word + Math.floor(low / 0x100000000);
      state[i + 1] = low;
    });
  }
}

const HASHES = {
  sha1: () => new Sha1(START_1, 64, 20),
  sha256: () => new Sha256(START_256, 64, 32),
  sha384: () => new Sha512(START_384, 128, 48),
  sha512: () => new Sha512(START_512, 128, 64),
};

const createHash = name => {
  if (!HASHES[name]) throw new Error(`Digest method not supported: ${name}`);
  return HASHES[name]();
};

// AES (FIPS 197), with tables of a whole round
let tables;
const makeTables = () => {
  const box = new Uint8Array(256);
  const back = new Uint8Array(256);
  const double = value => (value << 1) ^ (value & 0x80 ? 0x11b : 0);
  // all the values but 0, as powers of 3, and those of 1/3 next to them
  let p = 1;
  let q = 1;
  do {
    p ^= double(p);
    q ^= q << 1;
    q ^= q << 2;
    q ^= q << 4;
    q &= 0xff;
    if (q & 0x80) q ^= 0x09;
    const x = q ^ (q << 1) ^ (q << 2) ^ (q << 3) ^ (q << 4);
    box[p] = (x ^ (x >>> 8) ^ 0x63) & 0xff;
  } while (p !== 1);
  box[0] = 0x63;
  box.forEach((value, i) => (back[value] = i));
  const [into, out] = [0, 1].map(() => [0, 1, 2, 3].map(() => new Int32Array(256)));
  for (let i = 0; i < 256; i++) {
    const s = box[i];
    let word = (double(s) << 24) | (s << 16) | (s << 8) | (double(s) ^ s);
    const b = back[i];
    const [b2, b4] = [double(b), double(double(b))];
    const b8 = double(b4);
    let other = ((b8 ^ b4 ^ b2) << 24) | ((b8 ^ b) << 16) | ((b8 ^ b4 ^ b) << 8) | (b8 ^ b2 ^ b);
    for (let k = 0; k < 4; k++) {
      into[k][i] = word;
      out[k][i] = other;
      word = (word << 24) | (word >>> 8);
      other = (other << 24) | (other >>> 8);
    }
  }
  tables = {box, back, into, out};
};

class Aes {
  constructor(name, key, iv, isBack) {
    if (!tables) makeTables();
    const {box, out} = tables;
    this.isBack = isBack;
    this.last = /-cbc$/.test(name) ? Int32Array.from([0, 1, 2, 3], i => iv.readInt32BE(i * 4)) : undefined;
    const size = key.length / 4;
    const rounds = size + 6;
    const words = new Int32Array((rounds + 1) * 4);
    const boxed = word => (box[word >>> 24] << 24) | (box[(word >>> 16) & 255] << 16) | (box[(word >>> 8) & 255] << 8) | box[word & 255];
    let round = 1;
    for (let i = 0; i < words.length; i++) {
      if (i < size) {
        words[i] = key.readInt32BE(i * 4);
      } else {
        let word = words[i - 1];
        if (i % size === 0) {
          word = boxed((word << 8) | (word >>> 24)) ^ (round << 24);
          round = (round << 1) ^ (round & 0x80 ? 0x11b : 0);
        } else if (size > 6 && i % size === 4) {
          word = boxed(word);
        }
        words[i] = words[i - size] ^ word;
      }
    }
    this.words = words;
    if (isBack) {
      // from the last round to the first, and all between them as the tables need it
      this.words = Int32Array.from(words, (_, i) => {
        const word = words[words.length - 4 - (i & ~3) + (i & 3)];
        if (i < 4 || i >= words.length - 4) return word;
        return [24, 16, 8, 0].reduce((sum, shift, k) => sum ^ out[k][box[(word >>> shift) & 255]], 0);
      });
    }
  }

  setAutoPadding() {}

  final() {
    return Buffer.alloc(0);
  }

  update(bytes) {
    const {words, last, isBack} = this;
    const [t0, t1, t2, t3] = isBack ? tables.out : tables.into;
    const box = isBack ? tables.back : tables.box;
    const result = Buffer.alloc(bytes.length);
    const from = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
    const to = new DataView(result.buffer, result.byteOffset, result.length);
    const isChained = !!last;
    let [l0, l1, l2, l3] = last || [0, 0, 0, 0];
    const end = words.length - 4;
    const lastRound = (a, b, c, d, i) =>
      ((box[a >>> 24] << 24) | (box[(b >>> 16) & 255] << 16) | (box[(c >>> 8) & 255] << 8) | box[d & 255]) ^ words[end + i];
    for (let at = 0; at < bytes.length; at += 16) {
      const i0 = from.getInt32(at);
      const i1 = from.getInt32(at + 4);
      const i2 = from.getInt32(at + 8);
      const i3 = from.getInt32(at + 12);
      let a = i0 ^ words[0];
      let b = i1 ^ words[1];
      let c = i2 ^ words[2];
      let d = i3 ^ words[3];
      if (isChained && !isBack) {
        a ^= l0;
        b ^= l1;
        c ^= l2;
        d ^= l3;
      }
      // the rows move to the left, or to the right on the way back
      if (isBack) [b, d] = [d, b];
      for (let i = 4; i < end; i += 4) {
        const n0 = t0[a >>> 24] ^ t1[(b >>> 16) & 255] ^ t2[(c >>> 8) & 255] ^ t3[d & 255] ^ words[i];
        const n1 = t0[b >>> 24] ^ t1[(c >>> 16) & 255] ^ t2[(d >>> 8) & 255] ^ t3[a & 255] ^ words[isBack ? i + 3 : i + 1];
        const n2 = t0[c >>> 24] ^ t1[(d >>> 16) & 255] ^ t2[(a >>> 8) & 255] ^ t3[b & 255] ^ words[i + 2];
        d = t0[d >>> 24] ^ t1[(a >>> 16) & 255] ^ t2[(b >>> 8) & 255] ^ t3[c & 255] ^ words[isBack ? i + 1 : i + 3];
        a = n0;
        b = n1;
        c = n2;
      }
      let o0 = lastRound(a, b, c, d, 0);
      let o1 = lastRound(b, c, d, a, isBack ? 3 : 1);
      let o2 = lastRound(c, d, a, b, 2);
      let o3 = lastRound(d, a, b, c, isBack ? 1 : 3);
      if (isBack) {
        [o1, o3] = [o3, o1];
        if (isChained) {
          o0 ^= l0;
          o1 ^= l1;
          o2 ^= l2;
          o3 ^= l3;
          l0 = i0;
          l1 = i1;
          l2 = i2;
          l3 = i3;
        }
      } else {
        l0 = o0;
        l1 = o1;
        l2 = o2;
        l3 = o3;
      }
      to.setInt32(at, o0);
      to.setInt32(at + 4, o1);
      to.setInt32(at + 8, o2);
      to.setInt32(at + 12, o3);
    }
    if (last) last.set([l0, l1, l2, l3]);
    return result;
  }
}

module.exports = {
  createHash,
  getHashes: () => Object.keys(HASHES),
  // only whole blocks, without what others add to fill the last one
  createCipheriv: (name, key, iv) => new Aes(name, key, iv, false),
  createDecipheriv: (name, key, iv) => new Aes(name, key, iv, true),
  randomBytes: size => global.crypto.getRandomValues(Buffer.alloc(size)),
};
