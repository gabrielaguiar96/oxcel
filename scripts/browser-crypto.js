// The `crypto` of Node for the files in dist/. The one of browserify has every cipher and signature, and was a quarter of
// these files. A workbook needs the hash of a password for its protection (SHA-512), and random bytes.
// The browser has a SHA-512 too, but gives it later: with 100,000 in a row, that takes much longer
/* eslint-disable no-bitwise */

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
const START = wordsOf(
  '6a09e667f3bcc908bb67ae8584caa73b3c6ef372fe94f82ba54ff53a5f1d36f1510e527fade682d19b05688c2b3e6c1f1f83d9abfb41bd6b' +
  '5be0cd19137e2179'
);

const BLOCK = 128;

// A number of 64 bits is two of 32: high, low
class Sha512 {
  constructor() {
    this.state = START.slice();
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
    const size = Math.ceil((bytes.length + 17) / BLOCK) * BLOCK;
    const all = new Uint8Array(size);
    all.set(bytes);
    all[bytes.length] = 0x80;
    const view = new DataView(all.buffer);
    view.setUint32(size - 8, Math.floor(bytes.length / 0x20000000));
    view.setUint32(size - 4, bytes.length << 3);
    for (let at = 0; at < size; at += BLOCK) this.take(view, at);
    const result = Buffer.alloc(64);
    this.state.forEach((word, i) => result.writeInt32BE(word, i * 4));
    return result;
  }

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

const createHash = name => {
  if (name !== 'sha512') throw new Error(`Digest method not supported: ${name}`);
  return new Sha512();
};

module.exports = {
  createHash,
  getHashes: () => ['sha512'],
  randomBytes: size => global.crypto.getRandomValues(Buffer.alloc(size)),
};
