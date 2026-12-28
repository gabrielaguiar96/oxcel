//! The second half of a deflate compressor: somebody else finds the matches. This makes the
//! Huffman codes and the bits (RFC 1951).

const LITERALS: usize = 286;
const DISTANCES: usize = 30;
/// tokens in a block
const BLOCK: usize = 1 << 16;

/// base length of the codes 257 to 285, and how many more bits they have
const LENGTH_BASE: [u16; 29] = [
    3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195,
    227, 258,
];
const LENGTH_BITS: [u8; 29] = [
    0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0,
];

const LENGTH_CODE: [u8; 256] = {
    let mut table = [0; 256];
    let mut code = 0;
    let mut length = 3;
    while length <= 258 {
        while code < 28 && LENGTH_BASE[code + 1] as usize <= length {
            code += 1;
        }
        table[length - 3] = code as u8;
        length += 1;
    }
    table
};

/// (code, extra bits) of a distance from 1 to 32768
#[inline(always)]
fn distance_code(distance: u32) -> (u32, u32) {
    let d = distance - 1;
    if d < 4 {
        return (d, 0);
    }
    let log = 31 - d.leading_zeros();
    (log * 2 + ((d >> (log - 1)) & 1), log - 1)
}

pub struct Deflate {
    /// a literal, or 1 << 31 | code of the distance << 24 | (distance - 1) << 9 | length
    tokens: Vec<u32>,
    literals: [u32; LITERALS],
    distances: [u32; DISTANCES],
    out: Vec<u8>,
    bits: u64,
    count: u32,
}

/// Lengths of a Huffman code with at most `max` bits
fn code_lengths(counts: &[u32], max: u32, lengths: &mut [u8]) {
    lengths.fill(0);
    let mut leaves: Vec<(u32, u16)> = counts
        .iter()
        .enumerate()
        .filter(|(_, n)| **n > 0)
        .map(|(i, n)| (*n, i as u16))
        .collect();
    if leaves.len() < 2 {
        // a code of one bit, also if there is nothing: some readers do not take an empty code
        lengths[leaves.first().map_or(0, |leaf| leaf.1 as usize)] = 1;
        return;
    }
    leaves.sort_unstable();
    let n = leaves.len();
    // two queues: the leaves, and the nodes that come out in order
    let mut weight: Vec<u64> = leaves.iter().map(|leaf| leaf.0 as u64).collect();
    let mut parent = vec![0usize; 2 * n - 1];
    let (mut leaf, mut node) = (0, n);
    for _ in 0..n - 1 {
        let next = weight.len();
        let mut take = || {
            let at = if leaf < n && (node >= next || weight[leaf] <= weight[node]) {
                leaf += 1;
                leaf - 1
            } else {
                node += 1;
                node - 1
            };
            parent[at] = next;
            weight[at]
        };
        let sum = take() + take();
        weight.push(sum);
    }
    let mut depth = vec![0u32; 2 * n - 1];
    let mut per_length = [0u32; 33];
    for at in (0..2 * n - 2).rev() {
        depth[at] = depth[parent[at]] + 1;
        if at < n {
            per_length[depth[at].min(max) as usize] += 1;
        }
    }
    // the ones that were too long took more than the code has: make others longer
    let mut total: u64 = (1..=max)
        .map(|l| (per_length[l as usize] as u64) << (max - l))
        .sum();
    while total > 1 << max {
        let mut l = max - 1;
        while per_length[l as usize] == 0 {
            l -= 1;
        }
        per_length[l as usize] -= 1;
        per_length[l as usize + 1] += 2;
        per_length[max as usize] -= 1;
        total -= 1;
    }
    let mut at = 0;
    for l in (1..=max).rev() {
        for _ in 0..per_length[l as usize] {
            lengths[leaves[at].1 as usize] = l as u8;
            at += 1;
        }
    }
}

/// The codes for these lengths, with the bits in the order of the file
fn codes(lengths: &[u8], out: &mut [u32]) {
    let mut per_length = [0u32; 17];
    for l in lengths {
        per_length[*l as usize] += 1;
    }
    per_length[0] = 0;
    let mut next = [0u32; 17];
    for l in 1..16 {
        next[l + 1] = (next[l] + per_length[l]) << 1;
    }
    for (i, l) in lengths.iter().enumerate() {
        if *l > 0 {
            out[i] = next[*l as usize].reverse_bits() >> (32 - *l as u32);
            next[*l as usize] += 1;
        }
    }
}

impl Deflate {
    /// `tokens` may be the memory that `finish` gave back
    pub fn new(expected: usize, mut tokens: Vec<u32>) -> Self {
        tokens.reserve(BLOCK + 512);
        Deflate {
            tokens,
            literals: [0; LITERALS],
            distances: [0; DISTANCES],
            out: Vec::with_capacity(expected),
            bits: 0,
            count: 0,
        }
    }

    #[inline(always)]
    pub fn literal(&mut self, byte: u8) {
        self.literals[byte as usize] += 1;
        self.tokens.push(byte as u32);
    }

    /// 3 to 258 bytes that are also `distance` bytes back, 32768 at most
    #[inline(always)]
    pub fn matched(&mut self, length: usize, distance: usize) {
        self.literals[257 + LENGTH_CODE[(length - 3) & 255] as usize] += 1;
        let distance = distance as u32;
        let (code, _) = distance_code(distance);
        self.distances[code as usize % DISTANCES] += 1;
        self.tokens
            .push(1 << 31 | code << 24 | (distance - 1) << 9 | length as u32);
    }

    /// Call it now and then: it ends the block when it is long enough
    #[inline(always)]
    pub fn check(&mut self) {
        if self.tokens.len() >= BLOCK {
            self.block(false);
        }
    }

    #[inline(always)]
    fn put(&mut self, value: u32, n: u32) {
        self.bits |= (value as u64) << self.count;
        self.count += n;
        if self.count >= 32 {
            self.out.extend_from_slice(&(self.bits as u32).to_le_bytes());
            self.bits >>= 32;
            self.count -= 32;
        }
    }

    pub fn block(&mut self, last: bool) {
        self.literals[256] = 1;
        let mut lengths = [0u8; LITERALS + DISTANCES];
        let (literal_lengths, distance_lengths) = lengths.split_at_mut(LITERALS);
        code_lengths(&self.literals, 15, literal_lengths);
        code_lengths(&self.distances, 15, distance_lengths);
        let mut literal_codes = [0u32; LITERALS];
        let mut distance_codes = [0u32; DISTANCES];
        codes(literal_lengths, &mut literal_codes);
        codes(distance_lengths, &mut distance_codes);

        let n_literals = 257.max(literal_lengths.iter().rposition(|l| *l > 0).unwrap_or(0) + 1);
        let n_distances = distance_lengths.iter().rposition(|l| *l > 0).unwrap_or(0) + 1;
        // the lengths of both codes, with runs: (symbol, more bits, how many)
        let all: Vec<u8> = [&literal_lengths[..n_literals], &distance_lengths[..n_distances]].concat();
        let mut runs: Vec<(u8, u32, u32)> = vec![];
        let mut i = 0;
        while i < all.len() {
            let value = all[i];
            let mut run = all[i..].iter().take_while(|l| **l == value).count();
            i += run;
            if value == 0 {
                while run >= 3 {
                    let n = run.min(138);
                    runs.push(if n < 11 {
                        (17, n as u32 - 3, 3)
                    } else {
                        (18, n as u32 - 11, 7)
                    });
                    run -= n;
                }
            } else {
                runs.push((value, 0, 0));
                run -= 1;
                while run >= 3 {
                    let n = run.min(6);
                    runs.push((16, n as u32 - 3, 2));
                    run -= n;
                }
            }
            for _ in 0..run {
                runs.push((value, 0, 0));
            }
        }
        let mut counts = [0u32; 19];
        for run in &runs {
            counts[run.0 as usize] += 1;
        }
        let mut run_lengths = [0u8; 19];
        let mut run_codes = [0u32; 19];
        code_lengths(&counts, 7, &mut run_lengths);
        codes(&run_lengths, &mut run_codes);
        const ORDER: [usize; 19] = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];
        let n_runs = 4.max(ORDER.iter().rposition(|i| run_lengths[*i] > 0).unwrap_or(0) + 1);

        self.put(last as u32 | 2 << 1, 3);
        self.put(n_literals as u32 - 257, 5);
        self.put(n_distances as u32 - 1, 5);
        self.put(n_runs as u32 - 4, 4);
        for i in &ORDER[..n_runs] {
            self.put(run_lengths[*i] as u32, 3);
        }
        for (symbol, more, bits) in runs {
            self.put(run_codes[symbol as usize], run_lengths[symbol as usize] as u32);
            self.put(more, bits);
        }

        // code << 8 | bits for each literal; for the lengths, with the extra bits in it
        let literal: [u32; 256] = std::array::from_fn(|i| literal_codes[i] << 8 | literal_lengths[i] as u32);
        let length: [u32; 256] = std::array::from_fn(|i| {
            let code = LENGTH_CODE[i] as usize;
            let bits = literal_lengths[257 + code] as u32;
            let more = (i + 3) as u32 - LENGTH_BASE[code] as u32;
            (literal_codes[257 + code] | more << bits) << 8 | (bits + LENGTH_BITS[code] as u32)
        });
        // the same for each code of a distance, and how many extra bits come after it
        let distance: [(u32, u32); 32] = std::array::from_fn(|code| {
            let bits = *distance_lengths.get(code).unwrap_or(&0) as u32;
            let code_bits = *distance_codes.get(code).unwrap_or(&0);
            (code_bits << 8 | bits, (code as u32 / 2).saturating_sub(1))
        });
        let tokens = std::mem::take(&mut self.tokens);
        let (mut bits, mut count) = (self.bits, self.count);
        let mut at = self.out.len();
        // 48 bits for a token at most, and room for the last 8 bytes
        self.out.resize(at + tokens.len() * 6 + 16, 0);
        let out = &mut self.out[..];
        // puts the whole bytes of `bits` in the output, and leaves less than 8 bits
        let mut flush = |bits: &mut u64, count: &mut u32| {
            out[at..at + 8].copy_from_slice(&bits.to_le_bytes());
            at += (*count >> 3) as usize;
            *bits >>= *count & !7;
            *count &= 7;
        };
        flush(&mut bits, &mut count);
        for token in &tokens {
            if token >> 31 == 0 {
                let entry = literal[*token as usize & 255];
                bits |= ((entry >> 8) as u64) << count;
                count += entry & 255;
                // a match takes 48 bits
                if count >= 16 {
                    flush(&mut bits, &mut count);
                }
                continue;
            }
            let entry = length[((token & 511) as usize).wrapping_sub(3) & 255];
            bits |= ((entry >> 8) as u64) << count;
            count += entry & 255;
            let (entry, more) = distance[(token >> 24) as usize & 31];
            bits |= ((entry >> 8) as u64) << count;
            count += entry & 255;
            bits |= ((token >> 9 & ((1 << more) - 1)) as u64) << count;
            count += more;
            flush(&mut bits, &mut count);
        }
        self.out.truncate(at);
        self.bits = bits;
        self.count = count;
        self.put(literal_codes[256], literal_lengths[256] as u32);
        self.tokens = tokens;
        self.tokens.clear();
        self.literals.fill(0);
        self.distances.fill(0);
    }

    /// Ends the last block. If more pieces come after this one, an empty stored block takes the
    /// output to a whole byte. Gives the output, and the memory of the tokens for the next one
    pub fn finish(mut self, last: bool) -> (Vec<u8>, Vec<u32>) {
        self.block(last);
        if !last {
            self.put(0, 3);
        }
        while self.count > 0 {
            self.out.push(self.bits as u8);
            self.bits >>= 8;
            self.count = self.count.saturating_sub(8);
        }
        if !last {
            self.out.extend_from_slice(&[0, 0, 255, 255]);
        }
        (self.out, self.tokens)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn unpack(packed: &[u8], size: usize) -> Vec<u8> {
        let mut out = vec![0; size];
        let n = libdeflater::Decompressor::new()
            .deflate_decompress(packed, &mut out)
            .unwrap();
        assert_eq!(n, size);
        out
    }

    /// Each byte is there as often as the last two together: without a limit the longest code has
    /// as many bits as there are bytes
    #[test]
    fn limits_the_length_of_the_codes() {
        for kinds in 2..=24u8 {
            let (mut a, mut b) = (1, 1);
            let mut text = vec![];
            let mut counts = vec![];
            for byte in 0..kinds {
                text.resize(text.len() + a, byte);
                counts.push(a as u32);
                (a, b) = (b, a + b);
            }
            for max in [7, 15] {
                if (kinds as usize) < 1 << max {
                    let mut lengths = vec![0; counts.len()];
                    code_lengths(&counts, max, &mut lengths);
                    assert_eq!(*lengths.iter().max().unwrap() as u32, max.min(kinds as u32 - 1));
                    // the code is complete
                    let total: u32 = lengths.iter().map(|l| 1 << (max - *l as u32)).sum();
                    assert_eq!(total, 1 << max);
                }
            }
            // all in one block, so that these are the counts
            let mut deflate = Deflate::new(0, vec![]);
            text.iter().for_each(|byte| deflate.literal(*byte));
            assert_eq!(unpack(&deflate.finish(true).0, text.len()), text);
        }
    }

    /// The same for the distances, with all the lengths of a match
    #[test]
    fn packs_all_lengths_and_distances() {
        let mut deflate = Deflate::new(0, vec![]);
        let mut text = vec![];
        let mut next = 7u32;
        for _ in 0..32768 {
            next = next.wrapping_mul(1103515245).wrapping_add(12345);
            text.push((next >> 16) as u8);
            deflate.literal(*text.last().unwrap());
        }
        let mut distance = 1;
        let mut repeat = 1;
        while distance <= 32768 {
            for k in 0..repeat {
                let length = 3 + (text.len() + k) % 256;
                deflate.matched(length, distance);
                for _ in 0..length {
                    text.push(text[text.len() - distance]);
                }
                deflate.check();
            }
            distance = if distance == 32768 {
                32769
            } else {
                (distance * 5 / 4 + 1).min(32768)
            };
            repeat = (repeat * 5 / 4 + 1).min(2000);
        }
        deflate.block(false);
        assert_eq!(unpack(&deflate.finish(true).0, text.len()), text);
        assert_eq!(unpack(&Deflate::new(0, vec![]).finish(true).0, 0), []);
    }
}
