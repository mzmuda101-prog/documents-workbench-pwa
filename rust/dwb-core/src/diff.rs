// Linear-space Myers O((N+M)*D) diff algorithm (Myers 1986, Section 4b).
// Eliminates O(N*M) memory allocations (was up to 48 MB) and cell limits on long documents.
// Op codes: 0 = same, 1 = del (from a), 2 = ins (from b).

const OP_SAME: u8 = 0;
const OP_DEL: u8 = 1;
const OP_INS: u8 = 2;

struct Scratch {
    vf: Vec<isize>,
    vb: Vec<isize>,
}

/// Find the middle snake for a[a0..a1] vs b[b0..b1].
/// Returns (x_start, y_start, x_end, y_end) relative to (0, 0) of the subslice.
fn middle_snake(a: &[u32], b: &[u32], sc: &mut Scratch) -> (usize, usize, usize, usize) {
    let n = a.len() as isize;
    let m = b.len() as isize;
    let delta = n - m;
    let odd = (delta & 1) != 0;
    let max_d = (n + m + 1) / 2;
    let v_len = (2 * max_d + 3) as usize;
    let offset = max_d + 1;

    if sc.vf.len() < v_len {
        sc.vf.resize(v_len, 0);
        sc.vb.resize(v_len, 0);
    }
    let vf = &mut sc.vf[..v_len];
    let vb = &mut sc.vb[..v_len];
    vf[(offset + 1) as usize] = 0;
    vb[(offset + 1) as usize] = 0;

    for d in 0..=max_d {
        // Forward search
        let mut k = -d;
        while k <= d {
            let x_start = if k == -d || (k != d && vf[(offset + k - 1) as usize] < vf[(offset + k + 1) as usize]) {
                vf[(offset + k + 1) as usize]
            } else {
                vf[(offset + k - 1) as usize] + 1
            };
            let y_start = x_start - k;
            let mut x = x_start;
            let mut y = y_start;
            while x < n && y < m && a[x as usize] == b[y as usize] {
                x += 1;
                y += 1;
            }
            vf[(offset + k) as usize] = x;

            if odd && k >= delta - (d - 1) && k <= delta + (d - 1) {
                let bk = delta - k;
                if x + vb[(offset + bk) as usize] >= n {
                    return (x_start as usize, y_start as usize, x as usize, y as usize);
                }
            }
            k += 2;
        }

        // Backward search
        let mut k = -d;
        while k <= d {
            let bx_start = if k == -d || (k != d && vb[(offset + k - 1) as usize] < vb[(offset + k + 1) as usize]) {
                vb[(offset + k + 1) as usize]
            } else {
                vb[(offset + k - 1) as usize] + 1
            };
            let by_start = bx_start - k;
            let mut bx = bx_start;
            let mut by = by_start;
            while bx < n && by < m && a[(n - 1 - bx) as usize] == b[(m - 1 - by) as usize] {
                bx += 1;
                by += 1;
            }
            vb[(offset + k) as usize] = bx;

            if !odd && k >= delta - d && k <= delta + d {
                let fk = delta - k;
                if vf[(offset + fk) as usize] + bx >= n {
                    let x0 = (n - bx) as usize;
                    let y0 = (m - by) as usize;
                    let x1 = (n - bx_start) as usize;
                    let y1 = (m - by_start) as usize;
                    return (x0, y0, x1, y1);
                }
            }
            k += 2;
        }
    }

    (0, 0, 0, 0)
}

fn lcs_rec(a: &[u32], b: &[u32], sc: &mut Scratch, ops: &mut Vec<u8>) {
    // Strip common prefix and suffix in O(min(N, M))
    let mut pref = 0;
    let min_len = a.len().min(b.len());
    while pref < min_len && a[pref] == b[pref] {
        pref += 1;
    }
    let mut suff = 0;
    while suff < min_len - pref && a[a.len() - 1 - suff] == b[b.len() - 1 - suff] {
        suff += 1;
    }

    for _ in 0..pref {
        ops.push(OP_SAME);
    }

    let am = &a[pref..a.len() - suff];
    let bm = &b[pref..b.len() - suff];

    if am.is_empty() {
        for _ in 0..bm.len() {
            ops.push(OP_INS);
        }
    } else if bm.is_empty() {
        for _ in 0..am.len() {
            ops.push(OP_DEL);
        }
    } else if am.len() == 1 && bm.len() == 1 {
        // Guaranteed different because prefix/suffix were stripped
        ops.push(OP_DEL);
        ops.push(OP_INS);
    } else {
        let (x0, y0, x1, y1) = middle_snake(am, bm, sc);
        // Guard against degenerate zero-progress split (only possible when D = N+M and no common elem)
        if x0 == 0 && y0 == 0 && x1 == 0 && y1 == 0 {
            for _ in 0..am.len() {
                ops.push(OP_DEL);
            }
            for _ in 0..bm.len() {
                ops.push(OP_INS);
            }
        } else if x0 == 0 && y0 == 0 && x1 == am.len() && y1 == bm.len() {
            for _ in 0..am.len() {
                ops.push(OP_SAME);
            }
        } else {
            lcs_rec(&am[..x0], &bm[..y0], sc, ops);
            for _ in 0..(x1 - x0) {
                ops.push(OP_SAME);
            }
            lcs_rec(&am[x1..], &bm[y1..], sc, ops);
        }
    }

    for _ in 0..suff {
        ops.push(OP_SAME);
    }
}

/// Compute optimal edit script, grouping deletions before insertions within each changed block.
pub fn myers_diff(a: &[u32], b: &[u32], out: &mut [u8]) -> usize {
    let mut ops = Vec::with_capacity(a.len() + b.len());
    let mut sc = Scratch {
        vf: Vec::new(),
        vb: Vec::new(),
    };
    lcs_rec(a, b, &mut sc, &mut ops);

    // Normalize non-same blocks: all OP_DEL before OP_INS (matches Word / docx-redline)
    let mut idx = 0usize;
    let mut k = 0usize;
    let n = ops.len();
    while k < n {
        if ops[k] == OP_SAME {
            out[idx] = OP_SAME;
            idx += 1;
            k += 1;
            continue;
        }
        let mut dels = 0usize;
        let mut inss = 0usize;
        while k < n && ops[k] != OP_SAME {
            if ops[k] == OP_DEL {
                dels += 1;
            } else {
                inss += 1;
            }
            k += 1;
        }
        for _ in 0..dels {
            out[idx] = OP_DEL;
            idx += 1;
        }
        for _ in 0..inss {
            out[idx] = OP_INS;
            idx += 1;
        }
    }
    idx
}

#[cfg(test)]
mod tests {
    use super::*;

    fn apply_and_verify(a: &[u32], b: &[u32]) {
        let mut out = vec![0u8; a.len() + b.len() + 1];
        let len = myers_diff(a, b, &mut out);
        let mut ai = 0usize;
        let mut bi = 0usize;
        let mut reconstructed = Vec::new();
        for &op in &out[..len] {
            match op {
                OP_SAME => {
                    assert_eq!(a[ai], b[bi]);
                    reconstructed.push(a[ai]);
                    ai += 1;
                    bi += 1;
                }
                OP_DEL => {
                    ai += 1;
                }
                OP_INS => {
                    reconstructed.push(b[bi]);
                    bi += 1;
                }
                _ => panic!("bad op"),
            }
        }
        assert_eq!(ai, a.len());
        assert_eq!(bi, b.len());
        assert_eq!(reconstructed, b);
    }

    #[test]
    fn diff_basic_and_edge_cases() {
        apply_and_verify(&[], &[]);
        apply_and_verify(&[1, 2, 3], &[]);
        apply_and_verify(&[], &[1, 2, 3]);
        apply_and_verify(&[1, 2, 3], &[1, 2, 3]);
        apply_and_verify(&[1, 2, 3], &[4, 5, 6]);
        apply_and_verify(&[1, 2, 3, 4, 5], &[1, 9, 3, 5, 6]);
        // Randomized small tests against exact LCS length
        let mut seed = 42u32;
        let mut rnd = || {
            seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
            seed
        };
        for _ in 0..100 {
            let n = (rnd() % 25) as usize;
            let m = (rnd() % 25) as usize;
            let a: Vec<u32> = (0..n).map(|_| rnd() % 6).collect();
            let b: Vec<u32> = (0..m).map(|_| rnd() % 6).collect();
            apply_and_verify(&a, &b);
            // Verify optimality against O(n*m) DP LCS
            let mut dp = vec![0usize; (n + 1) * (m + 1)];
            for i in 1..=n {
                for j in 1..=m {
                    dp[i * (m + 1) + j] = if a[i - 1] == b[j - 1] {
                        dp[(i - 1) * (m + 1) + (j - 1)] + 1
                    } else {
                        dp[(i - 1) * (m + 1) + j].max(dp[i * (m + 1) + (j - 1)])
                    };
                }
            }
            let lcs_len = dp[n * (m + 1) + m];
            let mut out = vec![0u8; n + m + 1];
            let len = myers_diff(&a, &b, &mut out);
            let same_cnt = out[..len].iter().filter(|&&op| op == OP_SAME).count();
            assert_eq!(same_cnt, lcs_len, "not optimal LCS for a={:?} b={:?}", a, b);
        }
    }
}
