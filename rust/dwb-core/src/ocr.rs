// OCR image preprocessing kernels — matches app/pdf-ocr.js semantics.

#[inline(always)]
fn luma(r: u8, g: u8, b: u8) -> u8 {
    ((r as u32 * 299 + g as u32 * 587 + b as u32 * 114) / 1000) as u8
}

struct BgMap {
    bw: usize,
    bh: usize,
    block: usize,
    sm: Vec<f32>,
}

impl BgMap {
    fn build(gray: &[u8], w: usize, h: usize, block: usize) -> Self {
        let bw = (w + block - 1) / block;
        let bh = (h + block - 1) / block;
        let mut vals = vec![0.0f32; bw * bh];
        let mut hist = [0u32; 256];
        for by in 0..bh {
            let y0 = by * block;
            let y1 = h.min(y0 + block);
            for bx in 0..bw {
                hist.fill(0);
                let x0 = bx * block;
                let x1 = w.min(x0 + block);
                let mut n: u32 = 0;
                let mut y = y0;
                while y < y1 {
                    let row = y * w;
                    let mut x = x0;
                    while x < x1 {
                        hist[gray[row + x] as usize] += 1;
                        n += 1;
                        x += 2;
                    }
                    y += 2;
                }
                let mut k: usize = 255;
                let mut acc: u32 = 0;
                let want = (n as f32) * 0.1;
                while k > 0 && ((acc + hist[k]) as f32) < want {
                    acc += hist[k];
                    k -= 1;
                }
                vals[by * bw + bx] = (k.max(40)) as f32;
            }
        }
        let mut sm = vals.clone();
        for by in 0..bh {
            let y_lo = by.saturating_sub(1);
            let y_hi = (by + 1).min(bh - 1);
            for bx in 0..bw {
                let x_lo = bx.saturating_sub(1);
                let x_hi = (bx + 1).min(bw - 1);
                let mut m = vals[by * bw + bx];
                for yy in y_lo..=y_hi {
                    let r = yy * bw;
                    for xx in x_lo..=x_hi {
                        let cand = vals[r + xx] * 0.97;
                        if cand > m {
                            m = cand;
                        }
                    }
                }
                sm[by * bw + bx] = m;
            }
        }
        Self { bw, bh, block, sm }
    }

    #[inline(always)]
    fn sample(&self, x: usize, y: usize) -> f32 {
        let inv_b = 1.0 / (self.block as f32);
        let fx = ((x as f32) * inv_b - 0.5).clamp(0.0, (self.bw as f32) - 1.001);
        let fy = ((y as f32) * inv_b - 0.5).clamp(0.0, (self.bh as f32) - 1.001);
        let ix = fx as usize;
        let iy = fy as usize;
        let ax = fx - (ix as f32);
        let ay = fy - (iy as f32);
        let row0 = iy * self.bw;
        let row1 = ((iy + 1).min(self.bh - 1)) * self.bw;
        let ix1 = (ix + 1).min(self.bw - 1);
        let top = self.sm[row0 + ix] * (1.0 - ax) + self.sm[row0 + ix1] * ax;
        let bot = self.sm[row1 + ix] * (1.0 - ax) + self.sm[row1 + ix1] * ax;
        top * (1.0 - ay) + bot * ay
    }
}

fn paper_color(rgba: &[u8], gray: &[u8]) -> [f32; 3] {
    let n = gray.len();
    let m = n.min(40_000);
    if m == 0 {
        return [255.0, 255.0, 255.0];
    }
    let mut cnt = [0u32; 256];
    let mut sum_r = [0u64; 256];
    let mut sum_g = [0u64; 256];
    let mut sum_b = [0u64; 256];
    for k in 0..m {
        let idx = ((k as u64 * n as u64) / (m as u64)) as usize;
        let g = gray[idx] as usize;
        let o = idx * 4;
        cnt[g] += 1;
        sum_r[g] += rgba[o] as u64;
        sum_g[g] += rgba[o + 1] as u64;
        sum_b[g] += rgba[o + 2] as u64;
    }
    let mut want = ((m * 3) / 10).max(1) as u64;
    let total = want as f64;
    let mut sr = 0.0f64;
    let mut sg = 0.0f64;
    let mut sb = 0.0f64;
    for v in (0..256).rev() {
        let c = cnt[v] as u64;
        if c == 0 {
            continue;
        }
        if c <= want {
            sr += sum_r[v] as f64;
            sg += sum_g[v] as f64;
            sb += sum_b[v] as f64;
            want -= c;
            if want == 0 {
                break;
            }
        } else {
            let frac = (want as f64) / (c as f64);
            sr += (sum_r[v] as f64) * frac;
            sg += (sum_g[v] as f64) * frac;
            sb += (sum_b[v] as f64) * frac;
            break;
        }
    }
    [
        (sr / total).round() as f32,
        (sg / total).round() as f32,
        (sb / total).round() as f32,
    ]
}

fn fill_row_profile(xs: &[i32], ys: &[i32], deg: f32, span: usize, prof: &mut [u32]) {
    prof.fill(0);
    let rad = (deg as f64) * (core::f64::consts::PI / 180.0);
    let s_fp = (rad.sin() * 65536.0).round() as i32;
    let c_fp = (rad.cos() * 65536.0).round() as i32;
    let span_i = span as i32;
    let max_idx = (prof.len() - 1) as i32;
    for (&x, &y) in xs.iter().zip(ys.iter()) {
        // arithmetic right shift floors negative values; add span_i matches (x*s + y*c + span) | 0
        let idx = (((x * s_fp + y * c_fp) >> 16) + span_i).clamp(0, max_idx) as usize;
        prof[idx] += 1;
    }
}

fn sharpness(prof: &[u32]) -> f32 {
    let mut sc = 0.0f64;
    let mut prev = prof[0] as i64;
    for &cur_u in &prof[1..] {
        let cur = cur_u as i64;
        let d = (cur - prev) as f64;
        sc += d * d;
        prev = cur;
    }
    sc as f32
}

fn upside_down(prof: &[u32], span: usize) -> bool {
    let mut max_v = 0u32;
    for &v in prof {
        if v > max_v {
            max_v = v;
        }
    }
    let lo = (max_v as f32) * 0.03;
    let mut above = 0.0f32;
    let mut below = 0.0f32;
    let mut lines = 0usize;
    let mut k = 0usize;
    let n_prof = prof.len();
    let max_band = span / 8;
    while k < n_prof {
        if (prof[k] as f32) <= lo {
            k += 1;
            continue;
        }
        let mut e = k;
        while e < n_prof && (prof[e] as f32) > lo {
            e += 1;
        }
        let n = e - k;
        if n >= 4 && (n as f32) < (span as f32) / 8.0 && n <= max_band + 1 {
            let mut m = 0u32;
            for &v in &prof[k..e] {
                if v > m {
                    m = v;
                }
            }
            let thr = (m as f32) * 0.45;
            let mut cs = k;
            let mut ce = e - 1;
            while cs < e && (prof[cs] as f32) < thr {
                cs += 1;
            }
            while ce > cs && (prof[ce] as f32) < thr {
                ce -= 1;
            }
            let mut up = 0u64;
            let mut dn = 0u64;
            for &v in &prof[k..cs] {
                up += v as u64;
            }
            for &v in &prof[(ce + 1)..e] {
                dn += v as u64;
            }
            if up + dn > 0 {
                above += up as f32;
                below += dn as f32;
                lines += 1;
            }
        }
        k = e;
    }
    lines >= 3 && below > above * 1.25
}

fn typical_line_height(prof: &[u32]) -> f32 {
    let mut max_v = 0u32;
    for &v in prof {
        if v > max_v {
            max_v = v;
        }
    }
    let lo = (max_v as f32) * 0.03;
    let mut hs: Vec<usize> = Vec::new();
    let mut k = 0usize;
    while k < prof.len() {
        if (prof[k] as f32) <= lo {
            k += 1;
            continue;
        }
        let mut e = k;
        while e < prof.len() && (prof[e] as f32) > lo {
            e += 1;
        }
        if e - k >= 3 {
            hs.push(e - k);
        }
        k = e;
    }
    if hs.is_empty() {
        return 12.0;
    }
    hs.sort_unstable();
    hs[hs.len() >> 1] as f32
}

pub fn detect_orientation(rgba: &[u8], w: usize, h: usize, straighten: bool, out: &mut [f32]) {
    let n = w * h;
    let mut gray = vec![0u8; n];
    for (i, px) in rgba.chunks_exact(4).enumerate() {
        gray[i] = luma(px[0], px[1], px[2]);
    }
    let paper = paper_color(rgba, &gray);

    // inkPoints
    let bg = BgMap::build(&gray, w, h, 24);
    let mut mask = vec![0u8; n];
    // Precompute x interpolation factors for BgMap
    let inv_b = 1.0 / (bg.block as f32);
    let mut x_ix = vec![0usize; w];
    let mut x_ix1 = vec![0usize; w];
    let mut x_ax = vec![0.0f32; w];
    let max_fx = (bg.bw as f32) - 1.001;
    for x in 0..w {
        let fx = ((x as f32) * inv_b - 0.5).clamp(0.0, max_fx);
        let ix = fx as usize;
        x_ix[x] = ix;
        x_ix1[x] = (ix + 1).min(bg.bw - 1);
        x_ax[x] = fx - (ix as f32);
    }
    let max_fy = (bg.bh as f32) - 1.001;
    for y in 0..h {
        let fy = ((y as f32) * inv_b - 0.5).clamp(0.0, max_fy);
        let iy = fy as usize;
        let ay = fy - (iy as f32);
        let row0 = &bg.sm[iy * bg.bw..(iy + 1) * bg.bw];
        let row1 = &bg.sm[((iy + 1).min(bg.bh - 1)) * bg.bw..(((iy + 1).min(bg.bh - 1)) + 1) * bg.bw];
        let g_row = &gray[y * w..(y + 1) * w];
        let m_row = &mut mask[y * w..(y + 1) * w];
        let one_m_ay = 1.0 - ay;
        for x in 0..w {
            let ix = x_ix[x];
            let ix1 = x_ix1[x];
            let ax = x_ax[x];
            let top = row0[ix] + (row0[ix1] - row0[ix]) * ax;
            let bot = row1[ix] + (row1[ix1] - row1[ix]) * ax;
            let b = top * one_m_ay + bot * ay;
            let v = g_row[x] as f32;
            if v < b * 0.72 && v < b - 35.0 {
                m_row[x] = 1;
            }
        }
    }

    let max_h = ((w.max(h) as f32) * 0.045).max(12.0);
    let max_w = ((w as f32) * 0.2).max(24.0);
    let mut xs: Vec<i32> = Vec::with_capacity(n / 16);
    let mut ys: Vec<i32> = Vec::with_capacity(n / 16);
    let mut heights: Vec<usize> = Vec::new();
    let mut stack: Vec<(usize, usize, usize)> = Vec::with_capacity(1024);
    let mut comp: Vec<(i32, i32)> = Vec::with_capacity(256);

    for sy in 0..h {
        let row_off = sy * w;
        for sx in 0..w {
            let i = row_off + sx;
            if mask[i] != 1 {
                continue;
            }
            let mut x0 = sx;
            let mut x1 = sx;
            let mut y0 = sy;
            let mut y1 = sy;
            comp.clear();
            stack.push((i, sx, sy));
            mask[i] = 2;
            while let Some((j, x, y)) = stack.pop() {
                comp.push((x as i32, y as i32));
                if x < x0 { x0 = x; }
                if x > x1 { x1 = x; }
                if y < y0 { y0 = y; }
                if y > y1 { y1 = y; }
                if x > 0 && mask[j - 1] == 1 { mask[j - 1] = 2; stack.push((j - 1, x - 1, y)); }
                if x + 1 < w && mask[j + 1] == 1 { mask[j + 1] = 2; stack.push((j + 1, x + 1, y)); }
                if y > 0 && mask[j - w] == 1 { mask[j - w] = 2; stack.push((j - w, x, y - 1)); }
                if y + 1 < h && mask[j + w] == 1 { mask[j + w] = 2; stack.push((j + w, x, y + 1)); }
            }
            let ch = y1 - y0 + 1;
            let cw = x1 - x0 + 1;
            if (ch as f32) > max_h || (cw as f32) > max_w || comp.len() < 2 {
                continue;
            }
            if y1 - y0 >= 3 {
                heights.push(ch);
            }
            let step = if comp.len() > 400 { 2 } else { 1 };
            let mut k = 0;
            while k < comp.len() {
                let (cx, cy) = comp[k];
                xs.push(cx);
                ys.push(cy);
                k += step;
            }
        }
    }

    let letter_h = if heights.len() >= 20 {
        heights.sort_unstable();
        heights[(heights.len() * 9) / 10] as f32
    } else {
        0.0
    };

    let span = ((w as f64).hypot(h as f64)).ceil() as usize;
    let mut prof = vec![0u32; span * 2 + 2];
    let mut deg: f32 = 0.0;
    let mut base0: f32 = 0.0;
    let mut best_sc: f32 = 0.0;
    let mut s90: f32 = 0.0;

    if straighten && xs.len() > 500 {
        fill_row_profile(&xs, &ys, 0.0, span, &mut prof);
        base0 = sharpness(&prof);
        let mut best_deg = 0.0f32;
        best_sc = base0;

        for &center in &[0.0f32, 90.0f32] {
            for step in -24..=24 {
                let d = center + (step as f32) * 0.5;
                fill_row_profile(&xs, &ys, d, span, &mut prof);
                let sc = sharpness(&prof);
                if d == 90.0 {
                    s90 = sc;
                }
                if sc > best_sc {
                    best_sc = sc;
                    best_deg = d;
                }
            }
        }
        let coarse = best_deg;
        for step in -10..=10 {
            let d = coarse + (step as f32) * 0.05;
            fill_row_profile(&xs, &ys, d, span, &mut prof);
            let sc = sharpness(&prof);
            if sc > best_sc {
                best_sc = sc;
                best_deg = d;
            }
        }

        if best_deg.abs() >= 0.15 && best_sc >= base0 * 1.02 {
            deg = (best_deg * 100.0).round() / 100.0;
        }

        fill_row_profile(&xs, &ys, deg, span, &mut prof);
        if upside_down(&prof, span) {
            deg += 180.0;
        }
    }

    deg = ((deg % 360.0) + 360.0) % 360.0;
    if deg > 180.0 {
        deg -= 360.0;
    }

    let typ_line_h = if letter_h == 0.0 {
        fill_row_profile(&xs, &ys, deg, span, &mut prof);
        typical_line_height(&prof)
    } else {
        0.0
    };

    out[0] = paper[0];
    out[1] = paper[1];
    out[2] = paper[2];
    out[3] = deg;
    out[4] = letter_h;
    out[5] = typ_line_h;
    out[6] = xs.len() as f32;
    out[7] = base0;
    out[8] = best_sc;
    out[9] = s90;
}

pub fn rotate_rgba_bilinear(src: &[u8], dst: &mut [u8], w: usize, h: usize, deg: f32, paper: [u8; 3]) {
    let rad = (deg as f64) * (core::f64::consts::PI / 180.0);
    let cs = rad.cos();
    let sn = rad.sin();
    let cx = (w as f64) * 0.5;
    let cy = (h as f64) * 0.5;
    // 16.16 fixed-point coordinates (exact to 1/65536 px for w,h <= 16384)
    const FP: f64 = 65536.0;
    let cs_fp = (cs * FP).round() as i64;
    let sn_fp = (sn * FP).round() as i64;
    let w_lim = (w - 1) as i32;
    let h_lim = (h - 1) as i32;
    let stride = w * 4;
    let (pr, pg, pb) = (paper[0], paper[1], paper[2]);

    for y in 0..h {
        let dy = (y as f64) + 0.5 - cy;
        let mut sx_fp = ((cs * (0.5 - cx) + sn * dy + cx - 0.5) * FP).round() as i64;
        let mut sy_fp = ((-sn * (0.5 - cx) + cs * dy + cy - 0.5) * FP).round() as i64;
        let dst_row = &mut dst[y * stride..(y + 1) * stride];
        for x in 0..w {
            let x0 = (sx_fp >> 16) as i32;
            let y0 = (sy_fp >> 16) as i32;
            let o = x * 4;
            if (x0 as u32) >= (w_lim as u32) || (y0 as u32) >= (h_lim as u32) {
                dst_row[o] = pr;
                dst_row[o + 1] = pg;
                dst_row[o + 2] = pb;
                dst_row[o + 3] = 255;
            } else {
                // 8-bit fractional weights (0..255), sum of 4 weights = 256*256 = 65536
                let fx = ((sx_fp >> 8) & 255) as u32;
                let fy = ((sy_fp >> 8) & 255) as u32;
                let om_fx = 256 - fx;
                let om_fy = 256 - fy;
                let w00 = om_fx * om_fy;
                let w10 = fx * om_fy;
                let w01 = om_fx * fy;
                let w11 = fx * fy;
                let i = (y0 as usize) * stride + (x0 as usize) * 4;
                let j = i + stride;
                dst_row[o] = ((src[i] as u32 * w00 + src[i + 4] as u32 * w10 + src[j] as u32 * w01 + src[j + 4] as u32 * w11 + 32768) >> 16) as u8;
                dst_row[o + 1] = ((src[i + 1] as u32 * w00 + src[i + 5] as u32 * w10 + src[j + 1] as u32 * w01 + src[j + 5] as u32 * w11 + 32768) >> 16) as u8;
                dst_row[o + 2] = ((src[i + 2] as u32 * w00 + src[i + 6] as u32 * w10 + src[j + 2] as u32 * w01 + src[j + 6] as u32 * w11 + 32768) >> 16) as u8;
                dst_row[o + 3] = 255;
            }
            sx_fp += cs_fp;
            sy_fp -= sn_fp;
        }
    }
}

/// Cache-friendly 2x separable box blur + unsharp mask in 12.4 fixed-point u16
/// (halves working RAM vs f32 and eliminates float conversions in the inner loops).
fn unsharp(gray: &mut [u8], w: usize, h: usize, k: f32, radius: f32) {
    let r = (radius.round() as isize).clamp(1, 64) as usize;
    let win = (2 * r + 1) as u64;
    // 0.18 fixed-point reciprocal: max(acc * inv_fp) <= (255<<4) * (1<<18) ~ 1.07e9 < u32::MAX
    let inv_fp = (((1u64 << 18) + (win >> 1)) / win) as u32;
    let n = w * h;
    let mut src: Vec<u16> = gray.iter().map(|&v| (v as u16) << 4).collect();
    let mut dst = vec![0u16; n];
    let mut col_acc = vec![0u32; w];

    for _ in 0..2 {
        // Horizontal pass: src -> dst
        for y in 0..h {
            let row = &src[y * w..(y + 1) * w];
            let out = &mut dst[y * w..(y + 1) * w];
            let mut acc = (row[0] as u32) * ((r + 1) as u32);
            for i in 1..=r {
                acc += row[i.min(w - 1)] as u32;
            }
            let mid_start = r.min(w);
            let mid_end = w.saturating_sub(r + 1).max(mid_start);
            let first = row[0] as u32;
            let last = row[w - 1] as u32;
            for x in 0..mid_start {
                out[x] = ((acc * inv_fp + (1 << 17)) >> 18) as u16;
                acc = acc + (row[(x + r + 1).min(w - 1)] as u32) - first;
            }
            for x in mid_start..mid_end {
                out[x] = ((acc * inv_fp + (1 << 17)) >> 18) as u16;
                acc = acc + (row[x + r + 1] as u32) - (row[x - r] as u32);
            }
            for x in mid_end..w {
                out[x] = ((acc * inv_fp + (1 << 17)) >> 18) as u16;
                acc = acc + last - (row[x.saturating_sub(r)] as u32);
            }
        }

        // Vertical pass (row-major, sequential L1-friendly!): dst -> src
        let r1 = (r + 1) as u32;
        for x in 0..w {
            col_acc[x] = (dst[x] as u32) * r1;
        }
        for i in 1..=r {
            let row = &dst[i.min(h - 1) * w..(i.min(h - 1) + 1) * w];
            for x in 0..w {
                col_acc[x] += row[x] as u32;
            }
        }
        for y in 0..h {
            let out = &mut src[y * w..(y + 1) * w];
            let add_y = (y + r + 1).min(h - 1);
            let sub_y = y.saturating_sub(r);
            let row_add = &dst[add_y * w..(add_y + 1) * w];
            let row_sub = &dst[sub_y * w..(sub_y + 1) * w];
            for x in 0..w {
                let acc = col_acc[x];
                out[x] = ((acc * inv_fp + (1 << 17)) >> 18) as u16;
                col_acc[x] = acc + (row_add[x] as u32) - (row_sub[x] as u32);
            }
        }
    }

    let k_fp = (k * 256.0).round() as i32;
    for i in 0..n {
        let g16 = (gray[i] as i32) << 4;
        let diff = g16 - (src[i] as i32);
        let v = (g16 + ((k_fp * diff) >> 8)) >> 4;
        gray[i] = v.clamp(0, 255) as u8;
    }
}

#[derive(Clone, Copy)]
struct RawSeg {
    a: i32,
    b: i32,
    r0: i32,
    r1: i32,
    taken: bool,
}

#[derive(Clone, Copy)]
struct Seg {
    horiz: bool,
    x0: i32,
    x1: i32,
    y0: i32,
    y1: i32,
}

fn merge_runs_into_segs(runs_per_line: &[Vec<(i32, i32)>], horiz: bool, max_thick: i32) -> Vec<Seg> {
    let mut open: Vec<RawSeg> = Vec::new();
    let mut done: Vec<RawSeg> = Vec::new();
    let mut next: Vec<RawSeg> = Vec::new();

    for (r_idx, runs) in runs_per_line.iter().enumerate() {
        let r = r_idx as i32;
        next.clear();
        for &(a, b) in runs {
            let mut found: Option<usize> = None;
            for (oi, o) in open.iter().enumerate() {
                if o.taken {
                    continue;
                }
                let ov = b.min(o.b) - a.max(o.a);
                let mn = (b - a).min(o.b - o.a);
                if (ov as f32) >= 0.7 * (mn as f32) {
                    found = Some(oi);
                    break;
                }
            }
            if let Some(oi) = found {
                open[oi].taken = true;
                let sg = open[oi];
                next.push(RawSeg {
                    a: a.min(sg.a),
                    b: b.max(sg.b),
                    r0: sg.r0,
                    r1: r,
                    taken: false,
                });
            } else {
                next.push(RawSeg { a, b, r0: r, r1: r, taken: false });
            }
        }
        for o in &open {
            if !o.taken {
                done.push(*o);
            }
        }
        core::mem::swap(&mut open, &mut next);
    }
    for o in open {
        done.push(o);
    }

    done.sort_unstable_by(|p, q| p.r0.cmp(&q.r0).then(p.a.cmp(&q.a)));
    let mut merged: Vec<RawSeg> = Vec::with_capacity(done.len());
    for o in done {
        let mut hit = None;
        for (mi, q) in merged.iter().enumerate() {
            if o.r0 <= q.r1 + 2 && o.r1 >= q.r0 - 2 && o.a <= q.b + 3 && o.b >= q.a - 3 {
                hit = Some(mi);
                break;
            }
        }
        if let Some(mi) = hit {
            let m = &mut merged[mi];
            m.a = m.a.min(o.a);
            m.b = m.b.max(o.b);
            m.r0 = m.r0.min(o.r0);
            m.r1 = m.r1.max(o.r1);
        } else {
            merged.push(o);
        }
    }

    let mut out = Vec::new();
    for o in merged {
        if o.r1 - o.r0 + 1 <= max_thick {
            if horiz {
                out.push(Seg { horiz: true, x0: o.a, x1: o.b, y0: o.r0, y1: o.r1 });
            } else {
                out.push(Seg { horiz: false, x0: o.r0, x1: o.r1, y0: o.a, y1: o.b });
            }
        }
    }
    out
}

fn find_segs_both(gray: &[u8], w: usize, h: usize, min_h: usize, min_v: usize, max_thick: i32) -> (Vec<Seg>, Vec<Seg>) {
    let mut h_runs: Vec<Vec<(i32, i32)>> = Vec::with_capacity(h);
    let mut v_runs: Vec<Vec<(i32, i32)>> = vec![Vec::new(); w];
    let mut col_run = vec![0usize; w];

    // Single row-major pass collects BOTH horizontal and vertical runs! (100% cache-friendly!)
    // Fast-path for light paper pixels (>= 170, ~90%+ of page): avoid dirtying col_run[x] when already 0.
    for y in 0..h {
        let row = &gray[y * w..(y + 1) * w];
        let mut r_list: Vec<(i32, i32)> = Vec::new();
        let mut h_run = 0usize;
        for x in 0..w {
            if row[x] < 170 {
                h_run += 1;
                col_run[x] += 1;
            } else {
                if h_run != 0 {
                    if h_run >= min_h {
                        r_list.push(((x - h_run) as i32, (x - 1) as i32));
                    }
                    h_run = 0;
                }
                let cr = col_run[x];
                if cr != 0 {
                    if cr >= min_v {
                        v_runs[x].push(((y - cr) as i32, (y - 1) as i32));
                    }
                    col_run[x] = 0;
                }
            }
        }
        if h_run >= min_h {
            r_list.push(((w - h_run) as i32, (w - 1) as i32));
        }
        h_runs.push(r_list);
    }
    for x in 0..w {
        if col_run[x] >= min_v {
            v_runs[x].push(((h - col_run[x]) as i32, (h - 1) as i32));
        }
    }

    let hs = merge_runs_into_segs(&h_runs, true, max_thick);
    let vs = merge_runs_into_segs(&v_runs, false, max_thick);
    (hs, vs)
}

fn close_rounded_corners(segs: &mut [Seg], max_gap: f32) {
    let h_idx: Vec<usize> = segs.iter().enumerate().filter(|(_, s)| s.horiz).map(|(i, _)| i).collect();
    let v_idx: Vec<usize> = segs.iter().enumerate().filter(|(_, s)| !s.horiz).map(|(i, _)| i).collect();
    for &hi in &h_idx {
        let hy = (segs[hi].y0 + segs[hi].y1) as f32 * 0.5;
        for &vi in &v_idx {
            let vx = (segs[vi].x0 + segs[vi].x1) as f32 * 0.5;
            let dx_l = segs[hi].x0 as f32 - vx;
            let dx_r = vx - segs[hi].x1 as f32;
            let dy_t = segs[vi].y0 as f32 - hy;
            let dy_b = hy - segs[vi].y1 as f32;
            let dx = if dx_l > 0.0 && dx_l <= max_gap { -dx_l } else if dx_r > 0.0 && dx_r <= max_gap { dx_r } else { 0.0 };
            let dy = if dy_t > 0.0 && dy_t <= max_gap { -dy_t } else if dy_b > 0.0 && dy_b <= max_gap { dy_b } else { 0.0 };
            if dx == 0.0 || dy == 0.0 {
                continue;
            }
            let vx0 = segs[vi].x0;
            let vx1 = segs[vi].x1;
            let hy0 = segs[hi].y0;
            let hy1 = segs[hi].y1;
            if dx < 0.0 {
                segs[hi].x0 = segs[hi].x0.min(vx0);
            } else {
                segs[hi].x1 = segs[hi].x1.max(vx1);
            }
            if dy < 0.0 {
                segs[vi].y0 = segs[vi].y0.min(hy0);
            } else {
                segs[vi].y1 = segs[vi].y1.max(hy1);
            }
        }
    }
}

pub fn process_input(
    rgba: &mut [u8],
    w: usize,
    h: usize,
    text_px: f32,
    sharp: f32,
    do_lines: bool,
    gray: &mut [u8],
    segs_out: &mut [i32],
) -> usize {
    for (i, px) in rgba.chunks_exact(4).enumerate() {
        gray[i] = luma(px[0], px[1], px[2]);
    }
    process_gray_to_rgba(rgba, w, h, text_px, sharp, do_lines, gray, segs_out)
}

pub fn process_input_from(
    src_rgba: &[u8],
    out_rgba: &mut [u8],
    w: usize,
    h: usize,
    text_px: f32,
    sharp: f32,
    do_lines: bool,
    gray: &mut [u8],
    segs_out: &mut [i32],
) -> usize {
    for (i, px) in src_rgba.chunks_exact(4).enumerate() {
        gray[i] = luma(px[0], px[1], px[2]);
    }
    process_gray_to_rgba(out_rgba, w, h, text_px, sharp, do_lines, gray, segs_out)
}

fn process_gray_to_rgba(
    rgba: &mut [u8],
    w: usize,
    h: usize,
    text_px: f32,
    sharp: f32,
    do_lines: bool,
    gray: &mut [u8],
    segs_out: &mut [i32],
) -> usize {

    let block = (((w.max(h) as f32) / 60.0).round() as usize).max(32);
    let bg = BgMap::build(gray, w, h, block);
    for y in 0..h {
        let row = &mut gray[y * w..(y + 1) * w];
        let mut x = 0;
        while x < w {
            let b = bg.sample(x, y);
            let k_fp = ((255.0 * 65536.0) / b.max(40.0)) as u32;
            let e = (x + 8).min(w);
            for v in &mut row[x..e] {
                let scaled = ((*v as u32) * k_fp) >> 16;
                *v = if scaled >= 255 { 255 } else { scaled as u8 };
            }
            x += 8;
        }
    }

    if sharp != 0.0 {
        unsharp(gray, w, h, sharp, (text_px / 30.0).max(1.0));
    }

    let mut segs: Vec<Seg> = Vec::new();
    let mut short_h: Vec<Seg> = Vec::new();

    if do_lines {
        let max_thick = ((text_px * 0.45).round() as i32).max(8);
        let min_h = ((text_px * 1.5).round() as usize).max(30);
        let min_v = ((text_px * 1.3).round() as usize).max(24);
        let (hs, vs) = find_segs_both(gray, w, h, min_h, min_v, max_thick);
        let tol = ((text_px * 0.25).round() as i32).max(4);
        let touch = |a: &Seg, b: &Seg| {
            a.x0 - tol <= b.x1 && b.x0 - tol <= a.x1 && a.y0 - tol <= b.y1 && b.y0 - tol <= a.y1
        };
        let min_h_long = text_px * 4.0;
        let min_v_long = text_px * 3.0;
        let max_short_h_thick = (text_px * 0.15).max(3.0);

        for sg in &hs {
            let is_kept = ((sg.x1 - sg.x0 + 1) as f32) >= min_h_long || vs.iter().any(|v| touch(sg, v));
            if is_kept {
                segs.push(*sg);
            } else if ((sg.y1 - sg.y0 + 1) as f32) <= max_short_h_thick {
                short_h.push(*sg);
            }
        }
        for sg in &vs {
            let is_kept = ((sg.y1 - sg.y0 + 1) as f32) >= min_v_long
                || hs.iter().any(|hh| ((hh.x1 - hh.x0 + 1) as f32) >= min_h_long && touch(sg, hh));
            if is_kept {
                segs.push(*sg);
            }
        }
        let max_gap = ((text_px * 0.65).round()).max(10.0);
        close_rounded_corners(&mut segs, max_gap);
    }

    // Erase kept lines on gray image for Tesseract
    let wi = w as i32;
    let hi = h as i32;
    for sg in &segs {
        let y0 = (sg.y0 - 1).max(0) as usize;
        let y1 = (sg.y1 + 1).min(hi - 1) as usize;
        let x0 = (sg.x0 - 1).max(0) as usize;
        let x1 = (sg.x1 + 1).min(wi - 1) as usize;
        for y in y0..=y1 {
            let row = &mut gray[y * w..(y + 1) * w];
            for x in x0..=x1 {
                if row[x] < 235 {
                    row[x] = 255;
                }
            }
        }
    }

    // Write grayscale back to RGBA buffer
    for (&v, px) in gray.iter().zip(rgba.chunks_exact_mut(4)) {
        px[0] = v;
        px[1] = v;
        px[2] = v;
        px[3] = 255;
    }

    // Pack segs (kind=0) and short_h (kind=1)
    let max_out = segs_out.len() / 6;
    let mut written = 0usize;
    for sg in &segs {
        if written >= max_out {
            break;
        }
        let o = written * 6;
        segs_out[o] = 0;
        segs_out[o + 1] = if sg.horiz { 1 } else { 0 };
        segs_out[o + 2] = sg.x0;
        segs_out[o + 3] = sg.x1;
        segs_out[o + 4] = sg.y0;
        segs_out[o + 5] = sg.y1;
        written += 1;
    }
    for sg in &short_h {
        if written >= max_out {
            break;
        }
        let o = written * 6;
        segs_out[o] = 1;
        segs_out[o + 1] = 1;
        segs_out[o + 2] = sg.x0;
        segs_out[o + 3] = sg.x1;
        segs_out[o + 4] = sg.y0;
        segs_out[o + 5] = sg.y1;
        written += 1;
    }
    written
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn unsharp_fixed_point_matches_edge_and_flat() {
        // Flat image must remain unchanged
        let mut flat = vec![180u8; 64 * 48];
        unsharp(&mut flat, 64, 48, 1.5, 2.0);
        assert!(flat.iter().all(|&v| v == 180));

        // High-contrast step edge must be sharpened without overflow/underflow
        let mut img = vec![240u8; 64 * 48];
        for y in 16..32 {
            for x in 16..48 {
                img[y * 64 + x] = 30;
            }
        }
        unsharp(&mut img, 64, 48, 1.5, 1.0);
        assert_eq!(img[0], 240);
        assert!(img[24 * 64 + 32] <= 30);
        assert!(img[16 * 64 + 16] < 30); // dark side of edge gets darker (sharpened)
        assert!(img[15 * 64 + 16] >= 240); // bright side stays >= 240
    }
}
