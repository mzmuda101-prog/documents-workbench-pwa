// Photo scanner kernels — matches app/photo-import.js semantics.

#[inline(always)]
fn luma(r: u8, g: u8, b: u8) -> u8 {
    ((r as u32 * 299 + g as u32 * 587 + b as u32 * 114) / 1000) as u8
}

fn otsu(g: &[u8]) -> u8 {
    let mut hist = [0.0f64; 256];
    for &v in g {
        hist[v as usize] += 1.0;
    }
    let mut sum = 0.0f64;
    for k in 0..256 {
        sum += (k as f64) * hist[k];
    }
    let total = g.len() as f64;
    let mut w_b = 0.0f64;
    let mut sum_b = 0.0f64;
    let mut best = 0.0f64;
    let mut t = 128u8;
    for k in 0..256 {
        w_b += hist[k];
        if w_b == 0.0 {
            continue;
        }
        let w_f = total - w_b;
        if w_f == 0.0 {
            break;
        }
        sum_b += (k as f64) * hist[k];
        let m_b = sum_b / w_b;
        let m_f = (sum - sum_b) / w_f;
        let diff = m_b - m_f;
        let v = w_b * w_f * diff * diff;
        if v > best {
            best = v;
            t = k as u8;
        }
    }
    t
}

fn quad_area(q: &[(f64, f64); 4]) -> f64 {
    let mut s = 0.0f64;
    for k in 0..4 {
        let (x1, y1) = q[k];
        let (x2, y2) = q[(k + 1) % 4];
        s += x1 * y2 - x2 * y1;
    }
    s.abs() * 0.5
}

fn convex_ok(q: &[(f64, f64); 4]) -> bool {
    let mut sign = 0i32;
    for k in 0..4 {
        let (ax, ay) = q[k];
        let (bx, by) = q[(k + 1) % 4];
        let (cx, cy) = q[(k + 2) % 4];
        let cr = (bx - ax) * (cy - by) - (by - ay) * (cx - bx);
        if cr == 0.0 {
            return false;
        }
        let s = if cr > 0.0 { 1 } else { -1 };
        if sign != 0 && s != sign {
            return false;
        }
        sign = s;
        let v1x = ax - bx;
        let v1y = ay - by;
        let v2x = cx - bx;
        let v2y = cy - by;
        let denom = v1x.hypot(v1y) * v2x.hypot(v2y);
        if denom == 0.0 {
            return false;
        }
        let cos_a = ((v1x * v2x + v1y * v2y) / denom).clamp(-1.0, 1.0);
        let ang = cos_a.acos() * (180.0 / core::f64::consts::PI);
        if ang < 50.0 || ang > 130.0 {
            return false;
        }
    }
    true
}

pub fn find_page(rgba: &[u8], w: usize, h: usize, out_quad: &mut [f32]) -> bool {
    let n = w * h;
    let mut g = vec![0u8; n];
    let mut sat = vec![0u8; n];
    for (i, px) in rgba.chunks_exact(4).enumerate() {
        let (r, gr, bl) = (px[0], px[1], px[2]);
        g[i] = luma(r, gr, bl);
        let mx = r.max(gr).max(bl);
        let mn = r.min(gr).min(bl);
        sat[i] = if mx != 0 {
            (((mx - mn) as u32 * 255) / (mx as u32)) as u8
        } else {
            0
        };
    }

    // 7x7 blur (dy step 1, dx step 2)
    let mut b = vec![0u8; n];
    let wi = w as isize;
    let hi = h as isize;
    for y in 0..hi {
        let y_lo = (y - 3).max(0) as usize;
        let y_hi = (y + 3).min(hi - 1) as usize;
        let row_out = &mut b[(y as usize) * w..((y as usize) + 1) * w];
        for x in 0..wi {
            let mut s: u32 = 0;
            let mut cnt: u32 = 0;
            for yy in y_lo..=y_hi {
                let row = &g[yy * w..(yy + 1) * w];
                let mut dx = -3isize;
                while dx <= 3 {
                    let x2 = x + dx;
                    if x2 >= 0 && x2 < wi {
                        s += row[x2 as usize] as u32;
                        cnt += 1;
                    }
                    dx += 2;
                }
            }
            row_out[x as usize] = (s / cnt) as u8;
        }
    }

    let thr = otsu(&b) as f32;
    let half_thr = thr * 0.5;
    let bright = |i: usize| -> bool {
        let bv = b[i] as f32;
        bv > thr || (bv > half_thr && sat[i] < 40)
    };

    let mut seed: Option<usize> = None;
    let cx = (w >> 1) as isize;
    let cy = (h >> 1) as isize;
    let max_r = (w.min(h) as isize) / 3;
    let mut r = 0isize;
    while r < max_r && seed.is_none() {
        for &(dx, dy) in &[(0, 0), (r, 0), (-r, 0), (0, r), (0, -r)] {
            let px = cx + dx;
            let py = cy + dy;
            if px >= 0 && py >= 0 && px < wi && py < hi {
                let idx = (py as usize) * w + (px as usize);
                if bright(idx) {
                    seed = Some(idx);
                    break;
                }
            }
        }
        r += 2;
    }
    let seed = match seed {
        Some(s) => s,
        None => return false,
    };

    let mut mark = vec![0u8; n];
    let mut stack: Vec<usize> = Vec::with_capacity(4096);
    stack.push(seed);
    mark[seed] = 1;
    let mut area: usize = 0;
    let mut edge_touch: usize = 0;
    let mut tl = (i32::MAX, 0i32, 0i32);
    let mut br = (i32::MIN, 0i32, 0i32);
    let mut tr = (i32::MIN, 0i32, 0i32);
    let mut bl = (i32::MAX, 0i32, 0i32);
    let mut top = (0i32, i32::MAX);
    let mut bot = (0i32, i32::MIN);
    let mut lef = (i32::MAX, 0i32);
    let mut rig = (i32::MIN, 0i32);

    while let Some(i) = stack.pop() {
        let px = (i % w) as i32;
        let py = (i / w) as i32;
        area += 1;
        if px == 0 || py == 0 || px == (w as i32) - 1 || py == (h as i32) - 1 {
            edge_touch += 1;
        }
        let s_add = px + py;
        let s_sub = px - py;
        if s_add < tl.0 { tl = (s_add, px, py); }
        if s_add > br.0 { br = (s_add, px, py); }
        if s_sub > tr.0 { tr = (s_sub, px, py); }
        if s_sub < bl.0 { bl = (s_sub, px, py); }
        if py < top.1 { top = (px, py); }
        if py > bot.1 { bot = (px, py); }
        if px < lef.0 { lef = (px, py); }
        if px > rig.0 { rig = (px, py); }

        if px > 0 && mark[i - 1] == 0 && bright(i - 1) { mark[i - 1] = 1; stack.push(i - 1); }
        if (px as usize) + 1 < w && mark[i + 1] == 0 && bright(i + 1) { mark[i + 1] = 1; stack.push(i + 1); }
        if py > 0 && mark[i - w] == 0 && bright(i - w) { mark[i - w] = 1; stack.push(i - w); }
        if (py as usize) + 1 < h && mark[i + w] == 0 && bright(i + w) { mark[i + w] = 1; stack.push(i + w); }
    }

    let frac = (area as f64) / (n as f64);
    if frac < 0.18 || frac > 0.97 {
        return false;
    }
    if (edge_touch as f64) > ((w + h) as f64) * 1.2 {
        return false;
    }

    let qa = [
        (tl.1 as f64, tl.2 as f64),
        (tr.1 as f64, tr.2 as f64),
        (br.1 as f64, br.2 as f64),
        (bl.1 as f64, bl.2 as f64),
    ];
    let qb = [
        (top.0 as f64, top.1 as f64),
        (rig.0 as f64, rig.1 as f64),
        (bot.0 as f64, bot.1 as f64),
        (lef.0 as f64, lef.1 as f64),
    ];
    let q = if quad_area(&qa) >= quad_area(&qb) { qa } else { qb };
    if quad_area(&q) < (area as f64) * 0.85 || !convex_ok(&q) {
        return false;
    }
    for k in 0..4 {
        out_quad[k * 2] = (q[k].0 + 0.5) as f32;
        out_quad[k * 2 + 1] = (q[k].1 + 0.5) as f32;
    }
    true
}

pub fn warp_rgba(src: &[u8], sw: usize, sh: usize, dst: &mut [u8], dw: usize, dh: usize, h8: &[f64]) {
    let (a, b, c, dd, e, f, g, hh) = (h8[0], h8[1], h8[2], h8[3], h8[4], h8[5], h8[6], h8[7]);
    let max_x0 = (sw - 2) as i32;
    let max_y0 = (sh - 2) as i32;
    let src_stride = sw * 4;
    let dst_stride = dw * 4;

    for v in 0..dh {
        let vv = (v as f64) + 0.5;
        let mut nx = a * 0.5 + b * vv + c;
        let mut ny = dd * 0.5 + e * vv + f;
        let mut den = g * 0.5 + hh * vv + 1.0;
        let dst_row = &mut dst[v * dst_stride..(v + 1) * dst_stride];
        for u in 0..dw {
            let inv_den = 1.0 / den;
            let x = nx * inv_den - 0.5;
            let y = ny * inv_den - 0.5;
            nx += a;
            ny += dd;
            den += g;
            let x0 = (x.floor() as i32).clamp(0, max_x0);
            let y0 = (y.floor() as i32).clamp(0, max_y0);
            let fx = (((x - (x0 as f64)).clamp(0.0, 1.0)) * 256.0) as u32;
            let fy = (((y - (y0 as f64)).clamp(0.0, 1.0)) * 256.0) as u32;
            let om_fx = 256 - fx;
            let om_fy = 256 - fy;
            let w00 = om_fx * om_fy;
            let w10 = fx * om_fy;
            let w01 = om_fx * fy;
            let w11 = fx * fy;
            let i = (y0 as usize) * src_stride + (x0 as usize) * 4;
            let j = i + src_stride;
            let o = u * 4;
            dst_row[o] = ((src[i] as u32 * w00 + src[i + 4] as u32 * w10 + src[j] as u32 * w01 + src[j + 4] as u32 * w11 + 32768) >> 16) as u8;
            dst_row[o + 1] = ((src[i + 1] as u32 * w00 + src[i + 5] as u32 * w10 + src[j + 1] as u32 * w01 + src[j + 5] as u32 * w11 + 32768) >> 16) as u8;
            dst_row[o + 2] = ((src[i + 2] as u32 * w00 + src[i + 6] as u32 * w10 + src[j + 2] as u32 * w01 + src[j + 6] as u32 * w11 + 32768) >> 16) as u8;
            dst_row[o + 3] = 255;
        }
    }
}

/// 1D horizontal morphological dilation (`IS_MAX = true`) or erosion (`IS_MAX = false`)
/// using the branchless van Herk / Gil-Werman prefix-suffix block algorithm in O(w * h)
/// (at most 3 min/max ops per pixel, 100% sequential memory access, exact match to sliding window).
fn morph1d_horiz<const IS_MAX: bool>(
    src: &[u8],
    dst: &mut [u8],
    w: usize,
    h: usize,
    r: usize,
    pref: &mut [u8],
    suff: &mut [u8],
) {
    if r == 0 || w <= 1 {
        dst[..w * h].copy_from_slice(&src[..w * h]);
        return;
    }
    let k = 2 * r + 1;
    let last_b0 = ((w - 1) / k) * k;
    for y in 0..h {
        let srow = &src[y * w..(y + 1) * w];
        let drow = &mut dst[y * w..(y + 1) * w];

        // Prefix and suffix extrema within each block of size k = 2r + 1
        let mut b0 = 0usize;
        while b0 < w {
            let b1 = (b0 + k).min(w);
            let mut p = srow[b0];
            pref[b0] = p;
            for i in (b0 + 1)..b1 {
                let v = srow[i];
                p = if IS_MAX { p.max(v) } else { p.min(v) };
                pref[i] = p;
            }
            let mut s = srow[b1 - 1];
            suff[b1 - 1] = s;
            let mut i = b1 - 1;
            while i > b0 {
                i -= 1;
                let v = srow[i];
                s = if IS_MAX { s.max(v) } else { s.min(v) };
                suff[i] = s;
            }
            b0 = b1;
        }

        if w <= k {
            for x in 0..w {
                drow[x] = if x <= r {
                    pref[(x + r).min(w - 1)]
                } else {
                    suff[x - r]
                };
            }
            continue;
        }

        // Left border: window [0 .. x + r] lies inside block 0
        for x in 0..r {
            drow[x] = pref[x + r];
        }
        // Interior: window [x - r .. x + r] of length k touches 1 or 2 adjacent blocks;
        // op(suff[x - r], pref[x + r]) is exact in both cases (op(A, A) == A on block boundaries).
        for x in r..(w - r) {
            let a = suff[x - r];
            let b = pref[x + r];
            drow[x] = if IS_MAX { a.max(b) } else { a.min(b) };
        }
        // Right border: window [x - r .. w - 1]
        let split = (last_b0 + r).clamp(w - r, w);
        let p_end = pref[w - 1];
        for x in (w - r)..split {
            let a = suff[x - r];
            drow[x] = if IS_MAX { a.max(p_end) } else { a.min(p_end) };
        }
        for x in split..w {
            drow[x] = suff[x - r];
        }
    }
}

/// Cache-blocked 2D transpose (src: w x h -> dst: h x w) to turn vertical passes into sequential horizontal passes.
fn transpose_u8(src: &[u8], dst: &mut [u8], w: usize, h: usize) {
    const B: usize = 32;
    let mut y0 = 0;
    while y0 < h {
        let y1 = (y0 + B).min(h);
        let mut x0 = 0;
        while x0 < w {
            let x1 = (x0 + B).min(w);
            for y in y0..y1 {
                let srow = y * w;
                for x in x0..x1 {
                    dst[x * h + y] = src[srow + x];
                }
            }
            x0 += B;
        }
        y0 += B;
    }
}

#[inline(always)]
fn scale_by_bg4(px: u8, bg4: usize, inv_lut: &[u32; 1021]) -> u8 {
    let v = ((px as u32) * inv_lut[bg4] + 32768) >> 16;
    if v >= 255 { 255 } else { v as u8 }
}

pub fn whiten_rgba(rgba: &mut [u8], w: usize, h: usize) {
    let sw = ((w + 1) >> 1).max(1);
    let sh = ((h + 1) >> 1).max(1);
    let r = (((sw.max(sh) as f32) / 140.0).round() as usize).clamp(6, 16);
    let line_cap = sw.max(sh);
    let mut pref = vec![0u8; line_cap];
    let mut suff = vec![0u8; line_cap];
    let sn = sw * sh;
    let mut tmp_a = vec![0u8; sn];
    let mut tmp_b = vec![0u8; sn];
    let mut maps = [vec![0u8; sn], vec![0u8; sn], vec![0u8; sn]];

    // Downsample 2x2 max for all 3 RGB channels in a single pass over rgba
    let stride = w * 4;
    for sy in 0..sh {
        let y0 = sy * 2;
        let y1 = (y0 + 1).min(h - 1);
        let r0 = &rgba[y0 * stride..(y0 + 1) * stride];
        let r1 = &rgba[y1 * stride..(y1 + 1) * stride];
        let out_row = sy * sw;
        for sx in 0..sw {
            let x0 = sx * 2;
            let x1 = (x0 + 1).min(w - 1);
            let o0 = x0 * 4;
            let o1 = x1 * 4;
            let idx = out_row + sx;
            maps[0][idx] = r0[o0].max(r0[o1]).max(r1[o0]).max(r1[o1]);
            maps[1][idx] = r0[o0 + 1].max(r0[o1 + 1]).max(r1[o0 + 1]).max(r1[o1 + 1]);
            maps[2][idx] = r0[o0 + 2].max(r0[o1 + 2]).max(r1[o0 + 2]).max(r1[o1 + 2]);
        }
    }

    for bg in &mut maps {
        // Closing: dilate_H -> transpose -> dilate_V -> erode_V -> transpose -> erode_H
        // (erode_H(erode_V(X)) == erode_V(erode_H(X)) because min is commutative!)
        morph1d_horiz::<true>(bg, &mut tmp_a, sw, sh, r, &mut pref, &mut suff);
        transpose_u8(&tmp_a, &mut tmp_b, sw, sh);
        morph1d_horiz::<true>(&tmp_b, &mut tmp_a, sh, sw, r, &mut pref, &mut suff);
        morph1d_horiz::<false>(&tmp_a, &mut tmp_b, sh, sw, r, &mut pref, &mut suff);
        transpose_u8(&tmp_b, &mut tmp_a, sh, sw);
        morph1d_horiz::<false>(&tmp_a, bg, sw, sh, r, &mut pref, &mut suff);

        // 1px smoothing horizontal (bg -> tmp_a)
        for y in 0..sh {
            let s = &bg[y * sw..(y + 1) * sw];
            let d = &mut tmp_a[y * sw..(y + 1) * sw];
            if sw == 1 {
                d[0] = s[0];
            } else {
                d[0] = ((s[0] as u16 * 3 + s[1] as u16 + 2) >> 2) as u8;
                for x in 1..(sw - 1) {
                    d[x] = ((s[x - 1] as u16 + s[x] as u16 * 2 + s[x + 1] as u16 + 2) >> 2) as u8;
                }
                d[sw - 1] = ((s[sw - 2] as u16 + s[sw - 1] as u16 * 3 + 2) >> 2) as u8;
            }
        }
        // 1px smoothing vertical (tmp_a -> bg, row-major!)
        for y in 0..sh {
            let ym = y.saturating_sub(1);
            let yp = (y + 1).min(sh - 1);
            let rm = &tmp_a[ym * sw..(ym + 1) * sw];
            let rc = &tmp_a[y * sw..(y + 1) * sw];
            let rp = &tmp_a[yp * sw..(yp + 1) * sw];
            let out = &mut bg[y * sw..(y + 1) * sw];
            for x in 0..sw {
                let v = ((rm[x] as u16 + rc[x] as u16 * 2 + rp[x] as u16 + 2) >> 2) as u8;
                out[x] = v.max(50);
            }
        }
    }

    // Exact 2x2 bilinear upsampling + fixed-point reciprocal LUT (0 floats, 0 divisions per pixel).
    // Every map entry is clamped to >= 50, so 4 * bg is always in [200..=1020].
    let mut inv_lut = [0u32; 1021];
    for s in 200..=1020usize {
        inv_lut[s] = ((255u64 * 4 * 65536 + (s as u64 / 2)) / (s as u64)) as u32;
    }

    let [m0, m1, m2] = &maps;
    let pairs = w >> 1;
    let has_tail = (w & 1) != 0;

    for y in 0..h {
        let sy = y >> 1;
        let dst_row = &mut rgba[y * stride..(y + 1) * stride];
        let r0 = sy * sw;
        if (y & 1) == 0 {
            let m0_r0 = &m0[r0..r0 + sw];
            let m1_r0 = &m1[r0..r0 + sw];
            let m2_r0 = &m2[r0..r0 + sw];
            for sx in 0..pairs {
                let sx1 = (sx + 1).min(sw - 1);
                let a0 = m0_r0[sx] as usize;
                let a1 = m1_r0[sx] as usize;
                let a2 = m2_r0[sx] as usize;
                let b0 = m0_r0[sx1] as usize;
                let b1 = m1_r0[sx1] as usize;
                let b2 = m2_r0[sx1] as usize;
                let o = sx * 8;
                dst_row[o] = scale_by_bg4(dst_row[o], a0 << 2, &inv_lut);
                dst_row[o + 1] = scale_by_bg4(dst_row[o + 1], a1 << 2, &inv_lut);
                dst_row[o + 2] = scale_by_bg4(dst_row[o + 2], a2 << 2, &inv_lut);
                dst_row[o + 4] = scale_by_bg4(dst_row[o + 4], (a0 + b0) << 1, &inv_lut);
                dst_row[o + 5] = scale_by_bg4(dst_row[o + 5], (a1 + b1) << 1, &inv_lut);
                dst_row[o + 6] = scale_by_bg4(dst_row[o + 6], (a2 + b2) << 1, &inv_lut);
            }
            if has_tail {
                let sx = pairs;
                let o = sx * 8;
                dst_row[o] = scale_by_bg4(dst_row[o], (m0_r0[sx] as usize) << 2, &inv_lut);
                dst_row[o + 1] = scale_by_bg4(dst_row[o + 1], (m1_r0[sx] as usize) << 2, &inv_lut);
                dst_row[o + 2] = scale_by_bg4(dst_row[o + 2], (m2_r0[sx] as usize) << 2, &inv_lut);
            }
        } else {
            let r1 = (sy + 1).min(sh - 1) * sw;
            let m0_r0 = &m0[r0..r0 + sw];
            let m1_r0 = &m1[r0..r0 + sw];
            let m2_r0 = &m2[r0..r0 + sw];
            let m0_r1 = &m0[r1..r1 + sw];
            let m1_r1 = &m1[r1..r1 + sw];
            let m2_r1 = &m2[r1..r1 + sw];
            for sx in 0..pairs {
                let sx1 = (sx + 1).min(sw - 1);
                let c0_l = m0_r0[sx] as usize + m0_r1[sx] as usize;
                let c1_l = m1_r0[sx] as usize + m1_r1[sx] as usize;
                let c2_l = m2_r0[sx] as usize + m2_r1[sx] as usize;
                let c0_r = m0_r0[sx1] as usize + m0_r1[sx1] as usize;
                let c1_r = m1_r0[sx1] as usize + m1_r1[sx1] as usize;
                let c2_r = m2_r0[sx1] as usize + m2_r1[sx1] as usize;
                let o = sx * 8;
                dst_row[o] = scale_by_bg4(dst_row[o], c0_l << 1, &inv_lut);
                dst_row[o + 1] = scale_by_bg4(dst_row[o + 1], c1_l << 1, &inv_lut);
                dst_row[o + 2] = scale_by_bg4(dst_row[o + 2], c2_l << 1, &inv_lut);
                dst_row[o + 4] = scale_by_bg4(dst_row[o + 4], c0_l + c0_r, &inv_lut);
                dst_row[o + 5] = scale_by_bg4(dst_row[o + 5], c1_l + c1_r, &inv_lut);
                dst_row[o + 6] = scale_by_bg4(dst_row[o + 6], c2_l + c2_r, &inv_lut);
            }
            if has_tail {
                let sx = pairs;
                let o = sx * 8;
                dst_row[o] = scale_by_bg4(dst_row[o], (m0_r0[sx] as usize + m0_r1[sx] as usize) << 1, &inv_lut);
                dst_row[o + 1] = scale_by_bg4(dst_row[o + 1], (m1_r0[sx] as usize + m1_r1[sx] as usize) << 1, &inv_lut);
                dst_row[o + 2] = scale_by_bg4(dst_row[o + 2], (m2_r0[sx] as usize + m2_r1[sx] as usize) << 1, &inv_lut);
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn naive_morph1d(src: &[u8], w: usize, h: usize, r: usize, is_max: bool) -> Vec<u8> {
        let mut out = vec![0u8; w * h];
        for y in 0..h {
            for x in 0..w {
                let lo = x.saturating_sub(r);
                let hi = (x + r).min(w - 1);
                let mut acc = src[y * w + lo];
                for i in (lo + 1)..=hi {
                    let v = src[y * w + i];
                    acc = if is_max { acc.max(v) } else { acc.min(v) };
                }
                out[y * w + x] = acc;
            }
        }
        out
    }

    #[test]
    fn van_herk_matches_naive_exact() {
        let mut seed = 0x1234_5678u32;
        let mut rnd = || -> u8 {
            seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
            (seed >> 24) as u8
        };
        for w in [1, 2, 3, 5, 7, 12, 13, 14, 25, 33, 64, 97] {
            for r in [0, 1, 2, 6, 8, 16] {
                let h = 3;
                let src: Vec<u8> = (0..w * h).map(|_| rnd()).collect();
                let mut dst = vec![0u8; w * h];
                let mut pref = vec![0u8; w];
                let mut suff = vec![0u8; w];

                morph1d_horiz::<true>(&src, &mut dst, w, h, r, &mut pref, &mut suff);
                assert_eq!(dst, naive_morph1d(&src, w, h, r, true), "dilate mismatch w={w} r={r}");

                morph1d_horiz::<false>(&src, &mut dst, w, h, r, &mut pref, &mut suff);
                assert_eq!(dst, naive_morph1d(&src, w, h, r, false), "erode mismatch w={w} r={r}");
            }
        }
    }

    #[test]
    fn whiten_handles_odd_and_even_dimensions() {
        for (w, h) in [(1, 1), (3, 5), (32, 32), (63, 45), (120, 90)] {
            let mut rgba = vec![200u8; w * h * 4];
            for i in 0..(w * h) {
                rgba[i * 4] = 180;
                rgba[i * 4 + 1] = 170;
                rgba[i * 4 + 2] = 160;
                rgba[i * 4 + 3] = 255;
            }
            // Dark text patch
            if w > 20 && h > 20 {
                for y in 10..15 {
                    for x in 10..18 {
                        let o = (y * w + x) * 4;
                        rgba[o] = 25;
                        rgba[o + 1] = 25;
                        rgba[o + 2] = 25;
                    }
                }
            }
            whiten_rgba(&mut rgba, w, h);
            // Uniform paper background must whiten to ~255
            assert!(rgba[0] >= 253 && rgba[1] >= 253 && rgba[2] >= 253, "w={w} h={h} rgb={:?}", &rgba[0..3]);
            // Dark text stays dark
            if w > 20 && h > 20 {
                let o = (12 * w + 14) * 4;
                assert!(rgba[o] < 60, "text erased w={w} h={h} v={}", rgba[o]);
            }
        }
    }
}
