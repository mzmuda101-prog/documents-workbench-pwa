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
/// using a monotonic deque in O(w * h), 100% sequential memory access.
fn morph1d_horiz<const IS_MAX: bool>(
    src: &[u8],
    dst: &mut [u8],
    w: usize,
    h: usize,
    r: usize,
    q_idx: &mut [usize],
    q_val: &mut [u8],
) {
    let init_end = w.min(r);
    for y in 0..h {
        let srow = &src[y * w..(y + 1) * w];
        let drow = &mut dst[y * w..(y + 1) * w];
        let mut head = 0usize;
        let mut tail = 0usize;
        for i in 0..init_end {
            let v = srow[i];
            if IS_MAX {
                while tail > head && q_val[tail - 1] <= v { tail -= 1; }
            } else {
                while tail > head && q_val[tail - 1] >= v { tail -= 1; }
            }
            q_idx[tail] = i;
            q_val[tail] = v;
            tail += 1;
        }
        for x in 0..w {
            let add = x + r;
            if add < w {
                let v = srow[add];
                if IS_MAX {
                    while tail > head && q_val[tail - 1] <= v { tail -= 1; }
                } else {
                    while tail > head && q_val[tail - 1] >= v { tail -= 1; }
                }
                q_idx[tail] = add;
                q_val[tail] = v;
                tail += 1;
            }
            if x > r && q_idx[head] < x - r {
                head += 1;
            }
            drow[x] = q_val[head];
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

pub fn whiten_rgba(rgba: &mut [u8], w: usize, h: usize) {
    let sw = ((w + 1) >> 1).max(1);
    let sh = ((h + 1) >> 1).max(1);
    let r = (((sw.max(sh) as f32) / 140.0).round() as usize).clamp(6, 16);
    let q_cap = sw.max(sh) + 2;
    let mut q_idx = vec![0usize; q_cap];
    let mut q_val = vec![0u8; q_cap];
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
        morph1d_horiz::<true>(bg, &mut tmp_a, sw, sh, r, &mut q_idx, &mut q_val);
        transpose_u8(&tmp_a, &mut tmp_b, sw, sh);
        morph1d_horiz::<true>(&tmp_b, &mut tmp_a, sh, sw, r, &mut q_idx, &mut q_val);
        morph1d_horiz::<false>(&tmp_a, &mut tmp_b, sh, sw, r, &mut q_idx, &mut q_val);
        transpose_u8(&tmp_b, &mut tmp_a, sh, sw);
        morph1d_horiz::<false>(&tmp_a, bg, sw, sh, r, &mut q_idx, &mut q_val);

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

    // Bilinear upsampling + in-place division on RGBA
    let [m0, m1, m2] = &maps;
    let max_fx = (sw as f32) - 1.001;
    let max_fy = (sh as f32) - 1.001;
    let mut x_ix = vec![0usize; w];
    let mut x_ix1 = vec![0usize; w];
    let mut x_ax = vec![0.0f32; w];
    for x in 0..w {
        let fx = ((x as f32) * 0.5).clamp(0.0, max_fx);
        let ix = fx as usize;
        x_ix[x] = ix;
        x_ix1[x] = (ix + 1).min(sw - 1);
        x_ax[x] = fx - (ix as f32);
    }

    for y in 0..h {
        let fy = ((y as f32) * 0.5).clamp(0.0, max_fy);
        let iy = fy as usize;
        let ay = fy - (iy as f32);
        let om_ay = 1.0 - ay;
        let r0 = iy * sw;
        let r1 = (iy + 1).min(sh - 1) * sw;
        let dst_row = &mut rgba[y * stride..(y + 1) * stride];
        for x in 0..w {
            let ix = x_ix[x];
            let ix1 = x_ix1[x];
            let ax = x_ax[x];
            let om_ax = 1.0 - ax;
            let w00 = om_ax * om_ay;
            let w10 = ax * om_ay;
            let w01 = om_ax * ay;
            let w11 = ax * ay;
            let i00 = r0 + ix;
            let i10 = r0 + ix1;
            let i01 = r1 + ix;
            let i11 = r1 + ix1;
            let o = x * 4;
            let bg0 = m0[i00] as f32 * w00 + m0[i10] as f32 * w10 + m0[i01] as f32 * w01 + m0[i11] as f32 * w11;
            let bg1 = m1[i00] as f32 * w00 + m1[i10] as f32 * w10 + m1[i01] as f32 * w01 + m1[i11] as f32 * w11;
            let bg2 = m2[i00] as f32 * w00 + m2[i10] as f32 * w10 + m2[i01] as f32 * w01 + m2[i11] as f32 * w11;
            let v0 = (dst_row[o] as f32 * 255.0) / bg0;
            let v1 = (dst_row[o + 1] as f32 * 255.0) / bg1;
            let v2 = (dst_row[o + 2] as f32 * 255.0) / bg2;
            dst_row[o] = if v0 >= 255.0 { 255 } else { (v0 + 0.5) as u8 };
            dst_row[o + 1] = if v1 >= 255.0 { 255 } else { (v1 + 0.5) as u8 };
            dst_row[o + 2] = if v2 >= 255.0 { 255 } else { (v2 + 0.5) as u8 };
        }
    }
}
