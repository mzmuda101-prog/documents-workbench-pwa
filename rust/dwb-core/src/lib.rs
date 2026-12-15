// dwb-core: zero-dependency Rust/WASM compute kernels for Documents Workbench.
// Covers: OCR image preprocessing, photo scanner perspective/whitening, linear-space Myers diff.

mod diff;
mod ocr;
mod photo;
mod xml;
mod zip;

use std::alloc::{alloc as std_alloc, dealloc as std_dealloc, Layout};

const ALIGN: usize = 16;

#[no_mangle]
pub extern "C" fn dwb_alloc(len: usize) -> *mut u8 {
    if len == 0 {
        return ALIGN as *mut u8;
    }
    let layout = match Layout::from_size_align(len, ALIGN) {
        Ok(l) => l,
        Err(_) => return core::ptr::null_mut(),
    };
    unsafe { std_alloc(layout) }
}

#[no_mangle]
pub extern "C" fn dwb_dealloc(ptr: *mut u8, len: usize) {
    if len == 0 || ptr.is_null() {
        return;
    }
    if let Ok(layout) = Layout::from_size_align(len, ALIGN) {
        unsafe { std_dealloc(ptr, layout) };
    }
}

/// OCR step 1: RGBA (downscaled <= 1400*990) -> paper RGB, skew angle, upside-down, letter height.
/// Writes 9 f32 values to `out_ptr`:
/// [0..3] paper R,G,B; [3] deg; [4] letter_h (in downscaled px, 0 if none);
/// [5] typ_line_h (in downscaled px); [6] n_pts; [7] base0; [8] best_sc; [9] s90.
/// Expects `out_ptr` to hold at least 10 f32 values.
#[no_mangle]
pub unsafe extern "C" fn ocr_detect_orientation(
    rgba_ptr: *const u8,
    w: usize,
    h: usize,
    straighten: u32,
    out_ptr: *mut f32,
) -> u32 {
    if rgba_ptr.is_null() || out_ptr.is_null() || w == 0 || h == 0 {
        return 0;
    }
    let rgba = core::slice::from_raw_parts(rgba_ptr, w * h * 4);
    let out = core::slice::from_raw_parts_mut(out_ptr, 10);
    ocr::detect_orientation(rgba, w, h, straighten != 0, out);
    1
}

/// OCR step 2: bilinear rotation of full-res RGBA image around center.
#[no_mangle]
pub unsafe extern "C" fn ocr_rotate_rgba(
    src_ptr: *const u8,
    dst_ptr: *mut u8,
    w: usize,
    h: usize,
    deg: f32,
    paper_r: u8,
    paper_g: u8,
    paper_b: u8,
) {
    if src_ptr.is_null() || dst_ptr.is_null() || w == 0 || h == 0 {
        return;
    }
    let src = core::slice::from_raw_parts(src_ptr, w * h * 4);
    let dst = core::slice::from_raw_parts_mut(dst_ptr, w * h * 4);
    ocr::rotate_rgba_bilinear(src, dst, w, h, deg, [paper_r, paper_g, paper_b]);
}

/// OCR step 3: full-res RGBA in-place normalization + unsharp mask + line segment detection + erasing.
/// Writes clean grayscale into `gray_out_ptr` (w*h bytes) and overwrites `rgba_ptr` with grayscale RGBA.
/// Writes segments into `segs_out_ptr` (6 i32 per segment: kind[0=seg,1=shortH], horiz, x0, x1, y0, y1).
/// Returns number of written segments (<= max_segs).
#[no_mangle]
pub unsafe extern "C" fn ocr_process_input(
    rgba_ptr: *mut u8,
    w: usize,
    h: usize,
    text_px: f32,
    sharp: f32,
    do_lines: u32,
    gray_out_ptr: *mut u8,
    segs_out_ptr: *mut i32,
    max_segs: usize,
) -> u32 {
    if rgba_ptr.is_null() || gray_out_ptr.is_null() || w == 0 || h == 0 {
        return 0;
    }
    let rgba = core::slice::from_raw_parts_mut(rgba_ptr, w * h * 4);
    let gray = core::slice::from_raw_parts_mut(gray_out_ptr, w * h);
    let segs_out = if segs_out_ptr.is_null() || max_segs == 0 {
        &mut []
    } else {
        core::slice::from_raw_parts_mut(segs_out_ptr, max_segs * 6)
    };
    ocr::process_input(rgba, w, h, text_px, sharp, do_lines != 0, gray, segs_out) as u32
}

/// OCR step 2+3 fused: bilinear rotation into `upright_ptr` + full-res OCR input processing
/// on the rotated buffer in-place inside WASM memory (avoids 24MB getImageData + memcpy roundtrip).
#[no_mangle]
pub unsafe extern "C" fn ocr_rotate_and_process_input(
    src_ptr: *const u8,
    upright_ptr: *mut u8,
    ocr_rgba_ptr: *mut u8,
    w: usize,
    h: usize,
    deg: f32,
    paper_r: u8,
    paper_g: u8,
    paper_b: u8,
    text_px: f32,
    sharp: f32,
    do_lines: u32,
    gray_out_ptr: *mut u8,
    segs_out_ptr: *mut i32,
    max_segs: usize,
) -> u32 {
    if src_ptr.is_null() || upright_ptr.is_null() || ocr_rgba_ptr.is_null() || gray_out_ptr.is_null() || w == 0 || h == 0 {
        return 0;
    }
    let src = core::slice::from_raw_parts(src_ptr, w * h * 4);
    let upright = core::slice::from_raw_parts_mut(upright_ptr, w * h * 4);
    let ocr_rgba = core::slice::from_raw_parts_mut(ocr_rgba_ptr, w * h * 4);
    let gray = core::slice::from_raw_parts_mut(gray_out_ptr, w * h);
    let segs_out = if segs_out_ptr.is_null() || max_segs == 0 {
        &mut []
    } else {
        core::slice::from_raw_parts_mut(segs_out_ptr, max_segs * 6)
    };
    ocr::rotate_rgba_bilinear(src, upright, w, h, deg, [paper_r, paper_g, paper_b]);
    ocr::process_input_from(upright, ocr_rgba, w, h, text_px, sharp, do_lines != 0, gray, segs_out) as u32
}

/// Photo step 1: find page quadrilateral on downscaled RGBA (max 640px).
/// Writes 8 f32 coords [x0,y0, x1,y1, x2,y2, x3,y3] to `out_quad_ptr`. Returns 1 if found, 0 else.
#[no_mangle]
pub unsafe extern "C" fn photo_find_page(
    rgba_ptr: *const u8,
    w: usize,
    h: usize,
    out_quad_ptr: *mut f32,
) -> u32 {
    if rgba_ptr.is_null() || out_quad_ptr.is_null() || w == 0 || h == 0 {
        return 0;
    }
    let rgba = core::slice::from_raw_parts(rgba_ptr, w * h * 4);
    let out = core::slice::from_raw_parts_mut(out_quad_ptr, 8);
    if photo::find_page(rgba, w, h, out) {
        1
    } else {
        0
    }
}

/// Photo step 2: homography warp with bilinear interpolation.
/// `h8_ptr` holds 8 f64 coefficients [a,b,c,d,e,f,g,h].
#[no_mangle]
pub unsafe extern "C" fn photo_warp_rgba(
    src_ptr: *const u8,
    sw: usize,
    sh: usize,
    dst_ptr: *mut u8,
    dw: usize,
    dh: usize,
    h8_ptr: *const f64,
) {
    if src_ptr.is_null() || dst_ptr.is_null() || h8_ptr.is_null() || sw < 2 || sh < 2 || dw == 0 || dh == 0 {
        return;
    }
    let src = core::slice::from_raw_parts(src_ptr, sw * sh * 4);
    let dst = core::slice::from_raw_parts_mut(dst_ptr, dw * dh * 4);
    let h8 = core::slice::from_raw_parts(h8_ptr, 8);
    photo::warp_rgba(src, sw, sh, dst, dw, dh, h8);
}

/// Photo step 2+3 fused: homography warp + morphological whitening in one WASM call (avoids 30MB roundtrip).
#[no_mangle]
pub unsafe extern "C" fn photo_warp_and_whiten_rgba(
    src_ptr: *const u8,
    sw: usize,
    sh: usize,
    dst_ptr: *mut u8,
    dw: usize,
    dh: usize,
    h8_ptr: *const f64,
) {
    if src_ptr.is_null() || dst_ptr.is_null() || h8_ptr.is_null() || sw < 2 || sh < 2 || dw == 0 || dh == 0 {
        return;
    }
    let src = core::slice::from_raw_parts(src_ptr, sw * sh * 4);
    let dst = core::slice::from_raw_parts_mut(dst_ptr, dw * dh * 4);
    let h8 = core::slice::from_raw_parts(h8_ptr, 8);
    photo::warp_rgba(src, sw, sh, dst, dw, dh, h8);
    photo::whiten_rgba(dst, dw, dh);
}

/// Photo step 3: morphological background whitening of RGBA image in-place.
#[no_mangle]
pub unsafe extern "C" fn photo_whiten_rgba(rgba_ptr: *mut u8, w: usize, h: usize) {
    if rgba_ptr.is_null() || w == 0 || h == 0 {
        return;
    }
    let rgba = core::slice::from_raw_parts_mut(rgba_ptr, w * h * 4);
    photo::whiten_rgba(rgba, w, h);
}

/// Linear-space Myers diff on u32 ID slices.
/// Writes ops to `ops_out_ptr`: 0 = same, 1 = del (from a), 2 = ins (from b).
/// Returns number of written ops, or -1 if `ops_cap` is too small.
#[no_mangle]
pub unsafe extern "C" fn diff_u32(
    a_ptr: *const u32,
    a_len: usize,
    b_ptr: *const u32,
    b_len: usize,
    ops_out_ptr: *mut u8,
    ops_cap: usize,
) -> i32 {
    if ops_out_ptr.is_null() || ops_cap < a_len + b_len {
        return -1;
    }
    let a = if a_len == 0 || a_ptr.is_null() {
        &[]
    } else {
        core::slice::from_raw_parts(a_ptr, a_len)
    };
    let b = if b_len == 0 || b_ptr.is_null() {
        &[]
    } else {
        core::slice::from_raw_parts(b_ptr, b_len)
    };
    let out = core::slice::from_raw_parts_mut(ops_out_ptr, ops_cap);
    diff::myers_diff(a, b, out) as i32
}

/// IEEE 802.3 CRC-32 (PKZIP).
#[no_mangle]
pub unsafe extern "C" fn zip_crc32(ptr: *const u8, len: usize) -> u32 {
    if ptr.is_null() || len == 0 {
        return 0;
    }
    zip::crc32(core::slice::from_raw_parts(ptr, len))
}

/// Fast zip-bomb safety check reading Central Directory only.
/// Writes [entry_count, total_uncomp_lo, total_uncomp_hi] to `out_ptr` (3 u32). Returns 1 ok, 0 fallback.
#[no_mangle]
pub unsafe extern "C" fn zip_check_safety(ptr: *const u8, len: usize, out_ptr: *mut u32) -> u32 {
    if ptr.is_null() || out_ptr.is_null() || len == 0 {
        return 0;
    }
    let buf = core::slice::from_raw_parts(ptr, len);
    let out = core::slice::from_raw_parts_mut(out_ptr, 3);
    let (mut cnt, mut lo, mut hi) = (0u32, 0u32, 0u32);
    if zip::check_safety(buf, &mut cnt, &mut lo, &mut hi) {
        out[0] = cnt;
        out[1] = lo;
        out[2] = hi;
        1
    } else {
        0
    }
}

/// Locate a single ZIP entry's raw compressed range.
/// Writes [data_start, comp_size, uncomp_size, method, crc] to `out_ptr` (5 u32). Returns 1 found, 0 else.
#[no_mangle]
pub unsafe extern "C" fn zip_find_entry(
    zip_ptr: *const u8,
    zip_len: usize,
    name_ptr: *const u8,
    name_len: usize,
    out_ptr: *mut u32,
) -> u32 {
    if zip_ptr.is_null() || name_ptr.is_null() || out_ptr.is_null() || zip_len == 0 || name_len == 0 {
        return 0;
    }
    let buf = core::slice::from_raw_parts(zip_ptr, zip_len);
    let name = core::slice::from_raw_parts(name_ptr, name_len);
    let mut info = [0u32; 5];
    if zip::find_entry(buf, name, &mut info) {
        core::slice::from_raw_parts_mut(out_ptr, 5).copy_from_slice(&info);
        1
    } else {
        0
    }
}

/// Compare two ZIP archives without decompressing unchanged entries.
/// mode=0: all entries; mode=1: skip word/document.xml and docProps/*.
/// Returns: 1=identical, 0=different, 2=uncertain (need decompress), -1=unsupported ZIP.
#[no_mangle]
pub unsafe extern "C" fn zip_compare_archives(
    a_ptr: *const u8,
    a_len: usize,
    b_ptr: *const u8,
    b_len: usize,
    mode: u32,
) -> i32 {
    if a_ptr.is_null() || b_ptr.is_null() || a_len == 0 || b_len == 0 {
        return -1;
    }
    let a = core::slice::from_raw_parts(a_ptr, a_len);
    let b = core::slice::from_raw_parts(b_ptr, b_len);
    zip::compare_archives(a, b, mode)
}

/// Zero-copy ZIP patcher: returns newly `dwb_alloc`'d buffer pointer and writes its length to `out_len_ptr`.
/// Caller must free returned buffer via `dwb_dealloc(ptr, *out_len_ptr)`. Returns null on fallback/error.
#[no_mangle]
pub unsafe extern "C" fn zip_patch_archive(
    orig_ptr: *const u8,
    orig_len: usize,
    patch_ptr: *const u8,
    patch_len: usize,
    out_len_ptr: *mut u32,
) -> *mut u8 {
    if orig_ptr.is_null() || patch_ptr.is_null() || out_len_ptr.is_null() || orig_len == 0 || patch_len < 4 {
        return core::ptr::null_mut();
    }
    let orig = core::slice::from_raw_parts(orig_ptr, orig_len);
    let patch = core::slice::from_raw_parts(patch_ptr, patch_len);
    let res = match zip::patch_archive(orig, patch) {
        Some(v) => v,
        None => return core::ptr::null_mut(),
    };
    let len = res.len();
    let ptr = dwb_alloc(len);
    if ptr.is_null() {
        return core::ptr::null_mut();
    }
    core::ptr::copy_nonoverlapping(res.as_ptr(), ptr, len);
    *out_len_ptr = len as u32;
    ptr
}

/// Fast byte-level extractor for `dwbCompareParagraphs` on `word/document.xml` UTF-8 bytes.
/// Returns newly `dwb_alloc`'d buffer of `\0`-separated UTF-8 paragraph texts (non-empty only),
/// writing its byte length to `*out_len_ptr`:
///   > 0 : valid XML, caller decodes UTF-8, splits on `\0`, and frees via `dwb_dealloc(ptr, len)`.
///     0 : valid XML with 0 non-empty paragraphs (returns null, no dealloc needed).
///    -1 : fallback to JS DOMParser (malformed XML, DOCTYPE, exotic namespace rebinding, etc.).
#[no_mangle]
pub unsafe extern "C" fn xml_compare_paragraphs(
    xml_ptr: *const u8,
    xml_len: usize,
    out_len_ptr: *mut i32,
) -> *mut u8 {
    if out_len_ptr.is_null() {
        return core::ptr::null_mut();
    }
    if xml_ptr.is_null() || xml_len == 0 {
        *out_len_ptr = -1;
        return core::ptr::null_mut();
    }
    let buf = core::slice::from_raw_parts(xml_ptr, xml_len);
    let res = match xml::compare_paragraphs(buf) {
        Some(v) => v,
        None => {
            *out_len_ptr = -1;
            return core::ptr::null_mut();
        }
    };
    let len = res.len();
    if len == 0 {
        *out_len_ptr = 0;
        return core::ptr::null_mut();
    }
    if len > i32::MAX as usize {
        *out_len_ptr = -1;
        return core::ptr::null_mut();
    }
    let ptr = dwb_alloc(len);
    if ptr.is_null() {
        *out_len_ptr = -1;
        return core::ptr::null_mut();
    }
    core::ptr::copy_nonoverlapping(res.as_ptr(), ptr, len);
    *out_len_ptr = len as i32;
    ptr
}

/// Fast byte-level comparator for `changedParagraphIndices` on two `word/document.xml` UTF-8 buffers.
/// Writes result code / count to `*out_count_ptr`:
///   > 0 : exact count of changed paragraph indices; returns `dwb_alloc`'d `*mut u32` of `count * 4` bytes
///         (caller frees via `dwb_dealloc(ptr as *mut u8, count * 4)`).
///     0 : documents match with 0 changed paragraphs (returns null, no dealloc needed).
///    -1 : definitely `null` (paragraph count mismatch, drawn element in changed paragraph, or skeleton differs).
///    -2 : fallback to JS DOMParser (malformed XML, DOCTYPE, exotic namespace rebinding, etc.).
#[no_mangle]
pub unsafe extern "C" fn xml_changed_paragraphs(
    a_ptr: *const u8,
    a_len: usize,
    b_ptr: *const u8,
    b_len: usize,
    out_count_ptr: *mut i32,
) -> *mut u32 {
    if out_count_ptr.is_null() {
        return core::ptr::null_mut();
    }
    if a_ptr.is_null() || b_ptr.is_null() || a_len == 0 || b_len == 0 {
        *out_count_ptr = -2;
        return core::ptr::null_mut();
    }
    let a = core::slice::from_raw_parts(a_ptr, a_len);
    let b = core::slice::from_raw_parts(b_ptr, b_len);
    match xml::changed_paragraphs(a, b) {
        xml::ChangedResult::Fallback => {
            *out_count_ptr = -2;
            core::ptr::null_mut()
        }
        xml::ChangedResult::Null => {
            *out_count_ptr = -1;
            core::ptr::null_mut()
        }
        xml::ChangedResult::Changed(indices) => {
            let count = indices.len();
            if count == 0 {
                *out_count_ptr = 0;
                return core::ptr::null_mut();
            }
            let byte_len = match count.checked_mul(4) {
                Some(n) if count <= i32::MAX as usize => n,
                _ => {
                    *out_count_ptr = -2;
                    return core::ptr::null_mut();
                }
            };
            let ptr = dwb_alloc(byte_len) as *mut u32;
            if ptr.is_null() {
                *out_count_ptr = -2;
                return core::ptr::null_mut();
            }
            core::ptr::copy_nonoverlapping(indices.as_ptr(), ptr, count);
            *out_count_ptr = count as i32;
            ptr
        }
    }
}
