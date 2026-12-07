// Zero-dependency ZIP reader, comparator, safety checker, and zero-copy patcher for DOCX.
// Keeps unchanged entries (media, fonts, styles...) as raw compressed bytes (memcpy, zero recompression).
// Actual DEFLATE/INFLATE of modified XML parts is delegated to browser-native C++ CompressionStream("deflate-raw").

const SIG_LFH: u32 = 0x0403_4b50;
const SIG_CDH: u32 = 0x0201_4b50;
const SIG_EOCD: u32 = 0x0605_4b50;

#[inline(always)]
fn r_u16(b: &[u8], off: usize) -> u16 {
    u16::from_le_bytes([b[off], b[off + 1]])
}

#[inline(always)]
fn r_u32(b: &[u8], off: usize) -> u32 {
    u32::from_le_bytes([b[off], b[off + 1], b[off + 2], b[off + 3]])
}

#[inline(always)]
fn w_u16(out: &mut Vec<u8>, v: u16) {
    out.extend_from_slice(&v.to_le_bytes());
}

#[inline(always)]
fn w_u32(out: &mut Vec<u8>, v: u32) {
    out.extend_from_slice(&v.to_le_bytes());
}

/// Standard IEEE 802.3 CRC-32 (PKZIP).
pub fn crc32(data: &[u8]) -> u32 {
    // 256-entry lookup table computed once per call (tiny: 1 KB on stack, < 0.002 ms)
    let mut table = [0u32; 256];
    for i in 0..256u32 {
        let mut c = i;
        for _ in 0..8 {
            c = if (c & 1) != 0 { 0xEDB8_8320 ^ (c >> 1) } else { c >> 1 };
        }
        table[i as usize] = c;
    }
    let mut crc = 0xFFFF_FFFFu32;
    for &byte in data {
        crc = table[((crc ^ (byte as u32)) & 0xFF) as usize] ^ (crc >> 8);
    }
    !crc
}

#[derive(Clone, Copy)]
pub struct ZipEntry<'a> {
    pub name: &'a [u8],
    pub version_made: u16,
    pub version_need: u16,
    pub flags: u16,
    pub method: u16,
    pub mod_time: u16,
    pub mod_date: u16,
    pub crc: u32,
    pub comp_size: u32,
    pub uncomp_size: u32,
    pub ext_attr: u32,
    pub data_start: usize,
    pub data_end: usize,
}

/// Parse standard (non-ZIP64, non-encrypted) ZIP Central Directory into entries.
/// Returns None if malformed, ZIP64, or encrypted (caller falls back to JSZip).
pub fn parse_entries(buf: &[u8]) -> Option<Vec<ZipEntry<'_>>> {
    let len = buf.len();
    if len < 22 {
        return None;
    }
    // Find EOCD scanning backwards (max comment length = 65535)
    let min_pos = len.saturating_sub(22 + 65535);
    let mut eocd_pos = None;
    let mut pos = len - 22;
    loop {
        if r_u32(buf, pos) == SIG_EOCD {
            let comment_len = r_u16(buf, pos + 20) as usize;
            if pos + 22 + comment_len == len {
                eocd_pos = Some(pos);
                break;
            }
        }
        if pos == min_pos {
            break;
        }
        pos -= 1;
    }
    let eocd = eocd_pos?;
    let disk_no = r_u16(buf, eocd + 4);
    let cd_disk = r_u16(buf, eocd + 6);
    let count = r_u16(buf, eocd + 10);
    let cd_size = r_u32(buf, eocd + 12);
    let cd_off = r_u32(buf, eocd + 16);

    // Reject multi-disk or ZIP64 sentinels -> JSZip fallback
    if disk_no != 0 || cd_disk != 0 || count == 0xFFFF || cd_size == 0xFFFF_FFFF || cd_off == 0xFFFF_FFFF {
        return None;
    }
    let cd_start = cd_off as usize;
    let cd_end = cd_start.checked_add(cd_size as usize)?;
    if cd_end > eocd {
        return None;
    }

    let mut entries = Vec::with_capacity(count as usize);
    let mut cur = cd_start;
    for _ in 0..count {
        if cur + 46 > cd_end || r_u32(buf, cur) != SIG_CDH {
            return None;
        }
        let version_made = r_u16(buf, cur + 4);
        let version_need = r_u16(buf, cur + 6);
        let flags = r_u16(buf, cur + 8);
        let method = r_u16(buf, cur + 10);
        let mod_time = r_u16(buf, cur + 12);
        let mod_date = r_u16(buf, cur + 14);
        let crc = r_u32(buf, cur + 16);
        let comp_size = r_u32(buf, cur + 20);
        let uncomp_size = r_u32(buf, cur + 24);
        let name_len = r_u16(buf, cur + 28) as usize;
        let extra_len = r_u16(buf, cur + 30) as usize;
        let comment_len = r_u16(buf, cur + 32) as usize;
        let ext_attr = r_u32(buf, cur + 38);
        let lfh_off = r_u32(buf, cur + 42);

        // Reject encrypted, ZIP64 entry fields, or unsupported compression methods
        if (flags & 1) != 0
            || comp_size == 0xFFFF_FFFF
            || uncomp_size == 0xFFFF_FFFF
            || lfh_off == 0xFFFF_FFFF
            || (method != 0 && method != 8)
        {
            return None;
        }
        let name_start = cur + 46;
        let next_cur = name_start.checked_add(name_len)?.checked_add(extra_len)?.checked_add(comment_len)?;
        if next_cur > cd_end {
            return None;
        }
        let name = &buf[name_start..name_start + name_len];

        let lfh = lfh_off as usize;
        if lfh + 30 > len || r_u32(buf, lfh) != SIG_LFH {
            return None;
        }
        let lfh_name_len = r_u16(buf, lfh + 26) as usize;
        let lfh_extra_len = r_u16(buf, lfh + 28) as usize;
        let data_start = lfh.checked_add(30)?.checked_add(lfh_name_len)?.checked_add(lfh_extra_len)?;
        let data_end = data_start.checked_add(comp_size as usize)?;
        if data_end > len {
            return None;
        }

        entries.push(ZipEntry {
            name,
            version_made,
            version_need,
            flags,
            method,
            mod_time,
            mod_date,
            crc,
            comp_size,
            uncomp_size,
            ext_attr,
            data_start,
            data_end,
        });
        cur = next_cur;
    }
    Some(entries)
}

/// Fast zip-bomb safety check reading only Central Directory (zero decompression).
/// Writes [entry_count, total_uncompressed_low, total_uncompressed_high] (or f64? we use u64 -> 2x u32)
/// Returns 1 on success, 0 if unsupported/malformed (fallback to JSZip).
pub fn check_safety(buf: &[u8], out_count: &mut u32, out_total_lo: &mut u32, out_total_hi: &mut u32) -> bool {
    let entries = match parse_entries(buf) {
        Some(e) => e,
        None => return false,
    };
    let mut total: u64 = 0;
    for e in &entries {
        total = total.saturating_add(e.uncomp_size as u64);
    }
    *out_count = entries.len() as u32;
    *out_total_lo = total as u32;
    *out_total_hi = (total >> 32) as u32;
    true
}

/// Locate a single entry's raw compressed bytes inside the ZIP buffer.
/// Writes [data_start, data_len, uncomp_size, method, crc] into `out` (5 u32s).
/// Returns 1 if found, 0 if not found or unsupported ZIP.
pub fn find_entry(buf: &[u8], name: &[u8], out: &mut [u32; 5]) -> bool {
    let entries = match parse_entries(buf) {
        Some(e) => e,
        None => return false,
    };
    for e in entries {
        if e.name == name {
            out[0] = e.data_start as u32;
            out[1] = e.comp_size;
            out[2] = e.uncomp_size;
            out[3] = e.method as u32;
            out[4] = e.crc;
            return true;
        }
    }
    false
}

fn is_dir_entry(name: &[u8]) -> bool {
    name.last() == Some(&b'/')
}

/// Compare two ZIP archives without decompressing unchanged entries.
/// `mode == 0`: compare all non-directory entries (for undo.js sameZipContent).
/// `mode == 1`: skip `word/document.xml` and `docProps/*` (for document.js changedParagraphIndices).
/// Returns:
///   1 = definitely identical (same entry names, sizes, CRCs, and raw bytes),
///   0 = definitely different (different names, uncompressed sizes, or CRCs),
///   2 = uncertain (same names, sizes and CRCs, but different raw compressed bytes -> caller decompresses to confirm),
///  -1 = parse failed / unsupported ZIP (fallback to JSZip).
pub fn compare_archives(a: &[u8], b: &[u8], mode: u32) -> i32 {
    let ea = match parse_entries(a) {
        Some(e) => e,
        None => return -1,
    };
    let eb = match parse_entries(b) {
        Some(e) => e,
        None => return -1,
    };
    let skip = |name: &[u8]| -> bool {
        if is_dir_entry(name) {
            return true;
        }
        if mode == 1 {
            if name == b"word/document.xml" || name.starts_with(b"docProps/") {
                return true;
            }
        }
        false
    };
    let mut fa: Vec<ZipEntry<'_>> = ea.into_iter().filter(|e| !skip(e.name)).collect();
    let mut fb: Vec<ZipEntry<'_>> = eb.into_iter().filter(|e| !skip(e.name)).collect();
    if fa.len() != fb.len() {
        return 0;
    }
    fa.sort_unstable_by(|x, y| x.name.cmp(y.name));
    fb.sort_unstable_by(|x, y| x.name.cmp(y.name));

    let mut uncertain = false;
    for (x, y) in fa.iter().zip(fb.iter()) {
        if x.name != y.name || x.uncomp_size != y.uncomp_size || x.crc != y.crc {
            return 0;
        }
        // Same name, uncompressed size, and CRC32. If raw bytes & method match, guaranteed byte-for-byte identical!
        if x.method != y.method || x.comp_size != y.comp_size || a[x.data_start..x.data_end] != b[y.data_start..y.data_end] {
            uncertain = true;
        }
    }
    if uncertain { 2 } else { 1 }
}

/// Zero-copy ZIP patcher: copies all unchanged entries directly as raw compressed bytes,
/// replacing (or appending) entries described in `patch_blob`.
///
/// `patch_blob` format (little-endian):
///   u32 num_patches
///   for each patch:
///     u32 name_len
///     u32 comp_len
///     u32 uncomp_len
///     u32 crc32
///     u16 method (0 = STORE, 8 = DEFLATE)
///     u16 flags (0 = replace/add, 1 = delete)
///     [u8; name_len] name (UTF-8)
///     [u8; comp_len] compressed_bytes
///
/// Returns newly allocated Vec<u8> containing valid ZIP archive, or None on error.
pub fn patch_archive<'a>(orig: &'a [u8], patch_blob: &'a [u8]) -> Option<Vec<u8>> {
    let entries = parse_entries(orig)?;
    if patch_blob.len() < 4 {
        return None;
    }
    let num_patches = r_u32(patch_blob, 0) as usize;
    let mut cur = 4usize;

    struct Patch<'a> {
        name: &'a [u8],
        comp: &'a [u8],
        uncomp_len: u32,
        crc: u32,
        method: u16,
        delete: bool,
        applied: bool,
    }

    let mut patches = Vec::with_capacity(num_patches);
    for _ in 0..num_patches {
        if cur + 20 > patch_blob.len() {
            return None;
        }
        let name_len = r_u32(patch_blob, cur) as usize;
        let comp_len = r_u32(patch_blob, cur + 4) as usize;
        let uncomp_len = r_u32(patch_blob, cur + 8);
        let crc = r_u32(patch_blob, cur + 12);
        let method = r_u16(patch_blob, cur + 16);
        let pflags = r_u16(patch_blob, cur + 18);
        cur += 20;
        let name_end = cur.checked_add(name_len)?;
        let data_end = name_end.checked_add(comp_len)?;
        if data_end > patch_blob.len() {
            return None;
        }
        patches.push(Patch {
            name: &patch_blob[cur..name_end],
            comp: &patch_blob[name_end..data_end],
            uncomp_len,
            crc,
            method,
            delete: (pflags & 1) != 0,
            applied: false,
        });
        cur = data_end;
    }

    let mut out = Vec::with_capacity(orig.len() + 4096);
    struct CdRec<'a> {
        name: &'a [u8],
        version_made: u16,
        version_need: u16,
        flags: u16,
        method: u16,
        mod_time: u16,
        mod_date: u16,
        crc: u32,
        comp_size: u32,
        uncomp_size: u32,
        ext_attr: u32,
        lfh_off: u32,
    }
    let mut cd_recs: Vec<CdRec<'_>> = Vec::with_capacity(entries.len() + patches.len());

    let write_entry = |out: &mut Vec<u8>,
                       cd_recs: &mut Vec<CdRec<'a>>,
                       name: &'a [u8],
                       data: &[u8],
                       version_made: u16,
                       version_need: u16,
                       flags: u16,
                       method: u16,
                       mod_time: u16,
                       mod_date: u16,
                       crc: u32,
                       uncomp_size: u32,
                       ext_attr: u32| {
        let lfh_off = out.len() as u32;
        // Clear bit 3 (data descriptor) since we always write exact crc/sizes in LFH
        let clean_flags = flags & !0x0008;
        let comp_size = data.len() as u32;
        w_u32(out, SIG_LFH);
        w_u16(out, version_need);
        w_u16(out, clean_flags);
        w_u16(out, method);
        w_u16(out, mod_time);
        w_u16(out, mod_date);
        w_u32(out, crc);
        w_u32(out, comp_size);
        w_u32(out, uncomp_size);
        w_u16(out, name.len() as u16);
        w_u16(out, 0); // extra_len = 0
        out.extend_from_slice(name);
        out.extend_from_slice(data);
        cd_recs.push(CdRec {
            name,
            version_made,
            version_need,
            flags: clean_flags,
            method,
            mod_time,
            mod_date,
            crc,
            comp_size,
            uncomp_size,
            ext_attr,
            lfh_off,
        });
    };

    // Emit existing entries (patched or zero-copy raw)
    for e in &entries {
        let mut hit = None;
        for (pi, p) in patches.iter_mut().enumerate() {
            if p.name == e.name {
                p.applied = true;
                hit = Some(pi);
                break;
            }
        }
        if let Some(pi) = hit {
            let p = &patches[pi];
            if p.delete {
                continue;
            }
            let flags = e.flags | 0x0800; // UTF-8 filename flag
            write_entry(
                &mut out,
                &mut cd_recs,
                e.name,
                p.comp,
                e.version_made,
                20,
                flags,
                p.method,
                e.mod_time,
                e.mod_date,
                p.crc,
                p.uncomp_len,
                e.ext_attr,
            );
        } else {
            write_entry(
                &mut out,
                &mut cd_recs,
                e.name,
                &orig[e.data_start..e.data_end],
                e.version_made,
                e.version_need,
                e.flags,
                e.method,
                e.mod_time,
                e.mod_date,
                e.crc,
                e.uncomp_size,
                e.ext_attr,
            );
        }
    }

    // Emit brand new entries from patches
    for p in &patches {
        if p.applied || p.delete {
            continue;
        }
        write_entry(
            &mut out,
            &mut cd_recs,
            p.name,
            p.comp,
            20,
            20,
            0x0800, // UTF-8
            p.method,
            0,
            0x5421, // 2022-01-01 neutral DOS date
            p.crc,
            p.uncomp_len,
            0,
        );
    }

    if cd_recs.len() >= 0xFFFF || out.len() >= 0xFFFF_FFFF {
        return None;
    }

    let cd_offset = out.len() as u32;
    for r in &cd_recs {
        w_u32(&mut out, SIG_CDH);
        w_u16(&mut out, r.version_made);
        w_u16(&mut out, r.version_need);
        w_u16(&mut out, r.flags);
        w_u16(&mut out, r.method);
        w_u16(&mut out, r.mod_time);
        w_u16(&mut out, r.mod_date);
        w_u32(&mut out, r.crc);
        w_u32(&mut out, r.comp_size);
        w_u32(&mut out, r.uncomp_size);
        w_u16(&mut out, r.name.len() as u16);
        w_u16(&mut out, 0); // extra_len
        w_u16(&mut out, 0); // comment_len
        w_u16(&mut out, 0); // disk_start
        w_u16(&mut out, 0); // int_attr
        w_u32(&mut out, r.ext_attr);
        w_u32(&mut out, r.lfh_off);
        out.extend_from_slice(r.name);
    }
    let cd_size = (out.len() as u32) - cd_offset;

    // EOCD
    w_u32(&mut out, SIG_EOCD);
    w_u16(&mut out, 0);
    w_u16(&mut out, 0);
    w_u16(&mut out, cd_recs.len() as u16);
    w_u16(&mut out, cd_recs.len() as u16);
    w_u32(&mut out, cd_size);
    w_u32(&mut out, cd_offset);
    w_u16(&mut out, 0);

    Some(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn make_store_zip(files: &[(&[u8], &[u8])]) -> Vec<u8> {
        let mut out = Vec::new();
        let mut recs = Vec::new();
        for &(name, data) in files {
            let off = out.len() as u32;
            let c = crc32(data);
            w_u32(&mut out, SIG_LFH);
            w_u16(&mut out, 20);
            w_u16(&mut out, 0x0800);
            w_u16(&mut out, 0);
            w_u16(&mut out, 0);
            w_u16(&mut out, 0);
            w_u32(&mut out, c);
            w_u32(&mut out, data.len() as u32);
            w_u32(&mut out, data.len() as u32);
            w_u16(&mut out, name.len() as u16);
            w_u16(&mut out, 0);
            out.extend_from_slice(name);
            out.extend_from_slice(data);
            recs.push((name, c, data.len() as u32, off));
        }
        let cd_off = out.len() as u32;
        for &(name, c, sz, off) in &recs {
            w_u32(&mut out, SIG_CDH);
            w_u16(&mut out, 20);
            w_u16(&mut out, 20);
            w_u16(&mut out, 0x0800);
            w_u16(&mut out, 0);
            w_u16(&mut out, 0);
            w_u16(&mut out, 0);
            w_u32(&mut out, c);
            w_u32(&mut out, sz);
            w_u32(&mut out, sz);
            w_u16(&mut out, name.len() as u16);
            w_u16(&mut out, 0);
            w_u16(&mut out, 0);
            w_u16(&mut out, 0);
            w_u16(&mut out, 0);
            w_u32(&mut out, 0);
            w_u32(&mut out, off);
            out.extend_from_slice(name);
        }
        let cd_sz = (out.len() as u32) - cd_off;
        w_u32(&mut out, SIG_EOCD);
        w_u16(&mut out, 0);
        w_u16(&mut out, 0);
        w_u16(&mut out, recs.len() as u16);
        w_u16(&mut out, recs.len() as u16);
        w_u32(&mut out, cd_sz);
        w_u32(&mut out, cd_off);
        w_u16(&mut out, 0);
        out
    }

    #[test]
    fn crc32_standard_vector() {
        assert_eq!(crc32(b"123456789"), 0xCBF4_3926);
        assert_eq!(crc32(b""), 0);
    }

    #[test]
    fn parse_compare_and_patch_roundtrip() {
        let z1 = make_store_zip(&[
            (b"word/document.xml", b"<w:document>hello</w:document>"),
            (b"word/media/img1.jpg", b"\xff\xd8\xff\xe0FAKEJPEGDATA"),
            (b"docProps/core.xml", b"<core>v1</core>"),
        ]);
        assert_eq!(compare_archives(&z1, &z1, 0), 1);

        let mut info = [0u32; 5];
        assert!(find_entry(&z1, b"word/document.xml", &mut info));
        assert_eq!(&z1[info[0] as usize..(info[0] + info[1]) as usize], b"<w:document>hello</w:document>");

        // Build patch replacing word/document.xml
        let new_doc = b"<w:document>updated text</w:document>";
        let mut pb = Vec::new();
        w_u32(&mut pb, 1);
        w_u32(&mut pb, 17);
        w_u32(&mut pb, new_doc.len() as u32);
        w_u32(&mut pb, new_doc.len() as u32);
        w_u32(&mut pb, crc32(new_doc));
        w_u16(&mut pb, 0);
        w_u16(&mut pb, 0);
        pb.extend_from_slice(b"word/document.xml");
        pb.extend_from_slice(new_doc);

        let z2 = patch_archive(&z1, &pb).expect("patch ok");
        assert_eq!(compare_archives(&z1, &z2, 0), 0); // full compare sees diff
        assert_eq!(compare_archives(&z1, &z2, 1), 1); // non-document/docProps entries identical!
        assert!(find_entry(&z2, b"word/document.xml", &mut info));
        assert_eq!(&z2[info[0] as usize..(info[0] + info[1]) as usize], new_doc);
        assert!(find_entry(&z2, b"word/media/img1.jpg", &mut info));
        assert_eq!(&z2[info[0] as usize..(info[0] + info[1]) as usize], b"\xff\xd8\xff\xe0FAKEJPEGDATA");
    }
}
