// Zero-dependency byte-level OOXML (word/document.xml) scanner for Documents Workbench.
// Accelerates:
//   1. `changedParagraphIndices` (app/document.js) — replaces 2x DOMParser + ~3000x XMLSerializer
//   2. `dwbCompareParagraphs` (app/docx-compare.js) — replaces JSZip + DOMParser + getElementsByTagNameNS
//
// Preserves 100% behavioral parity with the JS DOMParser/XMLSerializer paths and returns Fallback
// on any exotic XML feature (DOCTYPE/ENTITY, nested W_NS rebinding, malformed XML, etc.).

const W_NS: &[u8] = b"http://schemas.openxmlformats.org/wordprocessingml/2006/main";

#[inline(always)]
fn is_xml_ws(b: u8) -> bool {
    matches!(b, b' ' | b'\t' | b'\r' | b'\n')
}

#[inline(always)]
fn is_valid_xml_char(c: u32) -> bool {
    matches!(c, 0x9 | 0xA | 0xD | 0x20..=0xD7FF | 0xE000..=0xFFFD | 0x10000..=0x10FFFF)
}

#[inline(always)]
fn is_js_unicode_ws(ch: char) -> bool {
    matches!(
        ch,
        '\u{0009}'..='\u{000D}'
            | ' '
            | '\u{00A0}'
            | '\u{1680}'
            | '\u{2000}'..='\u{200A}'
            | '\u{2028}'
            | '\u{2029}'
            | '\u{202F}'
            | '\u{205F}'
            | '\u{3000}'
            | '\u{FEFF}'
    )
}

#[inline(always)]
fn is_name_delim(b: u8) -> bool {
    b <= b'>' && matches!(b, b' ' | b'\t' | b'\r' | b'\n' | b'/' | b'>' | b'=' | b'<' | b'"' | b'\'' | b'&')
}

#[inline(always)]
fn is_valid_name_start(b: u8) -> bool {
    b.is_ascii_alphabetic() || b == b'_' || b == b':' || b >= 0x80
}

#[inline(always)]
fn local_name(qname: &[u8]) -> &[u8] {
    for (i, &b) in qname.iter().enumerate() {
        if b == b':' {
            return &qname[i + 1..];
        }
    }
    qname
}

#[inline(always)]
fn is_w_tag(qname: &[u8], w_prefix: Option<&[u8]>, local: &[u8]) -> bool {
    match w_prefix {
        None => false,
        Some(b"") => qname == local,
        Some(p) => {
            qname.len() == p.len() + 1 + local.len()
                && qname[p.len()] == b':'
                && &qname[..p.len()] == p
                && &qname[p.len() + 1..] == local
        }
    }
}

#[inline(always)]
fn is_skipped_container(local: &[u8]) -> bool {
    matches!(local, b"sectPr" | b"tblPr" | b"tblGrid" | b"trPr" | b"tcPr")
}

#[inline(always)]
fn is_xmlns_attr(name: &[u8]) -> bool {
    name == b"xmlns" || name.starts_with(b"xmlns:")
}

/// Validate that the entire buffer is valid UTF-8 and contains no illegal XML 1.0 control bytes.
fn validate_xml_bytes(xml: &[u8]) -> Result<(), ()> {
    if core::str::from_utf8(xml).is_err() {
        return Err(());
    }
    for &b in xml {
        if b < 0x20 && b != b'\t' && b != b'\n' && b != b'\r' {
            return Err(());
        }
    }
    Ok(())
}

/// Decode a single XML entity starting right after `&` at `bytes[start..]`.
/// Returns `(decoded_char, next_pos_after_semicolon)` or `Err(())` on invalid/unknown entity.
fn decode_entity(bytes: &[u8], start: usize) -> Result<(char, usize), ()> {
    let max_end = (start + 12).min(bytes.len());
    let mut semi = None;
    let mut i = start;
    while i < max_end {
        if bytes[i] == b';' {
            semi = Some(i);
            break;
        }
        i += 1;
    }
    let semi = semi.ok_or(())?;
    let ent = &bytes[start..semi];
    let ch = match ent {
        b"amp" => '&',
        b"lt" => '<',
        b"gt" => '>',
        b"quot" => '"',
        b"apos" => '\'',
        _ => {
            if ent.len() >= 2 && ent[0] == b'#' {
                let code = if ent[1] == b'x' || ent[1] == b'X' {
                    if ent.len() < 3 {
                        return Err(());
                    }
                    let mut v = 0u32;
                    for &d in &ent[2..] {
                        let digit = match d {
                            b'0'..=b'9' => (d - b'0') as u32,
                            b'a'..=b'f' => (d - b'a' + 10) as u32,
                            b'A'..=b'F' => (d - b'A' + 10) as u32,
                            _ => return Err(()),
                        };
                        v = v.checked_mul(16).and_then(|x| x.checked_add(digit)).ok_or(())?;
                        if v > 0x10FFFF {
                            return Err(());
                        }
                    }
                    v
                } else {
                    let mut v = 0u32;
                    for &d in &ent[1..] {
                        if !d.is_ascii_digit() {
                            return Err(());
                        }
                        v = v
                            .checked_mul(10)
                            .and_then(|x| x.checked_add((d - b'0') as u32))
                            .ok_or(())?;
                        if v > 0x10FFFF {
                            return Err(());
                        }
                    }
                    v
                };
                if !is_valid_xml_char(code) {
                    return Err(());
                }
                char::from_u32(code).ok_or(())?
            } else {
                return Err(());
            }
        }
    };
    Ok((ch, semi + 1))
}

/// Decode XML text (with entity decoding and `\r\n`/`\r` -> `\n` normalization) into `out`.
fn decode_xml_text_into(bytes: &[u8], out: &mut Vec<u8>) -> Result<(), ()> {
    let mut i = 0;
    let n = bytes.len();
    let mut tmp = [0u8; 4];
    while i < n {
        match bytes[i] {
            b'&' => {
                let (ch, next) = decode_entity(bytes, i + 1)?;
                out.extend_from_slice(ch.encode_utf8(&mut tmp).as_bytes());
                i = next;
            }
            b'\r' => {
                out.push(b'\n');
                if i + 1 < n && bytes[i + 1] == b'\n' {
                    i += 2;
                } else {
                    i += 1;
                }
            }
            b']' if i + 2 < n && bytes[i + 1] == b']' && bytes[i + 2] == b'>' => {
                return Err(());
            }
            b => {
                out.push(b);
                i += 1;
            }
        }
    }
    Ok(())
}

/// Decode XML attribute value per XML 1.0 §3.3.3 (literal \r\n, \r, \n, \t -> ' '; char refs kept).
fn decode_xml_attr_into(bytes: &[u8], out: &mut Vec<u8>) -> Result<(), ()> {
    let mut i = 0;
    let n = bytes.len();
    let mut tmp = [0u8; 4];
    while i < n {
        match bytes[i] {
            b'<' => return Err(()),
            b'&' => {
                let (ch, next) = decode_entity(bytes, i + 1)?;
                out.extend_from_slice(ch.encode_utf8(&mut tmp).as_bytes());
                i = next;
            }
            b'\r' => {
                out.push(b' ');
                if i + 1 < n && bytes[i + 1] == b'\n' {
                    i += 2;
                } else {
                    i += 1;
                }
            }
            b'\n' | b'\t' => {
                out.push(b' ');
                i += 1;
            }
            b => {
                out.push(b);
                i += 1;
            }
        }
    }
    Ok(())
}

/// Check if an attribute value equals `W_NS`, decoding entities only if `&` or `\r`/`\n`/`\t` appear.
fn attr_val_eq_w_ns(val_raw: &[u8]) -> Result<bool, ()> {
    if !val_raw.iter().any(|&b| matches!(b, b'&' | b'\r' | b'\n' | b'\t' | b'<')) {
        return Ok(val_raw == W_NS);
    }
    let mut tmp = Vec::with_capacity(val_raw.len());
    decode_xml_attr_into(val_raw, &mut tmp)?;
    Ok(tmp.as_slice() == W_NS)
}

/// Scan `<!-- ... -->` starting at `<` (`pos`). Returns position just after `-->`.
fn skip_comment(bytes: &[u8], pos: usize) -> Result<usize, ()> {
    if pos + 7 > bytes.len() || &bytes[pos..pos + 4] != b"<!--" {
        return Err(());
    }
    let mut i = pos + 4;
    let n = bytes.len();
    while i + 2 < n {
        if bytes[i] == b'-' && bytes[i + 1] == b'-' {
            if bytes[i + 2] == b'>' {
                return Ok(i + 3);
            }
            return Err(());
        }
        i += 1;
    }
    Err(())
}

/// Scan `<![CDATA[ ... ]]>` starting at `<` (`pos`). Returns `(content_start, content_end, after_end)`.
fn scan_cdata(bytes: &[u8], pos: usize) -> Result<(usize, usize, usize), ()> {
    if pos + 12 > bytes.len() || &bytes[pos..pos + 9] != b"<![CDATA[" {
        return Err(());
    }
    let start = pos + 9;
    let mut i = start;
    let n = bytes.len();
    while i + 2 < n {
        if bytes[i] == b']' && bytes[i + 1] == b']' && bytes[i + 2] == b'>' {
            return Ok((start, i, i + 3));
        }
        i += 1;
    }
    Err(())
}

/// Scan `<? ... ?>` starting at `<` (`pos`). Returns `(is_xml_decl, after_end)`.
fn skip_pi(bytes: &[u8], pos: usize) -> Result<(bool, usize), ()> {
    if pos + 4 > bytes.len() || bytes[pos] != b'<' || bytes[pos + 1] != b'?' {
        return Err(());
    }
    let name_start = pos + 2;
    let mut i = name_start;
    let n = bytes.len();
    if i >= n || !is_valid_name_start(bytes[i]) {
        return Err(());
    }
    while i < n && !is_name_delim(bytes[i]) && bytes[i] != b'?' {
        i += 1;
    }
    let target = &bytes[name_start..i];
    let is_xml = target.eq_ignore_ascii_case(b"xml");
    if i < n && !is_xml_ws(bytes[i]) && !(bytes[i] == b'?' && i + 1 < n && bytes[i + 1] == b'>') {
        return Err(());
    }
    while i + 1 < n {
        if bytes[i] == b'?' && bytes[i + 1] == b'>' {
            return Ok((is_xml, i + 2));
        }
        i += 1;
    }
    Err(())
}

/// Parse an opening or self-closing tag starting at `<` (`pos`).
/// Validates attributes (no duplicates, well-formed quotes/entities) and updates/checks `w_prefix`.
/// Returns `(qname, self_closing, next_pos)`.
fn parse_open_tag<'a>(
    bytes: &'a [u8],
    pos: usize,
    is_root: bool,
    w_prefix: &mut Option<&'a [u8]>,
    attr_names_buf: &mut Vec<&'a [u8]>,
) -> Result<(&'a [u8], bool, usize), ()> {
    let n = bytes.len();
    let mut i = pos + 1;
    if i >= n || !is_valid_name_start(bytes[i]) {
        return Err(());
    }
    let name_start = i;
    while i < n && !is_name_delim(bytes[i]) {
        i += 1;
    }
    let qname = &bytes[name_start..i];
    if qname.is_empty() {
        return Err(());
    }

    // Fast path for the super-common attribute-free tags (<w:p>, <w:r>, <w:t>, <w:b/>, <w:pPr>, <w:rPr>...)
    if i < n {
        if bytes[i] == b'>' {
            return Ok((qname, false, i + 1));
        }
        if bytes[i] == b'/' && i + 1 < n && bytes[i + 1] == b'>' {
            return Ok((qname, true, i + 2));
        }
    }

    attr_names_buf.clear();

    loop {
        let ws_start = i;
        while i < n && is_xml_ws(bytes[i]) {
            i += 1;
        }
        if i >= n {
            return Err(());
        }
        if bytes[i] == b'>' {
            return Ok((qname, false, i + 1));
        }
        if bytes[i] == b'/' {
            if i + 1 < n && bytes[i + 1] == b'>' {
                return Ok((qname, true, i + 2));
            }
            return Err(());
        }
        if i == ws_start || !is_valid_name_start(bytes[i]) {
            return Err(());
        }
        let an_start = i;
        while i < n && !is_name_delim(bytes[i]) {
            i += 1;
        }
        let attr_name = &bytes[an_start..i];
        if attr_name.is_empty() {
            return Err(());
        }
        if attr_names_buf.iter().any(|&prev| prev == attr_name) {
            return Err(());
        }
        attr_names_buf.push(attr_name);

        while i < n && is_xml_ws(bytes[i]) {
            i += 1;
        }
        if i >= n || bytes[i] != b'=' {
            return Err(());
        }
        i += 1;
        while i < n && is_xml_ws(bytes[i]) {
            i += 1;
        }
        if i >= n || (bytes[i] != b'"' && bytes[i] != b'\'') {
            return Err(());
        }
        let quote = bytes[i];
        i += 1;
        let val_start = i;
        while i < n && bytes[i] != quote {
            match bytes[i] {
                b'<' => return Err(()),
                b'&' => {
                    let (_, next) = decode_entity(bytes, i + 1)?;
                    i = next;
                }
                _ => i += 1,
            }
        }
        if i >= n {
            return Err(());
        }
        let val_raw = &bytes[val_start..i];
        i += 1;

        if is_xmlns_attr(attr_name) {
            let decl_prefix: &[u8] = if attr_name == b"xmlns" {
                b""
            } else {
                &attr_name[6..]
            };
            let binds_w = attr_val_eq_w_ns(val_raw)?;
            if is_root {
                if binds_w {
                    if let Some(existing) = *w_prefix {
                        if existing != decl_prefix {
                            return Err(());
                        }
                    } else {
                        *w_prefix = Some(decl_prefix);
                    }
                }
            } else {
                match *w_prefix {
                    Some(wp) if wp == decl_prefix => {
                        if !binds_w {
                            return Err(());
                        }
                    }
                    _ => {
                        if binds_w {
                            return Err(());
                        }
                    }
                }
            }
        }
    }
}

/// Parse closing tag `</qname>` starting at `<` (`pos`). Returns `(qname, next_pos)`.
#[inline]
fn parse_close_tag(bytes: &[u8], pos: usize) -> Result<(&[u8], usize), ()> {
    let n = bytes.len();
    let mut i = pos + 2;
    if i >= n || !is_valid_name_start(bytes[i]) {
        return Err(());
    }
    let name_start = i;
    while i < n && !is_name_delim(bytes[i]) {
        i += 1;
    }
    let qname = &bytes[name_start..i];
    if i < n && bytes[i] == b'>' {
        return Ok((qname, i + 1));
    }
    while i < n && is_xml_ws(bytes[i]) {
        i += 1;
    }
    if i >= n || bytes[i] != b'>' {
        return Err(());
    }
    Ok((qname, i + 1))
}

/// Scan text bytes until `<`, validating entities and rejecting `]]>` in a single pass.
#[inline]
fn scan_text_until_lt(xml: &[u8], mut pos: usize, inside_root: bool) -> Result<usize, ()> {
    let n = xml.len();
    if !inside_root {
        while pos < n && xml[pos] != b'<' {
            if !is_xml_ws(xml[pos]) {
                return Err(());
            }
            pos += 1;
        }
        return Ok(pos);
    }
    while pos < n {
        match xml[pos] {
            b'<' => return Ok(pos),
            b'&' => {
                let (_, next) = decode_entity(xml, pos + 1)?;
                pos = next;
            }
            b']' if pos + 2 < n && xml[pos + 1] == b']' && xml[pos + 2] == b'>' => {
                return Err(());
            }
            _ => pos += 1,
        }
    }
    Ok(pos)
}

// ── 1. Fast `dwbCompareParagraphs` text extractor ────────────────────────────────────────────

/// Append normalized UTF-8 (collapsing ECMAScript `\s+` to `' '`, trimming leading/trailing)
/// directly into `out`, tracking `started` (whether any non-ws emitted for current paragraph)
/// and `pending_space`. Calls `on_first` before the very first byte of the paragraph.
#[inline]
fn push_norm_char(
    out: &mut Vec<u8>,
    started: &mut bool,
    pending_space: &mut bool,
    need_sep: &mut bool,
    ch: char,
) {
    if is_js_unicode_ws(ch) {
        if *started {
            *pending_space = true;
        }
    } else {
        if *pending_space {
            out.push(b' ');
            *pending_space = false;
        } else if !*started {
            if *need_sep {
                out.push(0);
            }
            *started = true;
            *need_sep = true;
        }
        let mut tmp = [0u8; 4];
        out.extend_from_slice(ch.encode_utf8(&mut tmp).as_bytes());
    }
}

/// Fast raw-UTF-8 normalizer: copies whole non-whitespace word runs (ASCII + UTF-8 letters like Polish)
/// with a single `extend_from_slice`, checking exact UTF-8 byte sequences for all 25 ECMAScript `\s` chars.
#[inline]
fn push_plain_utf8_norm(
    out: &mut Vec<u8>,
    started: &mut bool,
    pending_space: &mut bool,
    need_sep: &mut bool,
    chunk: &[u8],
) {
    let mut i = 0;
    let n = chunk.len();
    while i < n {
        let b = chunk[i];
        if b < 0x80 {
            if b == b' ' || (b >= 0x09 && b <= 0x0D) {
                if *started {
                    *pending_space = true;
                }
                i += 1;
            } else {
                if *pending_space {
                    out.push(b' ');
                    *pending_space = false;
                } else if !*started {
                    if *need_sep {
                        out.push(0);
                    }
                    *started = true;
                    *need_sep = true;
                }
                let run_start = i;
                i += 1;
                while i < n {
                    let c = chunk[i];
                    if c < 0x80 {
                        if c == b' ' || (c >= 0x09 && c <= 0x0D) {
                            break;
                        }
                        i += 1;
                    } else if matches!(c, 0xC2 | 0xE1 | 0xE2 | 0xE3 | 0xEF) {
                        break;
                    } else {
                        i += 1;
                    }
                }
                out.extend_from_slice(&chunk[run_start..i]);
            }
        } else {
            let ws_len = match b {
                0xC2 if i + 1 < n && chunk[i + 1] == 0xA0 => 2,
                0xE1 if i + 2 < n && chunk[i + 1] == 0x9A && chunk[i + 2] == 0x80 => 3,
                0xE2 if i + 2 < n
                    && ((chunk[i + 1] == 0x80
                        && matches!(chunk[i + 2], 0x80..=0x8A | 0xA8 | 0xA9 | 0xAF))
                        || (chunk[i + 1] == 0x81 && chunk[i + 2] == 0x9F)) =>
                {
                    3
                }
                0xE3 if i + 2 < n && chunk[i + 1] == 0x80 && chunk[i + 2] == 0x80 => 3,
                0xEF if i + 2 < n && chunk[i + 1] == 0xBB && chunk[i + 2] == 0xBF => 3,
                _ => 0,
            };
            if ws_len > 0 {
                if *started {
                    *pending_space = true;
                }
                i += ws_len;
            } else {
                let char_len = if b < 0xE0 {
                    2
                } else if b < 0xF0 {
                    3
                } else {
                    4
                };
                let end = (i + char_len).min(n);
                if *pending_space {
                    out.push(b' ');
                    *pending_space = false;
                } else if !*started {
                    if *need_sep {
                        out.push(0);
                    }
                    *started = true;
                    *need_sep = true;
                }
                out.extend_from_slice(&chunk[i..end]);
                i = end;
            }
        }
    }
}

struct NestedParaBuf {
    bytes: Vec<u8>,
    started: bool,
    pending_space: bool,
}

impl NestedParaBuf {
    fn new() -> Self {
        Self {
            bytes: Vec::new(),
            started: false,
            pending_space: false,
        }
    }
}

fn feed_xml_text_compare(
    chunk: &[u8],
    out: &mut Vec<u8>,
    top_started: &mut bool,
    top_pending: &mut bool,
    has_any: &mut bool,
    nested: &mut [NestedParaBuf],
    active_nested: &[usize],
) -> Result<(), ()> {
    let mut i = 0;
    let n = chunk.len();
    let mut seg_start = 0;
    while i < n {
        match chunk[i] {
            b'&' => {
                if i > seg_start {
                    let seg = &chunk[seg_start..i];
                    push_plain_utf8_norm(out, top_started, top_pending, has_any, seg);
                    for &idx in active_nested {
                        let nb = &mut nested[idx];
                        let mut dummy = false;
                        push_plain_utf8_norm(&mut nb.bytes, &mut nb.started, &mut nb.pending_space, &mut dummy, seg);
                    }
                }
                let (ch, next) = decode_entity(chunk, i + 1)?;
                push_norm_char(out, top_started, top_pending, has_any, ch);
                for &idx in active_nested {
                    let nb = &mut nested[idx];
                    let mut dummy = false;
                    push_norm_char(&mut nb.bytes, &mut nb.started, &mut nb.pending_space, &mut dummy, ch);
                }
                i = next;
                seg_start = i;
            }
            b']' if i + 2 < n && chunk[i + 1] == b']' && chunk[i + 2] == b'>' => {
                return Err(());
            }
            _ => i += 1,
        }
    }
    if n > seg_start {
        let seg = &chunk[seg_start..n];
        push_plain_utf8_norm(out, top_started, top_pending, has_any, seg);
        for &idx in active_nested {
            let nb = &mut nested[idx];
            let mut dummy = false;
            push_plain_utf8_norm(&mut nb.bytes, &mut nb.started, &mut nb.pending_space, &mut dummy, seg);
        }
    }
    Ok(())
}

/// Extract non-empty paragraph texts matching `dwbCompareParagraphs`:
/// `Array.from(doc.getElementsByTagNameNS(W_NS, "p")).map(p => Array.from(p.getElementsByTagNameNS(W_NS, "t")).map(t => t.textContent).join("").replace(/\s+/g, " ").trim()).filter(s => s.length)`
///
/// Returns `Some(packed_utf8_nul_separated)` on valid XML (empty Vec if 0 non-empty paragraphs),
/// or `None` to trigger safe JS DOMParser fallback.
pub fn compare_paragraphs(xml: &[u8]) -> Option<Vec<u8>> {
    validate_xml_bytes(xml).ok()?;

    let mut pos = 0usize;
    let n = xml.len();
    if n >= 3 && &xml[..3] == b"\xEF\xBB\xBF" {
        pos = 3;
    }
    let start_after_bom = pos;

    let mut w_prefix: Option<&[u8]> = None;
    let mut elem_stack: Vec<&[u8]> = Vec::with_capacity(16);
    let mut attr_names_buf: Vec<&[u8]> = Vec::with_capacity(16);

    // Zero-allocation fast path: top-level <w:p> streams straight into `out`.
    // Only nested <w:p> (e.g. inside <w:txbxContent>) allocates temporary `NestedParaBuf`s.
    let mut out: Vec<u8> = Vec::with_capacity((n / 2).min(1024 * 1024));
    let mut has_any = false;
    let mut p_depth = 0usize;
    let mut top_started = false;
    let mut top_pending = false;
    let mut nested: Vec<NestedParaBuf> = Vec::new();
    let mut active_nested: Vec<usize> = Vec::new();

    let mut in_t_depth = 0usize;
    let mut saw_root = false;
    let mut root_closed = false;

    while pos < n {
        let text_start = pos;
        if in_t_depth > 0 && p_depth > 0 {
            while pos < n && xml[pos] != b'<' {
                pos += 1;
            }
            if pos > text_start {
                feed_xml_text_compare(
                    &xml[text_start..pos],
                    &mut out,
                    &mut top_started,
                    &mut top_pending,
                    &mut has_any,
                    &mut nested,
                    &active_nested,
                )
                .ok()?;
            }
        } else {
            pos = scan_text_until_lt(xml, pos, !elem_stack.is_empty()).ok()?;
        }

        if pos >= n {
            break;
        }
        if pos + 1 >= n {
            return None;
        }
        match xml[pos + 1] {
            b'!' => {
                if pos + 4 <= n && &xml[pos..pos + 4] == b"<!--" {
                    pos = skip_comment(xml, pos).ok()?;
                } else if pos + 9 <= n && &xml[pos..pos + 9] == b"<![CDATA[" {
                    if elem_stack.is_empty() {
                        return None;
                    }
                    let (cs, ce, next) = scan_cdata(xml, pos).ok()?;
                    if in_t_depth > 0 && p_depth > 0 {
                        let cdata = &xml[cs..ce];
                        push_plain_utf8_norm(&mut out, &mut top_started, &mut top_pending, &mut has_any, cdata);
                        for &idx in &active_nested {
                            let nb = &mut nested[idx];
                            let mut dummy = false;
                            push_plain_utf8_norm(&mut nb.bytes, &mut nb.started, &mut nb.pending_space, &mut dummy, cdata);
                        }
                    }
                    pos = next;
                } else {
                    return None;
                }
            }
            b'?' => {
                let (is_xml, next) = skip_pi(xml, pos).ok()?;
                if is_xml && (saw_root || pos != start_after_bom) {
                    return None;
                }
                pos = next;
            }
            b'/' => {
                let (qname, next) = parse_close_tag(xml, pos).ok()?;
                let expected = elem_stack.pop()?;
                if expected != qname {
                    return None;
                }
                if is_w_tag(qname, w_prefix, b"t") {
                    in_t_depth = in_t_depth.checked_sub(1)?;
                } else if is_w_tag(qname, w_prefix, b"p") {
                    p_depth = p_depth.checked_sub(1)?;
                    if p_depth == 0 {
                        top_started = false;
                        top_pending = false;
                        if !nested.is_empty() {
                            for nb in nested.drain(..) {
                                if !nb.bytes.is_empty() {
                                    if has_any {
                                        out.push(0);
                                    }
                                    has_any = true;
                                    out.extend_from_slice(&nb.bytes);
                                }
                            }
                            active_nested.clear();
                        }
                    } else {
                        active_nested.pop()?;
                    }
                }
                if elem_stack.is_empty() {
                    root_closed = true;
                }
                pos = next;
            }
            _ => {
                if root_closed {
                    return None;
                }
                let is_root = !saw_root;
                let (qname, self_closing, next) =
                    parse_open_tag(xml, pos, is_root, &mut w_prefix, &mut attr_names_buf).ok()?;
                if is_root {
                    saw_root = true;
                    if self_closing {
                        root_closed = true;
                    }
                }
                if !self_closing {
                    elem_stack.push(qname);
                    if is_w_tag(qname, w_prefix, b"p") {
                        if p_depth == 0 {
                            top_started = false;
                            top_pending = false;
                        } else {
                            let idx = nested.len();
                            nested.push(NestedParaBuf::new());
                            active_nested.push(idx);
                        }
                        p_depth += 1;
                    } else if is_w_tag(qname, w_prefix, b"t") {
                        in_t_depth += 1;
                    }
                }
                pos = next;
            }
        }
    }

    if !saw_root || !elem_stack.is_empty() {
        return None;
    }

    Some(out)
}

// ── 2. Fast `changedParagraphIndices` scanner & comparator ───────────────────────────────────

#[derive(Clone, Copy)]
struct ParaSpan {
    start: usize,
    end: usize,
    has_drawn: bool,
}

struct DocScan<'a> {
    root_start: usize,
    root_end: usize,
    w_prefix: Option<&'a [u8]>,
    paras: Vec<ParaSpan>,
}

fn scan_doc_paragraphs(xml: &[u8]) -> Result<DocScan<'_>, ()> {
    validate_xml_bytes(xml)?;

    let mut pos = 0usize;
    let n = xml.len();
    if n >= 3 && &xml[..3] == b"\xEF\xBB\xBF" {
        pos = 3;
    }
    let start_after_bom = pos;

    let mut w_prefix: Option<&[u8]> = None;
    let mut elem_stack: Vec<&[u8]> = Vec::with_capacity(16);
    let mut attr_names_buf: Vec<&[u8]> = Vec::with_capacity(16);
    let mut paras: Vec<ParaSpan> = Vec::with_capacity(256);

    let mut saw_root = false;
    let mut root_start = 0usize;
    let mut root_end = 0usize;
    let mut root_closed = false;
    let mut saw_body = false;

    let mut in_para_depth = 0usize;
    let mut cur_para_start = 0usize;
    let mut cur_para_drawn = false;
    let mut skip_depth = 0usize;

    while pos < n {
        pos = scan_text_until_lt(xml, pos, !elem_stack.is_empty())?;
        if pos >= n {
            break;
        }
        if pos + 1 >= n {
            return Err(());
        }
        match xml[pos + 1] {
            b'!' => {
                if pos + 4 <= n && &xml[pos..pos + 4] == b"<!--" {
                    if elem_stack.is_empty() {
                        return Err(());
                    }
                    pos = skip_comment(xml, pos)?;
                } else if pos + 9 <= n && &xml[pos..pos + 9] == b"<![CDATA[" {
                    if elem_stack.is_empty() {
                        return Err(());
                    }
                    let (_, _, next) = scan_cdata(xml, pos)?;
                    pos = next;
                } else {
                    return Err(());
                }
            }
            b'?' => {
                let (is_xml, next) = skip_pi(xml, pos)?;
                if elem_stack.is_empty() {
                    if !is_xml || saw_root || pos != start_after_bom {
                        return Err(());
                    }
                } else if is_xml {
                    return Err(());
                }
                pos = next;
            }
            b'/' => {
                let (qname, next) = parse_close_tag(xml, pos)?;
                let expected = elem_stack.pop().ok_or(())?;
                if expected != qname {
                    return Err(());
                }
                if in_para_depth > 0 {
                    in_para_depth -= 1;
                    if in_para_depth == 0 {
                        paras.push(ParaSpan {
                            start: cur_para_start,
                            end: next,
                            has_drawn: cur_para_drawn,
                        });
                    }
                } else if skip_depth > 0 {
                    skip_depth -= 1;
                }
                if elem_stack.is_empty() {
                    root_closed = true;
                    root_end = next;
                }
                pos = next;
            }
            _ => {
                if root_closed {
                    return Err(());
                }
                let tag_start = pos;
                let is_root = !saw_root;
                let (qname, self_closing, next) =
                    parse_open_tag(xml, pos, is_root, &mut w_prefix, &mut attr_names_buf)?;
                if is_root {
                    saw_root = true;
                    root_start = tag_start;
                    if self_closing {
                        root_closed = true;
                        root_end = next;
                    } else {
                        elem_stack.push(qname);
                    }
                } else {
                    if !saw_body && is_w_tag(qname, w_prefix, b"body") {
                        saw_body = true;
                    }
                    if in_para_depth > 0 {
                        if !cur_para_drawn
                            && (qname == b"mc:AlternateContent"
                                || is_w_tag(qname, w_prefix, b"drawing")
                                || is_w_tag(qname, w_prefix, b"pict")
                                || is_w_tag(qname, w_prefix, b"object"))
                        {
                            cur_para_drawn = true;
                        }
                        if !self_closing {
                            in_para_depth += 1;
                        }
                    } else if skip_depth > 0 {
                        if !self_closing {
                            skip_depth += 1;
                        }
                    } else if is_w_tag(qname, w_prefix, b"p") {
                        if self_closing {
                            paras.push(ParaSpan {
                                start: tag_start,
                                end: next,
                                has_drawn: false,
                            });
                        } else {
                            in_para_depth = 1;
                            cur_para_start = tag_start;
                            cur_para_drawn = false;
                        }
                    } else if is_skipped_container(local_name(qname)) {
                        if !self_closing {
                            skip_depth = 1;
                        }
                    }
                    if !self_closing {
                        elem_stack.push(qname);
                    }
                }
                pos = next;
            }
        }
    }

    if !saw_root || !elem_stack.is_empty() {
        return Err(());
    }
    if !saw_body {
        paras.clear();
    }

    Ok(DocScan {
        root_start,
        root_end,
        w_prefix,
        paras,
    })
}

// ── Normalized XML fragment comparator (only runs on slices where raw `a != b`) ──────────────

#[derive(PartialEq, Eq)]
enum XmlTok<'a> {
    Open(&'a [u8], Vec<(&'a [u8], Vec<u8>)>),
    Close(&'a [u8]),
    Text(Vec<u8>),
    Cdata(Vec<u8>),
    Comment(Vec<u8>),
    Pi(Vec<u8>),
}

fn push_norm_cr(src: &[u8], out: &mut Vec<u8>) {
    let mut i = 0;
    let n = src.len();
    while i < n {
        if src[i] == b'\r' {
            out.push(b'\n');
            if i + 1 < n && src[i + 1] == b'\n' {
                i += 2;
            } else {
                i += 1;
            }
        } else {
            out.push(src[i]);
            i += 1;
        }
    }
}

fn tokenize_fragment(bytes: &[u8]) -> Result<Vec<XmlTok<'_>>, ()> {
    let mut toks = Vec::new();
    let mut pos = 0usize;
    let n = bytes.len();
    while pos < n {
        let text_start = pos;
        while pos < n && bytes[pos] != b'<' {
            pos += 1;
        }
        if pos > text_start {
            let mut decoded = Vec::with_capacity(pos - text_start);
            decode_xml_text_into(&bytes[text_start..pos], &mut decoded)?;
            if !decoded.is_empty() {
                toks.push(XmlTok::Text(decoded));
            }
        }
        if pos >= n {
            break;
        }
        if pos + 1 >= n {
            return Err(());
        }
        match bytes[pos + 1] {
            b'!' => {
                if pos + 4 <= n && &bytes[pos..pos + 4] == b"<!--" {
                    let next = skip_comment(bytes, pos)?;
                    let mut v = Vec::new();
                    push_norm_cr(&bytes[pos + 4..next - 3], &mut v);
                    toks.push(XmlTok::Comment(v));
                    pos = next;
                } else if pos + 9 <= n && &bytes[pos..pos + 9] == b"<![CDATA[" {
                    let (cs, ce, next) = scan_cdata(bytes, pos)?;
                    let mut v = Vec::new();
                    push_norm_cr(&bytes[cs..ce], &mut v);
                    toks.push(XmlTok::Cdata(v));
                    pos = next;
                } else {
                    return Err(());
                }
            }
            b'?' => {
                let (_, next) = skip_pi(bytes, pos)?;
                let mut v = Vec::new();
                push_norm_cr(&bytes[pos + 2..next - 2], &mut v);
                toks.push(XmlTok::Pi(v));
                pos = next;
            }
            b'/' => {
                let (qname, next) = parse_close_tag(bytes, pos)?;
                toks.push(XmlTok::Close(qname));
                pos = next;
            }
            _ => {
                let mut i = pos + 1;
                let name_start = i;
                while i < n && !is_name_delim(bytes[i]) {
                    i += 1;
                }
                let qname = &bytes[name_start..i];
                let mut attrs = Vec::new();
                let self_closing;
                loop {
                    while i < n && is_xml_ws(bytes[i]) {
                        i += 1;
                    }
                    if i >= n {
                        return Err(());
                    }
                    if bytes[i] == b'>' {
                        self_closing = false;
                        i += 1;
                        break;
                    }
                    if bytes[i] == b'/' && i + 1 < n && bytes[i + 1] == b'>' {
                        self_closing = true;
                        i += 2;
                        break;
                    }
                    let an_start = i;
                    while i < n && !is_name_delim(bytes[i]) {
                        i += 1;
                    }
                    let an = &bytes[an_start..i];
                    while i < n && is_xml_ws(bytes[i]) {
                        i += 1;
                    }
                    if i >= n || bytes[i] != b'=' {
                        return Err(());
                    }
                    i += 1;
                    while i < n && is_xml_ws(bytes[i]) {
                        i += 1;
                    }
                    if i >= n || (bytes[i] != b'"' && bytes[i] != b'\'') {
                        return Err(());
                    }
                    let quote = bytes[i];
                    i += 1;
                    let vs = i;
                    while i < n && bytes[i] != quote {
                        i += 1;
                    }
                    if i >= n {
                        return Err(());
                    }
                    let mut av = Vec::with_capacity(i - vs);
                    decode_xml_attr_into(&bytes[vs..i], &mut av)?;
                    i += 1;
                    attrs.push((an, av));
                }
                toks.push(XmlTok::Open(qname, attrs));
                if self_closing {
                    toks.push(XmlTok::Close(qname));
                }
                pos = i;
            }
        }
    }
    Ok(toks)
}

/// Compare two XML slices for DOM/XMLSerializer equivalence.
/// Returns `Ok(true)` if definitely equivalent, `Ok(false)` if definitely different, `Err(())` for fallback.
fn xml_fragments_equal(a: &[u8], b: &[u8]) -> Result<bool, ()> {
    if a == b {
        return Ok(true);
    }
    let ta = tokenize_fragment(a)?;
    let tb = tokenize_fragment(b)?;
    if ta.len() != tb.len() {
        return Ok(false);
    }
    for (xa, xb) in ta.iter().zip(tb.iter()) {
        if xa == xb {
            continue;
        }
        if let (XmlTok::Open(na, aa), XmlTok::Open(nb, ab)) = (xa, xb) {
            if na == nb && aa.len() == ab.len() && aa.len() > 1 {
                // Browser XMLSerializer places `xmlns:*` declarations independently of regular attributes
                // (e.g. Word writes `<wp:inline distT="0" ... xmlns:wp="...">`, XMLSerializer emits
                // `<wp:inline xmlns:wp="..." distT="0" ...>`). When regular attributes match in order
                // AND xmlns declarations form the exact same set, DOMParser + XMLSerializer output is identical!
                let mut reg_a = aa.iter().filter(|(k, _)| !is_xmlns_attr(k));
                let mut reg_b = ab.iter().filter(|(k, _)| !is_xmlns_attr(k));
                let mut regs_same_order = true;
                loop {
                    match (reg_a.next(), reg_b.next()) {
                        (None, None) => break,
                        (Some(x), Some(y)) if x == y => {}
                        _ => {
                            regs_same_order = false;
                            break;
                        }
                    }
                }
                let xmlns_cnt_a = aa.iter().filter(|(k, _)| is_xmlns_attr(k)).count();
                let xmlns_cnt_b = ab.iter().filter(|(k, _)| is_xmlns_attr(k)).count();
                if regs_same_order
                    && xmlns_cnt_a == xmlns_cnt_b
                    && aa
                        .iter()
                        .filter(|(k, _)| is_xmlns_attr(k))
                        .all(|x| ab.iter().any(|y| x == y))
                {
                    continue;
                }
                // Same full attribute set in different regular order -> let JS XMLSerializer decide
                if aa.iter().all(|a_item| ab.iter().any(|b_item| a_item == b_item)) {
                    return Err(());
                }
            }
        }
        return Ok(false);
    }
    Ok(true)
}

pub enum ChangedResult {
    Changed(Vec<u32>),
    Null,
    Fallback,
}

/// Compare two `word/document.xml` UTF-8 buffers matching `changedParagraphIndices` (app/document.js).
pub fn changed_paragraphs(xml_a: &[u8], xml_b: &[u8]) -> ChangedResult {
    let scan_a = match scan_doc_paragraphs(xml_a) {
        Ok(s) => s,
        Err(()) => return ChangedResult::Fallback,
    };
    if xml_a == xml_b {
        return ChangedResult::Changed(Vec::new());
    }
    let scan_b = match scan_doc_paragraphs(xml_b) {
        Ok(s) => s,
        Err(()) => return ChangedResult::Fallback,
    };

    if scan_a.w_prefix != scan_b.w_prefix {
        return ChangedResult::Fallback;
    }

    let n = scan_a.paras.len();
    if n != scan_b.paras.len() {
        return ChangedResult::Null;
    }

    // 1. Verify skeleton gaps outside paragraphs are identical
    if n == 0 {
        let ga = &xml_a[scan_a.root_start..scan_a.root_end];
        let gb = &xml_b[scan_b.root_start..scan_b.root_end];
        return match xml_fragments_equal(ga, gb) {
            Ok(true) => ChangedResult::Changed(Vec::new()),
            Ok(false) => ChangedResult::Null,
            Err(()) => ChangedResult::Fallback,
        };
    }

    let mut prev_a = scan_a.root_start;
    let mut prev_b = scan_b.root_start;
    for i in 0..n {
        let pa = scan_a.paras[i];
        let pb = scan_b.paras[i];
        let ga = &xml_a[prev_a..pa.start];
        let gb = &xml_b[prev_b..pb.start];
        if ga != gb {
            match xml_fragments_equal(ga, gb) {
                Ok(true) => {}
                Ok(false) => return ChangedResult::Null,
                Err(()) => return ChangedResult::Fallback,
            }
        }
        prev_a = pa.end;
        prev_b = pb.end;
    }
    let ga = &xml_a[prev_a..scan_a.root_end];
    let gb = &xml_b[prev_b..scan_b.root_end];
    if ga != gb {
        match xml_fragments_equal(ga, gb) {
            Ok(true) => {}
            Ok(false) => return ChangedResult::Null,
            Err(()) => return ChangedResult::Fallback,
        }
    }

    // 2. Compare each paragraph and reject drawn elements in changed paragraphs
    let mut changed = Vec::new();
    for i in 0..n {
        let pa = scan_a.paras[i];
        let pb = scan_b.paras[i];
        let sa = &xml_a[pa.start..pa.end];
        let sb = &xml_b[pb.start..pb.end];
        if sa == sb {
            continue;
        }
        match xml_fragments_equal(sa, sb) {
            Ok(true) => continue,
            Err(()) => return ChangedResult::Fallback,
            Ok(false) => {
                if pa.has_drawn || pb.has_drawn {
                    return ChangedResult::Null;
                }
                changed.push(i as u32);
            }
        }
    }

    ChangedResult::Changed(changed)
}

#[cfg(test)]
mod tests {
    use super::*;

    const DOC_HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><w:body>"#;
    const DOC_TAIL: &str = "</w:body></w:document>";

    fn wrap_doc(body: &str) -> String {
        format!("{DOC_HEAD}{body}{DOC_TAIL}")
    }

    fn compare_vec(xml: &str) -> Option<Vec<String>> {
        let raw = compare_paragraphs(xml.as_bytes())?;
        if raw.is_empty() {
            return Some(Vec::new());
        }
        let s = std::str::from_utf8(&raw).unwrap();
        Some(s.split('\0').map(|x| x.to_string()).collect())
    }

    #[test]
    fn compare_entities_whitespace_and_runs() {
        let xml = wrap_doc(concat!(
            r#"<w:p><w:r><w:t xml:space="preserve">  Ala &amp; ma &lt;kota&gt; &quot;1&quot; &apos;2&apos; </w:t></w:r>"#,
            r#"<w:r><w:tab/><w:br/><w:t>&#160;&#x2014;   koniec&#xA;linii  </w:t></w:r></w:p>"#,
            r#"<w:p><w:r><w:t>   &#160;&#x2003;  </w:t></w:r></w:p>"#,
            r#"<w:p/>"#,
            "<w:p><w:r><w:t>Polskie\u{00A0}znaki\u{202F}zażółć\u{3000}gęślą—test</w:t></w:r></w:p>",
            r#"<w:p><w:r><w:t>a<!-- komentarz <w:t>fake</w:t> -->b</w:t></w:r><w:r><w:t><![CDATA[ & <c>]]></w:t></w:r></w:p>"#,
        ));
        let got = compare_vec(&xml).expect("valid xml");
        assert_eq!(
            got,
            vec![
                r#"Ala & ma <kota> "1" '2' — koniec linii"#,
                "Polskie znaki zażółć gęślą—test",
                "ab & <c>",
            ]
        );
    }

    #[test]
    fn compare_track_changes_comments_fields_and_nested_tables() {
        let xml = wrap_doc(concat!(
            r#"<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>Przed </w:t></w:r>"#,
            r#"<w:del w:id="2"><w:r><w:delText>usunięte</w:delText></w:r></w:del>"#,
            r#"<w:ins w:id="3"><w:r><w:t>wstawione</w:t></w:r></w:ins>"#,
            r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText> PAGE </w:instrText><w:fldChar w:fldCharType="separate"/><w:t> 5</w:t><w:fldChar w:fldCharType="end"/></w:r>"#,
            r#"<w:commentRangeEnd w:id="1"/></w:p>"#,
            r#"<w:tbl><w:tblPr/><w:tr><w:tc><w:p><w:r><w:t>Komórka 1</w:t></w:r></w:p>"#,
            r#"<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Zagnieżdżona</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
            r#"<w:p><w:r><w:t>Po zagnieżdżonej</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
        ));
        let got = compare_vec(&xml).expect("valid xml");
        assert_eq!(
            got,
            vec![
                "Przed wstawione 5",
                "Komórka 1",
                "Zagnieżdżona",
                "Po zagnieżdżonej",
            ]
        );
    }

    #[test]
    fn compare_nested_paragraph_in_textbox_matches_get_elements_by_tag_name() {
        let xml = wrap_doc(concat!(
            r#"<w:p><w:r><w:t>Zewnętrzny </w:t></w:r>"#,
            r#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:drawing><w:txbxContent>"#,
            r#"<w:p><w:r><w:t>W ramce</w:t></w:r></w:p>"#,
            r#"</w:txbxContent></w:drawing></w:r>"#,
            r#"<w:r><w:t> koniec</w:t></w:r></w:p>"#,
        ));
        let got = compare_vec(&xml).expect("valid xml");
        assert_eq!(got, vec!["Zewnętrzny W ramce koniec", "W ramce"]);
    }

    #[test]
    fn changed_paragraphs_basic_nested_tables_and_tabs_breaks() {
        let body_a = concat!(
            r#"<w:p><w:r><w:t>Akapit 0</w:t></w:r></w:p>"#,
            r#"<w:tbl><w:tblPr><w:tblW w:w="9000"/></w:tblPr><w:tblGrid><w:gridCol/></w:tblGrid>"#,
            r#"<w:tr><w:trPr/><w:tc><w:tcPr/><w:p><w:r><w:t>Kom 1</w:t></w:r></w:p>"#,
            r#"<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Inner 2</w:t><w:tab/></w:r></w:p></w:tc></w:tr></w:tbl>"#,
            r#"</w:tc></w:tr></w:tbl>"#,
            r#"<w:p><w:r><w:t>Ostatni 3</w:t></w:r></w:p>"#,
            r#"<w:sectPr><w:pgSz w:w="11906"/></w:sectPr>"#,
        );
        let body_b = concat!(
            r#"<w:p><w:r><w:t>Akapit 0</w:t></w:r></w:p>"#,
            r#"<w:tbl><w:tblPr><w:tblW w:w="9000"/></w:tblPr><w:tblGrid><w:gridCol/></w:tblGrid>"#,
            r#"<w:tr><w:trPr/><w:tc><w:tcPr/><w:p><w:r><w:t>Kom 1</w:t></w:r></w:p>"#,
            r#"<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Inner 2</w:t><w:br/></w:r></w:p></w:tc></w:tr></w:tbl>"#,
            r#"</w:tc></w:tr></w:tbl>"#,
            r#"<w:p><w:r><w:t>Ostatni 3 ZMIANA</w:t></w:r></w:p>"#,
            r#"<w:sectPr><w:pgSz w:w="11906"/></w:sectPr>"#,
        );
        let xa = wrap_doc(body_a);
        let xb = wrap_doc(body_b);
        match changed_paragraphs(xa.as_bytes(), xb.as_bytes()) {
            ChangedResult::Changed(v) => assert_eq!(v, vec![2, 3]),
            _ => panic!("expected Changed([2, 3])"),
        }
    }

    #[test]
    fn changed_paragraphs_drawn_and_skeleton_rules() {
        let a = wrap_doc(concat!(
            r#"<w:p><w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>Box</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></w:p>"#,
            r#"<w:p><w:r><w:t>Stary</w:t></w:r></w:p>"#,
        ));
        let b = wrap_doc(concat!(
            r#"<w:p><w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>Box</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></w:p>"#,
            r#"<w:p><w:r><w:t>Nowy</w:t></w:r></w:p>"#,
        ));
        match changed_paragraphs(a.as_bytes(), b.as_bytes()) {
            ChangedResult::Changed(v) => assert_eq!(v, vec![1]),
            _ => panic!("expected Changed([1])"),
        }

        let b_drawn = wrap_doc(concat!(
            r#"<w:p><w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>Box2</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></w:p>"#,
            r#"<w:p><w:r><w:t>Stary</w:t></w:r></w:p>"#,
        ));
        assert!(matches!(changed_paragraphs(a.as_bytes(), b_drawn.as_bytes()), ChangedResult::Null));

        let a_mc = wrap_doc(r#"<w:p><w:r><mc:AlternateContent><mc:Choice/></mc:AlternateContent></w:r></w:p>"#);
        let b_mc = wrap_doc(r#"<w:p><w:r><w:t>Bez kształtu</w:t></w:r></w:p>"#);
        assert!(matches!(changed_paragraphs(a_mc.as_bytes(), b_mc.as_bytes()), ChangedResult::Null));

        let a_sk = wrap_doc(r#"<w:p><w:r><w:t>A</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="1"/></w:sectPr>"#);
        let b_sk = wrap_doc(r#"<w:p><w:r><w:t>A</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="2"/></w:sectPr>"#);
        assert!(matches!(changed_paragraphs(a_sk.as_bytes(), b_sk.as_bytes()), ChangedResult::Null));

        let a_cnt = wrap_doc(r#"<w:p><w:r><w:t>A</w:t></w:r></w:p>"#);
        let b_cnt = wrap_doc(r#"<w:p><w:r><w:t>A</w:t></w:r></w:p><w:p><w:r><w:t>B</w:t></w:r></w:p>"#);
        assert!(matches!(changed_paragraphs(a_cnt.as_bytes(), b_cnt.as_bytes()), ChangedResult::Null));
    }

    #[test]
    fn changed_paragraphs_syntactic_and_xmlns_order_equivalence() {
        let a = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\r\n<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:pPr><w:jc w:val='left' /></w:pPr><w:r><w:b></w:b><w:drawing><wp:inline distT=\"0\" distB=\"0\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"/></w:drawing><w:t>Taki sam &apos;tekst&apos;</w:t></w:r></w:p><w:p><w:r><w:t>Stary</w:t></w:r></w:p></w:body></w:document>";
        let b = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:pPr><w:jc w:val=\"left\"/></w:pPr><w:r><w:b/><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" distT=\"0\" distB=\"0\"/></w:drawing><w:t>Taki sam 'tekst'</w:t></w:r></w:p><w:p><w:r><w:t>Nowy</w:t></w:r></w:p></w:body></w:document>";
        match changed_paragraphs(a.as_bytes(), b.as_bytes()) {
            ChangedResult::Changed(v) => assert_eq!(v, vec![1]),
            _ => panic!("expected syntactic + xmlns-order equivalence on p[0] and Changed([1])"),
        }
    }

    #[test]
    fn custom_prefix_and_default_namespace() {
        let xml = r#"<document xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><body><p><r><t>Domyślny NS</t></r></p></body></document>"#;
        assert_eq!(compare_vec(xml), Some(vec!["Domyślny NS".to_string()]));
        let xml2 = r#"<document xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><body><p><r><t>Zmieniony</t></r></p></body></document>"#;
        match changed_paragraphs(xml.as_bytes(), xml2.as_bytes()) {
            ChangedResult::Changed(v) => assert_eq!(v, vec![0]),
            _ => panic!("expected Changed([0])"),
        }
    }

    #[test]
    fn malformed_or_exotic_xml_triggers_fallback() {
        assert!(compare_paragraphs(b"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p></w:r></w:body></w:document>").is_none());
        assert!(compare_paragraphs(b"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p>").is_none());
        assert!(compare_paragraphs(b"<!DOCTYPE foo><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/>").is_none());
        let bad_ent = wrap_doc("<w:p><w:r><w:t>&nbsp;</w:t></w:r></w:p>");
        assert!(compare_paragraphs(bad_ent.as_bytes()).is_none());
        let dup_attr = wrap_doc(r#"<w:p a="1" a="2"><w:r><w:t>x</w:t></w:r></w:p>"#);
        assert!(compare_paragraphs(dup_attr.as_bytes()).is_none());
        let rebind = wrap_doc(r#"<w:p xmlns:w="http://example.com"><w:r><w:t>x</w:t></w:r></w:p>"#);
        assert!(compare_paragraphs(rebind.as_bytes()).is_none());
        assert!(matches!(
            changed_paragraphs(rebind.as_bytes(), rebind.as_bytes()),
            ChangedResult::Fallback
        ));
        let bad_cmt = wrap_doc("<!-- bad -- comment --><w:p><w:r><w:t>x</w:t></w:r></w:p>");
        assert!(compare_paragraphs(bad_cmt.as_bytes()).is_none());
    }
}
