use std::ops::Range;

fn math(s: &str) -> bool {
    (2..=750).contains(&s.encode_utf16().count())
        && !["$", r"\]", r"\)", "://"].iter().any(|k| s.contains(k))
        && (s.contains(|c| "=^_+/√∫∑≤≥≈≠→²³±".contains(c))
            || [
                r"\frac", r"\sqrt", r"\sum", r"\int", r"\lim", r"\alpha", r"\beta", r"\Delta",
                r"\sigma",
            ]
            .iter()
            .any(|k| s.contains(k)))
}

// Word addresses ranges in UTF-16 code units. Preserve offsets even for surrogate pairs.
fn scan(data: &[u16], start_whole: bool, end_whole: bool) -> Vec<[i32; 3]> {
    let mut out = Vec::new();
    let mut block: Option<(usize, &str)> = None;
    let mut first = 0;
    let add = |out: &mut Vec<[i32; 3]>, r: Range<usize>, n: usize, check: bool| {
        if r.len() > 2 * n
            && (!check || r.len() <= 790)
            && !String::from_utf16_lossy(&data[r.start + n..r.end - n])
                .trim()
                .is_empty()
        {
            out.push([r.start as i32, r.end as i32, n as i32]);
        }
    };
    for last in 0..=data.len() {
        if last < data.len() && !matches!(data[last], 7 | 11 | 12 | 13) {
            continue;
        }
        let whole = (first != 0 || start_whole) && (last < data.len() || end_whole);
        let mut a = first;
        let mut b = last;
        first = last + 1;
        while a < b && matches!(data[a], 9 | 32 | 160) {
            a += 1
        }
        while b > a && matches!(data[b - 1], 9 | 32 | 160) {
            b -= 1
        }
        let line = String::from_utf16_lossy(&data[a..b]);
        if let Some((offset, close)) = block {
            if line.ends_with(close) {
                add(&mut out, offset..b, 2, true);
                block = None;
            }
        } else if line.starts_with(r"\[") && !line[2..].contains(r"\]") {
            block = Some((a, r"\]"));
        } else if line.starts_with("$$") && !line[2..].contains("$$") {
            block = Some((a, "$$"));
        } else {
            let mut i = a;
            let mut seen = false;
            while i < b {
                let next = if i + 1 < b { data[i + 1] } else { 0 };
                let close: &[u16] = match (data[i], next) {
                    (92, 36) => {
                        i += 2;
                        continue;
                    }
                    (92, 40) => &[92, 41],
                    (92, 91) => &[92, 93],
                    (36, 36) => &[36, 36],
                    (36, _) => &[36],
                    _ => {
                        i += 1;
                        continue;
                    }
                };
                seen = true;
                let n = close.len();
                let mut j = i + n;
                while j + n <= b && (data[j - 1] == 92 || &data[j..j + n] != close) {
                    j += 1
                }
                if j + n > b {
                    break;
                }
                add(&mut out, i..j + n, n, n == 1);
                i = j + n;
            }
            if whole && !seen && math(&line) {
                add(&mut out, a..b, 0, true)
            }
        }
        if matches!(data.get(last), Some(7 | 12)) {
            block = None
        }
    }
    out
}

// Caller provides room for len integers. Every candidate consumes at least
// two units, so use an explicit capacity and report overflow without truncating.
#[no_mangle]
pub unsafe extern "C" fn equation_scan(
    ptr: *const u16,
    len: i32,
    flags: i32,
    dst: *mut i32,
    capacity: i32,
) -> i32 {
    if len < 0 || ptr.is_null() || dst.is_null() {
        return -1;
    }
    let entries = scan(
        std::slice::from_raw_parts(ptr, len as usize),
        flags & 1 != 0,
        flags & 2 != 0,
    );
    if capacity < 0 || entries.len() * 3 > capacity as usize {
        return -1;
    }
    std::ptr::copy_nonoverlapping(entries.as_ptr().cast::<i32>(), dst, entries.len() * 3);
    entries.len() as i32
}

#[cfg(test)]
mod tests {
    use super::*;
    fn read(s: &str) -> Vec<String> {
        let d: Vec<_> = s.encode_utf16().collect();
        scan(&d, true, true)
            .iter()
            .map(|&[a, b, _]| String::from_utf16_lossy(&d[a as usize..b as usize]))
            .collect()
    }
    #[test]
    fn mixed() {
        assert_eq!(
            read(r"📝 $x$ \(a\) \[b\] $$c$$ \$5"),
            ["$x$", r"\(a\)", r"\[b\]", "$$c$$"]
        )
    }
    #[test]
    fn blocks() {
        assert_eq!(
            read("  x^2  \r$$\ra+b\r$$\r\\[\rx\x07y\\]"),
            ["x^2", "$$\ra+b\r$$"]
        )
    }
    #[test]
    fn table_cells_are_independent() {
        assert_eq!(
            read("x^2\x07A $z+1$ B\x07\x07a=b\rt+u\x07\x07"),
            ["x^2", "$z+1$", "a=b", "t+u"]
        );
        assert!(read("\\[\rx\x07y\\]\x07").is_empty());
    }
    #[test]
    fn ignore() {
        assert!(read("https://a/b\rplain\r$  $\r\\(x+1").is_empty())
    }
    #[test]
    fn boundaries() {
        assert_eq!(
            scan(
                &"a+b\rc=d\re=f".encode_utf16().collect::<Vec<_>>(),
                false,
                false
            ),
            [[4, 7, 0]]
        )
    }
}
