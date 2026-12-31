//! Python の値の扱いを同じにする小さな道具(`int()`・`float()`・`str()`・`repr()`)。
//! 画面から来た JSON の値を、Python 版と同じ文字・同じ数にするために使う。

use serde_json::Value;

fn strip_py(s: &str) -> &str {
    s.trim_matches(|c: char| c.is_whitespace() || ('\u{1c}'..='\u{1f}').contains(&c))
}

/// 数字の間にだけ `_` を許す(Python の数の書き方)。だめなら None。
fn drop_underscores(s: &str) -> Option<String> {
    let b: Vec<char> = s.chars().collect();
    let mut out = String::with_capacity(s.len());
    for (i, &c) in b.iter().enumerate() {
        if c == '_' {
            let ok = i > 0 && i + 1 < b.len() && b[i - 1].is_ascii_digit() && b[i + 1].is_ascii_digit();
            if !ok {
                return None;
            }
        } else {
            out.push(c);
        }
    }
    Some(out)
}

/// 全角などの数字(Unicode の 10 進数字)を ASCII に(Python の int()/float() はそれも読む)。
fn ascii_digits(s: &str) -> String {
    s.chars()
        .map(|c| {
            if c.is_ascii() {
                return c;
            }
            let code = c as u32;
            // 主な 10 進数字の並び(0 から 9 が続いている)
            for base in [0xFF10u32, 0x0660, 0x06F0, 0x0966, 0x09E6, 0x0E50, 0x1D7CE] {
                if (base..base + 10).contains(&code) {
                    return char::from_digit(code - base, 10).unwrap();
                }
            }
            c
        })
        .collect()
}

/// Python `float(text)`。読めなければ None。
pub fn parse_float(text: &str) -> Option<f64> {
    let t = ascii_digits(strip_py(text));
    let low = t.to_ascii_lowercase();
    let (sign, body) = match low.strip_prefix('-') {
        Some(r) => (-1.0, r),
        None => (1.0, low.strip_prefix('+').unwrap_or(&low)),
    };
    match body {
        "inf" | "infinity" => return Some(sign * f64::INFINITY),
        "nan" => return Some(f64::NAN),
        _ => {}
    }
    if body.is_empty() || !body.chars().all(|c| c.is_ascii_digit() || matches!(c, '.' | 'e' | '_' | '+' | '-')) {
        return None;
    }
    let body = drop_underscores(body)?;
    // Rust の parse は "1." ".5" "1e5" を読む。Python も同じ。"e5" "." は両方だめ
    if !body.chars().any(|c| c.is_ascii_digit()) {
        return None;
    }
    let mant = body.split('e').next().unwrap_or("");
    if !mant.chars().any(|c| c.is_ascii_digit()) {
        return None;
    }
    body.parse::<f64>().ok().map(|f| sign * f)
}

/// Python `int(text)`(10 進)。読めなければ None。i128 に収まらない数も None。
pub fn parse_int(text: &str) -> Option<i128> {
    let t = ascii_digits(strip_py(text));
    let (neg, body) = match t.strip_prefix('-') {
        Some(r) => (true, r.to_string()),
        None => (false, t.strip_prefix('+').unwrap_or(&t).to_string()),
    };
    if body.is_empty() || !body.chars().all(|c| c.is_ascii_digit() || c == '_') {
        return None;
    }
    let body = drop_underscores(&body)?;
    let n: i128 = body.parse().ok()?;
    Some(if neg { -n } else { n })
}

/// Python の `int(v)`(JSON から来た値)。数でなければ None。
pub fn int_of(v: &Value) -> Option<i128> {
    match v {
        Value::Bool(b) => Some(*b as i128),
        Value::Number(n) => n.as_i64().map(|i| i as i128).or_else(|| n.as_f64().filter(|f| f.is_finite()).map(|f| f.trunc() as i128)),
        Value::String(s) => parse_int(s),
        _ => None,
    }
}

fn repr_str(s: &str) -> String {
    let quote = if s.contains('\'') && !s.contains('"') { '"' } else { '\'' };
    let mut out = String::new();
    out.push(quote);
    for c in s.chars() {
        match c {
            '\\' => out.push_str("\\\\"),
            '\n' => out.push_str("\\n"),
            '\r' => out.push_str("\\r"),
            '\t' => out.push_str("\\t"),
            c if c == quote => {
                out.push('\\');
                out.push(c);
            }
            c if (c as u32) < 0x20 || c as u32 == 0x7f => out.push_str(&format!("\\x{:02x}", c as u32)),
            c => out.push(c),
        }
    }
    out.push(quote);
    out
}

fn num_str(n: &serde_json::Number) -> String {
    if let Some(i) = n.as_i64() {
        i.to_string()
    } else if let Some(u) = n.as_u64() {
        u.to_string()
    } else {
        py_float(n.as_f64().unwrap_or(0.0))
    }
}

/// Python `repr(v)`。
pub fn repr(v: &Value) -> String {
    match v {
        Value::String(s) => repr_str(s),
        Value::Array(a) => format!("[{}]", a.iter().map(repr).collect::<Vec<_>>().join(", ")),
        Value::Object(m) => format!("{{{}}}", m.iter().map(|(k, x)| format!("{}: {}", repr_str(k), repr(x))).collect::<Vec<_>>().join(", ")),
        other => str_of(other),
    }
}

/// Python `str(v)`。
pub fn str_of(v: &Value) -> String {
    match v {
        Value::Null => "None".into(),
        Value::Bool(true) => "True".into(),
        Value::Bool(false) => "False".into(),
        Value::Number(n) => num_str(n),
        Value::String(s) => s.clone(),
        other => repr(other),
    }
}

/// `"" if v is None else str(v)`。
pub fn text_or_empty(v: &Value) -> String {
    if v.is_null() { String::new() } else { str_of(v) }
}

/// Python `str(v or "")`。
pub fn str_or_empty(v: &Value) -> String {
    if truthy(Some(v)) { str_of(v) } else { String::new() }
}

/// Python `str.isspace()` の 1 文字(Rust の空白に、0x1C〜0x1F を足したもの)。
pub fn is_space(c: char) -> bool {
    c.is_whitespace() || ('\u{1c}'..='\u{1f}').contains(&c)
}

/// Python `str.strip()`。
pub fn strip(s: &str) -> &str {
    s.trim_matches(is_space)
}

/// Python `str(float)`。
pub fn py_float(f: f64) -> String {
    if f.is_nan() {
        return "nan".into();
    }
    if f.is_infinite() {
        return if f > 0.0 { "inf".into() } else { "-inf".into() };
    }
    if f == 0.0 {
        return if f.is_sign_negative() { "-0.0".into() } else { "0.0".into() };
    }
    let e = format!("{:e}", f); // 例: "1.5e16" "-1e-5" "1.2345e2"
    let (mant, exp) = e.split_once('e').unwrap();
    let exp: i32 = exp.parse().unwrap();
    let neg = mant.starts_with('-');
    let digits: String = mant.trim_start_matches('-').chars().filter(|c| *c != '.').collect();
    let sign = if neg { "-" } else { "" };
    if (-4..16).contains(&exp) {
        let n = digits.len() as i32;
        let s = if exp >= 0 {
            if n <= exp + 1 {
                format!("{}{}.0", digits, "0".repeat((exp + 1 - n) as usize))
            } else {
                format!("{}.{}", &digits[..(exp + 1) as usize], &digits[(exp + 1) as usize..])
            }
        } else {
            format!("0.{}{}", "0".repeat((-exp - 1) as usize), digits)
        };
        format!("{sign}{s}")
    } else {
        let m = if digits.len() > 1 { format!("{}.{}", &digits[..1], &digits[1..]) } else { digits.clone() };
        format!("{sign}{m}e{}{:02}", if exp < 0 { "-" } else { "+" }, exp.abs())
    }
}


/// Python `bool(v)`(無い鍵は None と同じ)。
pub fn truthy(v: Option<&Value>) -> bool {
    match v {
        None | Some(Value::Null) => false,
        Some(Value::Bool(b)) => *b,
        Some(Value::Number(n)) => n.as_f64() != Some(0.0),
        Some(Value::String(s)) => !s.is_empty(),
        Some(Value::Array(a)) => !a.is_empty(),
        Some(Value::Object(m)) => !m.is_empty(),
    }
}

/// Python `round(x, 1)` / `round(x, 2)`。
pub fn round_to(x: f64, digits: usize) -> f64 {
    format!("{x:.digits$}").parse().unwrap_or(x)
}

/// Python `Path(name).suffix`(「.」で始まる・終わる名前は拡張子なし)。
pub fn suffix_of(name: &str) -> &str {
    match name.rfind('.') {
        Some(i) if i > 0 && i + 1 < name.len() => &name[i..],
        _ => "",
    }
}

/// パスの最後の名前(文字)。
pub fn name_of(p: &std::path::Path) -> String {
    p.file_name().map(|n| n.to_string_lossy().into_owned()).unwrap_or_default()
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn float_like_python() {
        assert_eq!(parse_float(" 1_000.5 "), Some(1000.5));
        assert_eq!(parse_float("１２"), Some(12.0));
        assert_eq!(parse_float("1e3"), Some(1000.0));
        assert_eq!(parse_float(".5"), Some(0.5));
        assert_eq!(parse_float("5."), Some(5.0));
        assert_eq!(parse_float("_1"), None);
        assert_eq!(parse_float("1__0"), None);
        assert_eq!(parse_float("abc"), None);
        assert_eq!(parse_float("e5"), None);
        assert!(parse_float("-Infinity").unwrap().is_infinite());
    }

    #[test]
    fn int_and_str_like_python() {
        assert_eq!(parse_int(" -1_2 "), Some(-12));
        assert_eq!(parse_int("3.0"), None);
        assert_eq!(int_of(&json!(3.9)), Some(3));
        assert_eq!(int_of(&json!(true)), Some(1));
        assert_eq!(str_of(&json!([1, "a'b", {"k": null}])), r#"[1, "a'b", {'k': None}]"#);
        assert_eq!(str_of(&json!(2.0)), "2.0");
    }
}
