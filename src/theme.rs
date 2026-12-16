use std::collections::BTreeMap;
use std::io::{Cursor, Read};
use std::path::{Path, PathBuf};

use anyhow::{Context, Result, bail};
use quick_xml::Reader;
use quick_xml::events::Event;
use serde::{Deserialize, Serialize};
use zip::ZipArchive;

/// Resolved Excel theme palette (from a built-in preset OR any real Office `.thmx` / `theme1.xml`).
#[derive(Debug, Clone)]
pub struct ResolvedTheme {
    pub name: String,
    pub primary_dark: String,
    pub primary_accent: String,
    pub subtitle_fill: String,
    pub subtitle_fg: String,
    pub total_fill: String,
    pub highlight_fill: String,
    pub highlight_fg: String,
    pub input_fill: String,
    pub input_fg: String,
    pub border_color: String,
    pub major_font: String,
    pub minor_font: String,
    /// When loaded from an actual `.thmx` or `.xml`, embed verbatim into `xl/theme/theme1.xml`!
    pub raw_theme_xml: Option<String>,
    /// Chrome colors for `photo` / `render`
    pub canvas_bg: String,
    pub banner_bg: String,
    pub banner_title_fg: String,
    pub banner_stat_fg: String,
    pub header_bg: String,
    pub header_fg: String,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
pub struct UserConfig {
    pub theme: Option<String>,
    pub font: Option<String>,
    pub font_size: Option<f64>,
}

pub fn config_dir() -> Option<PathBuf> {
    if let Ok(p) = std::env::var("SHEETFORGE_CONFIG_DIR")
        && !p.trim().is_empty()
    {
        return Some(PathBuf::from(p));
    }
    let home = std::env::var("HOME")
        .or_else(|_| std::env::var("USERPROFILE"))
        .ok()?;
    Some(PathBuf::from(home).join(".config").join("sheetforge"))
}

pub fn config_path() -> Option<PathBuf> {
    if let Ok(p) = std::env::var("SHEETFORGE_CONFIG")
        && !p.trim().is_empty()
    {
        return Some(PathBuf::from(p));
    }
    Some(config_dir()?.join("config.toml"))
}

pub fn load_user_config() -> UserConfig {
    let Some(path) = config_path() else {
        return UserConfig::default();
    };
    let Ok(raw) = std::fs::read_to_string(&path) else {
        return UserConfig::default();
    };
    let mut cfg = UserConfig::default();
    for line in raw.lines() {
        let trimmed = line.trim();
        if trimmed.is_empty() || trimmed.starts_with('#') {
            continue;
        }
        let Some((k, v)) = trimmed.split_once('=') else {
            continue;
        };
        let key = k.trim();
        let val = v.trim().trim_matches('"').trim_matches('\'');
        if val.is_empty() {
            continue;
        }
        match key {
            "theme" => cfg.theme = Some(val.to_string()),
            "font" | "font_name" => cfg.font = Some(val.to_string()),
            "font_size" => cfg.font_size = val.parse::<f64>().ok(),
            _ => {}
        }
    }
    cfg
}

pub fn save_user_config(cfg: &UserConfig) -> Result<PathBuf> {
    let path = config_path().ok_or_else(|| anyhow::anyhow!("cannot determine config path"))?;
    if let Some(parent) = path.parent() {
        std::fs::create_dir_all(parent)?;
    }
    let mut out = String::from("# Sheetforge user preferences (CLI + MCP defaults)\n");
    if let Some(ref t) = cfg.theme {
        out.push_str(&format!("theme = \"{}\"\n", t.replace('"', "\\\"")));
    }
    if let Some(ref f) = cfg.font {
        out.push_str(&format!("font = \"{}\"\n", f.replace('"', "\\\"")));
    }
    if let Some(sz) = cfg.font_size {
        out.push_str(&format!("font_size = {sz:.1}\n"));
    }
    std::fs::write(&path, out)?;
    Ok(path)
}

/// Resolve effective theme/font/font_size using priority:
/// explicit > env (`SHEETFORGE_*`) > `~/.config/sheetforge/config.toml` > defaults.
pub fn effective_prefs(
    explicit_theme: Option<String>,
    explicit_font: Option<String>,
    explicit_size: Option<f64>,
) -> (Option<String>, Option<String>, Option<f64>) {
    let cfg = load_user_config();
    let theme = explicit_theme
        .or_else(|| std::env::var("SHEETFORGE_THEME").ok().filter(|s| !s.trim().is_empty()))
        .or(cfg.theme);
    let font = explicit_font
        .or_else(|| std::env::var("SHEETFORGE_FONT").ok().filter(|s| !s.trim().is_empty()))
        .or(cfg.font);
    let size = explicit_size
        .or_else(|| {
            std::env::var("SHEETFORGE_FONT_SIZE")
                .ok()
                .and_then(|v| v.parse::<f64>().ok())
        })
        .or(cfg.font_size);
    (theme, font, size)
}

fn expand_tilde(s: &str) -> PathBuf {
    if let Some(rest) = s.strip_prefix("~/")
        && let Ok(home) = std::env::var("HOME").or_else(|_| std::env::var("USERPROFILE"))
    {
        return PathBuf::from(home).join(rest);
    }
    PathBuf::from(s)
}

/// Resolve a theme name OR a path to a real Office `.thmx` / `theme1.xml` file.
pub fn resolve_theme(theme_spec: Option<&str>) -> ResolvedTheme {
    if let Some(spec) = theme_spec.map(|s| s.trim()).filter(|s| !s.is_empty()) {
        // 1. Direct path to `.thmx` or `.xml`
        let candidate = expand_tilde(spec);
        if candidate.is_file()
            && let Ok(t) = load_theme_from_file(&candidate)
        {
            return t;
        }
        // 2. Named `.thmx` stored inside `~/.config/sheetforge/<name>.thmx`
        if let Some(dir) = config_dir() {
            let stored = dir.join(if spec.ends_with(".thmx") {
                spec.to_string()
            } else {
                format!("{spec}.thmx")
            });
            if stored.is_file()
                && let Ok(t) = load_theme_from_file(&stored)
            {
                return t;
            }
        }
        // 3. Built-in named preset
        return builtin_theme(spec);
    }
    builtin_theme("navy")
}

/// Load a real Office `.thmx` archive (ZIP with `theme/theme/theme1.xml`) or standalone `theme1.xml`.
pub fn load_theme_from_file(path: &Path) -> Result<ResolvedTheme> {
    let bytes = std::fs::read(path)
        .with_context(|| format!("failed to read theme file '{}'", path.display()))?;
    let ext = path
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("")
        .to_ascii_lowercase();

    let xml = if ext == "xml" {
        String::from_utf8(bytes).context("theme XML is not valid UTF-8")?
    } else {
        let mut archive = ZipArchive::new(Cursor::new(&bytes))
            .with_context(|| format!("'{}' is not a valid .thmx ZIP archive", path.display()))?;
        let mut found = None;
        for i in 0..archive.len() {
            let mut f = archive.by_index(i)?;
            let name = f.name().to_string();
            if name.ends_with("theme1.xml") || (name.contains("theme/") && name.ends_with(".xml") && !name.contains("themeManager")) {
                let mut s = String::new();
                f.read_to_string(&mut s)?;
                found = Some(s);
                break;
            }
        }
        found.ok_or_else(|| anyhow::anyhow!("no theme1.xml found inside '{}'", path.display()))?
    };

    parse_ooxml_theme(&xml)
}

pub fn parse_ooxml_theme(xml: &str) -> Result<ResolvedTheme> {
    let mut reader = Reader::from_str(xml);
    let mut buf = Vec::new();
    let mut theme_name = String::from("CustomTheme");
    let mut scheme_name = String::new();
    let mut colors: BTreeMap<String, [u8; 3]> = BTreeMap::new();
    let mut in_clr_scheme = false;
    let mut cur_slot: Option<String> = None;
    let mut in_major_font = false;
    let mut in_minor_font = false;
    let mut major_font = String::from("Calibri Light");
    let mut minor_font = String::from("Calibri");

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => match e.local_name().as_ref() {
                b"theme" => {
                    if let Some(n) = attr_str(&e, b"name")
                        && !n.trim().is_empty()
                    {
                        theme_name = n;
                    }
                }
                b"clrScheme" => {
                    in_clr_scheme = true;
                    if let Some(n) = attr_str(&e, b"name")
                        && !n.trim().is_empty()
                    {
                        scheme_name = n;
                    }
                }
                b"majorFont" => in_major_font = true,
                b"minorFont" => in_minor_font = true,
                slot if in_clr_scheme => {
                    let s = String::from_utf8_lossy(slot).into_owned();
                    if matches!(
                        s.as_str(),
                        "dk1" | "lt1" | "dk2" | "lt2" | "accent1" | "accent2" | "accent3"
                            | "accent4" | "accent5" | "accent6" | "hlink" | "folHlink"
                    ) {
                        cur_slot = Some(s);
                    }
                }
                _ => {}
            },
            Ok(Event::Empty(e)) => {
                let ln = e.local_name();
                if in_clr_scheme && let Some(ref slot) = cur_slot {
                    match ln.as_ref() {
                        b"srgbClr" => {
                            if let Some(v) = attr_str(&e, b"val")
                                && let Some(rgb) = parse_hex(&v)
                            {
                                colors.insert(slot.clone(), rgb);
                            }
                        }
                        b"sysClr" => {
                            if let Some(v) = attr_str(&e, b"lastClr")
                                && let Some(rgb) = parse_hex(&v)
                            {
                                colors.insert(slot.clone(), rgb);
                            }
                        }
                        _ => {}
                    }
                } else if ln.as_ref() == b"latin"
                    && let Some(tf) = attr_str(&e, b"typeface")
                    && !tf.trim().is_empty()
                {
                    if in_major_font {
                        major_font = tf;
                    } else if in_minor_font {
                        minor_font = tf;
                    }
                }
            }
            Ok(Event::End(e)) => match e.local_name().as_ref() {
                b"clrScheme" => {
                    in_clr_scheme = false;
                    cur_slot = None;
                }
                b"majorFont" => in_major_font = false,
                b"minorFont" => in_minor_font = false,
                slot if in_clr_scheme => {
                    let s = String::from_utf8_lossy(slot);
                    if cur_slot.as_deref() == Some(s.as_ref()) {
                        cur_slot = None;
                    }
                }
                _ => {}
            },
            Ok(Event::Eof) => break,
            Err(e) => bail!("failed to parse theme XML: {e}"),
            _ => {}
        }
        buf.clear();
    }

    let acc1 = colors.get("accent1").copied().unwrap_or([0, 56, 77]);
    let dk2 = colors.get("dk2").copied().unwrap_or([21, 95, 142]);
    let acc2 = colors.get("accent2").copied().unwrap_or(dk2);
    let acc3 = colors.get("accent3").copied().unwrap_or([51, 112, 97]);
    let acc6 = colors.get("accent6").copied().unwrap_or([237, 237, 237]);
    let hlink = colors.get("hlink").copied().unwrap_or(acc2);

    // Choose darker of accent1/dk2 for banner/primary_dark, the other for section accent
    let (primary_dark_rgb, primary_accent_rgb) = if luminance(acc1) <= luminance(dk2) {
        (acc1, if acc2 != acc1 { acc2 } else { dk2 })
    } else {
        (dk2, acc1)
    };

    let subtitle_fill_rgb = tint_toward_white(primary_accent_rgb, 0.85);
    let total_fill_rgb = if luminance(acc6) >= 210.0 && luminance(acc6) <= 248.0 {
        acc6
    } else {
        tint_toward_white(primary_dark_rgb, 0.92)
    };
    let highlight_fg_rgb = if luminance(acc3) < 140.0 {
        acc3
    } else {
        darken(acc3, 0.45)
    };
    let highlight_fill_rgb = tint_toward_white(acc3, 0.86);
    let input_fg_rgb = if luminance(hlink) < 150.0 {
        hlink
    } else {
        [29, 78, 216]
    };
    let input_fill_rgb = tint_toward_white(input_fg_rgb, 0.91);
    let canvas_bg_rgb = tint_toward_white(primary_dark_rgb, 0.96);
    let banner_stat_rgb = tint_toward_white(primary_accent_rgb, 0.65);

    let full_name = if !scheme_name.is_empty() && scheme_name != theme_name {
        format!("{theme_name} ({scheme_name})")
    } else {
        theme_name
    };

    Ok(ResolvedTheme {
        name: full_name,
        primary_dark: fmt_hex(primary_dark_rgb),
        primary_accent: fmt_hex(primary_accent_rgb),
        subtitle_fill: fmt_hex(subtitle_fill_rgb),
        subtitle_fg: fmt_hex(primary_dark_rgb),
        total_fill: fmt_hex(total_fill_rgb),
        highlight_fill: fmt_hex(highlight_fill_rgb),
        highlight_fg: fmt_hex(highlight_fg_rgb),
        input_fill: fmt_hex(input_fill_rgb),
        input_fg: fmt_hex(input_fg_rgb),
        border_color: fmt_hex(primary_dark_rgb),
        major_font,
        minor_font,
        raw_theme_xml: Some(xml.to_string()),
        canvas_bg: format!("#{}", fmt_hex(canvas_bg_rgb).to_ascii_lowercase()),
        banner_bg: format!("#{}", fmt_hex(primary_dark_rgb).to_ascii_lowercase()),
        banner_title_fg: "#f8fafc".to_string(),
        banner_stat_fg: format!("#{}", fmt_hex(banner_stat_rgb).to_ascii_lowercase()),
        header_bg: format!("#{}", fmt_hex(subtitle_fill_rgb).to_ascii_lowercase()),
        header_fg: format!("#{}", fmt_hex(primary_dark_rgb).to_ascii_lowercase()),
    })
}

pub fn builtin_theme(name: &str) -> ResolvedTheme {
    match name.trim().to_ascii_lowercase().as_str() {
        "slate" | "wallstreet" | "charcoal" => ResolvedTheme {
            name: "WallStreetSlate".into(),
            primary_dark: "1E293B".into(),
            primary_accent: "334155".into(),
            subtitle_fill: "E2E8F0".into(),
            subtitle_fg: "1E293B".into(),
            total_fill: "F1F5F9".into(),
            highlight_fill: "ECFDF5".into(),
            highlight_fg: "14532D".into(),
            input_fill: "EFF6FF".into(),
            input_fg: "1D4ED8".into(),
            border_color: "334155".into(),
            major_font: "Calibri".into(),
            minor_font: "Calibri".into(),
            raw_theme_xml: None,
            canvas_bg: "#f8fafc".into(),
            banner_bg: "#1e293b".into(),
            banner_title_fg: "#f8fafc".into(),
            banner_stat_fg: "#cbd5e1".into(),
            header_bg: "#e2e8f0".into(),
            header_fg: "#1e293b".into(),
        },
        "emerald" | "forest" | "green" => ResolvedTheme {
            name: "ExecutiveEmerald".into(),
            primary_dark: "064E3B".into(),
            primary_accent: "047857".into(),
            subtitle_fill: "D1FAE5".into(),
            subtitle_fg: "065F46".into(),
            total_fill: "F0FDF4".into(),
            highlight_fill: "FEF3C7".into(),
            highlight_fg: "92400E".into(),
            input_fill: "EFF6FF".into(),
            input_fg: "1D4ED8".into(),
            border_color: "065F46".into(),
            major_font: "Calibri".into(),
            minor_font: "Calibri".into(),
            raw_theme_xml: None,
            canvas_bg: "#f0fdf4".into(),
            banner_bg: "#064e3b".into(),
            banner_title_fg: "#f8fafc".into(),
            banner_stat_fg: "#a7f3d0".into(),
            header_bg: "#d1fae5".into(),
            header_fg: "#064e3b".into(),
        },
        "crimson" | "burgundy" | "red" => ResolvedTheme {
            name: "ExecutiveCrimson".into(),
            primary_dark: "7F1D1D".into(),
            primary_accent: "991B1B".into(),
            subtitle_fill: "FEE2E2".into(),
            subtitle_fg: "7F1D1D".into(),
            total_fill: "FEF2F2".into(),
            highlight_fill: "ECFDF5".into(),
            highlight_fg: "065F46".into(),
            input_fill: "EFF6FF".into(),
            input_fg: "1D4ED8".into(),
            border_color: "7F1D1D".into(),
            major_font: "Calibri".into(),
            minor_font: "Calibri".into(),
            raw_theme_xml: None,
            canvas_bg: "#fef2f2".into(),
            banner_bg: "#7f1d1d".into(),
            banner_title_fg: "#f8fafc".into(),
            banner_stat_fg: "#fecaca".into(),
            header_bg: "#fee2e2".into(),
            header_fg: "#7f1d1d".into(),
        },
        "monochrome" | "mono" | "sec" | "print" => ResolvedTheme {
            name: "MonochromeSEC".into(),
            primary_dark: "111827".into(),
            primary_accent: "374151".into(),
            subtitle_fill: "F3F4F6".into(),
            subtitle_fg: "111827".into(),
            total_fill: "F9FAFB".into(),
            highlight_fill: "E5E7EB".into(),
            highlight_fg: "111827".into(),
            input_fill: "F3F4F6".into(),
            input_fg: "1D4ED8".into(),
            border_color: "111827".into(),
            major_font: "Calibri".into(),
            minor_font: "Calibri".into(),
            raw_theme_xml: None,
            canvas_bg: "#ffffff".into(),
            banner_bg: "#111827".into(),
            banner_title_fg: "#f8fafc".into(),
            banner_stat_fg: "#d1d5db".into(),
            header_bg: "#f3f4f6".into(),
            header_fg: "#111827".into(),
        },
        "modern" | "aptos" | "teal" | "office2023" => ResolvedTheme {
            name: "ModernAptos".into(),
            primary_dark: "0F4C5C".into(),
            primary_accent: "156082".into(),
            subtitle_fill: "E0F2FE".into(),
            subtitle_fg: "0C4A6E".into(),
            total_fill: "F0F9FF".into(),
            highlight_fill: "ECFDF5".into(),
            highlight_fg: "065F46".into(),
            input_fill: "EFF6FF".into(),
            input_fg: "0369A1".into(),
            border_color: "156082".into(),
            major_font: "Aptos".into(),
            minor_font: "Aptos".into(),
            raw_theme_xml: None,
            canvas_bg: "#f0f9ff".into(),
            banner_bg: "#0f4c5c".into(),
            banner_title_fg: "#f8fafc".into(),
            banner_stat_fg: "#bae6fd".into(),
            header_bg: "#e0f2fe".into(),
            header_fg: "#0c4a6e".into(),
        },
        "dark" => ResolvedTheme {
            name: "DarkSlate".into(),
            primary_dark: "0F172A".into(),
            primary_accent: "1E3A8A".into(),
            subtitle_fill: "DBEAFE".into(),
            subtitle_fg: "1E3A8A".into(),
            total_fill: "F1F5F9".into(),
            highlight_fill: "ECFDF5".into(),
            highlight_fg: "065F46".into(),
            input_fill: "EFF6FF".into(),
            input_fg: "1D4ED8".into(),
            border_color: "334155".into(),
            major_font: "Calibri".into(),
            minor_font: "Calibri".into(),
            raw_theme_xml: None,
            canvas_bg: "#0b1120".into(),
            banner_bg: "#1e293b".into(),
            banner_title_fg: "#f8fafc".into(),
            banner_stat_fg: "#94a3b8".into(),
            header_bg: "#334155".into(),
            header_fg: "#e2e8f0".into(),
        },
        "light" | "minimal" => ResolvedTheme {
            name: "MinimalLight".into(),
            primary_dark: "0F172A".into(),
            primary_accent: "1E3A8A".into(),
            subtitle_fill: "F1F5F9".into(),
            subtitle_fg: "0F172A".into(),
            total_fill: "F8FAFC".into(),
            highlight_fill: "ECFDF5".into(),
            highlight_fg: "065F46".into(),
            input_fill: "EFF6FF".into(),
            input_fg: "1D4ED8".into(),
            border_color: "475569".into(),
            major_font: "Calibri".into(),
            minor_font: "Calibri".into(),
            raw_theme_xml: None,
            canvas_bg: "#ffffff".into(),
            banner_bg: "#f1f5f9".into(),
            banner_title_fg: "#0f172a".into(),
            banner_stat_fg: "#475569".into(),
            header_bg: "#f8fafc".into(),
            header_fg: "#334155".into(),
        },
        _ => ResolvedTheme {
            name: "ClassicNavy".into(),
            primary_dark: "0F172A".into(),
            primary_accent: "1E3A8A".into(),
            subtitle_fill: "DBEAFE".into(),
            subtitle_fg: "1E3A8A".into(),
            total_fill: "F1F5F9".into(),
            highlight_fill: "ECFDF5".into(),
            highlight_fg: "065F46".into(),
            input_fill: "EFF6FF".into(),
            input_fg: "1D4ED8".into(),
            border_color: "334155".into(),
            major_font: "Calibri".into(),
            minor_font: "Calibri".into(),
            raw_theme_xml: None,
            canvas_bg: "#f8fafc".into(),
            banner_bg: "#0f172a".into(),
            banner_title_fg: "#f8fafc".into(),
            banner_stat_fg: "#94a3b8".into(),
            header_bg: "#e2e8f0".into(),
            header_fg: "#334155".into(),
        },
    }
}

fn attr_str(e: &quick_xml::events::BytesStart<'_>, key: &[u8]) -> Option<String> {
    for attr in e.attributes().flatten() {
        if attr.key.as_ref() == key
            && let Ok(v) = attr.unescape_value()
        {
            return Some(v.into_owned());
        }
    }
    None
}

fn parse_hex(hex: &str) -> Option<[u8; 3]> {
    let h = hex.trim().trim_start_matches('#');
    let s = if h.len() == 8 { &h[2..8] } else if h.len() == 6 { h } else { return None };
    let r = u8::from_str_radix(&s[0..2], 16).ok()?;
    let g = u8::from_str_radix(&s[2..4], 16).ok()?;
    let b = u8::from_str_radix(&s[4..6], 16).ok()?;
    Some([r, g, b])
}

fn fmt_hex(rgb: [u8; 3]) -> String {
    format!("{:02X}{:02X}{:02X}", rgb[0], rgb[1], rgb[2])
}

fn luminance(rgb: [u8; 3]) -> f64 {
    0.299 * rgb[0] as f64 + 0.587 * rgb[1] as f64 + 0.114 * rgb[2] as f64
}

fn tint_toward_white(rgb: [u8; 3], factor: f64) -> [u8; 3] {
    let f = factor.clamp(0.0, 1.0);
    [
        (rgb[0] as f64 + (255.0 - rgb[0] as f64) * f).round() as u8,
        (rgb[1] as f64 + (255.0 - rgb[1] as f64) * f).round() as u8,
        (rgb[2] as f64 + (255.0 - rgb[2] as f64) * f).round() as u8,
    ]
}

fn darken(rgb: [u8; 3], factor: f64) -> [u8; 3] {
    let f = (1.0 - factor).clamp(0.0, 1.0);
    [
        (rgb[0] as f64 * f).round() as u8,
        (rgb[1] as f64 * f).round() as u8,
        (rgb[2] as f64 * f).round() as u8,
    ]
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_parse_ecp_theme() {
        let xml = r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="XLS"><a:themeElements><a:clrScheme name="ECP 2024"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="155F8E"/></a:dk2><a:lt2><a:srgbClr val="FFFFFF"/></a:lt2><a:accent1><a:srgbClr val="00384D"/></a:accent1><a:accent2><a:srgbClr val="155F8E"/></a:accent2><a:accent3><a:srgbClr val="337061"/></a:accent3><a:accent6><a:srgbClr val="EDEDED"/></a:accent6><a:hlink><a:srgbClr val="155F8E"/></a:hlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>"#;
        let t = parse_ooxml_theme(xml).unwrap();
        assert_eq!(t.primary_dark, "00384D");
        assert_eq!(t.primary_accent, "155F8E");
        assert_eq!(t.highlight_fg, "337061");
        assert_eq!(t.total_fill, "EDEDED");
        assert_eq!(t.minor_font, "Calibri");
    }
}
