//! 码表文案：内联 `spec/messages/{zh-CN,zh-TW,en}.json`。
//!
//! 核心只返回码，CLI 用这里把码映射成三语文案。

use std::sync::OnceLock;

use serde_json::Value;

const ZH_CN: &str = include_str!("../../../spec/messages/zh-CN.json");
const ZH_TW: &str = include_str!("../../../spec/messages/zh-TW.json");
const EN: &str = include_str!("../../../spec/messages/en.json");

/// 输出语言。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Lang {
    ZhCn,
    ZhTw,
    En,
}

impl Lang {
    /// 从命令行参数解析（`zh-CN` / `zh-TW` / `en`）。
    pub fn parse(value: &str) -> Option<Self> {
        match value {
            "zh-CN" | "zh-cn" | "zh" => Some(Lang::ZhCn),
            "zh-TW" | "zh-tw" => Some(Lang::ZhTw),
            "en" | "EN" => Some(Lang::En),
            _ => None,
        }
    }
}

/// 码表（按语言缓存解析结果）。
fn table(lang: Lang) -> &'static Value {
    static ZH_CN_TABLE: OnceLock<Value> = OnceLock::new();
    static ZH_TW_TABLE: OnceLock<Value> = OnceLock::new();
    static EN_TABLE: OnceLock<Value> = OnceLock::new();

    match lang {
        Lang::ZhCn => ZH_CN_TABLE
            .get_or_init(|| serde_json::from_str(ZH_CN).expect("内置码表应当是合法 JSON")),
        Lang::ZhTw => ZH_TW_TABLE
            .get_or_init(|| serde_json::from_str(ZH_TW).expect("内置码表应当是合法 JSON")),
        Lang::En => {
            EN_TABLE.get_or_init(|| serde_json::from_str(EN).expect("内置码表应当是合法 JSON"))
        }
    }
}

/// 按分段与码取文案；找不到时原样返回码。
pub fn message(lang: Lang, section: &str, code: &str) -> String {
    message_with(lang, section, code, &[])
}

/// 按分段与码取文案，并替换 `{name}` 之类的占位符。
pub fn message_with(lang: Lang, section: &str, code: &str, params: &[(&str, String)]) -> String {
    let text = table(lang)
        .get(section)
        .and_then(|part| part.get(code))
        .and_then(Value::as_str)
        .unwrap_or(code)
        .to_string();
    let mut result = text;
    for (key, value) in params {
        result = result.replace(&format!("{{{key}}}"), value);
    }
    result
}

/// 三语码表的键集合必须一致（自检用）。
pub fn code_sets_match() -> bool {
    fn keys(lang: Lang) -> Vec<String> {
        let mut out = Vec::new();
        if let Some(map) = table(lang).as_object() {
            for (section, part) in map {
                if let Some(part) = part.as_object() {
                    for key in part.keys() {
                        out.push(format!("{section}.{key}"));
                    }
                }
            }
        }
        out.sort();
        out
    }
    keys(Lang::ZhCn) == keys(Lang::ZhTw) && keys(Lang::ZhCn) == keys(Lang::En)
}
