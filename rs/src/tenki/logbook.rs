//! 転記ログ(InitLogSheet / WriteLog)。
//!
//! VBA の WriteLog は「A 列の最終行の次の行」に書く。ページ追加の「(システム)」行は
//! A 列(旧書式ページ)を空にするので、VBA では次の行に上書きされて残らない(R11)。
//! keep_system_rows=true(承認済みの直し D5)ならその行を残す。

use std::collections::HashMap;

pub const HEADER: [&str; 6] = ["旧書式ページ", "項目名", "結果", "旧書式の検出位置", "新書式の配置行", "処理日時"];

#[derive(Clone, Debug)]
pub struct LogEvent {
    /// 0 = システム行(A 列を空にする)
    pub page: i64,
    pub name: String,
    pub result: String,
    pub position: String,
    pub placed_row: i64,
    /// 図形の複製結果が Excel 側で決まる行
    pub shape_ref: Option<i64>,
}

pub type Row = [Option<String>; 5];

#[derive(Clone, Debug, Default)]
pub struct LogBook {
    pub keep_system_rows: bool,
    pub events: Vec<LogEvent>,
}

impl LogBook {
    /// シートに残る行(見出しを除く5列)。処理日時は書き出す側で足す。
    /// shape_results は {shape_ref: 結果の文言}。無い図形は計画どおり成功として扱う
    pub fn rows(&self, shape_results: &HashMap<i64, String>) -> Vec<Row> {
        let mut sheet: Vec<Row> = vec![std::array::from_fn(|i| Some(HEADER[i].to_string()))];
        for ev in &self.events {
            let result = ev.shape_ref.and_then(|r| shape_results.get(&r)).unwrap_or(&ev.result);
            let r = if self.keep_system_rows {
                sheet.len()
            } else {
                sheet.iter().rposition(|row| row[0].as_deref().is_some_and(|s| !s.is_empty())).unwrap_or(0) + 1
            };
            while sheet.len() <= r {
                sheet.push(Default::default());
            }
            let row = &mut sheet[r];
            if ev.page > 0 {
                row[0] = Some(format!("{}枚目", ev.page));
            }
            row[1] = Some(ev.name.clone());
            row[2] = Some(result.clone());
            row[3] = Some(ev.position.clone()).filter(|p| !p.is_empty());
            if ev.placed_row > 0 {
                row[4] = Some(format!("{}行目", ev.placed_row));
            }
        }
        sheet.split_off(1)
    }
}
