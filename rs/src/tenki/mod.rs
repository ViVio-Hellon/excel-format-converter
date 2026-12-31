//! 転記エンジン: VBA `modJisTransfer` の判定・検索・配置を、同じ手順で写したもの。
//!
//! Excel には触らない。旧書式ブックの格子(`model::Book`)を受け取り、原紙に対して
//! 何をどの順に行うかの「配置計画」(`placer::Plan`)を返すだけ。Excel を実際に
//! 動かすのは `bridge`。
//!
//! 合格条件は「VBA 実出力と同じ」。rs/tests/golden.rs が 4 冊の VBA 実出力と突き合わせる。

pub mod finder;
pub mod layout;
pub mod logbook;
pub mod model;
pub mod placer;
pub mod rules;
pub mod vbafunc;
pub mod wareki;
