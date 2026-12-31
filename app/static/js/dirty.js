/*
  dirty.js — 「保存していない変更」があるかを答える(連携契約 v1)

  ランチャーの「停止」(--stop)・窓の ×・自動終了は、保存していない変更があるあいだは止めない。
  何が未保存かは画面しか知らないので、心拍(`/api/alive`)に `dirty` を付けて送る(health.js)。

  数えるのは、設定画面の欄を変えてまだ「保存」していないものだけ(`views/settings.js` が登録する)。
  書式変換の画面の選択(転記対象・行間隔・ブック)は、押すまでの一時の選択なので数えない。
*/

let ask = () => false;

/** 画面が自分で判断する「未保存か」を登録する。画面を移れば、次の画面の登録で置き換わる */
export function register(fn) { ask = fn; }

export function isDirty() {
  try { return Boolean(ask()); } catch { return false; }
}
