// 試験用: Windows で「cscript.exe」として呼ばれ、fake_cscript.mjs(node)に渡すだけの小さな exe。
//   rustc tests/fake_cscript/shim.rs -o <フォルダ>/cscript.exe   (tests/e2e/e2e.mjs が作って PATH の先頭に置く)
fn main() {
    let script = std::env::var("FAKE_CSCRIPT_MJS").expect("FAKE_CSCRIPT_MJS");
    let status = std::process::Command::new("node").arg(script).args(std::env::args_os().skip(1)).status().expect("node");
    std::process::exit(status.code().unwrap_or(1));
}
