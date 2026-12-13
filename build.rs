use std::path::PathBuf;

fn main() {
    let manifest_dir = std::env::var("CARGO_MANIFEST_DIR").unwrap_or_default();
    let manifest_path = PathBuf::from(&manifest_dir).join("officetab-config.manifest");
    println!("cargo:rerun-if-changed=officetab-config.manifest");
    println!("cargo:rustc-link-arg-bin=officetab-config=/MANIFEST:EMBED");
    println!(
        "cargo:rustc-link-arg-bin=officetab-config=/MANIFESTINPUT:{}",
        manifest_path.display()
    );
}
