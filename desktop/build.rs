use std::{fs, io, path::Path};

fn copy(from: &Path, to: &Path) -> io::Result<()> {
    println!("cargo:rerun-if-changed={}", from.display());
    if !from.is_dir() {
        return fs::copy(from, to).map(|_| ());
    }
    fs::create_dir_all(to)?;
    for entry in fs::read_dir(from)? {
        let entry = entry?;
        copy(&entry.path(), &to.join(entry.file_name()))?;
    }
    Ok(())
}

fn web() -> io::Result<()> {
    let root = Path::new("..");
    let dist = Path::new("dist");
    if dist.exists() {
        fs::remove_dir_all(dist)?;
    }
    fs::create_dir_all(dist)?;
    for name in ["index.html", "favicon.svg", "LICENSE", "apps", "brand", "engines", "packages", "vendor"] {
        copy(&root.join(name), &dist.join(name))?;
    }
    let page = fs::read_to_string(dist.join("index.html"))?;
    let closed = "connect-src 'none'";
    assert!(page.contains(closed), "index.html policy changed");
    fs::write(dist.join("index.html"), page.replace(closed, "connect-src blob: ipc: http://ipc.localhost"))
}

fn main() {
    web().expect("could not stage the web app");
    tauri_build::build();
}
