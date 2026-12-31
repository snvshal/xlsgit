use anyhow::{Context, Result, bail};
use std::fs;
use std::path::{Path, PathBuf};
use std::process::Command;

const ATTR_LINES: &[&str] = &["*.xlsx diff=xlsx", "*.xlsm diff=xlsx"];
const IGNORE_LINES: &[&str] = &["~$*.xlsx", "~$*.xls", "~$*.xlsm"];

pub fn init_git(global: bool) -> Result<()> {
    let exe_path = std::env::current_exe().context("Could not locate xlsgit executable path")?;
    let exe_str = exe_path.to_string_lossy().replace('\\', "/");
    let textconv_cmd = if exe_str.contains(' ') {
        format!("\"{exe_str}\" textconv")
    } else {
        format!("{exe_str} textconv")
    };

    if global {
        run_git(&["config", "--global", "diff.xlsx.textconv", &textconv_cmd])?;
        run_git(&["config", "--global", "diff.xlsx.cachetextconv", "false"])?;

        let attrs_path = resolve_global_attributes_path()?;
        if let Some(parent) = attrs_path.parent() {
            fs::create_dir_all(parent)?;
        }
        ensure_lines(&attrs_path, ATTR_LINES)?;

        println!("Configured global Git diff driver for *.xlsx / *.xlsm:");
        println!("  diff.xlsx.textconv = {textconv_cmd}");
        println!("  attributes file    = {}", attrs_path.display());
        println!("Now `git diff` and `git log -p` show row-paired diffs in every repo!");
    } else {
        let root = git_repo_root()?;
        let attrs_path = root.join(".gitattributes");
        let ignore_path = root.join(".gitignore");

        ensure_lines(&attrs_path, ATTR_LINES)?;
        ensure_lines(&ignore_path, IGNORE_LINES)?;
        run_git(&["config", "diff.xlsx.textconv", &textconv_cmd])?;
        run_git(&["config", "diff.xlsx.cachetextconv", "false"])?;

        println!("Configured xlsgit in repository: {}", root.display());
        println!("  updated {}", attrs_path.display());
        println!("  updated {}", ignore_path.display());
        println!("  diff.xlsx.textconv = {textconv_cmd}");
        println!("Try: git diff   or   git log -p");
    }

    Ok(())
}

fn git_repo_root() -> Result<PathBuf> {
    let output = Command::new("git")
        .args(["rev-parse", "--show-toplevel"])
        .output()
        .context("Failed to run `git` — make sure Git is installed and on PATH")?;

    if !output.status.success() {
        bail!("Not inside a Git repository. Run `git init` first, or use `xlsgit init --global`.");
    }

    let root = String::from_utf8_lossy(&output.stdout).trim().to_string();
    Ok(PathBuf::from(root))
}

fn resolve_global_attributes_path() -> Result<PathBuf> {
    let output = Command::new("git")
        .args(["config", "--global", "--get", "core.attributesfile"])
        .output()
        .context("Failed to query git global config")?;

    if output.status.success() {
        let val = String::from_utf8_lossy(&output.stdout).trim().to_string();
        if !val.is_empty() {
            return Ok(expand_tilde(&val));
        }
    }

    let home = std::env::var_os("USERPROFILE")
        .or_else(|| std::env::var_os("HOME"))
        .map(PathBuf::from)
        .context("Could not determine home directory")?;
    let path = home.join(".config").join("git").join("attributes");
    let path_str = path.to_string_lossy().replace('\\', "/");
    run_git(&["config", "--global", "core.attributesfile", &path_str])?;
    Ok(path)
}

fn expand_tilde(path: &str) -> PathBuf {
    if let Some(rest) = path.strip_prefix("~/").or_else(|| path.strip_prefix("~\\"))
        && let Some(home) = std::env::var_os("USERPROFILE").or_else(|| std::env::var_os("HOME"))
    {
        return PathBuf::from(home).join(rest);
    }
    PathBuf::from(path)
}

fn ensure_lines(path: &Path, required: &[&str]) -> Result<()> {
    let existing = if path.exists() {
        fs::read_to_string(path)?
    } else {
        String::new()
    };

    let existing_lines: Vec<&str> = existing.lines().map(str::trim).collect();
    let mut to_add = Vec::new();
    for &line in required {
        if !existing_lines.contains(&line) {
            to_add.push(line);
        }
    }

    if to_add.is_empty() {
        return Ok(());
    }

    let mut out = existing;
    if !out.is_empty() && !out.ends_with('\n') {
        out.push('\n');
    }
    for line in to_add {
        out.push_str(line);
        out.push('\n');
    }
    fs::write(path, out)?;
    Ok(())
}

fn run_git(args: &[&str]) -> Result<()> {
    let status = Command::new("git")
        .args(args)
        .status()
        .context("Failed to execute `git`")?;
    if !status.success() {
        bail!("`git {}` exited with status {status}", args.join(" "));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::time::{SystemTime, UNIX_EPOCH};

    #[test]
    fn ensure_lines_is_idempotent_and_preserves_existing() {
        let nanos = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .unwrap()
            .as_nanos();
        let tmp = std::env::temp_dir().join(format!("xlsgit_test_attrs_{}_{nanos}", std::process::id()));
        fs::write(&tmp, "*.png binary").unwrap();

        ensure_lines(&tmp, ATTR_LINES).unwrap();
        let first = fs::read_to_string(&tmp).unwrap();
        assert_eq!(first, "*.png binary\n*.xlsx diff=xlsx\n*.xlsm diff=xlsx\n");

        // Second call must not duplicate any line.
        ensure_lines(&tmp, ATTR_LINES).unwrap();
        let second = fs::read_to_string(&tmp).unwrap();
        assert_eq!(second, first);

        let _ = fs::remove_file(&tmp);
    }

    #[test]
    fn expand_tilde_leaves_absolute_paths_untouched() {
        assert_eq!(
            expand_tilde("/etc/gitattributes"),
            PathBuf::from("/etc/gitattributes")
        );
    }
}
