mod diff;
mod git_setup;
mod watch;
mod xlsx;

use anyhow::Result;
use clap::{Parser, Subcommand};
use std::io::IsTerminal;
use std::path::PathBuf;

#[derive(Parser)]
#[command(
    name = "xlsgit",
    version,
    about = "Cell-level Git diffs and live terminal watching for Excel (.xlsx/.xlsm) files"
)]
struct Cli {
    #[command(subcommand)]
    command: Commands,
}

#[derive(Subcommand)]
enum Commands {
    /// Configure Git to show cell-by-cell diffs for all .xlsx/.xlsm files
    Init {
        /// Configure globally for every repository on this machine
        #[arg(long)]
        global: bool,
    },
    /// Convert an .xlsx/.xlsm workbook (all sheets) to text for Git textconv
    Textconv {
        /// Path to the Excel file
        path: PathBuf,
        /// Output one cell per line instead of one row per line
        #[arg(long)]
        cells: bool,
    },
    /// Show differences across all sheets between two Excel files
    Diff {
        /// Original (old) workbook
        old: PathBuf,
        /// Updated (new) workbook
        new: PathBuf,
        /// Output one cell per line instead of paired previous/new rows
        #[arg(long)]
        cells: bool,
        /// Disable ANSI colors in output
        #[arg(long)]
        no_color: bool,
    },
    /// Watch an Excel workbook live in the terminal with change highlights
    Watch {
        /// Path to the Excel file to watch
        path: PathBuf,
        /// Initial sheet name or 1-based index
        #[arg(long)]
        sheet: Option<String>,
        /// Poll interval in milliseconds
        #[arg(long, default_value_t = 350)]
        interval_ms: u64,
        /// Seconds to keep changed cells highlighted in green
        #[arg(long, default_value_t = 4)]
        highlight_secs: u64,
        /// Print one plain-text snapshot and exit
        #[arg(long)]
        once: bool,
    },
}

fn main() -> Result<()> {
    let cli = Cli::parse();

    match cli.command {
        Commands::Init { global } => git_setup::init_git(global)?,
        Commands::Textconv { path, cells } => {
            let wb = xlsx::load_workbook(&path)?;
            print!("{}", diff::format_textconv(&wb, cells));
        }
        Commands::Diff {
            old,
            new,
            cells,
            no_color,
        } => {
            let old_wb = xlsx::load_workbook(&old)?;
            let new_wb = xlsx::load_workbook(&new)?;
            let has_cell_changes = !diff::diff_workbooks(&old_wb, &new_wb).is_empty();
            let has_byte_changes = old_wb.hash != new_wb.hash;
            let use_color = !no_color && std::io::stdout().is_terminal();
            print!("{}", diff::format_diff_report(&old_wb, &new_wb, cells, use_color));
            if has_cell_changes || has_byte_changes {
                std::process::exit(1);
            }
        }
        Commands::Watch {
            path,
            sheet,
            interval_ms,
            highlight_secs,
            once,
        } => watch::run_watch(&path, sheet.as_deref(), interval_ms, highlight_secs, once)?,
    }

    Ok(())
}
