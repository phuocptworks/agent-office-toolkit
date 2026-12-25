mod common;
mod compact;
mod docx;
mod xlsx;

use anyhow::{bail, ensure, Context, Result};
use serde::Serialize;
use std::ffi::OsStr;
use std::fs::{self, File};
use std::io::{self, BufReader, Write};
use std::path::Path;
use std::process::ExitCode;
use std::time::Instant;

#[derive(Serialize)]
struct Receipt<'a> {
    backend: &'static str,
    output: &'a str,
    elapsed_ms: u128,
}

fn run() -> Result<()> {
    let start = Instant::now();
    let arguments: Vec<_> = std::env::args_os().skip(1).collect();
    let [kind, input, output] = arguments.as_slice() else {
        bail!("usage: office-native <xlsx|xlsx-compact|docx> ABSOLUTE_SPEC.json ABSOLUTE_OUTPUT");
    };
    let input = Path::new(input);
    let output = Path::new(output);
    let kind = kind
        .to_str()
        .filter(|kind| matches!(*kind, "xlsx" | "xlsx-compact" | "docx"));
    let kind = kind.context("format must be xlsx, xlsx-compact or docx")?;
    ensure!(
        input.is_absolute() && output.is_absolute(),
        "input and output paths must be absolute"
    );
    let output_str = output
        .to_str()
        .context("output path must be valid UTF-8 for the JSON receipt")?;
    ensure!(
        output
            .file_name()
            .is_some_and(|name| name != OsStr::new("..")),
        "output must name a file"
    );
    match fs::symlink_metadata(output) {
        Ok(_) => bail!("output already exists: {}", output.display()),
        Err(error) if error.kind() == io::ErrorKind::NotFound => {}
        Err(error) => return Err(error).with_context(|| format!("inspect {}", output.display())),
    }

    let parent = output
        .parent()
        .context("output must have a parent directory")?;
    let reader = BufReader::new(
        File::open(input).with_context(|| format!("open spec {}", input.display()))?,
    );
    let mut artifact = tempfile::Builder::new()
        .prefix(".office-native-")
        .tempfile_in(parent)
        .with_context(|| format!("create temporary output in {}", parent.display()))?;
    let backend = match kind {
        "xlsx" => {
            let spec = serde_json::from_reader(reader).context("invalid XLSX JSON")?;
            xlsx::generate(spec, artifact.as_file_mut(), parent).context("generate XLSX")?;
            "rust_xlsxwriter"
        }
        "xlsx-compact" => {
            let spec = serde_json::from_reader(reader).context("invalid compact XLSX JSON")?;
            compact::generate(spec, artifact.as_file_mut()).context("generate compact XLSX")?;
            "rust_xlsxwriter"
        }
        "docx" => {
            let spec = serde_json::from_reader(reader).context("invalid DOCX JSON")?;
            docx::generate(spec, artifact.as_file_mut()).context("generate DOCX")?;
            "docx-rs"
        }
        _ => unreachable!(),
    };
    artifact
        .as_file()
        .sync_all()
        .context("flush temporary output")?;
    artifact
        .persist_noclobber(output)
        .with_context(|| format!("publish {} without overwrite", output.display()))?;
    let mut stdout = io::stdout().lock();
    serde_json::to_writer(
        &mut stdout,
        &Receipt {
            backend,
            output: output_str,
            elapsed_ms: start.elapsed().as_millis(),
        },
    )?;
    writeln!(stdout)?;
    Ok(())
}

fn main() -> ExitCode {
    match run() {
        Ok(()) => ExitCode::SUCCESS,
        Err(error) => {
            eprintln!("office-native: {error:#}");
            ExitCode::FAILURE
        }
    }
}
