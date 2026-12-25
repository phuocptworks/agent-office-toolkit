use office_native::{docx_rs, rust_xlsxwriter};
use std::{env, error::Error, fs::File, path::PathBuf};

fn main() -> Result<(), Box<dyn Error>> {
    let directory = PathBuf::from(env::args_os().nth(1).ok_or("usage: sdk OUTPUT_DIRECTORY")?);

    let mut workbook = rust_xlsxwriter::Workbook::new();
    let data = workbook.add_worksheet().set_name("Inventory")?;
    data.write_string(0, 0, "Thiết bị")?;
    data.write_number(1, 0, 42)?;
    workbook.define_name("StockCount", "=Inventory!$A$2")?;
    workbook.save(directory.join("sdk.xlsx"))?;

    let doc = docx_rs::Docx::new().add_paragraph(
        docx_rs::Paragraph::new()
            .indent(Some(480), None, None, None)
            .add_run(docx_rs::Run::new().add_text("Ví dụ SDK Rust")),
    );
    doc.pack(
        File::options()
            .write(true)
            .create_new(true)
            .open(directory.join("sdk.docx"))?,
    )?;
    Ok(())
}
