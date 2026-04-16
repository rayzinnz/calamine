use std::path::Path;

//use anyhow::Result;
use calamine::{open_workbook_auto, DataType, Reader};

fn main() {
	let filepath = Path::new(r"C:\Users\hrag\tfsnz\ITSolutionsNewZealand\Tools\Excel Workbooks\EUNZWE\Organics data upload\SVOC\Organics SVOC eLIMS V10(Template).xlsb");

	match open_workbook_auto(filepath) {
		Ok(mut workbook) => {
			if let Ok(vbaop) = workbook.vba_project() {
				if let Some(vba) = vbaop {
					let vba_modules = vba.get_module_names();
					println!("vba_modules: {:#?}", vba_modules);
					// for module_name in vba_modules {
					// 	let module = vba.get_module(module_name).unwrap();
					// }
				}
			}

			let sheets_metadata = workbook.sheets_metadata().to_owned();
			for sheet in sheets_metadata {
				// let mut text: String = String::new();
				println!("sheet_metadata: {:?}", sheet);
				// if sheet.typ == calamine::SheetType::WorkSheet {
				// 	//trace!("Reading sheet: {}", sheet.name);
				// 	if let Ok(range) = workbook.worksheet_range(&sheet.name) {
				// 		for row in range.rows() {
				// 			let mut line: String = String::new();
				// 			for (icell, cell) in row.iter().enumerate() {
				// 				if icell>0 {
				// 					line.push_str("\t");
				// 				}
				// 				line.push_str(cell.as_string().unwrap_or_default().as_str());
				// 			}
				// 			if !line.trim().is_empty() {
				// 				line.push_str("\n");
				// 				text.push_str(&line);
				// 			}
				// 		}
				// 	}

				// 	// if !text.is_empty() {
				// 	// 	let mut sheet_name_filename_safe = sheet.name.clone();
				// 	// 	sheet_name_filename_safe.retain(|c| !FILENAME_ILLEGAL_CHARS.contains(&c));
				// 	// 	let outpath = tempfiles_location().join(&achive_uuid_subdir).join(format!("{}", sheet_name_filename_safe));
				// 	// 	fs::create_dir_all(outpath.parent().unwrap())?;
				// 	// 	match fs::write(&outpath, text) {
				// 	// 		Ok(_) => {
				// 	// 			let mut new_parent_files = parent_files.clone();
				// 	// 			new_parent_files.push(filepath.file_name().unwrap_or_default().to_string_lossy().to_string());
				// 	// 			extract_archive(outpath.as_path(), depth+1, new_parent_files, list_of_files_in_archive, progress_tx)?;
				// 	// 		},
				// 	// 		Err(e) => {
				// 	// 			error!("Error writing to file {:?}: {}", outpath, e)
				// 	// 		},
				// 	// 	}
				// 	// }
				// } else {
				// 	//trace!("Skipping sheet {} of type {:?}", sheet.name, sheet.typ);
				// }
			}

		}
		Err(err) => {
			eprintln!("{}", err);
		}
	}
	

}
