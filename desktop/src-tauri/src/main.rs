#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use std::{
    fs,
    path::PathBuf,
    process::Command,
    time::{SystemTime, UNIX_EPOCH},
};
#[cfg(windows)]
use std::os::windows::process::CommandExt;
use base64::{engine::general_purpose::STANDARD, Engine as _};
use tauri::{
    utils::config::WebviewUrl,
    webview::{NewWindowResponse, WebviewWindowBuilder},
};

fn rfq_root(division: &str) -> Result<PathBuf, String> {
    match division {
        "Commercial" => Ok(PathBuf::from(r"Q:\Customer RFQs")),
        "Aerospace" => Ok(PathBuf::from(r"P:\RFQs")),
        _ => Err("Choose Commercial or Aerospace.".to_string()),
    }
}

fn available_rfq_root(division: &str) -> Result<PathBuf, String> {
    let root = rfq_root(division)?;
    if !root.is_dir() {
        return Err(format!(
            "The {division} RFQ location is not available: {}. Connect the network drive and try again.",
            root.display()
        ));
    }
    root.canonicalize().map_err(|error| {
        format!(
            "The {division} RFQ location could not be opened: {} ({error})",
            root.display()
        )
    })
}

fn validate_folder_name(folder_name: &str) -> Result<&str, String> {
    let trimmed = folder_name.trim();
    if trimmed.is_empty() {
        return Err("Enter a folder name.".to_string());
    }
    if trimmed == "." || trimmed == ".." {
        return Err("Enter a valid folder name.".to_string());
    }
    if trimmed
        .chars()
        .any(|character| matches!(character, '<' | '>' | ':' | '"' | '/' | '\\' | '|' | '?' | '*'))
        || trimmed.ends_with(' ')
        || trimmed.ends_with('.')
    {
        return Err("The folder name contains characters Windows does not allow.".to_string());
    }
    let reserved = trimmed
        .split('.')
        .next()
        .unwrap_or_default()
        .to_ascii_uppercase();
    if matches!(
        reserved.as_str(),
        "CON" | "PRN" | "AUX" | "NUL"
            | "COM1" | "COM2" | "COM3" | "COM4" | "COM5" | "COM6" | "COM7" | "COM8" | "COM9"
            | "LPT1" | "LPT2" | "LPT3" | "LPT4" | "LPT5" | "LPT6" | "LPT7" | "LPT8" | "LPT9"
    ) {
        return Err("That folder name is reserved by Windows.".to_string());
    }
    Ok(trimmed)
}

#[tauri::command]
fn select_rfq_customer_folder(division: String) -> Result<Option<String>, String> {
    let root = available_rfq_root(&division)?;
    let title = format!("Select the {division} customer folder");
    let script = format!(
        "$shell = New-Object -ComObject Shell.Application; \
         $folder = $shell.BrowseForFolder(0, '{}', 0, '{}'); \
         if ($null -ne $folder) {{ [Console]::Out.Write($folder.Self.Path) }}",
        title.replace('\'', "''"),
        root.to_string_lossy().replace('\'', "''"),
    );
    let output = Command::new("powershell.exe")
        .args([
            "-NoProfile",
            "-STA",
            "-WindowStyle",
            "Hidden",
            "-Command",
            &script,
        ])
        .output()
        .map_err(|error| {
            format!(
                "The Windows customer-folder picker could not be opened: {error}"
            )
        })?;
    if !output.status.success() {
        let details = String::from_utf8_lossy(&output.stderr).trim().to_string();
        return Err(if details.is_empty() {
            "The Windows customer-folder picker closed unexpectedly.".to_string()
        } else {
            format!("The Windows customer-folder picker failed: {details}")
        });
    }
    let selected_text = String::from_utf8_lossy(&output.stdout).trim().to_string();
    if selected_text.is_empty() {
        return Ok(None);
    }
    let selected = PathBuf::from(selected_text);
    let selected = selected.canonicalize().map_err(|error| {
        format!(
            "The selected customer folder could not be opened: {} ({error})",
            selected.display()
        )
    })?;
    if selected == root || !selected.starts_with(&root) {
        return Err(format!(
            "Select an existing customer folder inside {}.",
            root.display()
        ));
    }
    Ok(Some(selected.to_string_lossy().into_owned()))
}

#[tauri::command]
fn create_rfq_folder(
    division: String,
    customer_folder: String,
    folder_name: String,
) -> Result<String, String> {
    let root = available_rfq_root(&division)?;
    let customer_folder = PathBuf::from(customer_folder)
        .canonicalize()
        .map_err(|error| format!("The selected customer folder is unavailable: {error}"))?;
    if customer_folder == root || !customer_folder.starts_with(&root) {
        return Err(format!(
            "Select an existing customer folder inside {}.",
            root.display()
        ));
    }
    let folder_name = validate_folder_name(&folder_name)?;
    let main_folder = customer_folder.join(folder_name);
    if main_folder.exists() {
        return Err(format!(
            "That folder already exists: {}",
            main_folder.display()
        ));
    }
    fs::create_dir(&main_folder).map_err(|error| {
        format!(
            "Could not create the {division} RFQ folder at {}: {error}",
            main_folder.display()
        )
    })?;
    for child in ["Customer Data", "Customer Request"] {
        if let Err(error) = fs::create_dir(main_folder.join(child)) {
            let _ = fs::remove_dir_all(&main_folder);
            return Err(format!(
                "Could not create the required {child} folder: {error}"
            ));
        }
    }
    Command::new("explorer.exe")
        .arg(&main_folder)
        .spawn()
        .map_err(|error| {
            format!(
                "The folder was created at {}, but Windows Explorer could not open it: {error}",
                main_folder.display()
            )
        })?;
    Ok(main_folder.to_string_lossy().into_owned())
}

#[tauri::command]
fn save_export_file(
    default_name: String,
    contents_base64: String,
) -> Result<Option<String>, String> {
    let file_name = PathBuf::from(default_name)
        .file_name()
        .and_then(|value| value.to_str())
        .map(str::to_string)
        .filter(|value| !value.trim().is_empty())
        .unwrap_or_else(|| "Krypton-Solutions-OOR-Export.xlsx".to_string());
    let file_name = if file_name.to_ascii_lowercase().ends_with(".xlsx") {
        file_name
    } else {
        format!("{file_name}.xlsx")
    };
    let escaped_name = file_name.replace('\'', "''");
    let script = format!(
        "Add-Type -AssemblyName System.Windows.Forms; \
         [Console]::OutputEncoding = [Text.Encoding]::UTF8; \
         $dialog = New-Object System.Windows.Forms.SaveFileDialog; \
         $dialog.Title = 'Save Krypton Excel export'; \
         $dialog.FileName = '{escaped_name}'; \
         $dialog.Filter = 'Excel Workbook (*.xlsx)|*.xlsx'; \
         $dialog.DefaultExt = 'xlsx'; \
         $dialog.AddExtension = $true; \
         $dialog.OverwritePrompt = $true; \
         $dialog.RestoreDirectory = $true; \
         if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {{ \
             [Console]::Out.Write($dialog.FileName) \
         }}"
    );
    let output = Command::new("powershell.exe")
        .args([
            "-NoProfile",
            "-STA",
            "-WindowStyle",
            "Hidden",
            "-Command",
            &script,
        ])
        .output()
        .map_err(|error| format!("The Windows save dialog could not be opened: {error}"))?;
    if !output.status.success() {
        let details = String::from_utf8_lossy(&output.stderr).trim().to_string();
        return Err(if details.is_empty() {
            "The Windows save dialog closed unexpectedly.".to_string()
        } else {
            format!("The Windows save dialog failed: {details}")
        });
    }
    let selected_text = String::from_utf8_lossy(&output.stdout).trim().to_string();
    if selected_text.is_empty() {
        return Ok(None);
    }
    let selected = PathBuf::from(selected_text);
    let contents = STANDARD
        .decode(contents_base64)
        .map_err(|error| format!("The Excel export data was invalid: {error}"))?;
    fs::write(&selected, contents).map_err(|error| {
        format!(
            "The Excel export could not be saved to {}: {error}",
            selected.display()
        )
    })?;
    Ok(Some(selected.to_string_lossy().into_owned()))
}

fn unique_backup_path(downloads: &std::path::Path, file_name: &str) -> PathBuf {
    let requested = PathBuf::from(file_name);
    let stem = requested
        .file_stem()
        .and_then(|value| value.to_str())
        .filter(|value| !value.trim().is_empty())
        .unwrap_or("Krypton-Solutions-OOR-Complete-Backup");
    let extension = requested
        .extension()
        .and_then(|value| value.to_str())
        .unwrap_or("xlsx");
    let first = downloads.join(format!("{stem}.{extension}"));
    if !first.exists() {
        return first;
    }
    for suffix in 1..10_000 {
        let candidate = downloads.join(format!("{stem} ({suffix}).{extension}"));
        if !candidate.exists() {
            return candidate;
        }
    }
    downloads.join(format!("{stem}-{}.{}", std::process::id(), extension))
}

#[tauri::command]
fn save_backup_file(default_name: String, contents_base64: String) -> Result<String, String> {
    let file_name = PathBuf::from(default_name)
        .file_name()
        .and_then(|value| value.to_str())
        .map(str::to_string)
        .filter(|value| !value.trim().is_empty())
        .unwrap_or_else(|| "Krypton-Solutions-OOR-Complete-Backup.xlsx".to_string());
    let file_name = if file_name.to_ascii_lowercase().ends_with(".xlsx") {
        file_name
    } else {
        format!("{file_name}.xlsx")
    };
    let downloads = dirs::download_dir()
        .or_else(|| {
            std::env::var_os("USERPROFILE")
                .map(PathBuf::from)
                .map(|profile| profile.join("Downloads"))
        })
        .ok_or_else(|| "Windows could not locate your Downloads folder.".to_string())?;
    fs::create_dir_all(&downloads).map_err(|error| {
        format!(
            "Windows could not open or create your Downloads folder at {}: {error}",
            downloads.display()
        )
    })?;
    let selected = unique_backup_path(&downloads, &file_name);
    let contents = STANDARD
        .decode(contents_base64)
        .map_err(|error| format!("The backup workbook data was invalid: {error}"))?;
    fs::write(&selected, contents).map_err(|error| {
        format!(
            "The backup could not be written to {}: {error}",
            selected.display()
        )
    })?;
    let _ = Command::new("explorer.exe")
        .arg("/select,")
        .arg(&selected)
        .spawn();
    Ok(selected.to_string_lossy().into_owned())
}

#[tauri::command]
fn open_outlook_draft(
    subject: String,
    html_body: String,
    cc: String,
    bcc: String,
) -> Result<String, String> {
    // VBScript uses Outlook's late-bound IDispatch interface. This avoids the
    // Microsoft.Office.Interop.Outlook.ApplicationClass cast that fails on
    // some Classic Outlook installations with TYPE_E_ELEMENTNOTFOUND.
    const SCRIPT: &str = r#"Option Explicit
On Error Resume Next

Function ReadUtf8(path)
  Dim stream
  Set stream = CreateObject("ADODB.Stream")
  stream.Type = 2
  stream.Charset = "utf-8"
  stream.Open
  stream.LoadFromFile path
  ReadUtf8 = stream.ReadText
  stream.Close
  Set stream = Nothing
End Function

Dim payload, outlook, mail, signature, inspector
payload = WScript.Arguments(0)

Err.Clear
Set outlook = GetObject(, "Outlook.Application")
If Err.Number <> 0 Then
  Err.Clear
  Set outlook = CreateObject("Outlook.Application")
End If
If Err.Number <> 0 Or outlook Is Nothing Then
  WScript.StdErr.Write "Classic Outlook could not be started: " & Err.Description
  WScript.Quit 1
End If

Err.Clear
Set mail = outlook.CreateItem(0)
If Err.Number <> 0 Or mail Is Nothing Then
  WScript.StdErr.Write "Classic Outlook could not create a mail draft: " & Err.Description
  WScript.Quit 1
End If

mail.Display
WScript.Sleep 600
signature = mail.HTMLBody
mail.Subject = ReadUtf8(payload & "\subject.txt")
mail.CC = ReadUtf8(payload & "\cc.txt")
mail.BCC = ReadUtf8(payload & "\bcc.txt")
mail.HTMLBody = ReadUtf8(payload & "\body.html") & signature
mail.Save
Set inspector = mail.GetInspector
inspector.Activate
If Err.Number <> 0 Then
  WScript.StdErr.Write "Classic Outlook opened but the draft could not be completed: " & Err.Description
  WScript.Quit 1
End If
WScript.StdOut.Write "opened"
"#;

    let nonce = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|duration| duration.as_nanos())
        .unwrap_or_default();
    let payload_dir = std::env::temp_dir().join(format!(
        "krypton-oor-outlook-{}-{nonce}",
        std::process::id()
    ));
    fs::create_dir_all(&payload_dir).map_err(|error| {
        format!("The job was created, but the Outlook draft data could not be prepared: {error}")
    })?;
    let write_result = (|| -> Result<(), std::io::Error> {
        fs::write(payload_dir.join("subject.txt"), subject.as_bytes())?;
        fs::write(payload_dir.join("body.html"), html_body.as_bytes())?;
        fs::write(payload_dir.join("cc.txt"), cc.as_bytes())?;
        fs::write(payload_dir.join("bcc.txt"), bcc.as_bytes())?;
        fs::write(payload_dir.join("open-draft.vbs"), SCRIPT.as_bytes())?;
        Ok(())
    })();
    if let Err(error) = write_result {
        let _ = fs::remove_dir_all(&payload_dir);
        return Err(format!(
            "The job was created, but the Outlook draft data could not be prepared: {error}"
        ));
    }
    let script_path = payload_dir.join("open-draft.vbs");
    let mut command = Command::new("cscript.exe");
    command.arg("//nologo").arg(&script_path).arg(&payload_dir);
    #[cfg(windows)]
    command.creation_flags(0x08000000);
    let output = command.output().map_err(|error| {
        let _ = fs::remove_dir_all(&payload_dir);
        format!("The job was created, but Windows could not start Classic Outlook: {error}")
    })?;
    let _ = fs::remove_dir_all(&payload_dir);
    if !output.status.success() {
        let details = String::from_utf8_lossy(&output.stderr).trim().to_string();
        return Err(if details.is_empty() {
            "The job was created, but Classic Outlook could not open the project confirmation draft. Confirm that Classic Outlook is installed, running, and signed in.".to_string()
        } else {
            format!(
                "The job was created, but Classic Outlook could not open the project confirmation draft: {details}"
            )
        });
    }
    Ok("Classic Outlook project confirmation draft opened.".to_string())
}

#[tauri::command]
fn finish_close(window: tauri::WebviewWindow) -> Result<(), String> {
    window.destroy().map_err(|error| error.to_string())
}

fn main() {
    tauri::Builder::default()
        .invoke_handler(tauri::generate_handler![
            select_rfq_customer_folder,
            create_rfq_folder,
            save_export_file,
            save_backup_file,
            open_outlook_draft,
            finish_close
        ])
        .setup(|app| {
            let main_window = WebviewWindowBuilder::new(app, "main", WebviewUrl::App("index.html".into()))
                .title("Krypton Solutions OOR")
                .inner_size(1440.0, 900.0)
                .min_inner_size(1100.0, 700.0)
                .resizable(true)
                .disable_drag_drop_handler()
                .on_navigation(|url| {
                    let packaged_app = url.scheme() == "tauri"
                        || matches!(url.host_str(), Some("tauri.localhost"));
                    let local_development = cfg!(debug_assertions)
                        && matches!(url.host_str(), Some("localhost") | Some("127.0.0.1"));
                    packaged_app || local_development
                })
                .on_new_window(|_, _| NewWindowResponse::Deny)
                .build()?;
            let closing_window = main_window.clone();
            main_window.on_window_event(move |event| {
                if let tauri::WindowEvent::CloseRequested { api, .. } = event {
                    api.prevent_close();
                    let _ = closing_window.eval("window.dispatchEvent(new Event('krypton-before-close'))");
                }
            });
            Ok(())
        })
        .run(tauri::generate_context!())
        .expect("Krypton Solutions OOR could not start");
}
