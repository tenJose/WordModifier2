from pathlib import Path
import os
import shutil
import subprocess
import sys


LIBREOFFICE_CANDIDATES = (
    "libreoffice",
    "soffice",
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
)


def find_libreoffice():
    for command in LIBREOFFICE_CANDIDATES:
        if shutil.which(command) or os.path.isfile(command):
            return command
    return None


def word_available():
    if sys.platform != "win32":
        return False
    try:
        import winreg

        with winreg.OpenKey(
            winreg.HKEY_CLASSES_ROOT, "Word.Application\\CurVer"
        ):
            return True
    except OSError:
        return False


def _convert_with_word(source, destination):
    import gc
    import pythoncom
    import pywintypes
    import win32com.client

    pythoncom.CoInitialize()
    word = None
    document = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        word.AutomationSecurity = 3
        try:
            document = word.Documents.Open(
                str(source),
                ConfirmConversions=False,
                ReadOnly=True,
                AddToRecentFiles=False,
                UpdateLinks=0,
                Visible=False,
                OpenAndRepair=True,
            )
        except (TypeError, pywintypes.com_error):
            document = word.Documents.Open(str(source), ReadOnly=True)
        try:
            document.SaveAs2(str(destination), FileFormat=16)
        except AttributeError:
            document.SaveAs(str(destination), FileFormat=16)
    finally:
        if document is not None:
            try:
                document.Close(SaveChanges=0)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        document = None
        word = None
        gc.collect()
        pythoncom.CoUninitialize()


def _convert_with_libreoffice(source, destination):
    executable = find_libreoffice()
    if not executable:
        raise EnvironmentError("LibreOffice is not installed or was not found.")
    output_directory = destination.parent
    profile = output_directory / "libreoffice_profile"
    command = [
        executable,
        "--headless",
        f"-env:UserInstallation={profile.resolve().as_uri()}",
        "--convert-to",
        "docx",
        "--outdir",
        str(output_directory),
        str(source),
    ]
    completed = subprocess.run(
        command,
        capture_output=True,
        text=True,
        timeout=120,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    if completed.returncode != 0:
        detail = completed.stderr.strip() or completed.stdout.strip()
        raise RuntimeError(detail or "LibreOffice could not convert the document.")
    produced = output_directory / f"{source.stem}.docx"
    if not produced.is_file():
        matches = list(output_directory.glob("*.docx"))
        if len(matches) == 1:
            produced = matches[0]
        else:
            raise RuntimeError("LibreOffice did not create the expected DOCX file.")
    if produced.resolve() != destination.resolve():
        os.replace(produced, destination)


def convert_word_to_docx(source_path, output_directory):
    source = Path(source_path).resolve()
    destination_directory = Path(output_directory).resolve()
    destination_directory.mkdir(parents=True, exist_ok=True)
    destination = destination_directory / f"{source.stem}.docx"
    failures = []

    if sys.platform == "win32" and word_available():
        try:
            _convert_with_word(source, destination)
            if destination.is_file():
                return str(destination)
            failures.append("Microsoft Word did not create the expected DOCX file.")
        except Exception as error:
            failures.append(f"Microsoft Word: {error}")

    if find_libreoffice():
        try:
            _convert_with_libreoffice(source, destination)
            if destination.is_file():
                return str(destination)
        except Exception as error:
            failures.append(f"LibreOffice: {error}")

    if failures:
        raise RuntimeError("; ".join(failures))
    raise EnvironmentError(
        f"No converter is available for {source.suffix or 'this document'}. "
        "Install Microsoft Word (Windows) or LibreOffice."
    )
