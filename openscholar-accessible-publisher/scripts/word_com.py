"""Microsoft Word automation (Windows, via pywin32).

Word is used for two things only it does well:
  * exporting a properly tagged PDF (its tagger understands its own document model), and
  * knowing where printed pages begin, so EPUB/HTML page markers match the PDF.
"""
from __future__ import annotations

import os
import shutil
import tempfile
from contextlib import contextmanager
from pathlib import Path

MARKER = "ZZOSPAGE{}ZZ"

# Word constants
wdGoToPage, wdGoToAbsolute = 1, 1
wdStatisticPages = 2
wdExportFormatPDF = 17
wdExportOptimizeForPrint = 0
wdExportAllDocument = 0
wdExportDocumentContent = 0
wdExportCreateHeadingBookmarks = 1
wdDoNotSaveChanges = 0


@contextmanager
def word_app():
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    app = win32com.client.DispatchEx("Word.Application")  # private instance; won't touch the user's open Word
    app.Visible = False
    app.DisplayAlerts = 0
    try:
        yield app
    finally:
        try:
            app.Quit(wdDoNotSaveChanges)
        finally:
            pythoncom.CoUninitialize()


def available() -> bool:
    if os.name != "nt":
        return False
    try:
        import win32com.client  # noqa: F401
        import winreg
        winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application")
        return True
    except Exception:  # noqa: BLE001
        return False


def paginate(src_docx: str, out_docx: str) -> int:
    """Copy src to out and insert a page marker at the start of pages 2..N. Returns N."""
    shutil.copy(src_docx, out_docx)
    with word_app() as app:
        doc = app.Documents.Open(str(Path(out_docx).resolve()), AddToRecentFiles=False)
        try:
            doc.TrackRevisions = False
            doc.Repaginate()
            n = doc.ComputeStatistics(wdStatisticPages)
            starts = [doc.GoTo(What=wdGoToPage, Which=wdGoToAbsolute, Count=i).Start for i in range(1, n + 1)]
            # insert from the end so earlier positions stay valid
            for page in range(n, 1, -1):
                pos = starts[page - 1]
                doc.Range(pos, pos).InsertBefore(MARKER.format(page))
            doc.Save()
        finally:
            doc.Close(wdDoNotSaveChanges)
    return n


def export_pdf(src_docx: str, out_pdf: str, meta: dict) -> None:
    """Tagged PDF export with heading bookmarks and document properties."""
    tmpdir = tempfile.mkdtemp(prefix="osa11y-")
    work = Path(tmpdir) / Path(src_docx).name
    shutil.copy(src_docx, work)
    with word_app() as app:
        doc = app.Documents.Open(str(work.resolve()), AddToRecentFiles=False)
        try:
            props = doc.BuiltInDocumentProperties
            if meta.get("title"):
                props("Title").Value = meta["title"]
            if meta.get("authors"):
                props("Author").Value = "; ".join(meta["authors"])
            if meta.get("keywords"):
                props("Keywords").Value = "; ".join(meta["keywords"])
            if meta.get("abstract"):
                props("Subject").Value = meta["abstract"][:255]
            kw = dict(OutputFileName=str(Path(out_pdf).resolve()), ExportFormat=wdExportFormatPDF,
                      OpenAfterExport=False, OptimizeFor=wdExportOptimizeForPrint, Range=wdExportAllDocument,
                      Item=wdExportDocumentContent, IncludeDocProps=True, KeepIRM=True,
                      CreateBookmarks=wdExportCreateHeadingBookmarks, DocStructureTags=True,
                      BitmapMissingFonts=True, UseISO19005_1=False)
            try:
                # Newer Word builds: improved tagging (better tables/lists/artifacts).
                doc.ExportAsFixedFormat3(**kw, ImproveExportTagging=True)
            except Exception:  # noqa: BLE001
                doc.ExportAsFixedFormat(**kw)
        finally:
            doc.Close(wdDoNotSaveChanges)
    shutil.rmtree(tmpdir, ignore_errors=True)
