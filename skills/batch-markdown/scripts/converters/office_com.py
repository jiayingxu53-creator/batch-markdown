"""Lazy Windows COM session for legacy .doc/.wps/.dot/.ppt/.pps/.dps/.xlsb/.et/.rtf files."""

from __future__ import annotations

from pathlib import Path

from .common import (
    LEGACY_EXCEL_COM_EXTS,
    LEGACY_PPT_EXTS,
    LEGACY_WORD_EXTS,
    RTF_EXTS,
    sanitize_filename,
)


class ComConverter:
    """Lazy Windows COM converter with clean Quit() teardown."""

    def __init__(self) -> None:
        self._word = None
        self._ppt = None
        self._excel = None

    def __enter__(self) -> ComConverter:
        return self

    def __exit__(self, *_args: object) -> None:
        self._quit_word()
        self._quit_ppt()
        self._quit_excel()

    def _quit_word(self) -> None:
        if self._word is not None:
            try:
                self._word.Quit(0)
            except Exception:
                pass
            self._word = None

    def _quit_ppt(self) -> None:
        if self._ppt is not None:
            try:
                self._ppt.Quit()
            except Exception:
                pass
            self._ppt = None

    def _quit_excel(self) -> None:
        if self._excel is not None:
            try:
                self._excel.Quit()
            except Exception:
                pass
            self._excel = None

    def _get_word(self, prefer_wps: bool = False) -> object:
        if self._word is None:
            import win32com.client  # type: ignore

            prog_ids = (
                ("Kwps.Application", "Word.Application")
                if prefer_wps
                else ("Word.Application", "Kwps.Application")
            )
            for prog_id in prog_ids:
                try:
                    app = win32com.client.DispatchEx(prog_id)
                    app.Visible = False
                    app.DisplayAlerts = 0
                    self._word = app
                    break
                except Exception:
                    continue
            if self._word is None:
                raise RuntimeError("No Word/WPS COM application available")
        return self._word

    def _get_ppt(self, prefer_wps: bool = False) -> object:
        if self._ppt is None:
            import win32com.client  # type: ignore

            prog_ids = (
                ("KWPP.Application", "PowerPoint.Application")
                if prefer_wps
                else ("PowerPoint.Application", "KWPP.Application")
            )
            for prog_id in prog_ids:
                try:
                    app = win32com.client.DispatchEx(prog_id)
                    try:
                        app.DisplayAlerts = 0
                    except Exception:
                        pass
                    self._ppt = app
                    break
                except Exception:
                    continue
            if self._ppt is None:
                raise RuntimeError("No PowerPoint/WPS Presentation COM available")
        return self._ppt

    def _get_excel(self, prefer_wps: bool = False) -> object:
        if self._excel is None:
            import win32com.client  # type: ignore

            prog_ids = (
                ("Ket.Application", "Excel.Application")
                if prefer_wps
                else ("Excel.Application", "Ket.Application")
            )
            for prog_id in prog_ids:
                try:
                    app = win32com.client.DispatchEx(prog_id)
                    app.Visible = False
                    try:
                        app.DisplayAlerts = False
                    except Exception:
                        pass
                    self._excel = app
                    break
                except Exception:
                    continue
            if self._excel is None:
                raise RuntimeError("No Excel/WPS Spreadsheets COM available")
        return self._excel

    def _convert_once(self, src: Path, tmp_out: Path, prefer_wps: bool) -> None:
        ext = src.suffix.lower()
        if ext in LEGACY_WORD_EXTS or ext in RTF_EXTS:
            app = self._get_word(prefer_wps=prefer_wps)
            doc = app.Documents.Open(  # type: ignore[attr-defined]
                str(src), ReadOnly=True, AddToRecentFiles=False
            )
            try:
                try:
                    doc.SaveAs2(str(tmp_out), FileFormat=16)  # wdFormatXMLDocument
                except Exception:
                    doc.SaveAs(str(tmp_out), 16)
            finally:
                doc.Close(0)
        elif ext in LEGACY_PPT_EXTS:
            app = self._get_ppt(prefer_wps=prefer_wps)
            pres = app.Presentations.Open(  # type: ignore[attr-defined]
                str(src), ReadOnly=True, WithWindow=False
            )
            try:
                pres.SaveAs(str(tmp_out), 24)  # ppSaveAsOpenXMLPresentation
            finally:
                pres.Close()
        elif ext in LEGACY_EXCEL_COM_EXTS:
            app = self._get_excel(prefer_wps=prefer_wps)
            wb = app.Workbooks.Open(  # type: ignore[attr-defined]
                str(src), ReadOnly=True, UpdateLinks=0
            )
            try:
                wb.SaveAs(str(tmp_out), FileFormat=51)  # xlOpenXMLWorkbook (.xlsx)
            finally:
                wb.Close(False)
        else:
            raise ValueError(f"Not a COM-convertible legacy Office format: {ext}")

    def to_modern_temp(self, src: Path, tmpdir: Path) -> Path:
        ext = src.suffix.lower()
        if ext in LEGACY_WORD_EXTS or ext in RTF_EXTS:
            suffix = ".docx"
            quitter = self._quit_word
        elif ext in LEGACY_PPT_EXTS:
            suffix = ".pptx"
            quitter = self._quit_ppt
        elif ext in LEGACY_EXCEL_COM_EXTS:
            suffix = ".xlsx"
            quitter = self._quit_excel
        else:
            raise ValueError(f"Unsupported COM format: {ext}")

        tmp_out = tmpdir / f"converted_{sanitize_filename(src.stem)}{suffix}"
        last_err: Exception | None = None
        for attempt, prefer_wps in enumerate((False, True)):
            try:
                self._convert_once(src, tmp_out, prefer_wps=prefer_wps)
                return tmp_out
            except Exception as exc:
                last_err = exc
                quitter()
                if attempt == 1:
                    raise
        raise last_err or RuntimeError("COM conversion failed")

    def try_rtf_to_docx(self, src: Path, tmpdir: Path) -> Path | None:
        try:
            return self.to_modern_temp(src, tmpdir)
        except Exception:
            return None
