#!/usr/bin/env python3
"""폴더 단위 문서 변환 및 압축 해제 도구 (Windows 중심).

지원 작업
  1) HWP -> HWPX       2) HWPX -> PDF      3) HWP -> PDF
  4) PPTX -> PDF       5) DOCX -> PDF      6) 압축파일 -> 개별 폴더

인자 없이 실행하면 GUI가 열리며, 명령행에서도 사용할 수 있다.
"""

from __future__ import annotations

import argparse
import ctypes
import os
import shutil
import subprocess
import sys
import tarfile
import traceback
import zipfile
from ctypes import wintypes
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Iterable, Sequence


def default_target_folder() -> Path:
    """cmd에서 실행한 현재 작업 디렉토리를 기본 대상 폴더로 사용한다."""
    return Path.cwd()


TASKS = {
    "hwp-to-hwpx": ("HWP → HWPX", {".hwp"}),
    "hwpx-to-pdf": ("HWPX → PDF", {".hwpx"}),
    "hwp-to-pdf": ("HWP → PDF", {".hwp"}),
    "pptx-to-pdf": ("PPTX → PDF", {".pptx"}),
    "docx-to-pdf": ("DOCX → PDF", {".docx"}),
    "extract": ("압축파일 풀기", {".zip", ".7z", ".rar", ".tar", ".tgz", ".gz", ".bz2", ".xz"}),
}


@dataclass
class Result:
    source: Path
    target: Path | None
    status: str  # success, skipped, failed
    message: str = ""


def iter_files(folder: Path, recursive: bool, extensions: set[str]) -> Iterable[Path]:
    iterator = folder.rglob("*") if recursive else folder.glob("*")
    for path in iterator:
        if path.is_file() and path.suffix.lower() in extensions:
            yield path


def target_file(source: Path, suffix: str, output_root: Path | None, base: Path) -> Path:
    if output_root is None:
        return source.with_suffix(suffix)
    relative_parent = source.parent.relative_to(base)
    return output_root / relative_parent / (source.stem + suffix)


def ensure_available(target: Path, overwrite: bool) -> Result | None:
    if target.exists() and not overwrite:
        return Result(target, target, "skipped", "결과 파일이 이미 있음")
    target.parent.mkdir(parents=True, exist_ok=True)
    return None


class HwpAutomation:
    """한컴오피스 COM 자동화. Windows와 설치된 한글이 필요하다."""

    def __init__(self, visible: bool = False):
        if os.name != "nt":
            raise RuntimeError("HWP 변환은 Windows에서만 지원됩니다.")
        try:
            import win32com.client  # type: ignore
        except ImportError as exc:
            raise RuntimeError("pywin32가 필요합니다: pip install pywin32") from exc
        try:
            self.app = win32com.client.gencache.EnsureDispatch("HWPFrame.HwpObject")
        except Exception as exc:
            raise RuntimeError("한컴오피스 한글을 실행할 수 없습니다. 한글 설치 여부를 확인하세요.") from exc
        # 보안 모듈이 등록된 PC에서는 파일 열기 경고를 줄인다. 실패해도 변환은 시도한다.
        try:
            self.app.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
        except Exception:
            pass
        try:
            self.app.XHwpWindows.Item(0).Visible = visible
        except Exception:
            pass

    def convert(self, source: Path, target: Path, format_name: str) -> None:
        opened = False
        try:
            opened = bool(self.app.Open(str(source.resolve()), "", "forceopen:true"))
            if not opened:
                raise RuntimeError("한글에서 파일을 열지 못했습니다.")
            ok = self.app.SaveAs(str(target.resolve()), format_name, "")
            if ok is False:
                raise RuntimeError(f"한글의 {format_name} 저장이 실패했습니다.")
        finally:
            if opened:
                try:
                    self.app.Clear(1)
                except Exception:
                    pass

    def close(self) -> None:
        try:
            self.app.Quit()
        except Exception:
            pass


class OfficeAutomation:
    def __init__(self):
        if os.name != "nt":
            raise RuntimeError("Microsoft Office COM 변환은 Windows에서만 지원됩니다.")
        try:
            import win32com.client  # type: ignore
        except ImportError as exc:
            raise RuntimeError("pywin32가 필요합니다: pip install pywin32") from exc
        self.win32 = win32com.client

    def word_to_pdf(self, source: Path, target: Path) -> None:
        app = self.win32.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        doc = None
        try:
            doc = app.Documents.Open(str(source.resolve()), ReadOnly=True)
            doc.ExportAsFixedFormat(str(target.resolve()), 17)  # wdExportFormatPDF
        finally:
            if doc is not None:
                doc.Close(False)
            app.Quit()

    def powerpoint_to_pdf(self, source: Path, target: Path) -> None:
        app = self.win32.DispatchEx("PowerPoint.Application")
        presentation = None
        try:
            presentation = app.Presentations.Open(str(source.resolve()), True, False, False)
            presentation.SaveAs(str(target.resolve()), 32)  # ppSaveAsPDF
        finally:
            if presentation is not None:
                presentation.Close()
            app.Quit()


def find_libreoffice() -> str | None:
    candidates = [
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    return next((str(p) for p in candidates if p and Path(p).exists()), None)


def libreoffice_to_pdf(source: Path, target: Path) -> None:
    executable = find_libreoffice()
    if not executable:
        raise RuntimeError("Microsoft Office 또는 LibreOffice를 찾지 못했습니다.")
    target.parent.mkdir(parents=True, exist_ok=True)
    completed = subprocess.run(
        [executable, "--headless", "--convert-to", "pdf", "--outdir", str(target.parent), str(source)],
        capture_output=True,
        text=True,
        timeout=300,
    )
    generated = target.parent / (source.stem + ".pdf")
    if completed.returncode != 0 or not generated.exists():
        detail = (completed.stderr or completed.stdout).strip()
        raise RuntimeError(f"LibreOffice 변환 실패: {detail}")
    if generated.resolve() != target.resolve():
        generated.replace(target)


def safe_destination(root: Path, member_name: str) -> Path:
    destination = (root / member_name).resolve()
    root_resolved = root.resolve()
    try:
        destination.relative_to(root_resolved)
    except ValueError as exc:
        raise RuntimeError(f"위험한 압축 경로를 차단했습니다: {member_name}") from exc
    return destination


def extract_archive(source: Path, target: Path) -> None:
    target.mkdir(parents=True, exist_ok=True)
    suffix = source.suffix.lower()
    if suffix == ".zip":
        with zipfile.ZipFile(source) as archive:
            for member in archive.infolist():
                safe_destination(target, member.filename)
            archive.extractall(target)
    elif suffix in {".tar", ".tgz", ".gz", ".bz2", ".xz"}:
        try:
            with tarfile.open(source, "r:*") as archive:
                for member in archive.getmembers():
                    safe_destination(target, member.name)
                    if member.issym() or member.islnk():
                        raise RuntimeError(f"링크가 든 압축파일은 안전을 위해 중단했습니다: {member.name}")
                archive.extractall(target, filter="data")
        except tarfile.ReadError as exc:
            raise RuntimeError("단일 GZ/BZ2/XZ가 아닌 TAR 압축만 지원합니다.") from exc
    elif suffix == ".7z":
        try:
            import py7zr  # type: ignore
        except ImportError as exc:
            raise RuntimeError("7Z 해제에는 py7zr가 필요합니다: pip install py7zr") from exc
        with py7zr.SevenZipFile(source, mode="r") as archive:
            for name in archive.getnames():
                safe_destination(target, name)
            archive.extractall(target)
    elif suffix == ".rar":
        try:
            import rarfile  # type: ignore
        except ImportError as exc:
            raise RuntimeError("RAR 해제에는 rarfile이 필요합니다: pip install rarfile") from exc
        with rarfile.RarFile(source) as archive:
            for member in archive.infolist():
                safe_destination(target, member.filename)
            archive.extractall(target)
    else:
        raise RuntimeError(f"지원하지 않는 압축 형식: {suffix}")


def archive_folder(source: Path, output_root: Path | None, base: Path) -> Path:
    # .tar.gz 같은 이름도 자연스럽게 '파일명' 폴더로 만든다.
    name = source.name
    for ending in (".tar.gz", ".tar.bz2", ".tar.xz", ".tgz", ".zip", ".7z", ".rar", ".tar", ".gz", ".bz2", ".xz"):
        if name.lower().endswith(ending):
            name = name[: -len(ending)]
            break
    parent = source.parent if output_root is None else output_root / source.parent.relative_to(base)
    return parent / name


def run_batch(
    folder: Path,
    task: str,
    recursive: bool = False,
    output_root: Path | None = None,
    overwrite: bool = False,
    logger: Callable[[str], None] = print,
    only_files: Sequence[Path] | None = None,
) -> list[Result]:
    folder = folder.resolve()
    if not folder.is_dir():
        raise ValueError(f"폴더가 아닙니다: {folder}")
    if task not in TASKS:
        raise ValueError(f"알 수 없는 작업: {task}")
    if output_root:
        output_root = output_root.resolve()
        output_root.mkdir(parents=True, exist_ok=True)

    if only_files is not None:
        files = [p.resolve() for p in only_files]
    else:
        files = list(iter_files(folder, recursive, TASKS[task][1]))
    results: list[Result] = []
    hwp: HwpAutomation | None = None
    office: OfficeAutomation | None = None
    try:
        for index, source in enumerate(files, 1):
            target = archive_folder(source, output_root, folder) if task == "extract" else target_file(
                source, ".hwpx" if task == "hwp-to-hwpx" else ".pdf", output_root, folder
            )
            logger(f"[{index}/{len(files)}] {source}")
            if target.exists() and not overwrite:
                result = Result(source, target, "skipped", "결과가 이미 있음")
                results.append(result)
                logger("  건너뜀: 결과가 이미 있습니다.")
                continue
            try:
                target.parent.mkdir(parents=True, exist_ok=True)
                if task in {"hwp-to-hwpx", "hwpx-to-pdf", "hwp-to-pdf"}:
                    hwp = hwp or HwpAutomation()
                    hwp.convert(source, target, "HWPX" if task == "hwp-to-hwpx" else "PDF")
                elif task in {"docx-to-pdf", "pptx-to-pdf"}:
                    try:
                        office = office or OfficeAutomation()
                        if task == "docx-to-pdf":
                            office.word_to_pdf(source, target)
                        else:
                            office.powerpoint_to_pdf(source, target)
                    except Exception as office_error:
                        logger(f"  Office 변환 실패, LibreOffice 시도: {office_error}")
                        libreoffice_to_pdf(source, target)
                else:
                    extract_archive(source, target)
                results.append(Result(source, target, "success"))
                logger(f"  완료: {target}")
            except Exception as exc:
                results.append(Result(source, target, "failed", str(exc)))
                logger(f"  실패: {exc}")
    finally:
        if hwp:
            hwp.close()
    return results


def open_outlook_with_attachments(paths: Sequence[Path], subject: str = "", body: str = "") -> None:
    """Outlook 새 메일 작성 창을 열고 파일을 첨부한다. 보내지는 않는다."""
    if os.name != "nt":
        raise RuntimeError("Outlook 연동은 Windows에서만 지원됩니다.")
    try:
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError("pywin32가 필요합니다: pip install pywin32") from exc
    missing = [p for p in paths if not p.exists()]
    if missing:
        raise RuntimeError("파일을 찾을 수 없습니다: " + ", ".join(str(p) for p in missing))
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
    except Exception as exc:
        raise RuntimeError("Outlook을 실행할 수 없습니다. Outlook 설치 여부를 확인하세요.") from exc
    mail = outlook.CreateItem(0)  # olMailItem
    if subject:
        mail.Subject = subject
    if body:
        mail.Body = body
    for path in paths:
        mail.Attachments.Add(str(path.resolve()))
    mail.Display(True)


class _DROPFILES(ctypes.Structure):
    _fields_ = [
        ("pFiles", wintypes.DWORD),
        ("pt", wintypes.POINT),
        ("fNC", wintypes.BOOL),
        ("fWide", wintypes.BOOL),
    ]


def copy_files_to_clipboard(paths: Sequence[Path]) -> None:
    """탐색기에서 Ctrl+C 한 것과 동일하게 파일 목록을 클립보드에 올린다."""
    if os.name != "nt":
        raise RuntimeError("클립보드 복사는 Windows에서만 지원됩니다.")

    kernel32 = ctypes.windll.kernel32
    user32 = ctypes.windll.user32
    kernel32.GlobalAlloc.restype = wintypes.HGLOBAL
    kernel32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
    kernel32.GlobalLock.restype = wintypes.LPVOID
    kernel32.GlobalLock.argtypes = [wintypes.HGLOBAL]
    kernel32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
    kernel32.GlobalFree.argtypes = [wintypes.HGLOBAL]
    user32.OpenClipboard.argtypes = [wintypes.HWND]
    user32.SetClipboardData.restype = wintypes.HANDLE
    user32.SetClipboardData.argtypes = [wintypes.UINT, wintypes.HANDLE]

    GMEM_MOVEABLE = 0x0002
    CF_HDROP = 15

    file_list = "\0".join(str(p.resolve()) for p in paths) + "\0\0"
    payload = file_list.encode("utf-16-le")

    header = _DROPFILES()
    header.pFiles = ctypes.sizeof(_DROPFILES)
    header.pt.x = 0
    header.pt.y = 0
    header.fNC = 0
    header.fWide = 1
    data = bytes(header) + payload

    h_global = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(data))
    if not h_global:
        raise RuntimeError("클립보드용 메모리를 할당하지 못했습니다.")
    ptr = kernel32.GlobalLock(h_global)
    if not ptr:
        kernel32.GlobalFree(h_global)
        raise RuntimeError("클립보드 메모리에 접근하지 못했습니다.")
    ctypes.memmove(ptr, data, len(data))
    kernel32.GlobalUnlock(h_global)

    if not user32.OpenClipboard(0):
        kernel32.GlobalFree(h_global)
        raise RuntimeError("클립보드를 열지 못했습니다. 다른 프로그램이 사용 중일 수 있습니다.")
    try:
        user32.EmptyClipboard()
        if not user32.SetClipboardData(CF_HDROP, h_global):
            kernel32.GlobalFree(h_global)
            raise RuntimeError("클립보드에 파일을 등록하지 못했습니다.")
    finally:
        user32.CloseClipboard()


def compose_new_mail_via_clipboard(paths: Sequence[Path], subject: str = "", body: str = "") -> None:
    """새 Outlook 등 COM 자동화가 안 되는 메일 앱을 위한 대안.

    파일을 클립보드에 복사해두고 mailto:로 기본 메일 앱의 새 메일 작성창을 연다.
    사용자가 본문에서 Ctrl+V 하면 클립보드의 파일이 첨부된다.
    """
    if os.name != "nt":
        raise RuntimeError("이 기능은 Windows에서만 지원됩니다.")
    missing = [p for p in paths if not p.exists()]
    if missing:
        raise RuntimeError("파일을 찾을 수 없습니다: " + ", ".join(str(p) for p in missing))
    copy_files_to_clipboard(paths)
    import urllib.parse

    params = {k: v for k, v in {"subject": subject, "body": body}.items() if v}
    uri = "mailto:" + (f"?{urllib.parse.urlencode(params)}" if params else "")
    os.startfile(uri)


def print_summary(results: Sequence[Result]) -> None:
    counts = {name: sum(r.status == name for r in results) for name in ("success", "skipped", "failed")}
    print(f"\n총 {len(results)}개 | 성공 {counts['success']} | 건너뜀 {counts['skipped']} | 실패 {counts['failed']}")
    for result in results:
        if result.status == "failed":
            print(f"실패 - {result.source}: {result.message}")


_FOLDER_PICK_PLACEHOLDER = "폴더 선택 (파일명은 그대로 두고 열기를 누르세요)"


class _OpenFileNameW(ctypes.Structure):
    _fields_ = [
        ("lStructSize", wintypes.DWORD),
        ("hwndOwner", wintypes.HWND),
        ("hInstance", wintypes.HINSTANCE),
        ("lpstrFilter", wintypes.LPCWSTR),
        ("lpstrCustomFilter", wintypes.LPWSTR),
        ("nMaxCustFilter", wintypes.DWORD),
        ("nFilterIndex", wintypes.DWORD),
        ("lpstrFile", wintypes.LPWSTR),
        ("nMaxFile", wintypes.DWORD),
        ("lpstrFileTitle", wintypes.LPWSTR),
        ("nMaxFileTitle", wintypes.DWORD),
        ("lpstrInitialDir", wintypes.LPCWSTR),
        ("lpstrTitle", wintypes.LPCWSTR),
        ("Flags", wintypes.DWORD),
        ("nFileOffset", wintypes.WORD),
        ("nFileExtension", wintypes.WORD),
        ("lpstrDefExt", wintypes.LPCWSTR),
        ("lCustData", wintypes.LPARAM),
        ("lpfnHook", ctypes.c_void_p),
        ("lpTemplateName", wintypes.LPCWSTR),
        ("pvReserved", ctypes.c_void_p),
        ("dwReserved", wintypes.DWORD),
        ("FlagsEx", wintypes.DWORD),
    ]


def browse_folder_with_files(parent, initial: str | None = None) -> str | None:
    """탐색기의 '열기' 대화상자(파일까지 모두 보임)를 그대로 사용해 폴더를 선택한다.

    파일 하나를 고르면 그 파일이 속한 폴더를, 아무 파일도 고르지 않고
    자리표시자 이름 그대로 '열기'를 누르면 현재 탐색 중인 폴더를 결과로 돌려준다.
    """
    if os.name != "nt":
        raise RuntimeError("이 폴더 선택 방식은 Windows에서만 지원됩니다.")

    OFN_PATHMUSTEXIST = 0x00000800
    OFN_NOVALIDATE = 0x00000100
    OFN_HIDEREADONLY = 0x00000004
    OFN_EXPLORER = 0x00080000
    OFN_NOCHANGEDIR = 0x00000008

    buffer_size = 32768
    file_buffer = ctypes.create_unicode_buffer(_FOLDER_PICK_PLACEHOLDER, buffer_size)
    filter_buffer = ctypes.create_unicode_buffer("모든 파일 (*.*)\0*.*\0\0")

    ofn = _OpenFileNameW()
    ofn.lStructSize = ctypes.sizeof(_OpenFileNameW)
    ofn.hwndOwner = parent.winfo_id() if parent is not None else 0
    ofn.lpstrFilter = ctypes.cast(filter_buffer, wintypes.LPCWSTR)
    ofn.lpstrFile = ctypes.cast(file_buffer, wintypes.LPWSTR)
    ofn.nMaxFile = buffer_size
    ofn.lpstrInitialDir = initial if initial and Path(initial).is_dir() else None
    ofn.lpstrTitle = "폴더 선택 (하위 파일도 함께 표시됩니다)"
    ofn.Flags = OFN_PATHMUSTEXIST | OFN_NOVALIDATE | OFN_HIDEREADONLY | OFN_EXPLORER | OFN_NOCHANGEDIR

    get_open_file_name = ctypes.windll.comdlg32.GetOpenFileNameW
    get_open_file_name.restype = wintypes.BOOL
    if not get_open_file_name(ctypes.byref(ofn)):
        return None

    selected = Path(file_buffer.value)
    if selected.name == _FOLDER_PICK_PLACEHOLDER:
        folder = selected.parent
    elif selected.is_dir():
        folder = selected
    else:
        folder = selected.parent
    return str(folder)


def launch_gui() -> None:
    import queue
    import threading
    import tkinter as tk
    from tkinter import messagebox, ttk

    root = tk.Tk()
    root.title("폴더 일괄 변환 도구")
    root.geometry("860x960")
    root.minsize(720, 750)

    folder_var = tk.StringVar(value=str(default_target_folder()))
    output_var = tk.StringVar()
    task_keys = list(TASKS)
    task_var = tk.StringVar(value=task_keys[0])
    recursive_var = tk.BooleanVar(value=True)
    overwrite_var = tk.BooleanVar(value=False)
    separate_output_var = tk.BooleanVar(value=False)
    messages: queue.Queue[tuple[str, object]] = queue.Queue()
    file_list_paths: list[Path] = []

    main = ttk.Frame(root, padding=14)
    main.pack(fill="both", expand=True)
    main.columnconfigure(1, weight=1)
    main.rowconfigure(6, weight=1)
    main.rowconfigure(8, weight=2)
    main.rowconfigure(10, weight=1)

    ttk.Label(main, text="대상 폴더").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=5)
    ttk.Entry(main, textvariable=folder_var).grid(row=0, column=1, sticky="ew", pady=5)
    ttk.Button(main, text="찾아보기", command=lambda: folder_var.set(browse_folder_with_files(root, folder_var.get()) or folder_var.get())).grid(row=0, column=2, padx=(8, 0))

    task_frame = ttk.LabelFrame(main, text="작업 선택")
    task_frame.grid(row=1, column=0, columnspan=3, sticky="ew", pady=5)
    for index, key in enumerate(task_keys):
        label = TASKS[key][0]
        ttk.Radiobutton(task_frame, text=label, value=key, variable=task_var).grid(
            row=index // 3, column=index % 3, sticky="w", padx=10, pady=4
        )

    ttk.Checkbutton(main, text="하위 폴더 포함", variable=recursive_var).grid(row=2, column=1, sticky="w")
    ttk.Checkbutton(main, text="기존 결과 덮어쓰기", variable=overwrite_var).grid(row=2, column=2, sticky="w")
    ttk.Checkbutton(main, text="결과 폴더 별도 지정", variable=separate_output_var).grid(row=3, column=1, sticky="w")
    output_entry = ttk.Entry(main, textvariable=output_var, state="disabled")
    output_entry.grid(row=4, column=1, sticky="ew", pady=5)
    output_button = ttk.Button(main, text="찾아보기", state="disabled", command=lambda: output_var.set(browse_folder_with_files(root, output_var.get()) or output_var.get()))
    output_button.grid(row=4, column=2, padx=(8, 0))

    def toggle_output() -> None:
        state = "normal" if separate_output_var.get() else "disabled"
        output_entry.configure(state=state)
        output_button.configure(state=state)

    separate_output_var.trace_add("write", lambda *_: toggle_output())

    files_label = ttk.Label(main, text="파일 목록")
    files_label.grid(row=5, column=0, columnspan=2, sticky="w", pady=(6, 0))
    refresh_button = ttk.Button(main, text="새로고침")
    refresh_button.grid(row=5, column=2, sticky="e", pady=(6, 0))

    CHECK_ON = "☑"  # ☑
    CHECK_OFF = "☐"  # ☐

    file_list = ttk.Treeview(main, show="tree", height=8, selectmode="none")
    file_list.grid(row=6, column=0, columnspan=3, sticky="nsew", pady=(2, 0))
    file_scrollbar = ttk.Scrollbar(main, orient="vertical", command=file_list.yview)
    file_scrollbar.grid(row=6, column=3, sticky="ns", pady=(2, 0))
    file_list.configure(yscrollcommand=file_scrollbar.set)

    checked_items: set[str] = set()
    rel_text: dict[str, str] = {}

    def item_label(iid: str) -> str:
        mark = CHECK_ON if iid in checked_items else CHECK_OFF
        return f"{mark} {rel_text[iid]}"

    def toggle_item(iid: str) -> None:
        if iid not in rel_text:
            return
        if iid in checked_items:
            checked_items.discard(iid)
        else:
            checked_items.add(iid)
        file_list.item(iid, text=item_label(iid))

    def on_click(event: "tk.Event") -> None:
        row = file_list.identify_row(event.y)
        if row:
            toggle_item(row)

    def on_space(_event: "tk.Event") -> None:
        row = file_list.focus()
        if row:
            toggle_item(row)

    file_list.bind("<Button-1>", on_click)
    file_list.bind("<space>", on_space)

    def refresh_files() -> None:
        file_list.delete(*file_list.get_children())
        file_list_paths.clear()
        checked_items.clear()
        rel_text.clear()
        folder_path = folder_var.get()
        base = Path(folder_path) if folder_path else None
        if not base or not base.is_dir():
            files_label.configure(text="파일 목록 (대상 폴더를 먼저 선택하세요)")
            return
        extensions = TASKS[task_var.get()][1]
        try:
            found = sorted(iter_files(base, recursive_var.get(), extensions))
        except OSError:
            found = []
        file_list_paths.extend(found)
        for index, path in enumerate(found):
            try:
                rel = path.relative_to(base)
            except ValueError:
                rel = path
            iid = str(index)
            rel_text[iid] = str(rel)
            file_list.insert("", "end", iid=iid, text=item_label(iid))
        files_label.configure(text=f"파일 목록 ({len(found)}개, 체크하면 체크한 파일만 변환합니다)")

    refresh_button.configure(command=refresh_files)
    folder_var.trace_add("write", lambda *_: refresh_files())
    task_var.trace_add("write", lambda *_: refresh_files())
    recursive_var.trace_add("write", lambda *_: refresh_files())
    refresh_files()

    run_button = ttk.Button(main, text="실행")
    run_button.grid(row=7, column=0, columnspan=3, sticky="ew", pady=(10, 8))
    log = tk.Text(main, wrap="word", height=12, state="disabled")
    log.grid(row=8, column=0, columnspan=3, sticky="nsew")
    scrollbar = ttk.Scrollbar(main, orient="vertical", command=log.yview)
    scrollbar.grid(row=8, column=3, sticky="ns")
    log.configure(yscrollcommand=scrollbar.set)

    results_label = ttk.Label(main, text="변환된 파일 (메일에 첨부할 파일을 체크하세요)")
    results_label.grid(row=9, column=0, columnspan=3, sticky="w", pady=(10, 0))

    result_list = ttk.Treeview(main, show="tree", height=6, selectmode="none")
    result_list.grid(row=10, column=0, columnspan=3, sticky="nsew", pady=(2, 0))
    result_scrollbar = ttk.Scrollbar(main, orient="vertical", command=result_list.yview)
    result_scrollbar.grid(row=10, column=3, sticky="ns", pady=(2, 0))
    result_list.configure(yscrollcommand=result_scrollbar.set)

    result_paths: dict[str, Path] = {}
    result_checked: set[str] = set()

    def result_item_label(iid: str) -> str:
        mark = CHECK_ON if iid in result_checked else CHECK_OFF
        return f"{mark} {result_paths[iid].name}"

    def toggle_result_item(iid: str) -> None:
        if iid not in result_paths:
            return
        if iid in result_checked:
            result_checked.discard(iid)
        else:
            result_checked.add(iid)
        result_list.item(iid, text=result_item_label(iid))

    def on_result_click(event: "tk.Event") -> None:
        row = result_list.identify_row(event.y)
        if row:
            toggle_result_item(row)

    def on_result_space(_event: "tk.Event") -> None:
        row = result_list.focus()
        if row:
            toggle_result_item(row)

    result_list.bind("<Button-1>", on_result_click)
    result_list.bind("<space>", on_result_space)

    def populate_results(results: list) -> None:
        result_list.delete(*result_list.get_children())
        result_paths.clear()
        result_checked.clear()
        success_paths = [r.target for r in results if r.status == "success" and r.target is not None]
        for index, path in enumerate(success_paths):
            iid = str(index)
            result_paths[iid] = path
            result_checked.add(iid)
            result_list.insert("", "end", iid=iid, text=result_item_label(iid))
        results_label.configure(text=f"변환된 파일 ({len(success_paths)}개, 메일에 첨부할 파일을 체크하세요)")

    def send_mail() -> None:
        selected = [result_paths[iid] for iid in sorted(result_checked, key=int)]
        if not selected:
            messagebox.showwarning("확인", "첨부할 파일을 선택하세요.")
            return
        try:
            compose_new_mail_via_clipboard(selected)
            messagebox.showinfo(
                "안내",
                "파일을 클립보드에 복사했습니다.\n"
                "새로 열린 메일 작성창의 본문에서 Ctrl+V를 누르면 파일이 첨부됩니다.",
            )
        except Exception as exc:
            messagebox.showerror("오류", str(exc))

    mail_button = ttk.Button(main, text="새 메일 작성 (파일 첨부용 복사)", command=send_mail)
    mail_button.grid(row=11, column=0, columnspan=3, sticky="ew", pady=(8, 0))

    def append_log(text: str) -> None:
        log.configure(state="normal")
        log.insert("end", text + "\n")
        log.see("end")
        log.configure(state="disabled")

    def worker(only_files: list[Path] | None) -> None:
        try:
            results = run_batch(
                Path(folder_var.get()), task_var.get(), recursive_var.get(),
                Path(output_var.get()) if separate_output_var.get() else None,
                overwrite_var.get(), lambda text: messages.put(("log", text)),
                only_files=only_files,
            )
            messages.put(("done", results))
        except Exception:
            messages.put(("error", traceback.format_exc()))

    def start() -> None:
        if not folder_var.get() or not Path(folder_var.get()).is_dir():
            messagebox.showerror("확인", "올바른 대상 폴더를 선택하세요.")
            return
        if separate_output_var.get() and not output_var.get():
            messagebox.showerror("확인", "결과 폴더를 선택하세요.")
            return
        only_files = [file_list_paths[int(iid)] for iid in sorted(checked_items, key=int)] if checked_items else None
        run_button.configure(state="disabled")
        if only_files:
            append_log(f"\n=== {TASKS[task_var.get()][0]} 시작 (선택한 {len(only_files)}개 파일) ===")
        else:
            append_log(f"\n=== {TASKS[task_var.get()][0]} 시작 ===")
        threading.Thread(target=worker, args=(only_files,), daemon=True).start()

    def poll() -> None:
        try:
            while True:
                kind, payload = messages.get_nowait()
                if kind == "log":
                    append_log(str(payload))
                elif kind == "done":
                    results = payload
                    assert isinstance(results, list)
                    success = sum(r.status == "success" for r in results)
                    skipped = sum(r.status == "skipped" for r in results)
                    failed = sum(r.status == "failed" for r in results)
                    append_log(f"총 {len(results)}개 | 성공 {success} | 건너뜀 {skipped} | 실패 {failed}")
                    run_button.configure(state="normal")
                    populate_results(results)
                    messagebox.showinfo("완료", f"성공 {success}개, 건너뜀 {skipped}개, 실패 {failed}개")
                else:
                    append_log(str(payload))
                    run_button.configure(state="normal")
                    messagebox.showerror("오류", "작업을 시작하지 못했습니다. 로그를 확인하세요.")
        except queue.Empty:
            pass
        root.after(150, poll)

    run_button.configure(command=start)
    poll()
    root.mainloop()


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="폴더 문서 일괄 변환 및 압축 해제")
    parser.add_argument("folder", nargs="?", type=Path, help="대상 폴더 (생략 시 GUI)")
    parser.add_argument("--task", choices=TASKS, help="수행할 작업")
    parser.add_argument("-r", "--recursive", action="store_true", help="하위 폴더 포함")
    parser.add_argument("-o", "--output", type=Path, help="별도 결과 폴더")
    parser.add_argument("--overwrite", action="store_true", help="기존 결과 덮어쓰기")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    if args.folder is None:
        launch_gui()
        return 0
    if not args.task:
        print("오류: 명령행 사용 시 --task가 필요합니다.", file=sys.stderr)
        return 2
    try:
        results = run_batch(args.folder, args.task, args.recursive, args.output, args.overwrite)
        print_summary(results)
        return 1 if any(r.status == "failed" for r in results) else 0
    except Exception as exc:
        print(f"오류: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
