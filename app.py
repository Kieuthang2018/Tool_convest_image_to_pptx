from __future__ import annotations

import json
import os
import queue
import subprocess
import sys
import threading
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox
from tkinter import font as tkfont
from typing import Callable
import tkinter as tk
from tkinter import ttk

from image_to_pptx import (
    PptxBuildError,
    SUPPORTED_EXTENSIONS,
    collect_images_from_folder,
    create_pptx_from_images,
    natural_sort_key,
)


APP_NAME = "ImageToPptxTool"
MAX_RECENT_FOLDERS = 8

WINDOW_BG = "#F5F7FA"
SURFACE_BG = "#FFFFFF"
SURFACE_ALT = "#F9FBFE"
BORDER = "#DDE3EC"
TEXT_MAIN = "#1D1D1F"
TEXT_MUTED = "#667085"
ACCENT = "#2563EB"
ACCENT_DARK = "#1D4ED8"
ACCENT_DISABLED = "#A8B7D3"

SLIDE_MODE_LABELS = {
    "Theo ảnh đầu tiên": "match_first",
    "Widescreen 16:9": "wide",
    "Standard 4:3": "standard",
}


def app_config_file() -> Path:
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Application Support" / APP_NAME / "config.json"
    if sys.platform.startswith("win"):
        root = Path.home() / "AppData" / "Roaming"
        return root / APP_NAME / "config.json"
    return Path.home() / ".config" / APP_NAME / "config.json"


class AccentButton(tk.Frame):
    def __init__(
        self,
        parent: tk.Widget,
        *,
        text: str,
        command: Callable[[], None],
        font: tkfont.Font,
    ) -> None:
        super().__init__(parent, bg=ACCENT, bd=0, highlightthickness=0, cursor="hand2")
        self.command = command
        self.enabled = True

        self.label = tk.Label(
            self,
            text=text,
            bg=ACCENT,
            fg="#FFFFFF",
            activebackground=ACCENT_DARK,
            activeforeground="#FFFFFF",
            padx=18,
            pady=8,
            cursor="hand2",
            font=font,
        )
        self.label.pack(fill="both", expand=True)

        for widget in (self, self.label):
            widget.bind("<Enter>", self._on_enter)
            widget.bind("<Leave>", self._on_leave)
            widget.bind("<Button-1>", self._on_click)

    def set_enabled(self, enabled: bool) -> None:
        self.enabled = enabled
        cursor = "hand2" if enabled else "watch"
        color = ACCENT if enabled else ACCENT_DISABLED
        self.configure(bg=color, cursor=cursor)
        self.label.configure(bg=color, cursor=cursor)

    def _on_enter(self, _event: tk.Event) -> None:
        if self.enabled:
            self.configure(bg=ACCENT_DARK)
            self.label.configure(bg=ACCENT_DARK)

    def _on_leave(self, _event: tk.Event) -> None:
        if self.enabled:
            self.configure(bg=ACCENT)
            self.label.configure(bg=ACCENT)

    def _on_click(self, _event: tk.Event) -> None:
        if self.enabled:
            self.command()


class ImageToPptxApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Chuyển ảnh sang PowerPoint")
        self.geometry("860x690")
        self.minsize(720, 500)
        self.configure(bg=WINDOW_BG)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

        self.config_file = app_config_file()
        self.config_data = self._load_config()
        self.recent_input_folders = self._load_recent_folders("recent_input_folders")
        self.recent_output_folders = self._load_recent_folders("recent_output_folders")

        initial_output = self._initial_input_dir()
        initial_slide_label = self.config_data.get("slide_mode_label", "Theo ảnh đầu tiên")
        if initial_slide_label not in SLIDE_MODE_LABELS:
            initial_slide_label = "Theo ảnh đầu tiên"

        self.images: list[Path] = []
        self.selected_folder: Path | None = None
        self.output_folder = tk.StringVar(value=str(initial_output))
        self.file_name = tk.StringVar(value=self._default_file_name())
        self.input_label = tk.StringVar(value=self._initial_input_text())
        self.status_text = tk.StringVar(value="Sẵn sàng")
        self.progress_value = tk.IntVar(value=0)
        self.include_subfolders = tk.BooleanVar(
            value=bool(self.config_data.get("include_subfolders", False))
        )
        self.slide_mode_label = tk.StringVar(value=initial_slide_label)
        self.generated_file: Path | None = None
        self.events: queue.Queue[tuple[str, object]] = queue.Queue()

        self._configure_style()
        self._build_ui()
        self.after_idle(self._fit_window_to_content)

    def _configure_style(self) -> None:
        self.option_add("*tearOff", False)

        default_font = tkfont.nametofont("TkDefaultFont")
        default_font.configure(size=12)
        text_font = tkfont.nametofont("TkTextFont")
        text_font.configure(size=12)
        self.title_font = tkfont.Font(family="Helvetica Neue", size=22, weight="bold")
        self.section_font = tkfont.Font(family="Helvetica Neue", size=13, weight="bold")
        self.caption_font = tkfont.Font(family="Helvetica Neue", size=12)
        self.small_font = tkfont.Font(family="Helvetica Neue", size=11)

        style = ttk.Style(self)
        if sys.platform != "darwin" and "clam" in style.theme_names():
            style.theme_use("clam")

        style.configure("TButton", padding=(10, 6))
        style.configure("Secondary.TButton", padding=(10, 6))
        style.configure("TEntry", padding=(7, 5))
        style.configure("TCombobox", padding=(7, 5))
        style.configure("Horizontal.TProgressbar", thickness=10)

    def _build_ui(self) -> None:
        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)

        self.scroll_canvas = tk.Canvas(self, bg=WINDOW_BG, highlightthickness=0, bd=0)
        self.scroll_canvas.grid(row=0, column=0, sticky="nsew")

        self.scrollbar = ttk.Scrollbar(self, orient="vertical", command=self.scroll_canvas.yview)
        self.scrollbar.grid(row=0, column=1, sticky="ns")
        self.scroll_canvas.configure(yscrollcommand=self._set_scrollbar)

        root = tk.Frame(self.scroll_canvas, bg=WINDOW_BG, padx=20, pady=16)
        self.content_frame = root
        self.content_window = self.scroll_canvas.create_window((0, 0), window=root, anchor="nw")
        self.scroll_canvas.bind("<Configure>", self._on_canvas_configure)
        root.bind("<Configure>", self._on_content_configure)
        self.bind_all("<MouseWheel>", self._on_mousewheel)
        self.bind_all("<Button-4>", self._on_mousewheel)
        self.bind_all("<Button-5>", self._on_mousewheel)

        root.columnconfigure(0, weight=1)

        header = tk.Frame(root, bg=WINDOW_BG)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        header.columnconfigure(0, weight=1)

        tk.Label(
            header,
            text="Chuyển ảnh sang PowerPoint",
            bg=WINDOW_BG,
            fg=TEXT_MAIN,
            font=self.title_font,
        ).grid(row=0, column=0, sticky="w")
        tk.Label(
            header,
            text="Tạo file slide deck từ nhiều ảnh theo đúng thứ tự file.",
            bg=WINDOW_BG,
            fg=TEXT_MUTED,
            font=self.caption_font,
        ).grid(row=1, column=0, sticky="w", pady=(2, 0))

        input_body = self._section(
            root,
            row=1,
            title="Ảnh đầu vào",
            subtitle="PNG, JPG, JPEG, GIF, BMP, TIFF và WEBP.",
        )
        input_body.columnconfigure(0, weight=1)

        source_pill = tk.Frame(
            input_body,
            bg=SURFACE_ALT,
            highlightthickness=0,
            padx=11,
            pady=8,
        )
        source_pill.grid(row=0, column=0, sticky="ew")
        source_pill.columnconfigure(0, weight=1)
        tk.Label(
            source_pill,
            textvariable=self.input_label,
            bg=SURFACE_ALT,
            fg=TEXT_MAIN,
            anchor="w",
            justify="left",
            font=self.caption_font,
        ).grid(row=0, column=0, sticky="ew")

        input_buttons = tk.Frame(input_body, bg=SURFACE_BG)
        input_buttons.grid(row=1, column=0, sticky="ew", pady=(9, 0))
        input_buttons.columnconfigure(3, weight=1)

        ttk.Button(
            input_buttons,
            text="Chọn file ảnh",
            style="Secondary.TButton",
            command=self.choose_files,
        ).grid(row=0, column=0, sticky="w", padx=(0, 8))
        ttk.Button(
            input_buttons,
            text="Chọn folder ảnh",
            style="Secondary.TButton",
            command=self.choose_folder,
        ).grid(row=0, column=1, sticky="w", padx=(0, 12))
        ttk.Checkbutton(
            input_buttons,
            text="Bao gồm thư mục con",
            variable=self.include_subfolders,
            command=self.reload_folder_if_possible,
        ).grid(row=0, column=2, sticky="w")

        options_body = self._section(
            root,
            row=2,
            title="File PowerPoint đầu ra",
            subtitle="Tên file và vị trí lưu PowerPoint.",
        )
        options_body.columnconfigure(1, weight=1)

        self._field_label(options_body, "Folder output").grid(row=0, column=0, sticky="w", padx=(0, 12))
        ttk.Entry(options_body, textvariable=self.output_folder).grid(row=0, column=1, sticky="ew")
        ttk.Button(
            options_body,
            text="Chọn folder",
            style="Secondary.TButton",
            command=self.choose_output_folder,
        ).grid(row=0, column=2, padx=(10, 0))

        self._field_label(options_body, "Tên file").grid(
            row=1,
            column=0,
            sticky="w",
            padx=(0, 12),
            pady=(9, 0),
        )
        ttk.Entry(options_body, textvariable=self.file_name).grid(
            row=1,
            column=1,
            sticky="ew",
            pady=(9, 0),
        )

        self._field_label(options_body, "Kích thước slide").grid(
            row=2,
            column=0,
            sticky="w",
            padx=(0, 12),
            pady=(9, 0),
        )
        ttk.Combobox(
            options_body,
            textvariable=self.slide_mode_label,
            values=list(SLIDE_MODE_LABELS.keys()),
            state="readonly",
            width=24,
        ).grid(row=2, column=1, sticky="w", pady=(9, 0))

        progress_body = self._section(
            root,
            row=3,
            title="Trạng thái generate",
            subtitle="Tiến độ hiện tại từ 0 đến 100%.",
        )
        progress_body.columnconfigure(0, weight=1)

        progress_line = tk.Frame(progress_body, bg=SURFACE_BG)
        progress_line.grid(row=0, column=0, sticky="ew")
        progress_line.columnconfigure(0, weight=1)

        self.progress_bar = ttk.Progressbar(
            progress_line,
            orient="horizontal",
            mode="determinate",
            maximum=100,
            variable=self.progress_value,
        )
        self.progress_bar.grid(row=0, column=0, sticky="ew")
        self.progress_percent = tk.Label(
            progress_line,
            text="0%",
            width=5,
            anchor="e",
            bg=SURFACE_BG,
            fg=TEXT_MAIN,
            font=self.caption_font,
        )
        self.progress_percent.grid(row=0, column=1, sticky="e", padx=(12, 0))

        tk.Label(
            progress_body,
            textvariable=self.status_text,
            bg=SURFACE_BG,
            fg=TEXT_MUTED,
            font=self.small_font,
            anchor="w",
            justify="left",
        ).grid(row=1, column=0, sticky="ew", pady=(7, 0))

        actions = tk.Frame(root, bg=WINDOW_BG)
        actions.grid(row=4, column=0, sticky="ew", pady=(12, 0))
        actions.columnconfigure(1, weight=1)

        self.open_button = ttk.Button(
            actions,
            text="Mở folder output",
            style="Secondary.TButton",
            command=self.open_output_folder,
        )
        self.open_button.grid(row=0, column=0, sticky="w")
        self.open_button.state(["disabled"])

        self.generate_button = AccentButton(
            actions,
            text="Generate PowerPoint",
            command=self.generate_pptx,
            font=self.section_font,
        )
        self.generate_button.grid(row=0, column=2, sticky="e")

    def _on_content_configure(self, _event: tk.Event) -> None:
        self.scroll_canvas.configure(scrollregion=self.scroll_canvas.bbox("all"))

    def _on_canvas_configure(self, event: tk.Event) -> None:
        self.scroll_canvas.itemconfigure(self.content_window, width=event.width)

    def _set_scrollbar(self, first: str, last: str) -> None:
        self.scrollbar.set(first, last)
        if float(first) <= 0.0 and float(last) >= 1.0:
            self.scrollbar.grid_remove()
        else:
            self.scrollbar.grid(row=0, column=1, sticky="ns")

    def _on_mousewheel(self, event: tk.Event) -> None:
        first, last = self.scroll_canvas.yview()
        if first <= 0.0 and last >= 1.0:
            return

        if getattr(event, "num", None) == 4:
            self.scroll_canvas.yview_scroll(-2, "units")
        elif getattr(event, "num", None) == 5:
            self.scroll_canvas.yview_scroll(2, "units")
        else:
            self.scroll_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def _fit_window_to_content(self) -> None:
        self.update_idletasks()
        content_width = self.content_frame.winfo_reqwidth()
        content_height = self.content_frame.winfo_reqheight()
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()

        target_width = min(max(content_width, 820), int(screen_width * 0.88))
        target_height = min(max(content_height, 640), int(screen_height * 0.86))
        x = max(0, int((screen_width - target_width) / 2))
        y = max(28, int((screen_height - target_height) / 3))

        self.geometry(f"{target_width}x{target_height}+{x}+{y}")

    def _section(self, parent: tk.Widget, row: int, title: str, subtitle: str) -> tk.Frame:
        shell = tk.Frame(
            parent,
            bg=SURFACE_BG,
            highlightthickness=1,
            highlightbackground=BORDER,
            padx=16,
            pady=12,
        )
        shell.grid(row=row, column=0, sticky="ew", pady=(0, 10))
        shell.columnconfigure(0, weight=1)

        tk.Label(
            shell,
            text=title,
            bg=SURFACE_BG,
            fg=TEXT_MAIN,
            font=self.section_font,
        ).grid(row=0, column=0, sticky="w")
        tk.Label(
            shell,
            text=subtitle,
            bg=SURFACE_BG,
            fg=TEXT_MUTED,
            font=self.small_font,
        ).grid(row=1, column=0, sticky="w", pady=(0, 9))

        body = tk.Frame(shell, bg=SURFACE_BG)
        body.grid(row=2, column=0, sticky="ew")
        return body

    def _field_label(self, parent: tk.Widget, text: str) -> tk.Label:
        return tk.Label(parent, text=text, bg=SURFACE_BG, fg=TEXT_MUTED, font=self.caption_font)

    def choose_files(self) -> None:
        filetypes = [
            ("Image files", "*.png *.jpg *.jpeg *.gif *.bmp *.tif *.tiff *.webp"),
            ("All files", "*.*"),
        ]
        selected = filedialog.askopenfilenames(
            title="Chọn ảnh",
            filetypes=filetypes,
            initialdir=str(self._initial_input_dir()),
        )
        if not selected:
            return

        self.selected_folder = None
        self.images = sorted(
            [Path(path) for path in selected if Path(path).suffix.casefold() in SUPPORTED_EXTENSIONS],
            key=natural_sort_key,
        )
        if self.images:
            input_folder = self._common_parent(self.images)
            self._remember_input_folder(input_folder)
            self._sync_output_to_input_folder(input_folder)
            self._save_config()
        self._refresh_input_summary()

    def choose_folder(self) -> None:
        selected = filedialog.askdirectory(
            title="Chọn folder chứa ảnh",
            initialdir=str(self._initial_input_dir()),
        )
        if not selected:
            return

        self.selected_folder = Path(selected).expanduser()
        self._remember_input_folder(self.selected_folder)
        self._sync_output_to_input_folder(self.selected_folder)
        self._save_config()
        self._load_images_from_selected_folder()

    def reload_folder_if_possible(self) -> None:
        self._save_config()
        if self.selected_folder:
            self._load_images_from_selected_folder()

    def _load_images_from_selected_folder(self) -> None:
        if not self.selected_folder:
            return
        try:
            self.images = collect_images_from_folder(
                self.selected_folder,
                include_subfolders=self.include_subfolders.get(),
            )
        except PptxBuildError as exc:
            messagebox.showerror("Không đọc được folder", str(exc))
            return
        self._refresh_input_summary()

    def _refresh_input_summary(self) -> None:
        if not self.images:
            self.input_label.set("Chưa tìm thấy ảnh hợp lệ")
            self.status_text.set("Hãy chọn file ảnh hoặc folder chứa ảnh.")
            return

        source = self.selected_folder if self.selected_folder else self.images[0].parent
        self.input_label.set(f"{len(self.images)} ảnh | Nguồn: {source}")
        self.status_text.set(f"Đã sẵn sàng generate {len(self.images)} slide.")
        self.progress_value.set(0)
        self.progress_percent.configure(text="0%")
        self.open_button.state(["disabled"])

    def choose_output_folder(self) -> None:
        selected = filedialog.askdirectory(
            title="Chọn folder output",
            initialdir=str(self._initial_output_dir()),
        )
        if selected:
            folder = Path(selected).expanduser()
            self.output_folder.set(str(folder))
            self._remember_output_folder(folder)
            self._save_config()

    def generate_pptx(self) -> None:
        if not self.images:
            messagebox.showwarning("Thiếu ảnh đầu vào", "Vui lòng chọn file ảnh hoặc folder chứa ảnh.")
            return

        output_dir = Path(self.output_folder.get()).expanduser()
        file_name = self.file_name.get().strip() or self._default_file_name()
        if not file_name.casefold().endswith(".pptx"):
            file_name = f"{file_name}.pptx"
        output_file = output_dir / file_name

        try:
            output_dir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            messagebox.showerror("Không tạo được folder output", str(exc))
            return

        self._remember_output_folder(output_dir)
        self._save_config()

        if output_file.exists():
            overwrite = messagebox.askyesno(
                "File đã tồn tại",
                f"File '{output_file.name}' đã tồn tại. Bạn muốn ghi đè không?",
            )
            if not overwrite:
                return

        self.generated_file = None
        self.progress_value.set(0)
        self.progress_percent.configure(text="0%")
        self.status_text.set("Đang chuẩn bị...")
        self.generate_button.set_enabled(False)
        self.open_button.state(["disabled"])

        worker = threading.Thread(
            target=self._generate_worker,
            args=(self.images.copy(), output_file, SLIDE_MODE_LABELS[self.slide_mode_label.get()]),
            daemon=True,
        )
        worker.start()
        self.after(100, self._poll_events)

    def _generate_worker(self, images: list[Path], output_file: Path, slide_mode: str) -> None:
        def progress(percent: int, message: str) -> None:
            self.events.put(("progress", (percent, message)))

        try:
            generated = create_pptx_from_images(
                images,
                output_file,
                slide_mode=slide_mode,
                progress_callback=progress,
            )
            self.events.put(("done", generated))
        except Exception as exc:
            self.events.put(("error", exc))

    def _poll_events(self) -> None:
        keep_polling = True
        while True:
            try:
                event, payload = self.events.get_nowait()
            except queue.Empty:
                break

            if event == "progress":
                percent, message = payload  # type: ignore[misc]
                self.progress_value.set(int(percent))
                self.progress_percent.configure(text=f"{int(percent)}%")
                self.status_text.set(str(message))
            elif event == "done":
                self.generated_file = Path(payload)  # type: ignore[arg-type]
                self.progress_value.set(100)
                self.progress_percent.configure(text="100%")
                self.status_text.set(f"Hoàn thành: {self.generated_file}")
                self.generate_button.set_enabled(True)
                self.open_button.state(["!disabled"])
                keep_polling = False
            elif event == "error":
                self.progress_value.set(0)
                self.progress_percent.configure(text="0%")
                self.status_text.set("Generate thất bại.")
                self.generate_button.set_enabled(True)
                messagebox.showerror("Generate thất bại", str(payload))
                keep_polling = False

        if keep_polling:
            self.after(100, self._poll_events)

    def open_output_folder(self) -> None:
        folder = self.generated_file.parent if self.generated_file else Path(self.output_folder.get()).expanduser()
        if not folder.exists():
            messagebox.showwarning("Folder không tồn tại", str(folder))
            return

        if sys.platform == "darwin":
            subprocess.run(["open", str(folder)], check=False)
        elif sys.platform.startswith("win"):
            subprocess.run(["explorer", str(folder)], check=False)
        else:
            subprocess.run(["xdg-open", str(folder)], check=False)

    def _load_config(self) -> dict[str, object]:
        if not self.config_file.exists():
            return {}
        try:
            return json.loads(self.config_file.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            return {}

    def _save_config(self) -> None:
        data = {
            "recent_input_folders": [str(path) for path in self.recent_input_folders],
            "recent_output_folders": [str(path) for path in self.recent_output_folders],
            "include_subfolders": self.include_subfolders.get(),
            "slide_mode_label": self.slide_mode_label.get(),
        }
        try:
            self.config_file.parent.mkdir(parents=True, exist_ok=True)
            self.config_file.write_text(
                json.dumps(data, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        except OSError:
            pass

    def _load_recent_folders(self, key: str) -> list[Path]:
        values = self.config_data.get(key, [])
        if not isinstance(values, list):
            return []

        folders: list[Path] = []
        for value in values:
            if not isinstance(value, str):
                continue
            folder = Path(value).expanduser()
            if folder.exists() and folder.is_dir() and folder not in folders:
                folders.append(folder)
        return folders[:MAX_RECENT_FOLDERS]

    def _remember_input_folder(self, folder: Path) -> None:
        self.recent_input_folders = self._prepend_recent_folder(self.recent_input_folders, folder)

    def _remember_output_folder(self, folder: Path) -> None:
        self.recent_output_folders = self._prepend_recent_folder(self.recent_output_folders, folder)

    def _sync_output_to_input_folder(self, folder: Path) -> None:
        self.output_folder.set(str(folder))
        self._remember_output_folder(folder)

    def _prepend_recent_folder(self, folders: list[Path], folder: Path) -> list[Path]:
        try:
            normalized = folder.expanduser().resolve()
        except OSError:
            normalized = folder.expanduser()

        filtered = [path for path in folders if path != normalized]
        return [normalized, *filtered][:MAX_RECENT_FOLDERS]

    def _initial_input_dir(self) -> Path:
        return self._first_existing_dir(self.recent_input_folders, self._default_input_folder())

    def _initial_output_dir(self) -> Path:
        typed = Path(self.output_folder.get()).expanduser()
        candidates = [typed, *self.recent_output_folders]
        return self._first_existing_dir(candidates, self._initial_input_dir())

    def _first_existing_dir(self, folders: list[Path] | tuple[Path, ...], fallback: Path) -> Path:
        for folder in folders:
            if folder.exists() and folder.is_dir():
                return folder
        if fallback.exists() and fallback.is_dir():
            return fallback
        return Path.home()

    def _initial_input_text(self) -> str:
        folder = self._initial_input_dir()
        if self.recent_input_folders:
            return f"Chưa chọn ảnh | Folder gần nhất: {folder}"
        return "Chưa chọn ảnh"

    def _common_parent(self, paths: list[Path]) -> Path:
        parents = [str(path.parent) for path in paths]
        try:
            return Path(os.path.commonpath(parents)) if parents else self._default_input_folder()
        except ValueError:
            return paths[0].parent

    def _default_input_folder(self) -> Path:
        vingroupway = Path(__file__).resolve().parents[1]
        return vingroupway if vingroupway.exists() else Path.home()

    def _default_output_folder(self) -> Path:
        return self._default_input_folder()

    def _on_close(self) -> None:
        typed_output = Path(self.output_folder.get()).expanduser()
        if typed_output.exists() and typed_output.is_dir():
            self._remember_output_folder(typed_output)
        self._save_config()
        self.destroy()

    @staticmethod
    def _default_file_name() -> str:
        return f"images_to_slides_{datetime.now():%Y%m%d_%H%M%S}.pptx"


if __name__ == "__main__":
    app = ImageToPptxApp()
    app.mainloop()
