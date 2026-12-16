"""Ventana CustomTkinter de herramientas PDF.

Flujo incremental: cada paso que el usuario anade se ejecuta en el acto en un
worker thread (con COM inicializado en Windows), y el PDF resultante se anade
automaticamente a la lista de archivos seleccionables. Esto evita el patron
`$prev`/`stepN` y permite que el usuario navegue los resultados intermedios
como archivos normales (ejemplo: convertir enero.docx -> enero.pdf aparece en
la lista; ahora puede usar enero.pdf como origen del siguiente paso).

La lista de archivos se renderiza de forma aislada en refresh_files_list() y
el historial en render_history() para que en el futuro puedan mostrar
thumbnails sin tocar PdfManager.
"""
from __future__ import annotations

import os
import sys
import threading
from copy import deepcopy
from os import path

from tkinter import filedialog

import customtkinter as ctt
from CTkMessagebox import CTkMessagebox

from Util.LanguageManager import LanguageManager
from Util.ui_theme import (
    DockGenToplevel,
    FONT_FAMILY,
    RADIUS,
    color,
    danger_button,
    panel as themed_panel,
    primary_button,
    secondary_button,
)
from .PdfManager import PdfManager
from .macro import ExecutedPdfStep
from . import win_com

PAGE_SEPARATOR = ","
INTERMEDIATES_SUBDIR = "_intermedios"

_OPS = [
    "convert", "to_word", "images_to_pdf", "extract", "delete", "merge", "reorder",
    "rotate", "add_blank",
]


class PdfWindow(DockGenToplevel):
    def __init__(self, parent, lang: LanguageManager | None = None,
                 output_folder: str | None = None, on_close=None):
        super().__init__(parent)
        self.lang = lang or LanguageManager()
        self._op_labels = {
            op: self.lang.get(f"pdf_op_{op}") for op in _OPS
        }
        self._op_by_label = {
            label: op for op, label in self._op_labels.items()
        }
        self.title(self.lang.get("pdf_tools_title"))
        self.geometry("1120x720")
        self.minsize(960, 620)
        self.configure(fg_color=color("app_bg"))
        self.make_modal()

        self.output_folder = output_folder
        self.on_close = on_close
        self.files: list[str] = []
        self.added_files_set: set[str] = set()
        self._checkbox_state: dict[str, bool] = {}
        self.history: list[tuple[str, str]] = []  # (label, output_path)
        self.executed_steps: list[ExecutedPdfStep] = []
        self.manager = PdfManager()
        self._worker: threading.Thread | None = None
        self._busy = False

        self.grid_columnconfigure(0, weight=0, minsize=330)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self._build_header()
        self._build_files_panel()
        self._build_builder_panel()
        self._build_history_panel()
        self.refresh_files_list()
        self.render_history()

        self.protocol("WM_DELETE_WINDOW", self._on_delete_window)

    # =================== Close handling ===================
    def _on_delete_window(self):
        self.destroy()

    def destroy(self):
        try:
            self.manager.cleanup()
        except Exception:
            pass
        try:
            if self.on_close is not None:
                self.on_close()
        except Exception:
            pass
        super().destroy()

    # =================== HEADER ===================
    def _build_header(self) -> None:
        header = ctt.CTkFrame(master=self, fg_color="transparent")
        header.grid(
            row=0, column=0, columnspan=2, sticky="ew",
            padx=22, pady=(18, 10),
        )
        header.grid_columnconfigure(0, weight=1)
        lbl = ctt.CTkLabel(
            master=header,
            text=self.lang.get("pdf_tools_title"),
            text_color=color("text"),
            font=ctt.CTkFont(
                family=FONT_FAMILY, size=24, weight="bold"
            ),
        )
        lbl.grid(row=0, column=0, sticky="w")
        ctt.CTkLabel(
            master=header,
            text=self.lang.get("pdf_tools_subtitle"),
            text_color=color("muted"),
            font=ctt.CTkFont(family=FONT_FAMILY, size=13),
        ).grid(row=1, column=0, sticky="w", pady=(3, 0))
        macro_btn = ctt.CTkButton(
            master=header,
            text=self.lang.get("open_macros"),
            command=self.open_macros,
            width=110,
            **primary_button(),
        )
        macro_btn.grid(row=0, column=1, rowspan=2, padx=(8, 0), sticky="e")
        out_btn = ctt.CTkButton(
            master=header,
            text=self.lang.get("select_output_folder"),
            command=self.choose_output_folder,
            width=170,
            **secondary_button(),
        )
        out_btn.grid(row=0, column=2, rowspan=2, padx=(8, 0), sticky="e")
        save_btn = ctt.CTkButton(
            master=header,
            text=self.lang.get("save_final_pdf"),
            command=self.save_final_pdf,
            width=150,
            **secondary_button(),
        )
        save_btn.grid(row=0, column=3, rowspan=2, padx=(8, 0), sticky="e")
        self._output_label = ctt.CTkLabel(
            master=header,
            text=self._output_display(),
            anchor="e",
            text_color=color("muted"),
            font=ctt.CTkFont(family=FONT_FAMILY, size=11),
        )
        self._output_label.grid(
            row=2, column=1, columnspan=3, pady=(4, 0), sticky="e"
        )

    def open_macros(self) -> None:
        from .MacroWindow import MacroWindow
        MacroWindow(self, lang=self.lang)

    def _output_display(self) -> str:
        if self.output_folder:
            fld = path.basename(self.output_folder) or self.output_folder
            return fld
        return self.lang.get("no_output_selected")

    def choose_output_folder(self) -> None:
        folder = filedialog.askdirectory(title=self.lang.get("select_output_folder"))
        if folder:
            self.output_folder = folder
            self._output_label.configure(text=self._output_display())

    def _intermediates_folder(self) -> str:
        if not self.output_folder:
            raise RuntimeError("output_folder no seleccionado")
        return os.path.join(self.output_folder, INTERMEDIATES_SUBDIR)

    # =================== FILES (IZQ ARRIBA) ===================
    def _build_files_panel(self) -> None:
        panel_widget = themed_panel(self)
        panel_widget.grid(
            row=1, column=0, sticky="nsew",
            padx=(22, 8), pady=(0, 8),
        )
        panel = panel_widget
        panel.grid_columnconfigure(0, weight=1)
        panel.grid_rowconfigure(1, weight=1)

        ctt.CTkLabel(
            master=panel, text=self.lang.get("files"),
            text_color=color("text"),
            font=ctt.CTkFont(
                family=FONT_FAMILY, size=16, weight="bold"
            ),
        ).grid(row=0, column=0, padx=16, pady=(16, 8), sticky="w")

        self._merge_hint = ctt.CTkLabel(
            master=panel, text=self.lang.get("merge_select_hint"),
            text_color=color("muted"),
            wraplength=285,
            justify="left",
            anchor="w",
            font=ctt.CTkFont(family=FONT_FAMILY, size=11),
        )
        self._merge_hint.grid(row=0, column=0, padx=16, pady=(4, 2),
                              sticky="ew")
        self._merge_hint.grid_remove()

        self._files_listbox = ctt.CTkScrollableFrame(
            master=panel,
            fg_color="transparent",
            corner_radius=0,
        )
        self._files_listbox.grid(
            row=1, column=0, sticky="nsew", padx=10, pady=4
        )
        self._files_listbox.grid_columnconfigure(0, weight=1)

        toolbar = ctt.CTkFrame(master=panel, fg_color="transparent")
        toolbar.grid(row=2, column=0, sticky="ew", padx=4, pady=4)
        toolbar.grid_columnconfigure(0, weight=1)
        toolbar.grid_columnconfigure(1, weight=1)
        ctt.CTkButton(
            master=toolbar, text=self.lang.get("add_file"),
            command=self.add_files,
            **primary_button(),
        ).grid(row=0, column=0, padx=2, sticky="ew")
        ctt.CTkButton(
            master=toolbar, text=self.lang.get("remove_selected_files"),
            command=self.remove_selected_files,
            **danger_button(),
        ).grid(row=0, column=1, padx=2, sticky="ew")

        order_toolbar = ctt.CTkFrame(master=panel, fg_color="transparent")
        order_toolbar.grid(row=3, column=0, sticky="ew", padx=4, pady=(0, 4))
        order_toolbar.grid_columnconfigure(0, weight=1)
        order_toolbar.grid_columnconfigure(1, weight=1)
        self._move_up_btn = ctt.CTkButton(
            master=order_toolbar, text=self.lang.get("move_up"),
            command=self.move_selected_up,
            **secondary_button(),
        )
        self._move_up_btn.grid(row=0, column=0, padx=2, sticky="ew")
        self._move_down_btn = ctt.CTkButton(
            master=order_toolbar, text=self.lang.get("move_down"),
            command=self.move_selected_down,
            **secondary_button(),
        )
        self._move_down_btn.grid(row=0, column=1, padx=2, sticky="ew")
        self._order_toolbar = order_toolbar
        order_toolbar.grid_remove()

    def add_files(self) -> None:
        new = list(
            filedialog.askopenfilenames(
                title=self.lang.get("add_file"),
                filetypes=[(
                    self.lang.get("pdf_supported_files"),
                    ("*.pdf", "*.docx", "*.doc", "*.png", "*.jpg", "*.jpeg",
                     "*.jfif", "*.bmp", "*.gif", "*.tif", "*.tiff", "*.webp"),
                ),
                           (self.lang.get("all_files"), "*.*")],
            parent=self,
            )
        )
        if not new:
            return
        for f in new:
            if f not in self.added_files_set:
                self.added_files_set.add(f)
                self.files.append(f)
                self._checkbox_state.setdefault(f, False)
        self.refresh_files_list()
        self._refresh_source_menu()

    def remove_selected_files(self) -> None:
        keep: list[str] = []
        removed = False
        for f in self.files:
            if self._checkbox_state.get(f, False):
                removed = True
                self._checkbox_state.pop(f, None)
            else:
                keep.append(f)
        self.files = keep
        self.added_files_set = set(self.files)
        if removed:
            self.refresh_files_list()
            self._refresh_source_menu()

    def move_selected_up(self) -> None:
        moved = False
        for i, f in enumerate(self.files):
            if i > 0 and self._checkbox_state.get(f, False) \
                    and not self._checkbox_state.get(self.files[i - 1], False):
                self.files[i - 1], self.files[i] = self.files[i], self.files[i - 1]
                moved = True
        if moved:
            self.refresh_files_list()

    def move_selected_down(self) -> None:
        moved = False
        for i in range(len(self.files) - 2, -1, -1):
            f = self.files[i]
            nxt = self.files[i + 1]
            if self._checkbox_state.get(f, False) \
                    and not self._checkbox_state.get(nxt, False):
                self.files[i + 1], self.files[i] = self.files[i], self.files[i + 1]
                moved = True
        if moved:
            self.refresh_files_list()

    def _selected_files_in_order(self) -> list[str]:
        """Archivos marcados (checkbox True) conservando el orden de `self.files`."""
        return [f for f in self.files if self._checkbox_state.get(f, False)]

    def refresh_files_list(self) -> None:
        """Lista de archivos renderizada de forma aislada.

        Usa `self._checkbox_state` (dict por path) como fuente de verdad para los
        checkboxes, de forma que el estado de seleccion sobrevive a reorders y
        re-renders (necesario para que el orden del merge se conserve al subir/
        bajar filas). Futuro: aqui se pueden anadir thumbnails al lado del
        nombre sin tocar PdfManager.
        """
        for widget in self._files_listbox.winfo_children():
            widget.destroy()
        if not self.files:
            ctt.CTkLabel(
                master=self._files_listbox,
                text=self.lang.get("add_file_first"),
                text_color=color("muted"),
                wraplength=250,
                justify="left",
                font=ctt.CTkFont(family=FONT_FAMILY, size=12),
            ).grid(row=0, column=0, sticky="w", padx=8, pady=14)
            return
        for i, f in enumerate(self.files):
            row = ctt.CTkFrame(
                master=self._files_listbox,
                fg_color=color("surface_alt"),
                corner_radius=RADIUS,
            )
            row.grid(row=i, column=0, sticky="ew", padx=2, pady=3)
            row.grid_columnconfigure(1, weight=1)
            row._path = f
            row._selected = self._checkbox_state.get(f, False)

            chk_var = ctt.BooleanVar(value=self._checkbox_state.get(f, False))
            chk = ctt.CTkCheckBox(
                master=row, text="", variable=chk_var,
                command=lambda r=row, v=chk_var,
                                fp=f: self._on_checkbox_toggle(fp, v.get()),
            )
            chk.grid(row=0, column=0, padx=2, sticky="w")
            ctt.CTkLabel(
                master=row,
                text=path.basename(f),
                anchor="w",
                text_color=color("text"),
                font=ctt.CTkFont(family=FONT_FAMILY, size=12),
            ).grid(row=0, column=1, padx=4, pady=8, sticky="ew")

    def _on_checkbox_toggle(self, file_path: str, value: bool) -> None:
        self._checkbox_state[file_path] = value

    def _refresh_source_menu(self) -> None:
        if not hasattr(self, "_source_menu"):
            return
        opts = self._source_options()
        self._source_menu.configure(values=opts)
        current = self._source_menu.get()
        if current not in opts:
            self._source_menu.set(opts[0] if opts else "")

    def _source_options(self) -> list[str]:
        basename_counts: dict[str, int] = {}
        for file_path in self.files:
            basename = path.basename(file_path)
            basename_counts[basename] = basename_counts.get(basename, 0) + 1

        self._source_path_by_label = {}
        for file_path in self.files:
            basename = path.basename(file_path)
            label = basename
            if basename_counts[basename] > 1:
                label = f"{basename} | {path.dirname(file_path)}"
            self._source_path_by_label[label] = file_path
        return list(self._source_path_by_label)

    def _resolve_source_path(self, label: str) -> str:
        if label in getattr(self, "_source_path_by_label", {}):
            return self._source_path_by_label[label]
        raise ValueError(self.lang.get("file_not_in_list").format(names=label))

    def _find_file_by_basename(self, basename: str) -> str | None:
        for f in self.files:
            if path.basename(f) == basename:
                return f
        return None

    # =================== BUILDER (IZQ ABAJO) ===================
    def _build_builder_panel(self) -> None:
        panel_widget = themed_panel(self)
        panel_widget.grid(
            row=2, column=0, sticky="nsew",
            padx=(22, 8), pady=(0, 22),
        )
        panel = panel_widget
        panel.grid_columnconfigure(1, weight=1)

        ctt.CTkLabel(
            master=panel, text=self.lang.get("step_builder"),
            text_color=color("text"),
            font=ctt.CTkFont(
                family=FONT_FAMILY, size=16, weight="bold"
            ),
        ).grid(
            row=0, column=0, columnspan=2,
            padx=16, pady=(16, 8), sticky="w",
        )

        ctt.CTkLabel(master=panel, text=self.lang.get("operation")).grid(
            row=1, column=0, padx=8, pady=4, sticky="w")
        self._op_menu = ctt.CTkOptionMenu(
            master=panel,
            values=[self._op_labels[op] for op in _OPS],
            command=self._on_op_changed,
            height=36,
            corner_radius=RADIUS,
            fg_color=color("surface_alt"),
            button_color=color("accent"),
            button_hover_color=color("accent_hover"),
            text_color=color("text"),
            font=ctt.CTkFont(family=FONT_FAMILY, size=12),
        )
        self._op_menu.set(self._op_labels["convert"])
        self._op_menu.grid(row=1, column=1, padx=8, pady=4, sticky="ew")

        src_lbl = ctt.CTkLabel(master=panel, text=self.lang.get("source"))
        src_lbl.grid(row=2, column=0, padx=8, pady=4, sticky="w")
        opts = self._source_options()
        self._source_menu = ctt.CTkOptionMenu(
            master=panel,
            values=opts if opts else [],
            height=36,
            corner_radius=RADIUS,
            fg_color=color("surface_alt"),
            button_color=color("accent"),
            button_hover_color=color("accent_hover"),
            text_color=color("text"),
            font=ctt.CTkFont(family=FONT_FAMILY, size=12),
        )
        self._source_menu.set(opts[0] if opts else "")
        self._source_menu.grid(row=2, column=1, padx=8, pady=4, sticky="ew")

        self._src_label = src_lbl

        self._merge_mode_label = ctt.CTkLabel(
            master=panel, text=self.lang.get("merge_mode"),
            text_color="#3a7ebf", wraplength=240, justify="left", anchor="w",
        )
        self._merge_mode_label.grid(row=2, column=0, columnspan=2, padx=8,
                                    pady=4, sticky="ew")
        self._merge_mode_label.grid_remove()

        self._extra_label = ctt.CTkLabel(master=panel, text=self.lang.get("extra_files"))
        self._extra_label.grid(row=3, column=0, padx=8, pady=4, sticky="w")
        self._extra_entry = ctt.CTkEntry(
            master=panel,
            placeholder_text="filename.pdf, otro.pdf",
            height=36,
            corner_radius=RADIUS,
            fg_color=color("surface_alt"),
            border_color=color("border"),
        )
        self._extra_entry.grid(row=3, column=1, padx=8, pady=4, sticky="ew")
        self._extra_info = ctt.CTkLabel(
            master=panel, text=self.lang.get("extra_files_hint"),
            text_color="gray", wraplength=200, justify="left",
        )
        self._extra_info.grid(row=4, column=0, columnspan=2, padx=8, pady=(0, 4),
                              sticky="ew")

        self._pages_label = ctt.CTkLabel(master=panel, text=self.lang.get("pages"))
        self._pages_label.grid(row=5, column=0, padx=8, pady=4, sticky="w")
        self._pages_entry = ctt.CTkEntry(
            master=panel,
            placeholder_text="1, 3, 5  (1-based)",
            height=36,
            corner_radius=RADIUS,
            fg_color=color("surface_alt"),
            border_color=color("border"),
        )
        self._pages_entry.grid(row=5, column=1, padx=8, pady=4, sticky="ew")

        self._rot_label = ctt.CTkLabel(master=panel, text=self.lang.get("rotation"))
        self._rot_label.grid(row=6, column=0, padx=8, pady=4, sticky="w")
        self._rot_menu = ctt.CTkOptionMenu(
            master=panel,
            values=["90", "180", "270"],
            height=36,
            corner_radius=RADIUS,
            fg_color=color("surface_alt"),
            button_color=color("accent"),
            button_hover_color=color("accent_hover"),
            text_color=color("text"),
            font=ctt.CTkFont(family=FONT_FAMILY, size=12),
        )
        self._rot_menu.set("90")
        self._rot_menu.grid(row=6, column=1, padx=8, pady=4, sticky="ew")

        self._param_widgets = [
            (self._extra_label, self._extra_entry, self._extra_info),
            (self._pages_label, self._pages_entry, None),
            (self._rot_label, self._rot_menu, None),
        ]
        self._on_op_changed("convert")

        self._run_btn = ctt.CTkButton(
            master=panel, text=self.lang.get("run_step"),
            command=self.run_step,
            **primary_button(),
        )
        self._run_btn.grid(row=7, column=0, columnspan=2,
                           padx=16, pady=(10, 16), sticky="ew")

    def _on_op_changed(self, selected_op: str) -> None:
        op = self._op_by_label.get(selected_op, selected_op)
        extra, pages, rot = self._param_widgets
        is_merge = op == "merge"
        is_image_conversion = op == "images_to_pdf"
        uses_checked_files = is_merge or is_image_conversion
        # En merge el origen/extras ya no van por dropdown/texto: se usa la lista
        # de archivos con checkboxes + botones Subir/Bajar. Ocultamos ese bloque
        # y mostramos el aviso de merge mode.
        self._toggle(extra, False)
        src_state = "disabled" if uses_checked_files else "normal"
        try:
            self._src_label.configure(state=src_state)
            self._source_menu.configure(state=src_state)
            if uses_checked_files:
                self._src_label.grid_remove()
                self._source_menu.grid_remove()
                self._merge_mode_label.configure(
                    text=self.lang.get(
                        "images_to_pdf_mode" if is_image_conversion else "merge_mode"
                    )
                )
                self._merge_mode_label.grid()
            else:
                self._src_label.grid()
                self._source_menu.grid()
                self._merge_mode_label.grid_remove()
        except Exception:
            pass
        # Botones Subir/Bajar + hint solo utiles en merge.
        try:
            if hasattr(self, "_order_toolbar"):
                if uses_checked_files:
                    self._merge_hint.configure(
                        text=self.lang.get(
                            "images_to_pdf_select_hint"
                            if is_image_conversion else "merge_select_hint"
                        )
                    )
                    self._order_toolbar.grid()
                    self._merge_hint.grid()
                else:
                    self._order_toolbar.grid_remove()
                    self._merge_hint.grid_remove()
        except Exception:
            pass
        self._toggle(pages, op in ("extract", "delete", "reorder", "rotate"))
        self._toggle(rot, op == "rotate")

    @staticmethod
    def _toggle(triple: tuple, on: bool) -> None:
        label, widget, extra = triple
        try:
            widgets = [label, widget]
            if extra is not None:
                widgets.append(extra)
            for item in widgets:
                if on:
                    item.grid()
                else:
                    item.grid_remove()
        except Exception:
            pass

    def _parse_pages_1based(self, text: str) -> list[int]:
        parts = [p.strip() for p in text.split(PAGE_SEPARATOR) if p.strip()]
        pages = [int(p) for p in parts]
        if not pages or any(page <= 0 for page in pages):
            raise ValueError("Las páginas deben empezar en 1")
        return [page - 1 for page in pages]

    def run_step(self) -> None:
        if self._busy:
            return
        if not self.output_folder:
            CTkMessagebox(
                title="Error", message=self.lang.get("no_output_selected"),
                icon="cancel", option_1="OK",
            )
            return
        if not self.files:
            CTkMessagebox(
                title="Error", message=self.lang.get("add_file_first"),
                icon="cancel", option_1="OK",
            )
            return
        op = self._op_by_label.get(self._op_menu.get(), self._op_menu.get())
        source = ""
        if op not in ("merge", "images_to_pdf"):
            try:
                source = self._resolve_source_path(self._source_menu.get())
            except ValueError as e:
                CTkMessagebox(title="Error", message=str(e), icon="cancel", option_1="OK")
                return
            if op != "convert" and not source.lower().endswith(".pdf"):
                CTkMessagebox(
                    title="Error",
                    message=self.lang.get("source_must_be_pdf").format(op=op),
                    icon="cancel", option_1="OK",
                )
                return
            if op == "convert":
                if not self.manager.is_convertible_source(source):
                    CTkMessagebox(
                        title="Error",
                        message=self.lang.get("unsupported_conversion_source"),
                        icon="cancel", option_1="OK",
                    )
                    return
                if (self.manager.is_word_source(source)
                        and not self.manager.pdf_engine_available()):
                    CTkMessagebox(
                        title="Error",
                        message=self.lang.get(
                            "no_word" if sys.platform == "win32" else "no_libreoffice"
                        ),
                        icon="cancel", option_1="OK",
                    )
                    return

        params: dict = {}
        try:
            if op == "merge":
                # Merge ordenado: toma los archivos marcados (checkbox) en el
                # orden actual de la lista (modificable con Subir/Bajar). Minimo 2.
                selected = self._selected_files_in_order()
                if len(selected) < 2:
                    CTkMessagebox(
                        title="Error",
                        message=self.lang.get("merge_min_two"),
                        icon="cancel", option_1="OK",
                    )
                    return
                # source sera el primero; el resto va como extra_files
                # (execute_step invoca merge_pdfs([source, *extra_files], out)).
                source = selected[0]
                params["extra_files"] = selected[1:]
                # Validar que todos sean PDFs (merge no convierte).
                for p in selected:
                    if not p.lower().endswith(".pdf"):
                        CTkMessagebox(
                            title="Error",
                            message=self.lang.get("source_must_be_pdf").format(op=op),
                            icon="cancel", option_1="OK",
                        )
                        return
            elif op == "images_to_pdf":
                selected = self._selected_files_in_order()
                if not selected:
                    CTkMessagebox(
                        title="Error",
                        message=self.lang.get("images_to_pdf_min_one"),
                        icon="cancel", option_1="OK",
                    )
                    return
                if any(not self.manager.is_image_source(item) for item in selected):
                    CTkMessagebox(
                        title="Error",
                        message=self.lang.get("images_to_pdf_only_images"),
                        icon="cancel", option_1="OK",
                    )
                    return
                source = selected[0]
                params["extra_files"] = selected[1:]
            elif op in ("extract", "delete", "reorder", "rotate"):
                pages_text = self._pages_entry.get().strip()
                if not pages_text:
                    CTkMessagebox(
                        title="Error",
                        message=self.lang.get("invalid_pages"),
                        icon="cancel", option_1="OK",
                    )
                    return
                parsed_pages = self._parse_pages_1based(pages_text)
                if op == "reorder":
                    params["new_order"] = parsed_pages
                else:
                    params["pages"] = parsed_pages
            if op == "rotate":
                params["rotation"] = int(self._rot_menu.get())
        except ValueError:
            CTkMessagebox(
                title="Error", message=self.lang.get("invalid_pages"),
                icon="cancel", option_1="OK",
            )
            return

        self._set_busy(True)
        self._worker = threading.Thread(
            target=self._worker_run, args=(op, source, params), daemon=True,
        )
        self._worker.start()

    def _set_busy(self, busy: bool) -> None:
        self._busy = busy
        state = "disabled" if busy else "normal"
        try:
            self._run_btn.configure(
                text=self.lang.get("processing") if busy else self.lang.get("run_step"),
                state=state,
            )
        except Exception:
            pass

    def _worker_run(self, op: str, source: str, params: dict) -> None:
        """Worker thread: inicializa COM en Windows, ejecuta el paso, reporta via after."""
        if sys.platform == "win32":
            import pythoncom
            pythoncom.CoInitialize()
        try:
            out_path = self.manager.execute_step(
                op, source, params, self._intermediates_folder(),
            )
            label = self.manager.build_output_name(op, source, params, params.get("extra_files", []))
        except Exception as e:
            self.after(0, lambda exc=e: self._on_step_error(exc))
            return
        finally:
            if sys.platform == "win32":
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
        self.after(
            0,
            lambda: self._on_step_done(
                label, out_path, op, source, deepcopy(params)
            ),
        )

    def _on_step_done(
        self, label: str, out_path: str, op: str, source: str, params: dict
    ) -> None:
        basename = os.path.basename(out_path)
        if out_path not in self.added_files_set:
            self.added_files_set.add(out_path)
            self.files.append(out_path)
            self.refresh_files_list()
            self._refresh_source_menu()
        self.history.append((label, out_path))
        self.executed_steps.append(
            ExecutedPdfStep(op, source, params, out_path)
        )
        self.render_history()
        self._set_busy(False)
        CTkMessagebox(
            title="Success",
            message=self.lang.get("step_done").format(name=basename),
            icon="check", option_1="OK",
        )

    def _on_step_error(self, exc: Exception) -> None:
        self._set_busy(False)
        if isinstance(exc, win_com.NoWordInstalledError):
            msg = self.lang.get("no_word")
        elif isinstance(exc, win_com.ConvertError):
            msg = self.lang.get("convert_failed").format(error=exc)
        else:
            msg = self.lang.get("convert_failed").format(error=exc)
        CTkMessagebox(title="Error", message=msg, icon="cancel", option_1="OK")

    # =================== HISTORIAL (DERECHA) ===================
    def _build_history_panel(self) -> None:
        panel_widget = themed_panel(self)
        panel_widget.grid(
            row=1, column=1, rowspan=2, sticky="nsew",
            padx=(8, 22), pady=(0, 22),
        )
        panel = panel_widget
        panel.grid_columnconfigure(1, weight=1)
        panel.grid_rowconfigure(1, weight=1)

        ctt.CTkLabel(
            master=panel, text=self.lang.get("history"),
            text_color=color("text"),
            font=ctt.CTkFont(
                family=FONT_FAMILY, size=16, weight="bold"
            ),
        ).grid(
            row=0, column=0, columnspan=2,
            padx=18, pady=(18, 10), sticky="w",
        )
        ctt.CTkButton(
            master=panel, text=self.lang.get("clear_history"),
            command=self.clear_history, width=110,
            **secondary_button(),
        ).grid(row=0, column=2, padx=18, pady=(12, 8), sticky="e")

        self._history_frame = ctt.CTkScrollableFrame(
            master=panel,
            fg_color="transparent",
            corner_radius=0,
        )
        self._history_frame.grid(row=1, column=0, columnspan=3,
                                 sticky="nsew", padx=12, pady=(0, 12))
        self._history_frame.grid_columnconfigure(0, weight=1)

    def render_history(self) -> None:
        """Historial textual de pasos ejecutados. Renderizado aislado para
        escalabilidad futura (aqui se podrian anadir previews)."""
        for widget in self._history_frame.winfo_children():
            widget.destroy()
        if not self.history:
            ctt.CTkLabel(
                master=self._history_frame,
                text=self.lang.get("no_history"),
                text_color=color("muted"),
                wraplength=520,
                justify="left",
                font=ctt.CTkFont(family=FONT_FAMILY, size=13),
            ).grid(row=0, column=0, sticky="w", padx=8, pady=12)
            return
        for i, (label, out_path) in enumerate(self.history):
            row = ctt.CTkFrame(
                master=self._history_frame,
                fg_color=color("surface_alt"),
                corner_radius=RADIUS,
            )
            row.grid(row=i, column=0, sticky="ew", padx=2, pady=4)
            row.grid_columnconfigure(1, weight=1)
            ctt.CTkLabel(
                master=row,
                text=str(i + 1),
                width=28,
                anchor="w",
                text_color=color("accent"),
                font=ctt.CTkFont(
                    family=FONT_FAMILY, size=12, weight="bold"
                ),
            ).grid(row=0, column=0, padx=(12, 4), pady=10, sticky="w")
            ctt.CTkLabel(
                master=row,
                text=label,
                anchor="w",
                text_color=color("text"),
                font=ctt.CTkFont(family=FONT_FAMILY, size=12),
            ).grid(row=0, column=1, padx=2, sticky="ew")
            ctt.CTkLabel(
                master=row, text=path.basename(out_path),
                text_color=color("muted"), anchor="w",
                font=ctt.CTkFont(family=FONT_FAMILY, size=11),
            ).grid(row=0, column=2, padx=(6, 12), sticky="e")

    def clear_history(self) -> None:
        self.history.clear()
        self.executed_steps.clear()
        self.render_history()

    def add_macro_result(self, macro, final_path: str, produced: list[str]) -> None:
        if final_path not in self.added_files_set:
            self.added_files_set.add(final_path)
            self.files.append(final_path)
            self._checkbox_state.setdefault(final_path, False)
            self.refresh_files_list()
            self._refresh_source_menu()
        self.history.append((macro.name, final_path))
        self.render_history()

    # =================== SAVE FINAL ===================
    def save_final_pdf(self) -> None:
        if not self.output_folder:
            CTkMessagebox(
                title="Error", message=self.lang.get("no_output_selected"),
                icon="cancel", option_1="OK",
            )
            return
        if not self.files:
            CTkMessagebox(
                title="Error", message=self.lang.get("add_file_first"),
                icon="cancel", option_1="OK",
            )
            return

        # Preguntar al usuario que archivo de la lista quiere guardar como final.
        choice = ctt.CTkInputDialog(
            title=self.lang.get("save_final_pdf"),
            text=self.lang.get("save_final_pdf_prompt"),
        )
        chosen = choice.get_input()
        if chosen is None:
            return

        target = None
        for name in (chosen.strip(),):
            target = self._find_file_by_basename(name)
            if target is None and name and "." not in name:
                target = self._find_file_by_basename(name + ".pdf")
            if target:
                break
        if target is None:
            CTkMessagebox(
                title="Error",
                message=self.lang.get("file_not_in_list").format(names=chosen),
                icon="cancel", option_1="OK",
            )
            return

        target = os.path.abspath(target)
        output_folder = os.path.abspath(self.output_folder)
        final_name = os.path.basename(target)
        if os.path.dirname(target) == output_folder:
            CTkMessagebox(
                title="Success",
                message=self.lang.get("already_final").format(path=target),
                icon="check", option_1="OK",
            )
            return
        final_path = os.path.join(output_folder, final_name)
        if os.path.exists(final_path):
            base, extension = os.path.splitext(final_path)
            suffix = 2
            while os.path.exists(f"{base}_{suffix}{extension}"):
                suffix += 1
            final_path = f"{base}_{suffix}{extension}"

        import shutil
        try:
            shutil.copy2(target, final_path)
        except OSError as e:
            CTkMessagebox(
                title="Error",
                message=self.lang.get("convert_failed").format(error=e),
                icon="cancel", option_1="OK",
            )
            return

        CTkMessagebox(
            title="Success",
            message=self.lang.get("final_saved").format(path=final_path),
            icon="check", option_1="OK",
        )
