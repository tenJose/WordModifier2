from __future__ import annotations

import os
import sys
import threading
from pathlib import Path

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
    panel,
    primary_button,
    secondary_button,
)
from .macro import (
    MACRO_FILE_EXTENSION,
    MacroError,
    MacroRecorder,
    MacroRunner,
    MacroStore,
    PdfMacro,
)


class MacroWindow(DockGenToplevel):
    def __init__(self, parent, lang: LanguageManager | None = None):
        super().__init__(parent)
        self.parent_pdf = parent
        self.lang = lang or LanguageManager()
        self.store = MacroStore()
        self.macros: list[PdfMacro] = []
        self._macro_by_label: dict[str, PdfMacro] = {}
        self._input_entries: dict[str, ctt.CTkEntry] = {}
        self._busy = False
        self._runner: MacroRunner | None = None

        self.title(self.lang.get("macros_title"))
        self.geometry("940x650")
        self.minsize(820, 580)
        self.configure(fg_color=color("app_bg"))
        self.grid_columnconfigure(0, minsize=300)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)
        self.make_modal(parent)

        self._build_header()
        self._build_library()
        self._build_execution()
        self._reload_macros()

    def _build_header(self):
        header = ctt.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, columnspan=2, sticky="ew", padx=24, pady=(20, 12))
        header.grid_columnconfigure(0, weight=1)
        ctt.CTkLabel(
            header,
            text=self.lang.get("macros_title"),
            text_color=color("text"),
            font=ctt.CTkFont(family=FONT_FAMILY, size=24, weight="bold"),
        ).grid(row=0, column=0, sticky="w")
        ctt.CTkLabel(
            header,
            text=self.lang.get("macros_subtitle"),
            text_color=color("muted"),
            font=ctt.CTkFont(family=FONT_FAMILY, size=13),
        ).grid(row=1, column=0, sticky="w", pady=(3, 0))
        ctt.CTkButton(
            header,
            text=self.lang.get("close"),
            command=self.destroy,
            width=96,
            **secondary_button(),
        ).grid(row=0, column=1, rowspan=2, sticky="e")

    def _build_library(self):
        library = panel(self)
        library.grid(row=1, column=0, sticky="nsew", padx=(24, 8), pady=(0, 24))
        library.grid_columnconfigure(0, weight=1)
        library.grid_rowconfigure(4, weight=1)

        ctt.CTkLabel(
            library,
            text=self.lang.get("macro_library"),
            text_color=color("text"),
            font=ctt.CTkFont(family=FONT_FAMILY, size=16, weight="bold"),
        ).grid(row=0, column=0, sticky="w", padx=18, pady=(18, 8))

        self._macro_menu = ctt.CTkOptionMenu(
            library,
            values=[],
            command=self._on_macro_selected,
            height=38,
            corner_radius=RADIUS,
            fg_color=color("surface_alt"),
            button_color=color("accent"),
            button_hover_color=color("accent_hover"),
            text_color=color("text"),
            font=ctt.CTkFont(family=FONT_FAMILY, size=13),
        )
        self._macro_menu.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 10))

        actions = ctt.CTkFrame(library, fg_color="transparent")
        actions.grid(row=2, column=0, sticky="ew", padx=18)
        actions.grid_columnconfigure((0, 1), weight=1)
        ctt.CTkButton(
            actions,
            text=self.lang.get("import_macro"),
            command=self.import_macro,
            **secondary_button(),
        ).grid(row=0, column=0, sticky="ew", padx=(0, 4))
        ctt.CTkButton(
            actions,
            text=self.lang.get("export_macro"),
            command=self.export_macro,
            **secondary_button(),
        ).grid(row=0, column=1, sticky="ew", padx=(4, 0))

        ctt.CTkLabel(
            library,
            text=self.lang.get("recording_help"),
            text_color=color("muted"),
            wraplength=245,
            justify="left",
            anchor="w",
            font=ctt.CTkFont(family=FONT_FAMILY, size=12),
        ).grid(row=3, column=0, sticky="ew", padx=18, pady=(20, 8))

        bottom = ctt.CTkFrame(library, fg_color="transparent")
        bottom.grid(row=5, column=0, sticky="ew", padx=18, pady=(10, 18))
        bottom.grid_columnconfigure(0, weight=1)
        ctt.CTkButton(
            bottom,
            text=self.lang.get("record_history"),
            command=self.record_history,
            **primary_button(),
        ).grid(row=0, column=0, sticky="ew")
        self._delete_btn = ctt.CTkButton(
            bottom,
            text=self.lang.get("delete_macro"),
            command=self.delete_macro,
            **danger_button(),
        )
        self._delete_btn.grid(row=1, column=0, sticky="ew", pady=(8, 0))

    def _build_execution(self):
        execution = panel(self)
        execution.grid(row=1, column=1, sticky="nsew", padx=(8, 24), pady=(0, 24))
        execution.grid_columnconfigure(0, weight=1)
        execution.grid_rowconfigure(3, weight=1)

        self._macro_title = ctt.CTkLabel(
            execution,
            text="",
            text_color=color("text"),
            anchor="w",
            font=ctt.CTkFont(family=FONT_FAMILY, size=20, weight="bold"),
        )
        self._macro_title.grid(row=0, column=0, sticky="ew", padx=22, pady=(20, 4))
        self._macro_description = ctt.CTkLabel(
            execution,
            text="",
            text_color=color("muted"),
            anchor="w",
            justify="left",
            wraplength=520,
            font=ctt.CTkFont(family=FONT_FAMILY, size=13),
        )
        self._macro_description.grid(row=1, column=0, sticky="ew", padx=22)

        self._inputs_frame = ctt.CTkScrollableFrame(
            execution,
            fg_color="transparent",
            corner_radius=0,
        )
        self._inputs_frame.grid(row=3, column=0, sticky="nsew", padx=18, pady=14)
        self._inputs_frame.grid_columnconfigure(0, weight=1)

        output = ctt.CTkFrame(execution, fg_color="transparent")
        output.grid(row=4, column=0, sticky="ew", padx=22, pady=(0, 10))
        output.grid_columnconfigure(0, weight=1)
        ctt.CTkLabel(
            output,
            text=self.lang.get("final_file_name"),
            text_color=color("text"),
            anchor="w",
            font=ctt.CTkFont(family=FONT_FAMILY, size=12, weight="bold"),
        ).grid(row=0, column=0, sticky="w", pady=(0, 5))
        self._output_entry = ctt.CTkEntry(
            output,
            height=38,
            corner_radius=RADIUS,
            fg_color=color("surface_alt"),
            border_color=color("border"),
            text_color=color("text"),
        )
        self._output_entry.grid(row=1, column=0, sticky="ew")

        self._status_label = ctt.CTkLabel(
            execution,
            text=self.lang.get("macro_ready"),
            text_color=color("muted"),
            anchor="w",
            font=ctt.CTkFont(family=FONT_FAMILY, size=12),
        )
        self._status_label.grid(row=5, column=0, sticky="ew", padx=22)
        self._run_btn = ctt.CTkButton(
            execution,
            text=self.lang.get("run_macro"),
            command=self.run_macro,
            **primary_button(),
        )
        self._run_btn.grid(row=6, column=0, sticky="ew", padx=22, pady=(10, 20))

    def _reload_macros(self, select_id: str | None = None):
        self.macros = self.store.list_macros()
        self._macro_by_label = {}
        labels = []
        for macro in self.macros:
            label = macro.name
            if macro.builtin:
                label = f"{label} ({self.lang.get('included')})"
            labels.append(label)
            self._macro_by_label[label] = macro
        self._macro_menu.configure(values=labels)
        selected_label = labels[0] if labels else ""
        if select_id:
            selected_label = next(
                (
                    label for label, macro in self._macro_by_label.items()
                    if macro.macro_id == select_id
                ),
                selected_label,
            )
        self._macro_menu.set(selected_label)
        if selected_label:
            self._render_macro(self._macro_by_label[selected_label])

    def _on_macro_selected(self, label):
        macro = self._macro_by_label.get(label)
        if macro:
            self._render_macro(macro)

    def _selected_macro(self) -> PdfMacro | None:
        return self._macro_by_label.get(self._macro_menu.get())

    def _render_macro(self, macro: PdfMacro):
        self._macro_title.configure(text=macro.name)
        self._macro_description.configure(text=macro.description)
        self._delete_btn.configure(state="disabled" if macro.builtin else "normal")
        for child in self._inputs_frame.winfo_children():
            child.destroy()
        self._input_entries.clear()

        for row_index, macro_input in enumerate(macro.inputs):
            block = ctt.CTkFrame(
                self._inputs_frame,
                fg_color=color("surface_alt"),
                corner_radius=RADIUS,
            )
            block.grid(row=row_index, column=0, sticky="ew", pady=5)
            block.grid_columnconfigure(0, weight=1)
            ctt.CTkLabel(
                block,
                text=macro_input.label,
                text_color=color("text"),
                anchor="w",
                font=ctt.CTkFont(family=FONT_FAMILY, size=13, weight="bold"),
            ).grid(row=0, column=0, sticky="w", padx=14, pady=(12, 2))
            ctt.CTkLabel(
                block,
                text=macro_input.description,
                text_color=color("muted"),
                anchor="w",
                justify="left",
                wraplength=430,
                font=ctt.CTkFont(family=FONT_FAMILY, size=11),
            ).grid(row=1, column=0, columnspan=2, sticky="ew", padx=14)
            entry = ctt.CTkEntry(
                block,
                height=36,
                corner_radius=RADIUS,
                fg_color=color("surface"),
                border_color=color("border"),
                text_color=color("text"),
            )
            entry.grid(row=2, column=0, sticky="ew", padx=(14, 6), pady=(8, 12))
            ctt.CTkButton(
                block,
                text=self.lang.get("browse"),
                width=90,
                command=lambda item=macro_input, target=entry:
                    self._choose_input(item, target),
                **secondary_button(),
            ).grid(row=2, column=1, padx=(0, 14), pady=(8, 12))
            self._input_entries[macro_input.input_id] = entry

        self._output_entry.delete(0, "end")
        self._output_entry.insert(0, macro.default_output_name)
        self._status_label.configure(text=self.lang.get("macro_ready"))

    def _choose_input(self, macro_input, entry):
        patterns = tuple(f"*{extension}" for extension in macro_input.extensions)
        file_path = filedialog.askopenfilename(
            parent=self,
            title=macro_input.label,
            filetypes=[(macro_input.label, patterns), ("All Files", "*.*")],
        )
        if file_path:
            entry.delete(0, "end")
            entry.insert(0, file_path)

    def run_macro(self):
        if self._busy:
            return
        macro = self._selected_macro()
        if macro is None:
            return
        if not self.parent_pdf.output_folder:
            self.parent_pdf.choose_output_folder()
        if not self.parent_pdf.output_folder:
            return

        inputs = {
            input_id: entry.get().strip()
            for input_id, entry in self._input_entries.items()
        }
        output_name = self._output_entry.get().strip() or macro.default_output_name
        if not output_name.lower().endswith(".pdf"):
            output_name += ".pdf"
        final_output = os.path.join(self.parent_pdf.output_folder, output_name)
        self._set_busy(True)
        thread = threading.Thread(
            target=self._run_worker,
            args=(macro, inputs, final_output),
            daemon=True,
        )
        thread.start()

    def _run_worker(self, macro, inputs, final_output):
        if sys.platform == "win32":
            import pythoncom
            pythoncom.CoInitialize()
        self._runner = MacroRunner(
            manager=self.parent_pdf.manager,
            work_dir=self.parent_pdf._intermediates_folder(),
        )
        try:
            final_path, produced = self._runner.run(
                macro,
                inputs,
                final_output,
                progress=lambda current, total, step: self.after(
                    0,
                    lambda c=current, t=total, s=step:
                    self._show_progress(c, t, s),
                ),
            )
        except Exception as error:
            self.after(0, lambda exc=error: self._on_error(exc))
            return
        finally:
            if sys.platform == "win32":
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
        self.after(
            0,
            lambda: self._on_done(macro, final_path, produced),
        )

    def _show_progress(self, current, total, step):
        label = step.label or step.op
        self._status_label.configure(
            text=self.lang.get("macro_progress").format(
                current=current, total=total, step=label
            )
        )

    def _on_done(self, macro, final_path, produced):
        self._set_busy(False)
        self._status_label.configure(
            text=self.lang.get("macro_completed").format(path=final_path),
            text_color=color("success"),
        )
        self.parent_pdf.add_macro_result(macro, final_path, produced)
        CTkMessagebox(
            title=self.lang.get("success"),
            message=self.lang.get("macro_completed").format(path=final_path),
            icon="check",
            option_1="OK",
        )

    def _on_error(self, error):
        self._set_busy(False)
        self._status_label.configure(
            text=str(error),
            text_color=color("danger"),
        )
        CTkMessagebox(
            title=self.lang.get("error"),
            message=self.lang.get("macro_failed").format(error=error),
            icon="cancel",
            option_1="OK",
        )

    def _set_busy(self, busy):
        self._busy = busy
        self._run_btn.configure(
            state="disabled" if busy else "normal",
            text=self.lang.get("processing") if busy else self.lang.get("run_macro"),
        )
        if not busy:
            self._status_label.configure(text_color=color("muted"))

    def record_history(self):
        name_dialog = ctt.CTkInputDialog(
            title=self.lang.get("record_history"),
            text=self.lang.get("macro_name_prompt"),
        )
        name = name_dialog.get_input()
        if not name or not name.strip():
            return
        try:
            macro = MacroRecorder.from_executions(
                name.strip(), self.parent_pdf.executed_steps
            )
            self.store.save(macro)
        except MacroError as error:
            self._on_error(error)
            return
        self._reload_macros(select_id=macro.macro_id)

    def import_macro(self):
        source = filedialog.askopenfilename(
            parent=self,
            title=self.lang.get("import_macro"),
            filetypes=[
                ("DockGen Macro", f"*{MACRO_FILE_EXTENSION}"),
                ("JSON", "*.json"),
            ],
        )
        if not source:
            return
        try:
            macro = self.store.import_file(source)
        except (OSError, ValueError, MacroError) as error:
            self._on_error(error)
            return
        self._reload_macros(select_id=macro.macro_id)

    def export_macro(self):
        macro = self._selected_macro()
        if macro is None:
            return
        destination = filedialog.asksaveasfilename(
            parent=self,
            title=self.lang.get("export_macro"),
            initialfile=f"{macro.macro_id}{MACRO_FILE_EXTENSION}",
            defaultextension=MACRO_FILE_EXTENSION,
            filetypes=[("DockGen Macro", f"*{MACRO_FILE_EXTENSION}")],
        )
        if not destination:
            return
        try:
            exported = self.store.export(macro, destination)
        except (OSError, MacroError) as error:
            self._on_error(error)
            return
        CTkMessagebox(
            title=self.lang.get("success"),
            message=self.lang.get("macro_exported").format(path=exported),
            icon="check",
            option_1="OK",
        )

    def delete_macro(self):
        macro = self._selected_macro()
        if macro is None or macro.builtin:
            return
        confirm = CTkMessagebox(
            title=self.lang.get("delete_macro"),
            message=self.lang.get("delete_macro_confirm").format(name=macro.name),
            icon="warning",
            option_1=self.lang.get("yes"),
            option_2=self.lang.get("no"),
        )
        if confirm.get() != self.lang.get("yes"):
            return
        try:
            self.store.delete(macro.macro_id)
        except (OSError, MacroError) as error:
            self._on_error(error)
            return
        self._reload_macros()
