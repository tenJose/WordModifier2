import tkinter as tk
from tkinter import PhotoImage
from tkinter import Spinbox
from tkinter import filedialog
import queue
import threading

import customtkinter as ctt
from CTkMessagebox import CTkMessagebox
from Util.DataProcess import DataProcess
from Util.TableSelector import SheetSelector, TableSelector
from Util.data_import import DataImportError
from os import path
import pandas as pd
from PIL import Image
from tksheet import Sheet
from Util.LanguageManager import LanguageManager
from Util.FileManager import FileManager
from Util.recent_values import RecentValues
from Util.template_scan import (
    CHOICE,
    TemplateField,
    column_name,
    form_fields,
    missing_fields,
    plan_columns,
    read_headers,
    read_links,
    save_fields,
    scan_templates,
)
from Util.ui_theme import (
    DockGenToplevel,
    FONT_FAMILY,
    RADIUS,
    color,
    current_color,
    danger_button,
    panel as themed_panel,
    primary_button,
    secondary_button,
)

class MyApp:
    assets_path = path.abspath(path.join(path.dirname(__file__),'..', "assets"))
    markers = []
    data: pd.DataFrame = pd.DataFrame()

    def __init__(self, root):
        self.root = root
        self.root.title("DockGen")
        self.root.minsize(980, 620)
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        window_width = min(1180, max(980, screen_width - 40))
        window_height = min(720, max(620, screen_height - 80))
        x_position = max(0, (screen_width - window_width) // 2)
        y_position = max(0, (screen_height - window_height) // 2)
        self.root.geometry(
            f"{window_width}x{window_height}+{x_position}+{y_position}"
        )
        self.root.resizable(True, True)
        self.root.configure(fg_color=color("app_bg"))
        self.doc_path = None
        self.doc_paths = []
        self.output_folder = None
        self.root.grid_columnconfigure(0, weight=0, minsize=370)
        self.root.grid_columnconfigure(1, weight=1)
        self.root.grid_rowconfigure(1, weight=1)
        self.markers = []
        self.marker_rules = {}
        self.column_links = {}
        self.data_path = None
        self.data_sheet = None
        self.data = pd.DataFrame()
        self.records_sheet = None
        self._generation_active = False
        self._generation_thread = None
        self._generation_queue = queue.Queue()
        self.lang = LanguageManager()

        self.header_frame = ctt.CTkFrame(
            master=self.root, fg_color="transparent"
        )
        self.left_frame = ctt.CTkFrame(
            master=self.root, fg_color="transparent"
        )
        self.template_section_frame = themed_panel(self.left_frame)
        self.markers_section_frame = themed_panel(self.left_frame)
        self.markers_frame = ctt.CTkScrollableFrame(
            master=self.markers_section_frame,
            fg_color="transparent",
            corner_radius=0,
            height=130,
        )
        self.data_frame = themed_panel(self.left_frame)
        self.extract_from_markers_checkbox = ctt.CTkCheckBox(
            master=self.data_frame, text="", command=lambda: ()
        )
        self.records_section_frame = themed_panel(self.root)
        self.record_controll_frame = ctt.CTkFrame(
            master=self.records_section_frame, fg_color="transparent"
        )
        self.records_frame = ctt.CTkFrame(
            master=self.records_section_frame, fg_color="transparent"
        )
        self.records_section_frame.columnconfigure(0, weight=1)
        self.records_section_frame.rowconfigure(1, weight=1)
        self.create_widgets()
        self.update_markers_grid()
        self.update_record_table()

    def create_widgets(self):
        header_label = ctt.CTkLabel(
            master=self.header_frame,
            text="DockGen",
            text_color=color("text"),
            font=ctt.CTkFont(
                family=FONT_FAMILY, size=26, weight="bold"
            ),
        )
        header_subtitle = ctt.CTkLabel(
            master=self.header_frame,
            text=self.lang.get("app_subtitle"),
            text_color=color("muted"),
            font=ctt.CTkFont(family=FONT_FAMILY, size=13),
        )
        unlock_doc_button = ctt.CTkButton(
            master=self.header_frame,
            text=self.lang.get("unlock_document"),
            command=self.unlock_document,
            width=170,
            **secondary_button(),
        )
        self.generate_docs_button = ctt.CTkButton(
            master=self.header_frame,
            text=self.lang.get("generate_documents"),
            command=self.generate_documents,
            width=170,
            **primary_button(),
        )
        pdf_tools_button = ctt.CTkButton(
            master=self.header_frame,
            text=self.lang.get("pdf_tools"),
            command=self.open_pdf_window,
            width=150,
            **secondary_button(),
        )
        self.header_frame.grid_columnconfigure(0, weight=1)
        header_label.grid(row=0, column=0, sticky="sw")
        header_subtitle.grid(row=1, column=0, sticky="nw", pady=(1, 0))
        pdf_tools_button.grid(row=0, column=1, rowspan=2, padx=(8, 0))
        unlock_doc_button.grid(row=0, column=2, rowspan=2, padx=(8, 0))
        self.generate_docs_button.grid(
            row=0, column=3, rowspan=2, padx=(8, 0)
        )
        self.generation_progress_frame = ctt.CTkFrame(
            self.header_frame,
            fg_color=color("surface_alt"),
            corner_radius=RADIUS,
        )
        self.generation_progress_frame.grid_columnconfigure(0, weight=1)
        self.generation_status_label = ctt.CTkLabel(
            self.generation_progress_frame,
            text=self.lang.get("generation_preparing"),
            text_color=color("muted"),
            anchor="w",
            font=ctt.CTkFont(family=FONT_FAMILY, size=12),
        )
        self.generation_progress_bar = ctt.CTkProgressBar(
            self.generation_progress_frame,
            height=12,
            corner_radius=6,
            progress_color=color("accent"),
        )
        self.generation_status_label.grid(
            row=0, column=0, padx=12, pady=(8, 2), sticky="ew"
        )
        self.generation_progress_bar.grid(
            row=1, column=0, padx=12, pady=(2, 9), sticky="ew"
        )
        self.generation_progress_bar.set(0)
        self.generation_progress_frame.grid(
            row=2,
            column=0,
            columnspan=4,
            pady=(10, 0),
            sticky="ew",
        )
        self.generation_progress_frame.grid_remove()
        self.header_frame.grid(
            row=0,
            column=0,
            sticky="ew",
            columnspan=2,
            padx=22,
            pady=(18, 12),
        )

        self.left_frame.grid_columnconfigure(0, weight=1)
        self.left_frame.grid_rowconfigure(0, weight=0)
        self.left_frame.grid_rowconfigure(1, weight=1)
        self.left_frame.grid_rowconfigure(2, weight=0)
        self.left_frame.grid(
            row=1,
            column=0,
            sticky="nsew",
            padx=(22, 8),
            pady=(0, 22),
        )

        self.template_section_frame.grid_columnconfigure((0, 1), weight=1)
        ctt.CTkLabel(
            self.template_section_frame,
            text=self.lang.get("document_setup"),
            text_color=color("text"),
            font=ctt.CTkFont(
                family=FONT_FAMILY, size=16, weight="bold"
            ),
        ).grid(
            row=0,
            column=0,
            columnspan=2,
            padx=16,
            pady=(16, 10),
            sticky="w",
        )
        select_file_button = ctt.CTkButton(
            master=self.template_section_frame,
            text=self.lang.get("select_template"),
            command=self.select_template,
            **primary_button(),
        )
        select_output_button = ctt.CTkButton(
            master=self.template_section_frame,
            text=self.lang.get("select_output_folder"),
            command=self.select_output,
            **secondary_button(),
        )
        select_file_button.grid(
            row=1, column=0, padx=(16, 5), pady=4, sticky="ew"
        )
        select_output_button.grid(
            row=1, column=1, padx=(5, 16), pady=4, sticky="ew"
        )
        self.template_name_entry = ctt.CTkEntry(
            self.template_section_frame,
            placeholder_text=self.lang.get("template_not_selected"),
            height=34,
            corner_radius=RADIUS,
            fg_color=color("surface_alt"),
            border_color=color("border"),
            state="disabled",
            text_color=color("text"),
        )
        self.output_folder_entry = ctt.CTkEntry(
            self.template_section_frame,
            placeholder_text=self.lang.get("folder_not_selected"),
            height=34,
            corner_radius=RADIUS,
            fg_color=color("surface_alt"),
            border_color=color("border"),
            state="disabled",
            text_color=color("text"),
        )
        self.template_name_entry.grid(
            row=2, column=0, padx=(16, 5), pady=(4, 16), sticky="ew"
        )
        self.output_folder_entry.grid(
            row=2, column=1, padx=(5, 16), pady=(4, 16), sticky="ew"
        )
        self.template_section_frame.grid(
            row=0, column=0, pady=(0, 8), sticky="ew"
        )

        markers_label = ctt.CTkLabel(
            master=self.markers_section_frame,
            text=self.lang.get("markers"),
            text_color=color("text"),
            font=ctt.CTkFont(
                family=FONT_FAMILY, size=16, weight="bold"
            ),
        )
        markers_entry = ctt.CTkEntry(
            master=self.markers_section_frame,
            placeholder_text=self.lang.get("marker_placeholder"),
            height=36,
            corner_radius=RADIUS,
            fg_color=color("surface_alt"),
            border_color=color("border"),
        )
        markers_entry.bind("<Return>", lambda event: self.on_marker_entry(event))
        remove_all_markers_button = ctt.CTkButton(
            master=self.markers_section_frame,
            text=self.lang.get("clear_markers"),
            command=self.remove_all_markers,
            width=90,
            **danger_button(),
        )
        markers_label.grid(
            row=0, column=0, padx=16, pady=(16, 8), sticky="w"
        )
        remove_all_markers_button.grid(
            row=0, column=1, padx=16, pady=(12, 6), sticky="e"
        )
        markers_entry.grid(
            row=1,
            column=0,
            columnspan=2,
            padx=16,
            pady=(0, 8),
            sticky="ew",
        )
        ctt.CTkLabel(
            master=self.markers_section_frame,
            text=self.lang.get("marker_rules_hint"),
            text_color=color("muted"),
            anchor="w",
            font=ctt.CTkFont(family=FONT_FAMILY, size=11),
        ).grid(
            row=2,
            column=0,
            columnspan=2,
            padx=16,
            pady=(0, 2),
            sticky="ew",
        )
        self.markers_section_frame.grid_columnconfigure(0, weight=1)
        self.markers_section_frame.grid_columnconfigure(1, weight=0)
        self.markers_section_frame.grid_rowconfigure(3, weight=1)
        self.markers_frame.grid_columnconfigure(0, weight=1)
        self.markers_frame.grid_columnconfigure(1, weight=0)
        self.markers_frame.grid(
            row=3,
            column=0,
            columnspan=2,
            padx=10,
            pady=(0, 10),
            sticky="nsew",
        )
        self.markers_section_frame.grid(
            row=1, column=0, pady=(0, 8), sticky="nsew"
        )

        data_icon = ctt.CTkImage(
            light_image=Image.open(path.join(self.assets_path, "data_icon_white.png")),
            dark_image=Image.open(path.join(self.assets_path, "data_icon_white.png")),
            size=(20, 20),
        )
        no_data_icon = ctt.CTkImage(
            light_image=Image.open(path.join(self.assets_path, "no_data_black.png")),
            dark_image=Image.open(path.join(self.assets_path, "no_data_white.png")),
            size=(20, 20),
        )
        data_import_label = ctt.CTkLabel(
            master=self.data_frame,
            text=self.lang.get("data"),
            text_color=color("text"),
            font=ctt.CTkFont(
                family=FONT_FAMILY, size=16, weight="bold"
            ),
        )
        data_import_button = ctt.CTkButton(
            master=self.data_frame,
            text=self.lang.get("import_data"),
            image=data_icon,
            compound="left",
            command=self.import_data,
            **primary_button(),
        )
        manual_data_button = ctt.CTkButton(
            master=self.data_frame,
            text=self.lang.get("add_data_manually"),
            image=no_data_icon,
            compound="left",
            command=self.add_record_manually,
            **secondary_button(),
        )
        extract_from_markers_label = ctt.CTkLabel(master=self.data_frame, text=self.lang.get("extract_from_markers"))
        data_import_label.grid(
            row=0,
            column=0,
            columnspan=2,
            padx=16,
            pady=(16, 8),
            sticky="w",
        )
        data_import_button.grid(
            row=1, column=0, padx=(16, 5), pady=4, sticky="ew"
        )
        manual_data_button.grid(
            row=1, column=1, padx=(5, 16), pady=4, sticky="ew"
        )
        extract_from_markers_label.grid(
            row=2, column=0, padx=16, pady=(10, 16), sticky="w"
        )
        self.extract_from_markers_checkbox.grid(
            row=2, column=1, padx=16, pady=(10, 16), sticky="e"
        )
        self.data_source_label = ctt.CTkLabel(
            self.data_frame,
            text=self.lang.get("no_data_source"),
            text_color=color("muted"),
            anchor="w",
            font=ctt.CTkFont(family=FONT_FAMILY, size=11),
        )
        self.data_source_label.grid(
            row=3, column=0, columnspan=2,
            padx=16, pady=(0, 8), sticky="ew",
        )
        ctt.CTkButton(
            self.data_frame,
            text=self.lang.get("create_data_excel"),
            command=self.open_field_selector,
            **primary_button(),
        ).grid(
            row=4, column=0,
            padx=(16, 5), pady=(0, 16), sticky="ew",
        )
        ctt.CTkButton(
            self.data_frame,
            text=self.lang.get("remove_empty_columns"),
            command=self.remove_empty_columns,
            **secondary_button(),
        ).grid(
            row=4, column=1,
            padx=(5, 16), pady=(0, 16), sticky="ew",
        )
        self.data_frame.grid_columnconfigure((0, 1), weight=1)
        self.data_frame.grid(row=2, column=0, sticky="ew")

        records_label = ctt.CTkLabel(
            master=self.records_section_frame,
            text=self.lang.get("records"),
            text_color=color("text"),
            font=ctt.CTkFont(
                family=FONT_FAMILY, size=18, weight="bold"
            ),
        )
        delete_all_records_button = ctt.CTkButton(
            master=self.records_section_frame,
            text=self.lang.get("clear_all"),
            command=self.remove_all_records,
            width=120,
            **danger_button(),
        )
        remove_empty_rows_button = ctt.CTkButton(
            master=self.records_section_frame,
            text=self.lang.get("remove_empty_rows"),
            command=self.remove_empty_rows,
            width=145,
            **secondary_button(),
        )
        self.generate_selected_button = ctt.CTkButton(
            master=self.records_section_frame,
            text=self.lang.get("generate_selected_documents"),
            command=self.generate_selected_documents,
            width=170,
            **primary_button(),
        )
        delete_all_records_button.grid(
            row=0, column=1, padx=(8, 0), pady=14, sticky="e"
        )
        self.generate_selected_button.grid(
            row=0, column=2, padx=(8, 0), pady=14, sticky="e"
        )
        remove_empty_rows_button.grid(
            row=0, column=3, padx=(8, 16), pady=14, sticky="e"
        )
        records_label.grid(
            row=0, column=0, padx=18, pady=16, sticky="w"
        )
        fill_bar = ctt.CTkFrame(
            self.records_section_frame, fg_color="transparent"
        )
        fill_bar.grid(
            row=2, column=0, columnspan=4, padx=16, pady=(0, 14), sticky="ew"
        )
        fill_bar.grid_columnconfigure(2, weight=1)
        ctt.CTkLabel(
            fill_bar,
            text=self.lang.get("filename_column"),
            text_color=color("text"),
        ).grid(row=0, column=0, padx=(0, 8))
        self.filename_menu = ctt.CTkOptionMenu(
            fill_bar,
            values=[self.lang.get("filename_default")],
            width=220,
            height=32,
            corner_radius=RADIUS,
            dynamic_resizing=False,
            fg_color=color("surface_alt"),
            button_color=color("accent"),
            button_hover_color=color("accent_hover"),
            text_color=color("text"),
        )
        self.filename_menu.set(self.lang.get("filename_default"))
        self.filename_menu.grid(row=0, column=1, sticky="w")
        ctt.CTkButton(
            fill_bar,
            text=self.lang.get("fill_template"),
            command=self.open_fill_window,
            width=240,
            **primary_button(),
        ).grid(row=0, column=3, sticky="e")
        self.records_section_frame.grid(
            row=1,
            column=1,
            sticky="nsew",
            padx=(8, 22),
            pady=(0, 22),
        )
        self.records_frame.grid(
            row=1,
            column=0,
            columnspan=4,
            padx=12,
            pady=(0, 12),
            sticky="nsew",
        )

    def _sheet_theme_kwargs(self):
        surface = current_color("surface")
        surface_alt = current_color("surface_alt")
        text = current_color("text")
        border = current_color("border")
        accent = current_color("accent")
        accent_soft = current_color("accent_soft")
        return {
            "frame_bg": surface,
            "table_bg": surface,
            "table_fg": text,
            "table_grid_fg": border,
            "header_bg": surface_alt,
            "header_fg": text,
            "header_grid_fg": border,
            "index_bg": surface_alt,
            "index_fg": text,
            "index_grid_fg": border,
            "popup_menu_bg": surface,
            "popup_menu_fg": text,
            "popup_menu_highlight_bg": accent_soft,
            "popup_menu_highlight_fg": text,
            "table_selected_cells_bg": accent_soft,
            "table_selected_cells_fg": text,
            "table_selected_cells_border_fg": accent,
            "table_selected_rows_bg": accent_soft,
            "table_selected_rows_fg": text,
            "table_selected_rows_border_fg": accent,
            "table_selected_columns_bg": accent_soft,
            "table_selected_columns_fg": text,
            "table_selected_columns_border_fg": accent,
            "index_selected_rows_bg": accent_soft,
            "index_selected_rows_fg": text,
            "header_selected_columns_bg": accent,
            "header_selected_columns_fg": "#FFFFFF",
            "header_selected_cells_bg": accent_soft,
            "header_selected_cells_fg": text,
            "index_selected_cells_bg": accent_soft,
            "index_selected_cells_fg": text,
            "vertical_scroll_background": surface_alt,
            "horizontal_scroll_background": surface_alt,
            "vertical_scroll_troughcolor": surface,
            "horizontal_scroll_troughcolor": surface,
            "vertical_scroll_lightcolor": surface_alt,
            "horizontal_scroll_lightcolor": surface_alt,
            "vertical_scroll_darkcolor": border,
            "horizontal_scroll_darkcolor": border,
            "vertical_scroll_active_bg": accent,
            "horizontal_scroll_active_bg": accent,
            "vertical_scroll_not_active_bg": border,
            "horizontal_scroll_not_active_bg": border,
            "vertical_scroll_pressed_bg": accent,
            "horizontal_scroll_pressed_bg": accent,
            "outline_color": border,
            "drag_and_drop_bg": accent,
            "resizing_line_fg": accent,
        }


    def extract_checkbox_changed(self):
        return self.extract_from_markers_checkbox.get()        

    @staticmethod
    def _dataframe_has_values(frame):
        if frame is None or frame.shape[0] == 0 or frame.shape[1] == 0:
            return False
        normalized = frame.replace(r"^\s*$", pd.NA, regex=True)
        return bool(normalized.notna().to_numpy().any())

    @staticmethod
    def _manual_values_have_content(values):
        return any(str(value).strip() for value in values)

    def add_marker(self, marker):
        marker = marker.strip()
        if marker in self.markers:
            CTkMessagebox(title="Error", message=self.lang.get("markers_exist").format(marker=marker), icon="cancel")
            return False
        elif marker == "":
            CTkMessagebox(title="Error", message=self.lang.get("marker_cannot_be_empty"), icon="cancel")
            return False
        if not self._dataframe_has_values(self.data):
            existing_columns = [
                existing
                for existing in self.markers
                if self.data is not None and existing in self.data.columns
            ]
            self.data = pd.DataFrame(columns=existing_columns)
        self.markers.append(marker)
        self.data[marker] = ""
        self.update_markers_grid()
        return True

    def update_markers_grid(self):
        for widget in self.markers_frame.winfo_children():
            widget.destroy()

        if not self.markers:
            ctt.CTkLabel(
                master=self.markers_frame,
                text=self.lang.get("no_markers_yet"),
                text_color=color("muted"),
                wraplength=290,
                justify="left",
                anchor="w",
                font=ctt.CTkFont(family=FONT_FAMILY, size=12),
            ).grid(row=0, column=0, columnspan=2, padx=8, pady=12, sticky="w")
            return

        for index, marker in enumerate(self.markers):
            rule_count = len(getattr(self, "marker_rules", {}).get(marker, {}))
            button_text = self.lang.get("marker_rules_button").format(
                marker=marker,
                count=rule_count,
            )
            btn = ctt.CTkButton(
                master=self.markers_frame,
                text=button_text,
                command=lambda m=marker: self.open_marker_rules(m),
                height=32,
                corner_radius=RADIUS,
                fg_color=color("accent_soft"),
                hover_color=color("surface_alt"),
                text_color=color("text"),
                border_width=1,
                border_color=color("border"),
                font=ctt.CTkFont(family=FONT_FAMILY, size=12),
                anchor="w",
            )
            btn.grid(row=index, column=0, padx=(5, 2), pady=4, sticky="ew")
            ctt.CTkButton(
                master=self.markers_frame,
                text="×",
                command=lambda m=marker: self.remove_marker(m),
                width=34,
                **{**danger_button(), "height": 32},
            ).grid(row=index, column=1, padx=(2, 5), pady=4)

    def open_marker_rules(self, marker):
        rules_window = DockGenToplevel(self.root)
        rules_window.title(
            self.lang.get("marker_rules_title").format(marker=marker)
        )
        rules_window.geometry("620x460")
        rules_window.minsize(520, 380)
        rules_window.make_modal(self.root)
        rules_window.grid_columnconfigure(0, weight=1)
        rules_window.grid_rowconfigure(2, weight=1)

        ctt.CTkLabel(
            rules_window,
            text=self.lang.get("marker_rules_title").format(marker=marker),
            text_color=color("text"),
            font=ctt.CTkFont(family=FONT_FAMILY, size=19, weight="bold"),
        ).grid(row=0, column=0, padx=20, pady=(20, 4), sticky="w")
        ctt.CTkLabel(
            rules_window,
            text=self.lang.get("marker_rules_help"),
            text_color=color("muted"),
            justify="left",
            anchor="w",
            wraplength=560,
        ).grid(row=1, column=0, padx=20, pady=(0, 12), sticky="ew")

        rules_frame = ctt.CTkScrollableFrame(
            rules_window,
            fg_color=color("surface_alt"),
            corner_radius=RADIUS,
        )
        rules_frame.grid(row=2, column=0, padx=20, pady=4, sticky="nsew")
        rules_frame.grid_columnconfigure(0, weight=1)
        rules_frame.grid_columnconfigure(1, weight=1)

        rule_rows = []
        for input_value, output_value in getattr(
            self,
            "marker_rules",
            {},
        ).get(marker, {}).items():
            rule_rows.append({
                "input": tk.StringVar(value=input_value),
                "output": tk.StringVar(value=output_value),
            })

        def render_rows():
            for widget in rules_frame.winfo_children():
                widget.destroy()
            ctt.CTkLabel(
                rules_frame,
                text=self.lang.get("rule_input_value"),
                font=ctt.CTkFont(weight="bold"),
            ).grid(row=0, column=0, padx=6, pady=6, sticky="w")
            ctt.CTkLabel(
                rules_frame,
                text=self.lang.get("rule_output_value"),
                font=ctt.CTkFont(weight="bold"),
            ).grid(row=0, column=1, padx=6, pady=6, sticky="w")

            for row_index, rule_row in enumerate(rule_rows, start=1):
                ctt.CTkEntry(
                    rules_frame,
                    textvariable=rule_row["input"],
                ).grid(row=row_index, column=0, padx=6, pady=4, sticky="ew")
                ctt.CTkEntry(
                    rules_frame,
                    textvariable=rule_row["output"],
                ).grid(row=row_index, column=1, padx=6, pady=4, sticky="ew")
                ctt.CTkButton(
                    rules_frame,
                    text="×",
                    width=34,
                    command=lambda row=rule_row: delete_row(row),
                    **danger_button(),
                ).grid(row=row_index, column=2, padx=6, pady=4)

        def delete_row(rule_row):
            rule_rows.remove(rule_row)
            render_rows()

        def add_rule_row():
            rule_rows.append({
                "input": tk.StringVar(),
                "output": tk.StringVar(),
            })
            render_rows()

        if not rule_rows:
            add_rule_row()
        else:
            render_rows()

        button_frame = ctt.CTkFrame(rules_window, fg_color="transparent")
        button_frame.grid(row=3, column=0, padx=20, pady=(12, 20), sticky="ew")
        button_frame.grid_columnconfigure(0, weight=1)
        ctt.CTkButton(
            button_frame,
            text=self.lang.get("add_rule"),
            command=add_rule_row,
            **secondary_button(),
        ).grid(row=0, column=0, sticky="w")

        def save_rules():
            saved_rules = {}
            normalized_inputs = set()
            for rule_row in rule_rows:
                input_value = rule_row["input"].get().strip()
                output_value = rule_row["output"].get().strip()
                if not input_value and not output_value:
                    continue
                if not input_value:
                    CTkMessagebox(
                        title=self.lang.get("error"),
                        message=self.lang.get("rule_input_required"),
                        icon="cancel",
                        option_1="OK",
                    )
                    return
                input_key = input_value.casefold()
                if input_key in normalized_inputs:
                    CTkMessagebox(
                        title=self.lang.get("error"),
                        message=self.lang.get("duplicate_rule_input").format(
                            value=input_value
                        ),
                        icon="cancel",
                        option_1="OK",
                    )
                    return
                normalized_inputs.add(input_key)
                saved_rules[input_value] = output_value

            if saved_rules:
                self.marker_rules[marker] = saved_rules
            else:
                self.marker_rules.pop(marker, None)
            self.update_markers_grid()
            rules_window.destroy()

        ctt.CTkButton(
            button_frame,
            text=self.lang.get("cancel"),
            command=rules_window.destroy,
            **secondary_button(),
        ).grid(row=0, column=1, padx=(8, 0))
        ctt.CTkButton(
            button_frame,
            text=self.lang.get("save_rules"),
            command=save_rules,
            **primary_button(),
        ).grid(row=0, column=2, padx=(8, 0))

    def remove_marker(self, marker):
        if marker in self.markers:
            self.markers.remove(marker)
            self.marker_rules.pop(marker, None)
            if marker in self.data.columns:
                self.data.drop(columns=marker, inplace=True)
            if not self.markers or self.data.shape[1] == 0:
                self.data = pd.DataFrame()
            print(f"Number of markers remaining: \n{(self.data)}")
            #remove button with marker name

            for widget in self.markers_section_frame.grid_slaves():
                if isinstance(widget, ctt.CTkButton) and widget.cget("text") == marker:
                    widget.destroy()
                    break
            self.update_markers_grid()
            self.update_record_table()

    def remove_all_markers(self):
        self.markers = []
        self.marker_rules = {}
        self.data = pd.DataFrame()
        self.update_markers_grid()
        self.update_record_table()

    def on_marker_entry(self, event):
        marker = event.widget.get()
        if self.add_marker(marker):
            self.update_record_table()
            print(f"Number of markers: {(self.markers)}")
        event.widget.delete(0, tk.END)

    def _coerce_sheet_value(self, column_name, value):
        if value is None:
            return pd.NA

        if isinstance(value, str):
            value = value.strip()

        if value == "":
            return pd.NA

        dtype = self.data[column_name].dtype

        if pd.api.types.is_integer_dtype(dtype):
            return int(value)
        if pd.api.types.is_float_dtype(dtype):
            return float(value)
        return value

    def _on_sheet_edit(self, event_data):
        try:
            row = event_data["row"]
            column = event_data["column"]
            value = event_data["value"]
        except Exception:
            return

        if self.data is None or self.data.empty:
            return

        if column == 0:
            return

        data_column = column - 1
        if row < 0 or data_column < 0 or row >= len(self.data.index) or data_column >= len(self.data.columns):
            return

        column_name = self.data.columns[data_column]
        original_value = self.data.iat[row, data_column]

        try:
            self.data.iat[row, data_column] = self._coerce_sheet_value(column_name, value)
        except (ValueError, TypeError):
            CTkMessagebox(
                title=self.lang.get("error"),
                message=self.lang.get("invalid_value_type").format(
                    expected_type=self.data[column_name].dtype
                ),
                icon="cancel",
                option_1="OK",
            )
            self.records_sheet.set_cell_data(row, column, "" if pd.isna(original_value) else original_value, redraw=False)
            self.records_sheet.refresh()
            return

    def _refresh_filename_menu(self):
        menu = getattr(self, "filename_menu", None)
        if menu is None:
            return
        default = self.lang.get("filename_default")
        columns = [] if self.data is None else [str(c) for c in self.data.columns]
        menu.configure(values=columns or [default])
        if menu.get() not in columns:
            preferred = "NOMBRE_COMPLETO"
            menu.set(
                preferred if preferred in columns
                else columns[0] if columns else default
            )

    def _filename_column(self):
        menu = getattr(self, "filename_menu", None)
        if menu is None or self.data is None:
            return None
        value = menu.get()
        return value if value in self.data.columns else None

    def update_record_table(self):
            self._refresh_filename_menu()
            for widget in self.records_frame.winfo_children():
                widget.destroy()

            if self.data is None or self.data.empty:
                self.records_sheet = None
                empty_state = ctt.CTkFrame(
                    master=self.records_frame,
                    fg_color="transparent",
                )
                empty_state.grid(row=0, column=0)
                ctt.CTkLabel(
                    master=empty_state,
                    text=self.lang.get("no_records_loaded"),
                    text_color=color("text"),
                    font=ctt.CTkFont(
                        family=FONT_FAMILY, size=20, weight="bold"
                    ),
                ).grid(row=0, column=0)
                ctt.CTkLabel(
                    master=empty_state,
                    text=self.lang.get("records_empty_help"),
                    text_color=color("muted"),
                    wraplength=430,
                    justify="center",
                    font=ctt.CTkFont(family=FONT_FAMILY, size=13),
                ).grid(row=1, column=0, pady=(6, 0))
                self.records_frame.grid_columnconfigure(0, weight=1)
                self.records_frame.grid_rowconfigure(0, weight=1)
                return

            self.records_frame.grid_columnconfigure(0, weight=1)
            self.records_frame.grid_rowconfigure(0, weight=1)

            record_values = self.data.fillna("").astype(str).values.tolist()
            sheet_data = [[False, *row] for row in record_values]
            headers = [
                self.lang.get("select_record"),
                *[str(marker) for marker in self.data.columns],
            ]

            self.records_sheet = Sheet(
                self.records_frame,
                data=sheet_data,
                headers=headers,
                show_row_index=False,
                show_header=True,
                show_x_scrollbar=True,
                show_y_scrollbar=True,
                **self._sheet_theme_kwargs(),
            )
            self.records_sheet.grid(row=0, column=0, sticky="nsew")
            self.records_sheet.basic_bindings(True)
            self.records_sheet.extra_bindings("end_edit_cell", self._on_sheet_edit)
            self.records_sheet.enable_bindings()
            self.records_sheet.checkbox_column(
                0,
                checked=False,
                text="",
                redraw=False,
            )
            self.records_sheet.column_width(
                column=0,
                width=70,
                redraw=False,
            )
            self.records_sheet.refresh()


    def select_template(self):
        files = list(filedialog.askopenfilenames(
            title=self.lang.get("select_template"),
            filetypes=[("Word Documents", ("*.docx", "*.doc", "*.odt"))],
        ))
        if files:
            self.doc_paths = files
            self.doc_path = files[0]
            display_value = (
                path.basename(files[0])
                if len(files) == 1
                else self.lang.get("templates_selected").format(
                    count=len(files)
                )
            )
            self._set_display_entry(
                self.template_name_entry,
                display_value,
            )
            print(f"Selected templates: {self.doc_paths}")

    def _show_message(self, title_key, message, icon):
        CTkMessagebox(
            title=self.lang.get(title_key),
            message=message,
            icon=icon,
            option_1="OK",
        )

    def open_field_selector(self):
        if not self.doc_paths:
            self._show_message(
                "error", self.lang.get("no_template_selected"), "cancel"
            )
            return
        try:
            fields = scan_templates(self.doc_paths)
        except Exception as error:
            self._show_message(
                "error",
                self.lang.get("scan_failed").format(error=error),
                "cancel",
            )
            return

        window = DockGenToplevel(self.root)
        window.title(self.lang.get("create_data_excel"))
        window.geometry("660x620")
        window.minsize(560, 440)
        window.make_modal(self.root)
        window.grid_columnconfigure(0, weight=1)
        window.grid_rowconfigure(1, weight=1)

        ctt.CTkLabel(
            window,
            text=self.lang.get("field_selector_help"),
            text_color=color("text"),
            justify="left",
            anchor="w",
            wraplength=600,
        ).grid(row=0, column=0, padx=20, pady=(18, 10), sticky="ew")
        fields_frame = ctt.CTkScrollableFrame(
            window,
            fg_color=color("surface_alt"),
            corner_radius=RADIUS,
        )
        fields_frame.grid(row=1, column=0, padx=20, sticky="nsew")
        fields_frame.grid_columnconfigure(0, weight=1)

        choices = []

        def add_field_row(item):
            variable = tk.BooleanVar(value=item.selected)
            label = item.name
            if item.kind == CHOICE:
                label += "  (" + self.lang.get("choice_field").format(
                    count=len(item.options)
                ) + ")"
            ctt.CTkCheckBox(
                fields_frame, text=label, variable=variable
            ).grid(row=len(choices), column=0, padx=10, pady=4, sticky="w")
            choices.append((item, variable))

        for item in fields:
            add_field_row(item)

        add_frame = ctt.CTkFrame(window, fg_color="transparent")
        add_frame.grid(row=2, column=0, padx=20, pady=(10, 0), sticky="ew")
        add_frame.grid_columnconfigure(0, weight=1)
        new_field_entry = ctt.CTkEntry(
            add_frame,
            placeholder_text=self.lang.get("new_field_placeholder"),
        )
        new_field_entry.grid(row=0, column=0, sticky="ew")

        def add_manual_field(_event=None):
            name = column_name(new_field_entry.get())
            known = {item.name.casefold() for item, _ in choices}
            if name and name.casefold() not in known:
                add_field_row(TemplateField(name))
            new_field_entry.delete(0, tk.END)

        new_field_entry.bind("<Return>", add_manual_field)
        ctt.CTkButton(
            add_frame,
            text=self.lang.get("add_field"),
            command=add_manual_field,
            **secondary_button(),
        ).grid(row=0, column=1, padx=(8, 0))

        loaded = self._loaded_excel()

        def save_workbook(existing, output_path=None):
            selected = [item for item, variable in choices if variable.get()]
            if not selected:
                self._show_message(
                    "warning", self.lang.get("no_fields_selected"), "warning"
                )
                return
            options = {
                "parent": window,
                "title": self.lang.get("create_data_excel"),
                "filetypes": [("Excel", "*.xlsx")],
            }
            if output_path:
                pass
            elif existing:
                output_path = filedialog.askopenfilename(**options)
            else:
                output_path = filedialog.asksaveasfilename(
                    defaultextension=".xlsx",
                    initialfile="datos.xlsx",
                    **options,
                )
            if not output_path:
                return
            try:
                plan = plan_columns(
                    selected,
                    output_path if path.isfile(output_path) else None,
                    self._sheet_for(output_path),
                )
            except Exception as error:
                self._show_excel_error(error)
                return
            window.destroy()
            similar = [entry for entry in plan if entry[2]]
            if similar:
                self._confirm_columns(selected, output_path, plan, similar)
            else:
                self._write_fields(selected, output_path)

        buttons = ctt.CTkFrame(window, fg_color="transparent")
        buttons.grid(row=3, column=0, padx=20, pady=16, sticky="e")
        ctt.CTkButton(
            buttons,
            text=self.lang.get("cancel"),
            command=window.destroy,
            **secondary_button(),
        ).grid(row=0, column=0, padx=(8, 0))
        ctt.CTkButton(
            buttons,
            text=self.lang.get("add_to_excel"),
            command=lambda: save_workbook(True),
            **(secondary_button() if loaded else primary_button()),
        ).grid(row=0, column=1, padx=(8, 0))
        ctt.CTkButton(
            buttons,
            text=self.lang.get("new_excel"),
            command=lambda: save_workbook(False),
            **(secondary_button() if loaded else primary_button()),
        ).grid(row=0, column=2, padx=(8, 0))
        if loaded:
            ctt.CTkButton(
                buttons,
                text=self.lang.get("save_in_loaded").format(
                    name=path.basename(loaded)
                ),
                command=lambda: save_workbook(True, loaded),
                **primary_button(),
            ).grid(row=0, column=3, padx=(8, 0))

    def _loaded_excel(self):
        """El Excel importado, destino por defecto de los marcadores."""
        if self.data_path and path.isfile(self.data_path):
            return self.data_path
        return None

    def _sheet_for(self, output_path):
        return self.data_sheet if output_path == self.data_path else None

    def _reload_loaded_excel(self):
        """Vuelve a leer el Excel para mostrar las columnas nuevas."""
        result = DataProcess.inspect(self.data_path, sheet_name=self.data_sheet)
        if result.tables:
            data = result.tables[0].data.copy()
        else:
            data = pd.DataFrame(
                columns=read_headers(self.data_path, self.data_sheet)
            )
        data.columns = self._sanitize_column_names(data.columns)
        self.data = data
        self.column_links = read_links(self.data_path)
        self.markers = list(data.columns)
        self.update_markers_grid()
        self.update_record_table()

    def _show_excel_error(self, error):
        self._show_message(
            "error",
            self.lang.get("excel_create_failed").format(error=error),
            "cancel",
        )

    def _confirm_columns(self, fields, output_path, plan, similar):
        """Pregunta que columna usar para los nombres parecidos."""
        window = DockGenToplevel(self.root)
        window.title(self.lang.get("similar_title"))
        window.geometry("720x460")
        window.minsize(600, 340)
        window.make_modal(self.root)
        window.grid_columnconfigure(0, weight=1)
        window.grid_rowconfigure(1, weight=1)
        ctt.CTkLabel(
            window,
            text=self.lang.get("similar_help"),
            text_color=color("text"),
            justify="left",
            anchor="w",
            wraplength=660,
        ).grid(row=0, column=0, padx=20, pady=(18, 10), sticky="ew")
        frame = ctt.CTkScrollableFrame(
            window, fg_color=color("surface_alt"), corner_radius=RADIUS
        )
        frame.grid(row=1, column=0, padx=20, sticky="nsew")
        frame.grid_columnconfigure(0, weight=1)

        new_column = self.lang.get("new_column")
        selections = {}
        for row, (item, proposed, candidates) in enumerate(similar):
            ctt.CTkLabel(frame, text=item.name, anchor="w").grid(
                row=row, column=0, padx=10, pady=5, sticky="w"
            )
            variable = tk.StringVar(value=proposed or new_column)
            ctt.CTkOptionMenu(
                frame,
                values=[new_column, *candidates],
                variable=variable,
                width=330,
            ).grid(row=row, column=1, padx=10, pady=5)
            selections[item.name] = variable

        def accept():
            targets = {
                name: None if variable.get() == new_column else variable.get()
                for name, variable in selections.items()
            }
            window.destroy()
            self._write_fields(fields, output_path, targets)

        ctt.CTkButton(
            window,
            text=self.lang.get("save_excel"),
            command=accept,
            **primary_button(),
        ).grid(row=2, column=0, padx=20, pady=16, sticky="e")

    def _write_fields(self, fields, output_path, targets=None):
        try:
            added, backup = save_fields(
                fields, output_path, targets,
                sheet_name=self._sheet_for(output_path),
            )
            if output_path == self.data_path:
                self._reload_loaded_excel()
        except Exception as error:
            self._show_excel_error(error)
            return
        message = self.lang.get("excel_created").format(
            path=output_path, count=len(added)
        )
        if backup:
            message += "\n\n" + self.lang.get("excel_backup").format(
                name=path.basename(backup)
            )
        self._show_message("success", message, "check")

    def _column_values(self, column):
        """Valores distintos que hay capturados en una columna del Excel."""
        if self.data is None or column not in self.data.columns:
            return []
        values = (
            FileManager._format_value(value).strip()
            for value in self.data[column]
        )
        return list(dict.fromkeys(value for value in values if value))

    @staticmethod
    def _fill_dropdown(box, sections):
        """Lista con secciones tituladas; CTkComboBox solo admite una plana."""
        menu = box._dropdown_menu
        menu.delete(0, "end")
        for title, values in sections:
            if not values:
                continue
            if menu.index("end") is not None:
                menu.add_separator()
            menu.add_command(label=title, state="disabled")
            for value in values:
                menu.add_command(
                    label=value,
                    command=lambda chosen=value: box._dropdown_callback(chosen),
                )

    def open_fill_window(self):
        """Arma un documento eligiendo el dato de cada espacio."""
        if not self.doc_paths:
            self._show_message(
                "error", self.lang.get("no_template_selected"), "cancel"
            )
            return
        columns = [] if self.data is None else list(self.data.columns)
        try:
            fields = form_fields(self.doc_paths, columns, self.column_links)
        except Exception as error:
            self._show_message(
                "error",
                self.lang.get("scan_failed").format(error=error),
                "cancel",
            )
            return

        window = DockGenToplevel(self.root)
        window.title(self.lang.get("fill_template"))
        window.geometry("780x640")
        window.minsize(640, 440)
        window.make_modal(self.root)
        window.grid_columnconfigure(0, weight=1)
        window.grid_rowconfigure(2, weight=1)
        ctt.CTkLabel(
            window,
            text=self.lang.get("fill_help"),
            text_color=color("text"),
            justify="left",
            anchor="w",
            wraplength=720,
        ).grid(row=0, column=0, padx=20, pady=(18, 10), sticky="ew")

        frame = ctt.CTkScrollableFrame(
            window, fg_color=color("surface_alt"), corner_radius=RADIUS
        )
        frame.grid(row=2, column=0, padx=20, sticky="nsew")
        frame.grid_columnconfigure(1, weight=1)

        inputs = {}
        recents = RecentValues()
        for row, item in enumerate(fields):
            values = self._column_values(item.name)
            initial = values[0] if len(values) == 1 else ""
            source_title = "from_excel"
            if item.kind == CHOICE:
                values = item.options
                source_title = "options"
            recent = recents.get(item.name)
            if item.kind == CHOICE:
                recent = [value for value in recent if value in values]
            values = [value for value in values if value not in recent]
            ctt.CTkLabel(frame, text=item.name, anchor="w").grid(
                row=row, column=0, padx=10, pady=4, sticky="w"
            )
            box = ctt.CTkComboBox(frame, values=[*recent, *values] or [""])
            self._fill_dropdown(box, [
                (self.lang.get("recent_values"), recent),
                (self.lang.get(source_title), values),
            ])
            box.set(initial)
            box.grid(row=row, column=1, padx=10, pady=4, sticky="ew")
            inputs[item.name] = box

        def generate():
            values = {
                name: box.get().strip()
                for name, box in inputs.items()
                if box.get().strip()
            }
            if not values:
                self._show_message(
                    "warning", self.lang.get("manual_record_empty"), "warning"
                )
                return
            window.grab_release()
            if self._generate_documents_from_data(pd.DataFrame([values])):
                try:
                    recents.remember(values)
                except OSError as error:
                    print(f"No se pudieron guardar los recientes: {error}")
                window.destroy()
            else:
                window.grab_set()

        buttons = ctt.CTkFrame(window, fg_color="transparent")
        buttons.grid(row=3, column=0, padx=20, pady=16, sticky="e")
        ctt.CTkButton(
            buttons,
            text=self.lang.get("cancel"),
            command=window.destroy,
            **secondary_button(),
        ).grid(row=0, column=0, padx=(8, 0))
        ctt.CTkButton(
            buttons,
            text=self.lang.get("generate_document"),
            command=generate,
            **primary_button(),
        ).grid(row=0, column=1, padx=(8, 0))

    def select_output(self):
        folder = filedialog.askdirectory(title=self.lang.get("select_output_folder"))
        if folder:
            self.output_folder = folder
            self._set_display_entry(
                self.output_folder_entry,
                path.basename(folder),
            )
            print(f"Selected output folder: {self.output_folder}")

    @staticmethod
    def _set_display_entry(entry, value):
        entry.configure(state="normal")
        entry.delete(0, tk.END)
        entry.insert(0, value)
        entry.configure(state="disabled")

    @staticmethod
    def _sanitize_column_names(columns):
        clean_columns = []
        counts = {}
        for column in columns:
            base = str(column).strip().replace(" ", "_").replace(":", "")
            base = base or "column"
            counts[base] = counts.get(base, 0) + 1
            clean_columns.append(
                base if counts[base] == 1 else f"{base}_{counts[base]}"
            )
        return clean_columns

    @staticmethod
    def _column_match_key(column):
        return (
            str(column)
            .strip()
            .replace(" ", "_")
            .replace(":", "")
            .casefold()
        )

    @classmethod
    def _filter_data_to_markers(cls, frame, markers):
        columns_by_key = {}
        for column in frame.columns:
            columns_by_key.setdefault(cls._column_match_key(column), column)

        selected_columns = []
        renamed_columns = {}
        for marker in markers:
            column = columns_by_key.get(cls._column_match_key(marker))
            if column is not None and column not in selected_columns:
                selected_columns.append(column)
                renamed_columns[column] = marker

        return frame.loc[:, selected_columns].rename(columns=renamed_columns)

    def _select_sheet(self, sheet_names):
        if not sheet_names:
            return None
        if len(sheet_names) == 1:
            return sheet_names[0]
        selector = SheetSelector(self.root, sheet_names, lang=self.lang)
        self.root.wait_window(selector)
        if selector.selected_index is None:
            return None
        return sheet_names[selector.selected_index]

    def _select_table(self, candidates):
        if not candidates:
            return None
        if len(candidates) == 1:
            return candidates[0]
        selector = TableSelector(self.root, candidates, lang=self.lang)
        self.root.wait_window(selector)
        if selector.selected_index is None:
            return None
        return candidates[selector.selected_index]

    def _show_import_error(self, file_path, error):
        message_key = getattr(error, "message_key", "data_import_failed")
        template = self.lang.get(message_key)
        message = template.format(
            name=path.basename(file_path),
            error=str(error),
        )
        CTkMessagebox(
            title=self.lang.get("error"),
            message=message,
            icon="cancel",
            option_1="OK",
        )

    def import_data(self):
        extract_from_markers = bool(self.extract_checkbox_changed())
        data_file = list(filedialog.askopenfilenames(
            title=self.lang.get("select_data_file"),
            filetypes=[
                (self.lang.get("data_files"), (
                    "*.csv", "*.tsv", "*.xlsx", "*.xlsm", "*.xltx",
                    "*.xltm", "*.docx", "*.doc", "*.json", "*.jsonl",
                    "*.ndjson", "*.sav",
                )),
                (self.lang.get("all_files"), "*.*"),
            ],
        ))

        if not data_file:
            return

        loaded_any = False
        previous_path = self.data_path
        for item in data_file:
            extension = path.splitext(item)[1].lower()
            try:
                sheet_name = None
                if extension in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
                    sheet_name = self._select_sheet(
                        DataProcess.get_sheet_names(item)
                    )
                    if sheet_name is None:
                        continue

                result = DataProcess.inspect(
                    item,
                    sheet_name=sheet_name,
                )
                if sheet_name is not None:
                    # Destino de los marcadores, aunque aun no tenga filas.
                    self.data_path = item
                    self.data_sheet = sheet_name
                    self.column_links.update(read_links(item))
                    self.data_source_label.configure(
                        text=self.lang.get("loaded_file").format(
                            name=path.basename(item)
                        )
                    )
                candidate = self._select_table(result.tables)
                if candidate is None:
                    if not result.tables and not (
                        sheet_name is not None and extract_from_markers
                    ):
                        message = self.lang.get("no_tables_found").format(
                            name=path.basename(item)
                        )
                        if result.warnings:
                            message += "\n\n" + self.lang.get(
                                "table_parse_failures"
                            ).format(warnings="\n".join(result.warnings))
                        CTkMessagebox(
                            title=self.lang.get("warning"),
                            message=message,
                            icon="warning",
                            option_1="OK",
                        )
                    continue
                imported_data = candidate.data
                if result.warnings:
                    CTkMessagebox(
                        title=self.lang.get("warning"),
                        message=self.lang.get("partial_parse_warning").format(
                            name=path.basename(item),
                            warnings="\n".join(result.warnings),
                        ),
                        icon="warning",
                        option_1="OK",
                    )
            except (DataImportError, FileNotFoundError, OSError, ValueError) as error:
                self._show_import_error(item, error)
                continue
            except Exception as error:
                self._show_import_error(item, error)
                continue

            if imported_data is None or imported_data.empty:
                CTkMessagebox(
                    title=self.lang.get("warning"),
                    message=self.lang.get("table_has_no_records").format(
                        name=path.basename(item)
                    ),
                    icon="warning",
                    option_1="OK",
                )
                continue
            imported_data = imported_data.copy()
            imported_data.columns = self._sanitize_column_names(
                imported_data.columns
            )
            # Volver a importar el mismo Excel lo refresca, no duplica filas.
            if (
                self.data is not None and not self.data.empty
                and item != previous_path
            ):
                current_columns = list(self.data.columns)
                
                if current_columns != list(imported_data.columns):
                    CTkMessagebox(
                        title=self.lang.get("warning"),
                        message=self.lang.get("columns_do_not_match").format(
                            name=path.basename(item)
                        ),
                        icon="warning",
                        option_1="OK",
                    )
                    continue

                # Matching markers mean the new rows can be safely concatenated.
                self.data = pd.concat([self.data, imported_data], ignore_index=True)
            else:
                # No data is loaded yet, so use this file as the starting dataset.
                self.data = imported_data

            try:
                self.column_links.update(read_links(item))
            except Exception as error:
                self._show_import_error(item, error)
            loaded_any = True
            self.data_source_label.configure(
                text=self.lang.get("loaded_file").format(name=path.basename(item))
            )
        if loaded_any:
            self.markers = list(self.data.columns)
            self.update_markers_grid()
        self.update_record_table()
        if extract_from_markers and self.data_path in data_file:
            self.open_field_selector()

    def unlock_document(self):
        if self.doc_path is None:
            CTkMessagebox(title="Error", message=self.lang.get("no_template_selected"), icon="cancel", option_1="OK")
            return
        file_manager = FileManager(self.doc_path)
        unlocked_path = file_manager.unlock_document(self.doc_path, self.output_folder)
        if unlocked_path:
            CTkMessagebox(title="Success", message=self.lang.get("document_unlocked").format(unlocked_path=unlocked_path), icon="check", option_1="OK")
        else:
            CTkMessagebox(title="Error", message=self.lang.get("document_unlock_failed"), icon="cancel", option_1="OK")

    def remove_empty_columns(self):
        if self.data is not None and not self.data.empty:
            self.data.replace("", pd.NA, inplace=True)
            self.data.dropna(axis=1, how='all', inplace=True)
            self.markers = list(self.data.columns)
            self.update_markers_grid()
            self.update_record_table()
    def remove_empty_rows(self):
        if self.data is not None and not self.data.empty:
            self.data.replace("", pd.NA, inplace=True)
            self.data.dropna(how='all', inplace=True)
            self.data.reset_index(drop=True, inplace=True)
            self.markers = list(self.data.columns)
            self.update_markers_grid()
            self.update_record_table()

    def remove_all_records(self):
        self.data = pd.DataFrame()
        self.markers = []
        self.marker_rules = {}
        self.column_links = {}
        self.data_path = None
        self.data_sheet = None
        self.records_sheet = None
        self.data_source_label.configure(
            text=self.lang.get("no_data_source")
        )
        self.update_markers_grid()
        self.update_record_table()
    
    def add_record_manually(self):
        if(self.markers is None or len(self.markers) == 0):
            CTkMessagebox(title="Error", message=self.lang.get("no_markers_available"), icon="cancel", option_1="OK")
            return
        #open a new window with a table to add the data manually, the table will have two columns: "Marker" and "Value", and a button to save the data, when you click the button, it will save the data in a dictionary, the key of the dictionary will be the marker and the value of the dictionary will be the value you provided
        manual_data_window = DockGenToplevel(self.root)
        manual_data_window.title(self.lang.get("add_data_manually"))
        manual_data_window.geometry("400x400")
        manual_data_window.grid_columnconfigure(0, weight=1)
        manual_data_window.grid_rowconfigure(0, weight=1)
        table_frame = ctt.CTkScrollableFrame(manual_data_window)
        table_frame.grid(row=0, column=0, padx=10, pady=10, sticky="nsew")
        table_frame.grid_columnconfigure(0, weight=1)
        table_frame.grid_columnconfigure(1, weight=1)
        table_frame.grid_rowconfigure(0, weight=0)
        marker_label = ctt.CTkLabel(table_frame, text=self.lang.get("marker"), font=ctt.CTkFont(weight="bold"))
        value_label = ctt.CTkLabel(table_frame, text=self.lang.get("value"), font=ctt.CTkFont(weight="bold"))
        marker_label.grid(row=0, column=0, padx=5, pady=5)
        value_label.grid(row=0, column=1, padx=5, pady=5)
        entries = []
        entry_variables = []
        for i, marker in enumerate(self.markers):
            marker_lbl = ctt.CTkLabel(table_frame, text=marker)
            marker_lbl.grid(row=i+1, column=0, padx=5, pady=5)
            value_variable = tk.StringVar()
            value_entry = ctt.CTkEntry(
                table_frame,
                textvariable=value_variable,
            )
            value_entry.grid(row=i+1, column=1, padx=5, pady=5)
            entries.append((marker, value_entry))
            entry_variables.append(value_variable)

        def save_manual_data():
            if(self.data is None) or self.markers is None or len(self.markers) == 0:
                CTkMessagebox(title="Error", message=self.lang.get("no_markers_available"), icon="cancel", option_1="OK")
                return
            values = {
                marker: entry.get().strip()
                for marker, entry in entries
            }
            if not self._manual_values_have_content(values.values()):
                CTkMessagebox(
                    title=self.lang.get("warning"),
                    message=self.lang.get("manual_record_empty"),
                    icon="warning",
                    option_1="OK",
                )
                return
            #insert the new values into the data
            new_record_df = pd.DataFrame([values], columns=self.markers)

            self.data = pd.concat([self.data, new_record_df], ignore_index=True)
            self.update_record_table()
            manual_data_window.destroy()
        save_button = ctt.CTkButton(
            manual_data_window,
            text=self.lang.get("save"),
            command=save_manual_data,
            state="disabled",
            **primary_button(),
        )
        save_button.grid(row=1, column=0, padx=10, pady=10, sticky="e")

        def update_save_button(*_args):
            has_content = self._manual_values_have_content(
                entry.get() for _, entry in entries
            )
            save_button.configure(
                state="normal" if has_content else "disabled"
            )

        for entry_variable in entry_variables:
            entry_variable.trace_add("write", update_save_button)
        self.update_record_table()

    def remove_selected_records(self):
        if self.records_sheet is None or self.data is None or self.data.empty:
            CTkMessagebox(title="Error", message=self.lang.get("no_records_loaded"), icon="cancel", option_1="OK")
            return

        selected_rows = sorted(self.records_sheet.get_selected_rows())
        if not selected_rows:
            CTkMessagebox(title="Error", message=self.lang.get("no_records_selected"), icon="cancel", option_1="OK")
            return
        print(f"Selected indices for deletion: {selected_rows}")
        confirm = CTkMessagebox(title=self.lang.get("confirm_deletion"), message=self.lang.get("confirm_deletion_message").format(num_records=len(selected_rows)), icon="warning", option_2=self.lang.get("no"), option_1=self.lang.get("yes"))
        if confirm.get() == self.lang.get("yes"):
            self.data.drop(index=selected_rows, inplace=True)
            self.data.reset_index(drop=True, inplace=True)
            self.update_record_table()

    def _checked_record_indices(self):
        if self.records_sheet is None or self.data is None:
            return []
        checked_rows = []
        for row in range(len(self.data.index)):
            try:
                if self.records_sheet.get_cell_data(row, 0) is True:
                    checked_rows.append(row)
            except Exception:
                continue
        return checked_rows

    def open_pdf_window(self):
        from Util.pdf import PdfWindow
        # Ocultar la ventana principal mientras PDF Tools esta abierta.
        # Evita que los dialogos (Añadir Archivo, etc.) se superpongan detras.
        self.root.withdraw()
        def restore():
            try:
                self.root.deiconify()
            except Exception:
                pass
        PdfWindow(
            self.root,
            lang=self.lang,
            output_folder=getattr(self, "output_folder", None),
            on_close=restore,
        )

    def _generate_documents_from_data(self, data):
        if getattr(self, "_generation_active", False):
            return False
        templates = list(getattr(self, "doc_paths", []) or [])
        if not templates and getattr(self, "doc_path", None):
            templates = [self.doc_path]
        if not templates:
            CTkMessagebox(title="Error", message=self.lang.get("no_template_selected"), icon="cancel", option_1="OK")
            return False
        if data is None or data.empty:
            CTkMessagebox(title="Error", message=self.lang.get("no_data_loaded"), icon="cancel", option_1="OK")
            return False
        if not getattr(self, "output_folder", None):
            CTkMessagebox(
                title=self.lang.get("error"),
                message=self.lang.get("select_output_first"),
                icon="cancel",
                option_1="OK",
            )
            return False
        column_links = dict(getattr(self, "column_links", {}))
        if not self._confirm_missing_fields(
            templates, [str(c) for c in data.columns], column_links
        ):
            return False
        generation_data = data.copy(deep=True)
        output_folder = self.output_folder
        markers = list(self.markers)
        marker_rules = {
            marker: dict(rules)
            for marker, rules in self.marker_rules.items()
        }
        self._generation_queue = queue.Queue()
        self._set_generation_busy(True)
        self._generation_thread = threading.Thread(
            target=self._generation_worker,
            args=(
                templates,
                generation_data,
                output_folder,
                markers,
                marker_rules,
                self._filename_column(),
                column_links,
            ),
            daemon=True,
        )
        self._generation_thread.start()
        self.root.after(100, self._poll_generation_events)
        return True

    def _confirm_missing_fields(self, templates, columns, column_links):
        """Avisa si una plantilla quedaria con espacios sin llenar."""
        lines = []
        for template in templates:
            try:
                missing = missing_fields(template, columns, column_links)
            except Exception:
                continue  # la generacion mostrara el error de la plantilla
            if missing:
                lines.append(f"{path.basename(template)}: {', '.join(missing)}")
        if not lines:
            return True
        answer = CTkMessagebox(
            title=self.lang.get("warning"),
            message=self.lang.get("missing_fields").format(
                details="\n".join(lines)
            ),
            icon="warning",
            option_1=self.lang.get("yes"),
            option_2=self.lang.get("no"),
        )
        return answer.get() == self.lang.get("yes")

    def _generation_worker(
        self,
        templates,
        data,
        output_folder,
        markers,
        marker_rules,
        filename_column=None,
        column_links=None,
    ):
        try:
            if len(templates) == 1:
                template = templates[0]
                file_manager = FileManager(
                    template=template,
                    output_folder=output_folder,
                    markers=markers,
                    marker_rules=marker_rules,
                    column_links=column_links,
                )
                generated_files = file_manager.generate_documents(
                    data,
                    filename_column=filename_column,
                    progress=lambda current, total: self._generation_queue.put((
                        "progress",
                        {
                            "completed": current,
                            "total": total,
                            "template_index": 1,
                            "template_count": 1,
                            "template": template,
                        },
                    )),
                )
            else:
                results = FileManager.generate_from_templates(
                    templates=templates,
                    data=data,
                    output_folder=output_folder,
                    markers=markers,
                    marker_rules=marker_rules,
                    filename_column=filename_column,
                    column_links=column_links,
                    progress=lambda completed, total, template_index,
                    template_count, template: self._generation_queue.put((
                        "progress",
                        {
                            "completed": completed,
                            "total": total,
                            "template_index": template_index,
                            "template_count": template_count,
                            "template": template,
                        },
                    )),
                )
                generated_files = [
                    generated_file
                    for result in results
                    for generated_file in result["files"]
                ]
        except Exception as error:
            self._generation_queue.put(("error", error))
            return

        self._generation_queue.put((
            "done",
            {
                "count": len(generated_files),
                "templates": len(templates),
            },
        ))

    def _set_generation_busy(self, busy):
        self._generation_active = busy
        state = "disabled" if busy else "normal"
        self.generate_docs_button.configure(state=state)
        self.generate_selected_button.configure(state=state)
        if busy:
            self.generation_progress_frame.grid()
            self.generation_progress_bar.set(0)
            self.generation_status_label.configure(
                text=self.lang.get("generation_preparing"),
                text_color=color("muted"),
            )

    def _poll_generation_events(self):
        latest_progress = None
        terminal_event = None
        while True:
            try:
                event_type, payload = self._generation_queue.get_nowait()
            except queue.Empty:
                break
            if event_type == "progress":
                latest_progress = payload
            else:
                terminal_event = (event_type, payload)

        if latest_progress is not None:
            self._show_generation_progress(latest_progress)

        if terminal_event is not None:
            event_type, payload = terminal_event
            if event_type == "done":
                self._on_generation_done(payload)
            else:
                self._on_generation_error(payload)
            return

        if self._generation_active:
            self.root.after(100, self._poll_generation_events)

    def _show_generation_progress(self, progress):
        total = max(1, progress["total"])
        self.generation_progress_bar.set(progress["completed"] / total)
        self.generation_status_label.configure(
            text=self.lang.get("generation_progress").format(
                template_index=progress["template_index"],
                template_count=progress["template_count"],
                template=path.basename(progress["template"]),
                completed=progress["completed"],
                total=progress["total"],
            ),
            text_color=color("text"),
        )

    def _on_generation_done(self, result):
        self._set_generation_busy(False)
        self.generation_progress_bar.set(1)
        message = self.lang.get("generated_documents_summary").format(
            count=result["count"],
            templates=result["templates"],
        )
        self.generation_status_label.configure(
            text=message,
            text_color=color("success"),
        )
        CTkMessagebox(
            title=self.lang.get("success"),
            message=message,
            icon="check",
            option_1="OK",
        )

    def _on_generation_error(self, error):
        self._set_generation_busy(False)
        message = self.lang.get("generation_failed").format(error=error)
        self.generation_status_label.configure(
            text=message,
            text_color=color("danger"),
        )
        CTkMessagebox(
            title=self.lang.get("error"),
            message=message,
            icon="cancel",
            option_1="OK",
        )

    def generate_documents(self):
        self._generate_documents_from_data(self.data)

    def generate_selected_documents(self):
        if self.data is None or self.data.empty:
            CTkMessagebox(
                title=self.lang.get("error"),
                message=self.lang.get("no_data_loaded"),
                icon="cancel",
                option_1="OK",
            )
            return
        checked_rows = self._checked_record_indices()
        if not checked_rows:
            CTkMessagebox(
                title=self.lang.get("warning"),
                message=self.lang.get("no_checked_records"),
                icon="warning",
                option_1="OK",
            )
            return
        selected_data = self.data.iloc[checked_rows].reset_index(drop=True)
        self._generate_documents_from_data(selected_data)
