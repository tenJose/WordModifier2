import customtkinter as ctt
from Util.LanguageManager import LanguageManager
from Util.ui_theme import (
    DockGenToplevel,
    FONT_FAMILY,
    RADIUS,
    color,
    primary_button,
)


class _ItemSelector(DockGenToplevel):
    def __init__(self, parent, title, help_text, items):
        super().__init__(parent)
        self.title(title)
        self.geometry("620x460")
        self.configure(fg_color=color("app_bg"))
        self.selected_index = None
        self.make_modal(parent)

        label = ctt.CTkLabel(
            self,
            text=help_text,
            text_color=color("text"),
            justify="left",
            font=ctt.CTkFont(family=FONT_FAMILY, size=18, weight="bold"),
        )
        label.pack(anchor="w", padx=24, pady=(24, 12))

        scroll_frame = ctt.CTkScrollableFrame(
            self,
            corner_radius=RADIUS + 2,
            fg_color=color("surface"),
            border_width=1,
            border_color=color("border"),
        )
        scroll_frame.pack(padx=24, pady=(0, 24), fill="both", expand=True)

        for index, item_text in enumerate(items):
            button = ctt.CTkButton(
                master=scroll_frame,
                text=item_text,
                anchor="w",
                command=lambda selected=index: self.select_item(selected),
                **primary_button(),
            )
            button.pack(fill="x", padx=14, pady=7)

    def select_item(self, index):
        self.selected_index = index
        self.destroy()


class TableSelector(_ItemSelector):
    def __init__(self, parent, tables_data, lang=None):
        self.lang = lang or LanguageManager()
        items = [
            self._preview(index, table)
            for index, table in enumerate(tables_data)
        ]
        super().__init__(
            parent,
            self.lang.get("select_table"),
            self.lang.get("select_table_help"),
            items,
        )

    def _preview(self, index, table):
        frame = getattr(table, "data", table)
        headers = [str(column) for column in list(frame.columns)[:4]]
        title = self.lang.get("table_number").format(number=index + 1)
        candidate_name = getattr(table, "name", None)
        if candidate_name and not candidate_name.startswith(("table_", "detected_table_")):
            title += f" · {candidate_name}"
        sheet_name = getattr(table, "sheet_name", None)
        if sheet_name:
            title += " · " + self.lang.get("sheet_name").format(name=sheet_name)
        cell_range = getattr(table, "cell_range", None)
        if cell_range:
            title += f" · {cell_range}"
        title += " · " + self.lang.get("table_dimensions").format(
            rows=len(frame.index),
            columns=len(frame.columns),
        )
        if headers:
            title += "\n" + " | ".join(headers)
            if len(frame.columns) > len(headers):
                title += "…"
        return title


class SheetSelector(_ItemSelector):
    def __init__(self, parent, sheet_names, lang=None):
        self.lang = lang or LanguageManager()
        items = [
            self.lang.get("sheet_number").format(number=index + 1, name=name)
            for index, name in enumerate(sheet_names)
        ]
        super().__init__(
            parent,
            self.lang.get("select_sheet"),
            self.lang.get("select_sheet_help"),
            items,
        )
