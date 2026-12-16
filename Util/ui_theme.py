import tkinter as tk

import customtkinter as ctt

FONT_FAMILY = "Segoe UI"
RADIUS = 10

COLORS = {
    "app_bg": ("#F3F6F8", "#10171C"),
    "surface": ("#FFFFFF", "#172027"),
    "surface_alt": ("#EAF0F4", "#1F2A32"),
    "border": ("#D6E0E6", "#31404A"),
    "text": ("#17242D", "#EDF3F6"),
    "muted": ("#60717C", "#9FB0BA"),
    "accent": ("#126782", "#2F7E99"),
    "accent_hover": ("#0E5369", "#286F87"),
    "accent_soft": ("#DCEEF3", "#183743"),
    "danger": ("#B42318", "#E06C63"),
    "danger_hover": ("#8F1C13", "#C95750"),
    "success": ("#2D6A4F", "#62B58A"),
}


class DockGenWindow(ctt.CTk):
    pass


class DockGenToplevel(ctt.CTkToplevel):
    def make_modal(self, parent=None):
        if parent is not None:
            self.transient(parent)
        self.after_idle(self._grab_when_viewable)

    def _grab_when_viewable(self, attempts=0):
        try:
            if not self.winfo_exists():
                return
            if self.winfo_viewable():
                self.lift()
                self.grab_set()
                self.focus_set()
                return
            if attempts < 100:
                self._retry_modal_grab(attempts)
        except tk.TclError:
            if attempts < 100:
                self._retry_modal_grab(attempts)

    def _retry_modal_grab(self, attempts):
        try:
            self.after(
                10,
                lambda: self._grab_when_viewable(attempts + 1),
            )
        except tk.TclError:
            pass


def color(name):
    return COLORS[name]


def current_color(name):
    light, dark = COLORS[name]
    return dark if ctt.get_appearance_mode() == "Dark" else light


def apply_app_theme():
    ctt.set_appearance_mode("system")
    ctt.set_default_color_theme("blue")


def primary_button():
    return {
        "height": 38,
        "corner_radius": RADIUS,
        "fg_color": color("accent"),
        "hover_color": color("accent_hover"),
        "text_color": ("#FFFFFF", "#FFFFFF"),
        "font": ctt.CTkFont(family=FONT_FAMILY, size=13, weight="bold"),
    }


def secondary_button():
    return {
        "height": 38,
        "corner_radius": RADIUS,
        "fg_color": "transparent",
        "hover_color": color("accent_soft"),
        "border_width": 1,
        "border_color": color("border"),
        "text_color": color("text"),
        "font": ctt.CTkFont(family=FONT_FAMILY, size=13),
    }


def danger_button():
    return {
        "height": 38,
        "corner_radius": RADIUS,
        "fg_color": "transparent",
        "hover_color": color("surface_alt"),
        "border_width": 1,
        "border_color": color("border"),
        "text_color": color("danger"),
        "font": ctt.CTkFont(family=FONT_FAMILY, size=13),
    }


def panel(master, **kwargs):
    options = {
        "master": master,
        "corner_radius": RADIUS + 2,
        "fg_color": color("surface"),
        "border_width": 1,
        "border_color": color("border"),
    }
    options.update(kwargs)
    return ctt.CTkFrame(**options)
