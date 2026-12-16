from Util.MyApp import MyApp
from Util.ui_theme import DockGenWindow, apply_app_theme


def main():
    apply_app_theme()
    root = DockGenWindow()
    MyApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
