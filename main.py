"""Entry point: python main.py"""
from inspector.ui.app import InspectorApp


def main() -> None:
    app = InspectorApp()
    app.mainloop()


if __name__ == "__main__":
    main()
