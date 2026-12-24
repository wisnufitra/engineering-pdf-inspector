"""Colours and fonts. Colour pairs are (light, dark) as CustomTkinter expects."""

PRIMARY = "#004F9F"
PRIMARY_HOVER = "#003D7A"
SIDEBAR_BG = ("#004F9F", "#0B1F3A")
SIDEBAR_TEXT_MUTED = "#AECFEB"
APP_BG = ("#F4F6F9", "#14181F")
CARD_BG = ("#FFFFFF", "#1E242D")
CARD_BORDER = ("#E0E4EA", "#2C3440")
TEXT = ("#1F2933", "#E6EAF0")
TEXT_MUTED = ("#6B7785", "#8D99A8")
ACCENT_TEXT = ("#004F9F", "#6CB2F5")
DANGER = "#C62828"
DANGER_HOVER = "#9F1F1F"
SUCCESS = "#217346"
SUCCESS_HOVER = "#185A36"
WORD_BLUE = "#2B579A"
WORD_BLUE_HOVER = "#1F4378"
CSV_GREY = "#5B6770"
CSV_GREY_HOVER = "#46515A"

FONT = "Segoe UI"
MONO = "Consolas"

# ttk.Treeview palettes (plain strings, selected by current appearance mode)
TREE = {
    "Light": {"bg": "#FFFFFF", "fg": "#1F2933", "head_bg": "#E8EEF6", "head_fg": "#004F9F",
              "sel": "#CFE3F8", "reply_bg": "#F2F7FC", "muted": "#6B7785"},
    "Dark": {"bg": "#1E242D", "fg": "#E6EAF0", "head_bg": "#28313D", "head_fg": "#6CB2F5",
             "sel": "#2F5A8A", "reply_bg": "#232B36", "muted": "#8D99A8"},
}
