"""OmniView 主题：深色、无渐变、低重绘开销的扁平样式。"""

BG = "#111318"
PANEL = "#171a21"
PANEL_2 = "#1d212a"
BORDER = "#272c37"
TEXT = "#dfe4ec"
TEXT_DIM = "#8b93a3"
ACCENT = "#4c8dff"
ACCENT_DIM = "#2f5ea8"
PAPER = "#ffffff"

QSS = f"""
* {{ outline: 0; }}
QWidget {{
    background: {BG};
    color: {TEXT};
    font-family: "Microsoft YaHei UI", "Segoe UI";
    font-size: 12px;
}}
QToolBar {{
    background: {PANEL};
    border: 0;
    border-bottom: 1px solid {BORDER};
    padding: 2px 6px;
    spacing: 4px;
}}
QToolButton {{
    background: transparent;
    border: 1px solid transparent;
    border-radius: 5px;
    padding: 4px 8px;
    color: {TEXT};
}}
QToolButton:hover {{ background: {PANEL_2}; border-color: {BORDER}; }}
QToolButton:pressed {{ background: {ACCENT_DIM}; }}
QToolButton:disabled {{ color: #4b515e; }}
QToolButton:checked {{ background: {ACCENT_DIM}; }}
QPushButton {{
    background: {PANEL_2};
    border: 1px solid {BORDER};
    border-radius: 5px;
    padding: 4px 10px;
}}
QPushButton:hover {{ border-color: {ACCENT_DIM}; }}
QTabWidget::pane {{ border: 0; }}
QTabBar {{ background: {PANEL}; }}
QTabBar::tab {{
    background: {PANEL};
    color: {TEXT_DIM};
    border: 0;
    border-right: 1px solid {BORDER};
    padding: 6px 14px;
    max-width: 220px;
}}
QTabBar::tab:selected {{ background: {BG}; color: {TEXT}; border-top: 2px solid {ACCENT}; }}
QTabBar::tab:hover {{ color: {TEXT}; }}
QStatusBar {{
    background: {PANEL};
    border-top: 1px solid {BORDER};
    color: {TEXT_DIM};
}}
QStatusBar QLabel {{ color: {TEXT_DIM}; padding: 0 6px; }}
QScrollBar:vertical {{ background: transparent; width: 10px; margin: 0; }}
QScrollBar:horizontal {{ background: transparent; height: 10px; margin: 0; }}
QScrollBar::handle:vertical {{ background: #333a47; min-height: 30px; border-radius: 5px; }}
QScrollBar::handle:horizontal {{ background: #333a47; min-width: 30px; border-radius: 5px; }}
QScrollBar::handle:hover {{ background: #46505f; }}
QScrollBar::add-line, QScrollBar::sub-line {{ height: 0; width: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}
QListWidget {{
    background: {PANEL};
    border: 0;
    border-right: 1px solid {BORDER};
    padding: 4px;
}}
QListWidget::item {{ border-radius: 4px; padding: 3px; color: {TEXT_DIM}; }}
QListWidget::item:selected {{ background: {ACCENT_DIM}; color: #fff; }}
QLineEdit {{
    background: {PANEL_2};
    border: 1px solid {BORDER};
    border-radius: 5px;
    padding: 4px 8px;
    selection-background-color: {ACCENT_DIM};
}}
QLineEdit:focus {{ border-color: {ACCENT}; }}
QTableView {{
    background: {PAPER};
    color: #1b1e24;
    border: 0;
    gridline-color: #dfe3ea;
    selection-background-color: #cfe0ff;
    selection-color: #10131a;
}}
QHeaderView::section {{
    background: #eef1f6;
    color: #4b5361;
    border: 0;
    border-right: 1px solid #dfe3ea;
    border-bottom: 1px solid #cfd5e0;
    padding: 3px 6px;
}}
QTextEdit {{
    background: {PAPER};
    color: #1b1e24;
    border: 0;
    selection-background-color: #b8d3ff;
}}
QFrame#Rail {{ background: {PANEL}; border-right: 1px solid {BORDER}; }}
QFrame#Bar {{ background: {PANEL}; border-bottom: 1px solid {BORDER}; }}
QLabel#Badge {{ color: {TEXT_DIM}; background: {PANEL_2}; border-radius: 4px; padding: 2px 7px; }}
QToolTip {{ background: {PANEL_2}; color: {TEXT}; border: 1px solid {BORDER}; padding: 4px; }}
QMenu {{ background: {PANEL_2}; border: 1px solid {BORDER}; padding: 4px; }}
QMenu::item {{ padding: 5px 24px 5px 16px; border-radius: 4px; }}
QMenu::item:selected {{ background: {ACCENT_DIM}; }}
"""
