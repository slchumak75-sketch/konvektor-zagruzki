"""Проверка настоящих заголовков и цветов виджетов в Windows CI."""
from konvektor.gui import KonvertorApp, PREVIEW_COLUMNS, NAVY, BG_SOFT
from tkinter import ttk
from konvektor.pick import SourceDialog, TEXT, BG

app = KonvertorApp()
try:
    app.update()
    assert app.winfo_exists()
    assert "headings" in tuple(map(str, app.tk.splitlist(app.preview.cget("show"))))
    for title in PREVIEW_COLUMNS:
        assert app.preview.heading(title, "text") == title
    style = ttk.Style(app)
    assert style.lookup("Grid.Treeview.Heading", "foreground").lower() == NAVY.lower()
    assert style.lookup("Grid.Treeview.Heading", "background").lower() == BG_SOFT.lower()
    assert NAVY != BG_SOFT
    assert "Pill.background" not in str(style.layout("Header.TButton"))
    assert app.source_btn.winfo_viewable()
    dialog = SourceDialog(app, ['Бета', 'Альфа'], on_done=lambda *_: None)
    app.update()
    try:
        assert list(dialog.supplier_checks) == ['Альфа', 'Бета']
        assert dialog.supplier_checks['Альфа'].winfo_viewable()
        assert style.lookup("Supplier.TCheckbutton", "foreground").lower() == TEXT.lower()
        assert style.lookup("Supplier.TCheckbutton", "background").lower() == BG.lower()
        dialog.supplier_checks['Альфа'].invoke()
        assert dialog.supplier_value() == 'Альфа'
    finally:
        dialog.win.destroy()
    print("Windows Tk GUI, headings and supplier selection: OK")
except Exception:
    import traceback
    message = traceback.format_exc().encode("ascii", "backslashreplace").decode("ascii")
    print("::error::" + message.replace("%", "%25").replace("\n", "%0A").replace("\r", "%0D"))
    raise
finally:
    app.destroy()
