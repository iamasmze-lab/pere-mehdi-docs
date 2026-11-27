"""
Père Mehdi Docs - Lecteur de documents PDF, Word et Excel.
Ouvrir un fichier, le lire, et l'enregistrer sur l'appareil.
Windows (.exe) et Android (.apk) - Flet.
"""
import os
import shutil
import sys
import threading

import flet as ft

import lecteurs as L

APP = "Père Mehdi Docs"
IS_ANDROID = hasattr(sys, "getandroidapilevel") or "ANDROID_ROOT" in os.environ
COLORS = {"pdf": ft.Colors.RED_600, "word": ft.Colors.BLUE_700, "excel": ft.Colors.GREEN_700}
ICONS = {"pdf": ft.Icons.PICTURE_AS_PDF, "word": ft.Icons.DESCRIPTION, "excel": ft.Icons.TABLE_CHART}
LABELS = {"pdf": "PDF", "word": "Word", "excel": "Excel"}


def save_folder():
    if IS_ANDROID:
        for p in ("/storage/emulated/0/Download/Pere Mehdi Docs", "/sdcard/Download/Pere Mehdi Docs"):
            try:
                os.makedirs(p, exist_ok=True)
                t = os.path.join(p, ".t")
                open(t, "w").close()
                os.remove(t)
                return p
            except Exception:
                continue
        p = os.path.join(os.environ.get("FLET_APP_STORAGE_DATA", os.getcwd()), "Documents")
    else:
        p = os.path.join(os.path.expanduser("~"), "Documents", "Pere Mehdi Docs")
    os.makedirs(p, exist_ok=True)
    return p


def unique_path(folder, name):
    base, ext = os.path.splitext(name)
    dest = os.path.join(folder, name)
    n = 1
    while os.path.exists(dest):
        dest = os.path.join(folder, f"{base} ({n}){ext}")
        n += 1
    return dest


def human_size(b):
    for u in ("o", "Ko", "Mo", "Go"):
        if b < 1024:
            return f"{b:.0f} {u}"
        b /= 1024
    return f"{b:.1f} To"


def main(page: ft.Page):
    page.title = APP
    page.theme_mode = ft.ThemeMode.LIGHT
    page.theme = ft.Theme(color_scheme_seed=ft.Colors.INDIGO)
    page.padding = 0
    if not IS_ANDROID:
        page.window.width = 1000
        page.window.height = 800

    state = {"path": None, "kind": None, "pdf": None, "page": 0, "zoom": 1.6, "hits": [], "hit_i": 0}
    body = ft.Container(expand=True)

    def snack(msg):
        page.open(ft.SnackBar(ft.Text(msg), duration=4000))

    # ============================================================ ENREGISTRER
    def on_save_dialog(e: ft.FilePickerResultEvent):
        if not e.path:
            return
        dest = e.path
        if not os.path.splitext(dest)[1]:
            dest += os.path.splitext(state["path"])[1]
        try:
            shutil.copyfile(state["path"], dest)
            snack(f"✅ Enregistré : {dest}")
        except Exception as ex:
            snack(f"❌ Erreur : {ex}")

    saver = ft.FilePicker(on_result=on_save_dialog)

    def save_current(e=None):
        src = state["path"]
        if not src:
            return
        name = os.path.basename(src)
        if IS_ANDROID:
            try:
                dest = unique_path(save_folder(), name)
                shutil.copyfile(src, dest)
                snack(f"✅ Enregistré dans Téléchargements › Pere Mehdi Docs\n{os.path.basename(dest)}")
            except Exception as ex:
                snack("❌ Impossible d'enregistrer. Autorisez l'accès aux fichiers dans "
                      f"Paramètres › Applications › Père Mehdi Docs. ({ex})")
        else:
            saver.save_file(dialog_title="Enregistrer le document", file_name=name,
                            initial_directory=save_folder())

    # ============================================================ OUVRIR
    def on_pick(e: ft.FilePickerResultEvent):
        if e.files:
            f = e.files[0]
            if f.path:
                open_doc(f.path)
            else:
                snack("Impossible d'accéder à ce fichier.")

    picker = ft.FilePicker(on_result=on_pick)
    page.overlay.extend([picker, saver])

    def pick(e=None):
        picker.pick_files(dialog_title="Ouvrir un document", allow_multiple=False,
                          file_type=ft.FilePickerFileType.CUSTOM,
                          allowed_extensions=["pdf", "docx", "xlsx", "xlsm", "xls"])

    def open_doc(path):
        kind = L.kind_of(path)
        if kind == "unsupported_old":
            snack("Ce format (.doc, .ppt, .pub) n'est pas pris en charge. "
                  "Utilisez un fichier .docx, .xlsx ou .pdf.")
            return
        if not kind:
            snack("Format non reconnu.")
            return
        if state["pdf"]:
            state["pdf"].close()
            state["pdf"] = None
        state.update(path=path, kind=kind, page=0, hits=[], hit_i=0)
        show_loading(os.path.basename(path))

        def work():
            try:
                if kind == "pdf":
                    state["pdf"] = L.PdfDoc(path)
                    show_pdf()
                elif kind == "word":
                    show_word(L.read_word(path))
                else:
                    show_excel(L.read_excel(path))
            except Exception as ex:
                show_home()
                snack(f"❌ Impossible d'ouvrir ce fichier : {str(ex)[:150]}")
        threading.Thread(target=work, daemon=True).start()

    # ============================================================ BARRE DU HAUT
    def viewer_bar(extra=None):
        kind = state["kind"]
        name = os.path.basename(state["path"])
        page.appbar = ft.AppBar(
            leading=ft.IconButton(ft.Icons.ARROW_BACK, icon_color=ft.Colors.WHITE,
                                  on_click=lambda e: show_home()),
            title=ft.Text(name, size=15, color=ft.Colors.WHITE, max_lines=1,
                          overflow=ft.TextOverflow.ELLIPSIS),
            bgcolor=COLORS[kind],
            actions=(extra or []) + [
                ft.IconButton(ft.Icons.SAVE_ALT, icon_color=ft.Colors.WHITE,
                              tooltip="Enregistrer sur l'appareil", on_click=save_current),
            ],
        )

    def show_loading(name):
        page.appbar = None
        body.content = ft.Column([ft.ProgressRing(), ft.Text(f"Ouverture de {name}…")],
                                 horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                                 alignment=ft.MainAxisAlignment.CENTER, expand=True)
        page.update()

    # ============================================================ PDF
    pdf_img = ft.Image(src_base64="", fit=ft.ImageFit.FIT_WIDTH)
    pdf_text = ft.Text("", selectable=True, size=14)
    pdf_label = ft.Text("", weight=ft.FontWeight.BOLD)
    pdf_search = ft.TextField(hint_text="Rechercher…", dense=True, width=170,
                              prefix_icon=ft.Icons.SEARCH, bgcolor=ft.Colors.WHITE)

    def render_pdf_page():
        doc = state["pdf"]
        i = state["page"]
        pdf_label.value = f"{i + 1} / {doc.count}"
        if doc.can_render:
            pdf_img.src_base64 = doc.page_png_b64(i, state["zoom"])
            pdf_img.width = None
        else:
            pdf_text.value = doc.page_text(i) or "(page sans texte)"
        page.update()

    def go(delta=0, to=None):
        doc = state["pdf"]
        n = state["page"] + delta if to is None else to
        state["page"] = max(0, min(doc.count - 1, n))
        render_pdf_page()

    def zoom(f):
        state["zoom"] = max(0.8, min(4.0, state["zoom"] * f))
        render_pdf_page()

    def do_search(e=None):
        q = (pdf_search.value or "").strip()
        if not q:
            return
        hits = state["pdf"].search(q)
        if not hits:
            snack(f"« {q} » introuvable.")
            return
        if state["hits"] == hits:
            state["hit_i"] = (state["hit_i"] + 1) % len(hits)
        else:
            state["hits"], state["hit_i"] = hits, 0
        snack(f"« {q} » : {len(hits)} page(s). Page {hits[state['hit_i']] + 1}")
        go(to=hits[state["hit_i"]])

    pdf_search.on_submit = do_search

    def show_pdf():
        doc = state["pdf"]
        viewer_bar()
        content = pdf_img if doc.can_render else ft.Container(pdf_text, padding=16,
                                                               bgcolor=ft.Colors.WHITE)
        controls = ft.Row([
            ft.IconButton(ft.Icons.FIRST_PAGE, on_click=lambda e: go(to=0)),
            ft.IconButton(ft.Icons.CHEVRON_LEFT, on_click=lambda e: go(-1)),
            pdf_label,
            ft.IconButton(ft.Icons.CHEVRON_RIGHT, on_click=lambda e: go(1)),
            ft.IconButton(ft.Icons.LAST_PAGE, on_click=lambda e: go(to=doc.count - 1)),
            ft.IconButton(ft.Icons.ZOOM_OUT, on_click=lambda e: zoom(1 / 1.25),
                          visible=doc.can_render),
            ft.IconButton(ft.Icons.ZOOM_IN, on_click=lambda e: zoom(1.25),
                          visible=doc.can_render),
            pdf_search,
        ], wrap=True, alignment=ft.MainAxisAlignment.CENTER, spacing=0)
        body.content = ft.Column([
            ft.Container(controls, bgcolor=ft.Colors.GREY_100, padding=4),
            ft.Container(
                ft.Column([ft.Row([content], scroll=ft.ScrollMode.AUTO,
                                  alignment=ft.MainAxisAlignment.CENTER)],
                          scroll=ft.ScrollMode.AUTO, expand=True),
                expand=True, bgcolor=ft.Colors.GREY_300, padding=6,
                on_long_press=None,
            ),
        ], expand=True, spacing=0)
        render_pdf_page()

    # ============================================================ TABLEAUX
    def data_table(rows, header=True):
        if not rows:
            return ft.Text("(vide)")
        width = max(len(r) for r in rows)
        rows = [r + [""] * (width - len(r)) for r in rows]
        head = rows[0] if header else [L.col_letter(i) if hasattr(L, "col_letter") else str(i + 1)
                                       for i in range(width)]
        data = rows[1:] if header else rows
        return ft.Row([ft.DataTable(
            columns=[ft.DataColumn(ft.Text(h or " ", weight=ft.FontWeight.BOLD)) for h in head],
            rows=[ft.DataRow(cells=[ft.DataCell(ft.Text(c, size=13, selectable=True)) for c in r])
                  for r in data],
            border=ft.border.all(1, ft.Colors.GREY_400),
            vertical_lines=ft.BorderSide(1, ft.Colors.GREY_300),
            horizontal_lines=ft.BorderSide(1, ft.Colors.GREY_300),
            heading_row_color=ft.Colors.GREY_200,
            data_row_min_height=32, data_row_max_height=60, column_spacing=18,
        )], scroll=ft.ScrollMode.AUTO)

    # ============================================================ WORD
    def show_word(blocks):
        viewer_bar()
        items = []
        for b in blocks:
            t = b[0]
            if t == "h1":
                items.append(ft.Text(b[1], size=24, weight=ft.FontWeight.BOLD,
                                     color=ft.Colors.BLUE_900, selectable=True))
            elif t == "h2":
                items.append(ft.Text(b[1], size=19, weight=ft.FontWeight.BOLD,
                                     color=ft.Colors.BLUE_800, selectable=True))
            elif t == "h3":
                items.append(ft.Text(b[1], size=16, weight=ft.FontWeight.BOLD, selectable=True))
            elif t == "li":
                items.append(ft.Row([ft.Text("•", size=15), ft.Text(b[1], size=15, expand=True,
                                     selectable=True)], vertical_alignment=ft.CrossAxisAlignment.START))
            elif t == "p":
                items.append(ft.Text(b[1], size=15, selectable=True,
                                     weight=ft.FontWeight.BOLD if b[2] else None))
            elif t == "table":
                items.append(data_table(b[1]))
            elif t == "image":
                items.append(ft.Image(src_base64=b[1], fit=ft.ImageFit.CONTAIN))
        if not items:
            items.append(ft.Text("Document vide."))
        body.content = ft.Container(
            ft.Container(ft.Column(items, scroll=ft.ScrollMode.AUTO, spacing=10, expand=True),
                         bgcolor=ft.Colors.WHITE, padding=24, border_radius=6,
                         shadow=ft.BoxShadow(blur_radius=6, color=ft.Colors.BLACK26)),
            bgcolor=ft.Colors.GREY_200, padding=10, expand=True)
        page.update()

    # ============================================================ EXCEL
    def show_excel(sheets):
        viewer_bar()
        tabs = []
        for name, rows in sheets.items():
            tabs.append(ft.Tab(text=name, content=ft.Container(
                ft.Column([data_table(rows, header=True)], scroll=ft.ScrollMode.AUTO, expand=True),
                padding=8)))
        if not tabs:
            body.content = ft.Text("Classeur vide.")
        else:
            body.content = ft.Tabs(tabs=tabs, expand=True, scrollable=True,
                                   label_color=ft.Colors.GREEN_800,
                                   indicator_color=ft.Colors.GREEN_700)
        page.update()

    # ============================================================ ACCUEIL
    def saved_docs():
        folder = save_folder()
        out = []
        try:
            for f in os.listdir(folder):
                p = os.path.join(folder, f)
                if os.path.isfile(p) and L.kind_of(p) in ("pdf", "word", "excel"):
                    out.append(p)
        except Exception:
            pass
        out.sort(key=lambda p: os.path.getmtime(p), reverse=True)
        return out

    def show_home():
        if state["pdf"]:
            state["pdf"].close()
            state["pdf"] = None
        page.appbar = None
        docs = saved_docs()
        doc_list = ft.Column(spacing=4)
        for p in docs:
            k = L.kind_of(p)
            doc_list.controls.append(ft.ListTile(
                leading=ft.Icon(ICONS[k], color=COLORS[k], size=34),
                title=ft.Text(os.path.basename(p), max_lines=1, overflow=ft.TextOverflow.ELLIPSIS),
                subtitle=ft.Text(f"{LABELS[k]} • {human_size(os.path.getsize(p))}"),
                on_click=lambda e, path=p: open_doc(path),
            ))
        if not docs:
            doc_list.controls.append(ft.Text("Aucun document enregistré pour l'instant.",
                                             color=ft.Colors.GREY_600, italic=True))

        def fmt_chip(k):
            return ft.Container(ft.Row([ft.Icon(ICONS[k], color=ft.Colors.WHITE, size=18),
                                        ft.Text(LABELS[k], color=ft.Colors.WHITE)], tight=True),
                                bgcolor=COLORS[k], padding=ft.padding.symmetric(6, 12),
                                border_radius=20)

        body.content = ft.Column([
            ft.Container(
                gradient=ft.LinearGradient(colors=[ft.Colors.INDIGO_700, ft.Colors.INDIGO_400]),
                padding=ft.padding.only(20, 40 if IS_ANDROID else 24, 20, 24),
                content=ft.Column([
                    ft.Row([ft.Icon(ft.Icons.FOLDER_OPEN, color=ft.Colors.WHITE, size=36),
                            ft.Text(APP, size=26, weight=ft.FontWeight.BOLD,
                                    color=ft.Colors.WHITE)]),
                    ft.Text("Lire et enregistrer vos documents", color=ft.Colors.WHITE70),
                    ft.Row([fmt_chip("pdf"), fmt_chip("word"), fmt_chip("excel")], wrap=True),
                ], spacing=10),
            ),
            ft.Container(ft.FilledButton("Ouvrir un document", icon=ft.Icons.FILE_OPEN,
                                         on_click=pick, height=56, width=320,
                                         style=ft.ButtonStyle(text_style=ft.TextStyle(size=17))),
                         alignment=ft.alignment.center, padding=20),
            ft.Container(ft.Row([ft.Icon(ft.Icons.SAVE, size=20),
                                 ft.Text("Mes documents enregistrés", weight=ft.FontWeight.BOLD,
                                         size=16)]),
                         padding=ft.padding.only(left=20)),
            ft.Container(ft.Text(save_folder(), size=11, color=ft.Colors.GREY_600, selectable=True),
                         padding=ft.padding.only(left=20)),
            ft.Container(ft.Column([doc_list], scroll=ft.ScrollMode.AUTO, expand=True),
                         padding=ft.padding.symmetric(horizontal=10), expand=True),
        ], expand=True, spacing=4)
        page.update()

    page.add(body)
    show_home()


if __name__ == "__main__":
    ft.app(target=main)
