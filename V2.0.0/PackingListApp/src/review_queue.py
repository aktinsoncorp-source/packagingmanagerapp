"""Show packing exceptions next to their page in the source PDF."""
from pathlib import Path
import re
import tkinter as tk
from tkinter import ttk

from PIL import ImageTk


def source_pdf(folder, value):
    if not value:
        return None
    folder = Path(folder).resolve()
    path = (folder / value).resolve()
    return path if path.is_relative_to(folder) and path.suffix.lower() == '.pdf' else None


def review_issues(folder, entries, reconciliation, source_issues):
    issues = list(reconciliation.get('issues', []))
    already_reported = {(issue.get('path'), issue.get('detail')) for issue in issues}
    sku_issues = {(issue.get('path'), issue.get('order_id'), issue.get('product'), issue.get('variation'))
                  for issue in issues if issue.get('kind') == 'missing_sku'}
    for entry in entries:
        status, message = entry.get('status'), entry.get('message', '')
        if status not in ('ERROR', 'COURIER') and not entry.get('requires_revision'):
            continue
        if (entry['path'], message) in already_reported:
            continue
        page = re.search(r'\bPage (\d+)\b', message, re.I)
        order = re.search(r'\bOrder ([A-Z0-9-]+)\b', message)
        issues.append({'kind': 'packing_file', 'severity': 'error' if status == 'ERROR' else 'review',
                       'title': {'ERROR': 'Packing list needs review', 'COURIER': 'Choose courier'}.get(status, 'Changed packing list'),
                       'detail': message, 'path': entry['path'], 'page': int(page[1]) if page else None,
                       'order_id': order[1] if order else '', 'platform': entry.get('platform', '')})
    for item in source_issues:
        if 'missing_sku' not in item.get('reasons', []):
            continue
        for source in item.get('sources', []):
            path = source_pdf(folder, source.get('path'))
            if path is None:
                continue
            relative = path.relative_to(Path(folder).resolve()).as_posix()
            order_id, product = source.get('order_id', ''), source.get('product', '')
            variation = source.get('variation', '')
            signature = (relative, order_id, product, variation)
            if signature in sku_issues:
                continue
            sku_issues.add(signature)
            detail = f'{product}\n{variation}\nOrder {order_id}\nThe seller SKU is missing or unusable in this PDF.'
            issues.append({'kind': 'missing_sku', 'severity': 'caution', 'title': 'Missing Seller SKU in PDF',
                'detail': detail, 'path': relative,
                           'order_id': order_id, 'platform': source.get('platform', '')})
    return sorted(issues, key=lambda issue: (issue.get('severity') != 'error', issue.get('path', '')))


def locate_page(document, order_id):
    if not order_id:
        return None
    pattern = re.compile(r'(?<![A-Z0-9])' + re.escape(order_id) + r'(?![A-Z0-9])', re.I)
    for index in range(len(document)):
        page = document[index]
        try:
            text = page.get_textpage()
            try:
                if pattern.search(text.get_text_range()):
                    return index + 1
            finally:
                text.close()
        finally:
            page.close()
    return None


class ReviewQueue(tk.Toplevel):
    def __init__(self, parent, folder, issues, counts, allow_continue=False,
                 on_review=None, review_paths=()):
        super().__init__(parent)
        self.folder, self.issues = Path(folder), issues
        self.on_review = on_review
        self.review_paths = set(review_paths)
        self.path = self.document = self.image = None
        self.page_number = 1
        self.zoom = 1.0
        self.result = False
        self._render_id = None
        self.title('Pre-print review')
        self.transient(parent)
        self.minsize(780, 480)
        width = min(1080, parent.winfo_screenwidth() - 30)
        height = min(680, parent.winfo_screenheight() - 95)
        self.geometry(f'{width}x{height}+{max(0, (parent.winfo_screenwidth()-width)//2)}+24')
        self.protocol('WM_DELETE_WINDOW', self._close)
        self.bind('<Escape>', lambda event: self._close())

        outer = ttk.Frame(self, style='App.TFrame', padding=(14, 10))
        outer.pack(fill='both', expand=True)
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(2, weight=1)
        ttk.Label(outer, text='Pre-print review', style='Section.TLabel').grid(row=0, column=0, sticky='w')
        comparison = (f'{counts.get("matched_shipments", 0)} matched  ·  '
                      f'{counts.get("packing_shipments", 0)} packing shipments  ·  '
                      f'{counts.get("waybill_shipments", 0)} waybill shipments')
        if not counts.get('waybill_files'):
            comparison = 'Waybill comparison is available when waybill PDFs are in the dated folder.'
        cautions = sum(issue.get('severity') == 'caution' for issue in issues)
        summary = f'{len(issues) - cautions} issues'
        if cautions:
            summary += f', {cautions} cautions'
        ttk.Label(outer, text=f'{summary}  ·  {comparison}', style='Muted.TLabel').grid(
            row=1, column=0, sticky='w', pady=(4, 9))

        panels = ttk.Panedwindow(outer, orient='horizontal')
        panels.grid(row=2, column=0, sticky='nsew')
        left = ttk.Frame(panels, style='Paper.TFrame', padding=9)
        right = ttk.Frame(panels, style='Paper.TFrame', padding=9)
        panels.add(left, weight=2)
        panels.add(right, weight=3)
        left.rowconfigure(0, weight=1)
        left.columnconfigure(0, weight=1)
        right.rowconfigure(1, weight=1)
        right.columnconfigure(0, weight=1)

        self.tree = ttk.Treeview(left, columns=('issue', 'reference'), show='headings', selectmode='browse', height=7)
        self.tree.heading('issue', text='Issue')
        self.tree.heading('reference', text='Order / file')
        self.tree.column('issue', width=190, minwidth=145)
        self.tree.column('reference', width=145, minwidth=110)
        self.tree.grid(row=0, column=0, sticky='nsew')
        tree_scroll = ttk.Scrollbar(left, command=self.tree.yview)
        tree_scroll.grid(row=0, column=1, sticky='ns')
        self.tree.configure(yscrollcommand=tree_scroll.set)
        self.tree.tag_configure('error', foreground='#903519')
        self.tree.tag_configure('caution', foreground='#75500B')
        for index, issue in enumerate(self.issues):
            self.tree.insert('', 'end', str(index), values=(issue['title'], issue.get('order_id') or
                             Path(issue.get('path', '')).name), tags=(issue.get('severity', ''),))
        self.tree.bind('<<TreeviewSelect>>', self._selected)

        self.details = tk.Text(left, wrap='word', width=34, height=6, padx=9, pady=8,
                               font=('Segoe UI', 10), relief='flat')
        self.details.grid(row=1, column=0, sticky='ew', pady=(8, 0))
        details_scroll = ttk.Scrollbar(left, command=self.details.yview)
        details_scroll.grid(row=1, column=1, sticky='ns', pady=(8, 0))
        self.details.configure(yscrollcommand=details_scroll.set)

        self.caption = tk.StringVar()
        ttk.Label(right, textvariable=self.caption, style='PaperSection.TLabel', wraplength=480).grid(
            row=0, column=0, sticky='ew', pady=(0, 6))
        self.canvas = tk.Canvas(right, background='#dadee0', highlightthickness=0, width=425, height=260)
        self.canvas.grid(row=1, column=0, sticky='nsew')
        vertical = ttk.Scrollbar(right, command=self.canvas.yview)
        horizontal = ttk.Scrollbar(right, orient='horizontal', command=self.canvas.xview)
        vertical.grid(row=1, column=1, sticky='ns')
        horizontal.grid(row=2, column=0, sticky='ew')
        self.canvas.configure(xscrollcommand=horizontal.set, yscrollcommand=vertical.set)
        self.canvas.bind('<MouseWheel>', lambda event: self.canvas.yview_scroll(-int(event.delta / 120) * 3, 'units'))
        self.canvas.bind('<Configure>', self._schedule_render)
        toolbar = ttk.Frame(right, style='Paper.TFrame')
        toolbar.grid(row=3, column=0, sticky='ew', pady=(6, 0))
        self.previous = ttk.Button(toolbar, text='Previous', command=lambda: self._move(-1))
        self.next_page = ttk.Button(toolbar, text='Next', command=lambda: self._move(1))
        self.page_text = tk.StringVar()
        self.previous.pack(side='left')
        ttk.Label(toolbar, textvariable=self.page_text, style='CardMuted.TLabel').pack(side='left', padx=6)
        self.next_page.pack(side='left')
        self.zoom_button = ttk.Button(toolbar, text='Zoom in', command=self._toggle_zoom)
        self.zoom_button.pack(side='left', padx=(8, 0))

        buttons = ttk.Frame(outer, style='App.TFrame')
        buttons.grid(row=3, column=0, sticky='ew', pady=(9, 0))
        self.open_pdf = ttk.Button(buttons, text='Open PDF', command=lambda: parent.open_path(self.path))
        self.open_pdf.pack(side='left')
        self.other = ttk.Button(buttons, text='Compare PDF', command=self._compare)
        self.other.pack(side='left', padx=6)
        self.resolve = ttk.Button(buttons, text='Review issue', command=self._resolve)
        self.resolve.pack(side='left')
        close = ttk.Button(buttons, text='Close', command=self._close)
        close.pack(side='right')
        if allow_continue:
            ttk.Button(buttons, text='Continue to generate', command=self._continue).pack(side='right', padx=(0, 7))
        self.grab_set()
        if issues:
            self.tree.selection_set('0')
            self.tree.focus('0')
            self.tree.focus_set()
        else:
            self._selected()
            close.focus_set()

    def _current(self):
        selected = self.tree.selection()
        return self.issues[int(selected[0])] if selected else {}

    def _selected(self, event=None):
        issue = self._current()
        self.details.configure(state='normal')
        self.details.delete('1.0', 'end')
        self.details.insert('1.0', issue.get('detail', 'No exceptions for the current date.'))
        self.details.configure(state='disabled')
        self.other.configure(text='Compare PDF', state='normal' if issue.get('related_path') else 'disabled')
        is_sku = issue.get('kind') == 'missing_sku'
        has_row = self.review_paths.intersection((issue.get('path'), issue.get('related_path')))
        self.resolve.configure(text='Go to source row', state='normal' if self.on_review and has_row and not is_sku else 'disabled')
        self._show_source(issue.get('path'), issue.get('page'), issue.get('order_id'))

    def _resolve(self):
        issue = self._current()
        if issue.get('kind') != 'missing_sku' and self.on_review:
            self._close()
            self.on_review(issue)

    def _compare(self):
        issue = self._current()
        related = source_pdf(self.folder, issue.get('related_path'))
        using_related = self.path == related
        self.other.configure(text='Compare PDF' if using_related else 'Primary PDF')
        self._show_source(issue.get('path' if using_related else 'related_path'),
                          issue.get('page' if using_related else 'related_page'), issue.get('order_id'))

    def _show_source(self, value, page_number, order_id):
        import pypdfium2 as pdfium

        if self.document is not None:
            self.document.close()
            self.document = None
        self.path = source_pdf(self.folder, value)
        self.caption.set('Source preview')
        if self.path and self.path.is_file():
            try:
                self.document = pdfium.PdfDocument(self.path)
                located = page_number or locate_page(self.document, order_id)
                self.page_number = max(1, min(len(self.document), located or 1))
                suffix = '  ·  Page not identified' if order_id and not located else ''
                self.caption.set(self.path.name + suffix)
            except (OSError, ValueError, RuntimeError) as exc:
                self.caption.set(f'Cannot preview {self.path.name}: {exc}')
        elif value:
            self.caption.set('Source PDF unavailable')
        self.open_pdf.configure(state='normal' if self.path and self.path.is_file() else 'disabled')
        self.canvas.xview_moveto(0)
        self.canvas.yview_moveto(0)
        self._schedule_render()

    def _move(self, direction):
        if self.document is not None:
            self.page_number = min(len(self.document), max(1, self.page_number + direction))
            self.canvas.yview_moveto(0)
            self._schedule_render()

    def _toggle_zoom(self):
        self.zoom = 1.6 if self.zoom == 1.0 else 1.0
        self.zoom_button.configure(text='Fit width' if self.zoom != 1.0 else 'Zoom in')
        self._schedule_render()

    def _schedule_render(self, event=None):
        if self._render_id is not None:
            self.after_cancel(self._render_id)
        self._render_id = self.after(45, self._render)

    def _render(self):
        self._render_id = None
        self.canvas.delete('all')
        total = len(self.document) if self.document is not None else 0
        self.previous.configure(state='normal' if total and self.page_number > 1 else 'disabled')
        self.next_page.configure(state='normal' if self.page_number < total else 'disabled')
        self.zoom_button.configure(state='normal' if total else 'disabled')
        self.page_text.set(f'{self.page_number} / {total}' if total else '')
        if not total:
            return
        try:
            page = self.document[self.page_number - 1]
            try:
                width, _ = page.get_size()
                scale = max(0.2, min(2.4, (self.canvas.winfo_width() - 12) / width * self.zoom))
                bitmap = page.render(scale=scale)
                try:
                    self.image = ImageTk.PhotoImage(bitmap.to_pil(), master=self)
                finally:
                    bitmap.close()
            finally:
                page.close()
        except (OSError, ValueError, RuntimeError) as exc:
            self.caption.set(f'Unable to render page {self.page_number}: {exc}')
            return
        self.canvas.create_image(6, 6, anchor='nw', image=self.image)
        self.canvas.configure(scrollregion=(0, 0, self.image.width() + 12, self.image.height() + 12))

    def _continue(self):
        self.result = True
        self._close()

    def _close(self):
        if self._render_id is not None:
            self.after_cancel(self._render_id)
        if self.document is not None:
            self.document.close()
        self.destroy()
