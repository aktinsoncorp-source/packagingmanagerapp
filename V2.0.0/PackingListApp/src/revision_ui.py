"""Compare saved and current orders before choosing the rows to print."""

from collections import Counter
import tkinter as tk
from tkinter import ttk


STATUSES = {'added': 'New', 'changed': 'Changed', 'unchanged': 'Unchanged', 'removed': 'Removed'}


def line_key(item):
    return (*(' '.join((item.get(field) or '').split()) for field in ('product', 'variation', 'seller_sku')),
            item.get('pieces'), item.get('unit_price'), item.get('total_price'))


def order_text(order, filename='', missing='', compare_to=None):
    if order is None:
        return missing
    header = '  ·  '.join(value for value in (order.get('platform'), order.get('tracking_id')) if value)
    lines = [line for line in (filename, header) if line]
    if lines:
        lines.append('')
    matches = Counter(line_key(item) for item in compare_to.get('items', [])) if compare_to else None
    for item in order.get('items', []):
        changed = ''
        if matches is not None:
            key = line_key(item)
            if matches[key]:
                matches[key] -= 1
            else:
                changed = 'Changed line  ·  '
        lines.extend((f'{changed}{item["pieces"]} pcs  ·  {item["product"]}', item['variation']))
        if item.get('seller_sku'):
            lines.append(f'SKU  {item["seller_sku"]}')
        prices = []
        if item.get('unit_price') is not None:
            prices.append(f'Unit  {item["unit_price"]}')
        if item.get('total_price') is not None:
            prices.append(f'Total  {item["total_price"]}')
        if prices:
            lines.append('  ·  '.join(prices))
        lines.append('')
    if order.get('buyer_comment'):
        lines.extend(('Buyer comment', order['buyer_comment']))
    return '\n'.join(lines).strip()


class RevisionDialog(tk.Toplevel):
    def __init__(self, parent, preview, on_generate, on_keep=None):
        super().__init__(parent)
        self.transient(parent)
        self.title('Review packing orders')
        self.minsize(675, 470)
        width = min(1040, self.winfo_screenwidth() - 64)
        height = min(680, self.winfo_screenheight() - 130)
        x = max(0, parent.winfo_rootx() + (parent.winfo_width() - width) // 2)
        y = max(0, parent.winfo_rooty() + (parent.winfo_height() - height) // 2)
        self.geometry(f'{width}x{height}+{x}+{y}')
        self.orders = {row['key']: row for row in preview['orders']}
        self.checked = set(preview['suggested_order_keys']) if preview['requires_revision'] else set()
        self.on_generate = on_generate
        self.on_keep = on_keep

        layout = ttk.Frame(self, padding=16, style='App.TFrame')
        layout.pack(fill='both', expand=True)
        ttk.Label(layout, text='Review packing orders', style='Section.TLabel').pack(anchor='w')
        ttk.Label(layout, text=preview['path'], style='Muted.TLabel', wraplength=610).pack(anchor='w', pady=(3, 8))

        search_row = ttk.Frame(layout, style='App.TFrame')
        search_row.pack(fill='x', pady=(0, 6))
        ttk.Label(search_row, text='Find order or tracking number').pack(side='left', padx=(0, 8))
        self.query = tk.StringVar()
        search = ttk.Entry(search_row, textvariable=self.query)
        search.pack(side='left', fill='x', expand=True)
        ttk.Label(search_row, text='Click Print to check or uncheck an order', style='Muted.TLabel').pack(side='left', padx=(10, 0))

        list_area = ttk.Frame(layout, style='App.TFrame')
        list_area.pack(fill='x')
        self.tree = ttk.Treeview(list_area, show='headings', columns=('print', 'order', 'status', 'change'),
                                 selectmode='browse', height=5)
        for name, label, width, stretch in (
                ('print', 'Print', 55, False), ('order', 'Order or shipment', 270, True),
                ('status', 'Status', 105, False), ('change', 'Changed fields', 260, True)):
            self.tree.heading(name, text=label)
            self.tree.column(name, width=width, minwidth=45, stretch=stretch,
                             anchor='center' if name == 'print' else 'w')
        scroll = ttk.Scrollbar(list_area, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right', fill='y')
        self.tree.pack(fill='x', expand=True)
        self.tree.bind('<<TreeviewSelect>>', self.show_details)
        self.tree.bind('<Button-1>', self.click_check, add='+')
        self.tree.bind('<space>', self.toggle_selected)

        comparison = ttk.Panedwindow(layout, orient='horizontal')
        comparison.pack(fill='both', expand=True, pady=(10, 10))
        self.before = self.make_pane(comparison, 'Earlier packing record')
        self.after = self.make_pane(comparison, 'Current source PDF')

        actions = ttk.Frame(layout, style='App.TFrame')
        actions.pack(fill='x')
        ttk.Button(actions, text='Close', command=self.destroy).pack(side='right')
        if on_keep:
            ttk.Button(actions, text='Keep earlier output', command=self.keep).pack(side='right', padx=(0, 7))
        self.generate_button = ttk.Button(actions, style='Primary.TButton', command=self.generate_checked)
        self.generate_button.pack(side='left', padx=(0, 7))
        if preview['requires_revision']:
            ttk.Button(actions, text='Queue full revision', command=lambda: self.generate(None)).pack(side='left')
        if any(row['status'] == 'removed' for row in self.orders.values()):
            ttk.Label(layout, text='Use Queue full revision to retire orders removed from the source.',
                      style='Muted.TLabel', wraplength=600).pack(anchor='w', pady=(6, 0))

        self.query.trace_add('write', self.populate)
        self.populate()
        self.bind('<Escape>', lambda event: self.destroy())
        self.grab_set()
        search.focus_set()

    @staticmethod
    def make_pane(comparison, title):
        block = ttk.Labelframe(comparison, text=title, padding=6)
        comparison.add(block, weight=1)
        box = tk.Text(block, wrap='word', font=('Segoe UI', 11), width=32, height=8,
                      relief='flat', padx=5, pady=5, state='disabled')
        bar = ttk.Scrollbar(block, command=box.yview)
        box.configure(yscrollcommand=bar.set)
        bar.pack(side='right', fill='y')
        box.pack(side='left', fill='both', expand=True)
        return box

    def populate(self, *_args):
        previous = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        query = self.query.get().strip().casefold()
        for key, row in self.orders.items():
            if query not in row['label'].casefold():
                continue
            marked = '[x]' if key in self.checked else '[ ]' if row['after'] else ''
            self.tree.insert('', 'end', iid=key, values=(marked, row['label'], STATUSES[row['status']],
                                                       ', '.join(row['changes'])))
        rows = self.tree.get_children()
        if rows:
            current = previous[0] if previous and self.tree.exists(previous[0]) else rows[0]
            self.tree.selection_set(current)
            self.tree.focus(current)
        self.show_details()
        self.update_button()

    def update_button(self):
        self.generate_button.configure(text=f'Generate checked ({len(self.checked)})',
                                       state='normal' if self.checked else 'disabled')

    def show_details(self, _event=None):
        selected = self.tree.selection()
        if selected:
            row = self.orders[selected[0]]
            texts = (order_text(row['before'], row['previous_output'], 'No earlier record for this shipment.', row['after']),
                     order_text(row['after'], missing='This order was removed from the current PDF.', compare_to=row['before']))
        else:
            texts = ('', '')
        for box, value in zip((self.before, self.after), texts):
            box.configure(state='normal')
            box.delete('1.0', 'end')
            box.insert('1.0', value)
            box.configure(state='disabled')

    def toggle(self, key):
        if self.orders[key]['after'] is not None:
            if key in self.checked:
                self.checked.remove(key)
            else:
                self.checked.add(key)
            self.tree.set(key, 'print', '[x]' if key in self.checked else '[ ]')
            self.update_button()

    def click_check(self, event):
        key = self.tree.identify_row(event.y)
        if key and self.tree.identify_column(event.x) == '#1':
            self.tree.selection_set(key)
            self.tree.focus(key)
            self.tree.focus_set()
            self.toggle(key)
            return 'break'

    def toggle_selected(self, _event):
        selected = self.tree.selection()
        if selected:
            self.toggle(selected[0])
        return 'break'

    def generate_checked(self):
        if self.checked:
            self.generate([key for key in self.orders if key in self.checked])

    def generate(self, keys):
        self.destroy()
        self.on_generate(keys)

    def keep(self):
        self.destroy()
        self.on_keep()
