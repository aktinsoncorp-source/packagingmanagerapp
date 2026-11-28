"""End-of-shift packing and courier handoff controls."""

from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import ttk

from app import ALTERNATE, BG, ROW, center_window


STATUS_LABELS = {'to_pack': 'To pack', 'packed': 'Packed · awaiting pickup',
                 'set_aside': 'Set aside', 'handed_off': 'Handed off'}
EVIDENCE_LABELS = {'pending': 'Pending', 'saved': 'Saved', 'not_tracked': 'Not tracked'}
CHECKLIST_LABELS = {'ready': 'Ready', 'missing': 'Not generated', 'review': 'Needs review',
                    'unavailable': 'Unavailable'}
FILTERS = {'All parcels': None, **{label: key for key, label in STATUS_LABELS.items()},
           'Evidence pending': 'evidence_pending'}


class DispatchWindow(tk.Toplevel):
    def __init__(self, parent, folder, waybills=None):
        super().__init__(parent)
        self.withdraw()
        self.transient(parent)
        self.title('Dispatch closeout')
        self.configure(background=BG)
        self.folder = Path(folder)
        self.waybills = waybills or {}
        self.rows = {}
        self.working = False
        self.minsize(825, 460)
        self.protocol('WM_DELETE_WINDOW', self.destroy)
        self.bind('<Escape>', lambda _event: self.destroy())

        body = ttk.Frame(self, style='App.TFrame', padding=16)
        body.pack(fill='both', expand=True)
        body.columnconfigure(0, weight=1)
        body.rowconfigure(3, weight=1)
        date = datetime.strptime(self.folder.name, '%Y%m%d').strftime('%B %d, %Y')
        ttk.Label(body, text=f'Dispatch closeout · {date}', style='Title.TLabel').grid(sticky='w')
        self.summary = tk.StringVar(value='Loading parcels…')
        summary = ttk.Label(body, textvariable=self.summary, style='Muted.TLabel', justify='left')
        summary.grid(row=1, sticky='ew', pady=(4, 12))
        summary.bind('<Configure>', lambda e: summary.configure(wraplength=e.width))

        filters = ttk.Frame(body, style='App.TFrame')
        filters.grid(row=2, sticky='ew', pady=(0, 8))
        filters.columnconfigure(1, weight=1)
        ttk.Label(filters, text='Order or tracking').grid(row=0, column=0, padx=(0, 8))
        self.search = tk.StringVar()
        search = ttk.Entry(filters, textvariable=self.search)
        search.grid(row=0, column=1, sticky='ew', padx=(0, 12))
        self.filter = tk.StringVar(value='All parcels')
        self.filter_menu = ttk.Combobox(filters, textvariable=self.filter, values=tuple(FILTERS), state='readonly', width=22)
        self.filter_menu.grid(row=0, column=2, padx=(0, 10))
        self.refresh_button = ttk.Button(filters, text='Refresh', command=self.refresh)
        self.refresh_button.grid(row=0, column=3)

        area = ttk.Frame(body, style='App.TFrame')
        area.grid(row=3, sticky='nsew')
        area.columnconfigure(0, weight=1)
        area.rowconfigure(0, weight=1)
        columns = (('order', 'Order ID', 134, 116), ('tracking', 'Tracking', 140, 110),
                   ('courier', 'Courier', 79, 68), ('pieces', 'Pieces', 62, 58),
                   ('checklist', 'Checklist', 107, 90), ('status', 'Packing status', 187, 153),
                   ('evidence', 'Evidence', 99, 83))
        self.tree = ttk.Treeview(area, columns=[c[0] for c in columns], show='headings', selectmode='extended', height=5)
        self.tree.grid(row=0, column=0, sticky='nsew')
        for key, label, width, minimum in columns:
            self.tree.heading(key, text=label)
            self.tree.column(key, width=width, minwidth=minimum, anchor='center' if key == 'pieces' else 'w',
                             stretch=key in ('order', 'tracking', 'status'))
        self.tree.tag_configure('even', background=ROW)
        self.tree.tag_configure('odd', background=ALTERNATE)
        self.tree.tag_configure('attention', foreground='#843d0a')
        yscroll = ttk.Scrollbar(area, orient='vertical', command=self.tree.yview)
        yscroll.grid(row=0, column=1, sticky='ns')
        xscroll = ttk.Scrollbar(area, orient='horizontal', command=self.tree.xview)
        xscroll.grid(row=1, column=0, sticky='ew')
        self.tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        self.empty = ttk.Label(area, text='No parcels match this view.', style='CardMuted.TLabel', anchor='center')

        actions = ttk.Frame(body, style='App.TFrame')
        actions.grid(row=4, sticky='ew', pady=(10, 0))
        actions.columnconfigure(5, weight=1)
        self.actions = {}
        for column, (action, label) in enumerate((('pack', 'Mark packed'), ('hand_off', 'Mark handed off'),
                ('set_aside', 'Set aside'), ('return_to_queue', 'Return to packing'))):
            button = ttk.Button(actions, text=label, command=lambda a=action: self._apply(a))
            button.grid(row=0, column=column, padx=(0, 6))
            self.actions[action] = button
        self.evidence = ttk.Menubutton(actions, text='Evidence')
        self.evidence.grid(row=0, column=4)
        menu = tk.Menu(self.evidence, tearoff=False)
        for state in EVIDENCE_LABELS:
            menu.add_command(label=EVIDENCE_LABELS[state], command=lambda a=state: self._apply(a))
        self.evidence.configure(menu=menu)
        ttk.Button(actions, text='Close', command=self.destroy).grid(row=0, column=6, sticky='e')

        self.message = tk.StringVar()
        notice = ttk.Label(body, textvariable=self.message, style='Muted.TLabel', justify='left')
        notice.grid(row=5, sticky='ew', pady=(8, 0))
        notice.bind('<Configure>', lambda e: notice.configure(wraplength=e.width))
        self.search.trace_add('write', self._show_rows)
        self.filter_menu.bind('<<ComboboxSelected>>', self._show_rows)
        self.tree.bind('<<TreeviewSelect>>', self._update_actions)
        center_window(self, parent, 1020, 610)
        self.deiconify()
        self.grab_set()
        search.focus_set()
        self._update_actions()
        self.after_idle(self.refresh)

    def _tracking(self, row):
        from_waybill = self.waybills.get(row['key'], {})
        return row['tracking_id'] or (from_waybill.get('tracking_id', '')
                                      if from_waybill.get('platform') == row['platform'] else '')

    def _show_rows(self, *_args):
        selected = set(self.tree.selection())
        self.tree.delete(*self.tree.get_children())
        term = self.search.get().strip().casefold()
        chosen = FILTERS[self.filter.get()]
        shown = 0
        for key, row in self.rows.items():
            if chosen == 'evidence_pending' and row['evidence'] != 'pending':
                continue
            if chosen in STATUS_LABELS and row['status'] != chosen:
                continue
            tracking = self._tracking(row)
            haystack = ' '.join((row['order_id'], tracking, row['platform'])).casefold()
            if term and term not in haystack:
                continue
            status = 'Packed · recheck' if row['recheck'] else STATUS_LABELS[row['status']]
            tags = ['odd' if shown % 2 else 'even']
            if row['status'] == 'set_aside' or row['recheck'] or row['checklist'] == 'review':
                tags.append('attention')
            self.tree.insert('', 'end', iid=key, tags=tags, values=(row['order_id'], tracking or '—',
                row['platform'], row['pieces'], CHECKLIST_LABELS[row['checklist']], status,
                EVIDENCE_LABELS[row['evidence']]))
            shown += 1
        if shown:
            self.empty.place_forget()
            self.tree.selection_set([key for key in self.tree.get_children() if key in selected])
        elif not self.working:
            self.empty.place(relx=.5, rely=.5, anchor='center')
        self._update_actions()

    def _selected(self):
        return [self.rows[key] for key in self.tree.selection() if key in self.rows]

    def _update_actions(self, _event=None):
        rows = self._selected()
        enabled = bool(rows) and not self.working
        applicable = {
            'pack': all(row['status'] in ('to_pack', 'packed') and row['checklist'] == 'ready' for row in rows),
            'hand_off': all(row['status'] == 'packed' and not row['recheck'] for row in rows),
            'set_aside': all(row['status'] != 'handed_off' for row in rows),
            'return_to_queue': all(row['status'] != 'to_pack' for row in rows),
        }
        for key, button in self.actions.items():
            button.state(['!disabled' if enabled and applicable[key] else 'disabled'])
        self.evidence.state(['!disabled' if enabled else 'disabled'])
        self.refresh_button.state(['disabled' if self.working else '!disabled'])

    def refresh(self):
        self._request({'action': 'dispatch_read'}, 'Loading dispatch closeout…')

    def _apply(self, command):
        selection = [{key: row[key] for key in ('key', 'revision', 'sha256', 'packing_signature')}
                     for row in self._selected()]
        if selection:
            self._request({'action': 'dispatch_update', 'command': command, 'parcels': selection},
                          'Saving dispatch status…')

    def _request(self, request, message):
        if self.working:
            return
        if self.folder != self.master.date_folder:
            self.message.set('The packing date changed. Reopen dispatch closeout for the selected date.')
            return
        self.working = True
        self.message.set(message)
        self.empty.place_forget()
        self._update_actions()
        self.master.call_engine(request, self._received, message, self._failed)

    def _received(self, result):
        if not self.winfo_exists():
            return
        self.working = False
        self.rows = {row['key']: row for row in result['rows']}
        counts = result['counts']
        self.summary.set(f"{counts['to_pack']} to pack   ·   {counts['packed']-counts['recheck']} awaiting pickup   ·   "
                         f"{counts['set_aside']} set aside   ·   {counts['handed_off']} handed off   ·   "
                         f"{counts['evidence_pending']} evidence pending   ·   {counts['recheck']} need recheck")
        self.message.set('Select parcels to record packing, courier handoff, or evidence status.')
        self._show_rows()

    def _failed(self, error):
        if self.winfo_exists():
            self.working = False
            self.message.set(str(error))
            self._update_actions()
