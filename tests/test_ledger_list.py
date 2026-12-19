import os
import sys
import unittest
from types import SimpleNamespace

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from ui.productivity_dialogs import LedgerListDialog


class FakeTree:
    def __init__(self):
        self.order = ['a', 'b', 'c']
        self.values = {'a': {'amount': '100', 'partner': '店'},
                       'b': {'amount': '20', 'partner': '別'},
                       'c': {'amount': '100', 'partner': '店'}}
        self.headings = {}

    def get_children(self): return tuple(self.order)
    def set(self, iid, column): return self.values[iid][column]
    def set_children(self, parent, *order): self.order = list(order)
    def heading(self, column, text): self.headings[column] = text


class LedgerListTests(unittest.TestCase):
    def test_calendar_updates_only_selected_field(self):
        class Field:
            def __init__(self): self.value = '2026-09'
            def configure(self, **kwargs): pass
            def get(self): return self.value
            def delete(self, *args): self.value = ''
            def insert(self, index, value): self.value = value
        start, end = Field(), Field()
        view = SimpleNamespace(start=start, end=end, refresh=lambda: None)
        LedgerListDialog.pick_period(view, start, 2026, 8)
        self.assertEqual((start.get(), end.get()), ('2026-08', '2026-09'))
        start.value = end.value = '2026-09'
        LedgerListDialog.pick_period(view, end, 2026, 10)
        self.assertEqual((start.get(), end.get()), ('2026-09', '2026-10'))

    def test_numeric_sort_preserves_row_identity(self):
        tree = FakeTree()
        references = {'a': ('2026-9-1-3', 0, ['first']), 'b': ('2026-9-2-3', 0, ['second']), 'c': ('2026-9-1-3', 1, ['third'])}
        view = SimpleNamespace(tree=tree, references=references, sort_column='amount', sort_reverse=False,
                               column_titles={'amount': '金額'})
        LedgerListDialog.apply_sort(view)
        self.assertEqual(tree.order, ['b', 'a', 'c'])
        self.assertEqual(references['b'][2], ['second'])
        view.sort_reverse = True
        LedgerListDialog.apply_sort(view)
        self.assertEqual(tree.order, ['a', 'c', 'b'])
