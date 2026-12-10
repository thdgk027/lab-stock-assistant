"""Offline tests use fake Sheets/AI modules: no credentials, network or writes to Google."""
import importlib.util
import pathlib
import sys
import types
import unittest
from unittest.mock import patch
from contextlib import redirect_stdout
from io import StringIO

class SheetMissing(Exception): pass
class APIError(Exception): pass
fake_gspread = types.ModuleType('gspread')
fake_gspread.WorksheetNotFound = SheetMissing
fake_gspread.exceptions = types.SimpleNamespace(GSpreadException=Exception)
fake_genai = types.ModuleType('google.genai')
fake_errors = types.ModuleType('google.genai.errors')
fake_errors.APIError = APIError
fake_errors.ServerError = APIError
fake_genai.errors = fake_errors
fake_google = types.ModuleType('google')
fake_google.genai = fake_genai
spec = importlib.util.spec_from_file_location('tested_lab', pathlib.Path(__file__).with_name('lab_stock.py'))
app = importlib.util.module_from_spec(spec)
with patch.dict(sys.modules, {'gspread': fake_gspread, 'google': fake_google,
                             'google.genai': fake_genai, 'google.genai.errors': fake_errors}):
    spec.loader.exec_module(app)

class Sheet:
    def __init__(self): self.rows=[]; self.writes=0
    def get_all_values(self): return [r[:] for r in self.rows]
    def update(self, *, range_name, values, value_input_option):
        import re
        start=int(re.search(r'\d+',range_name).group())-1
        for i,row in enumerate(values,start):
            while len(self.rows)<=i: self.rows.append([])
            self.rows[i]=[str(v) for v in row]
        self.writes+=1
    def cell(self,r,c): return types.SimpleNamespace(value=self.rows[r-1][c-1])

class Book:
    def __init__(self): self.tabs={}
    def worksheet(self,name):
        if name not in self.tabs: raise SheetMissing(name)
        return self.tabs[name]
    def add_worksheet(self,title,rows,cols):
        self.tabs[title]=Sheet(); return self.tabs[title]

class LabTests(unittest.TestCase):
    def setUp(self):
        self.book=Book()
        self.out=StringIO()
        with redirect_stdout(self.out): app.prepare_sheet(self.book)
        app.reset_session_state()
    def run_silent(self,fn,*args,answers=()):
        with redirect_stdout(self.out), patch('builtins.input',side_effect=answers): return fn(*args)
    def save(self,cycles=200,identifier='TEST-1',confirm='예'):
        app.parsed_experiment=app.ExperimentInput(precursor='TMA',cycles=cycles,recipe_id='TMA_BASE')
        app.test_message=f'오늘 TMA 기본 레시피로 {cycles}사이클 했어.'
        return self.run_silent(app.save_experiment,answers=[identifier,confirm])
    def test_prepare_preserves_existing(self):
        self.save()
        before=self.book.worksheet('실험 일지').get_all_values()
        self.run_silent(app.prepare_sheet,self.book)
        self.assertEqual(before,self.book.worksheet('실험 일지').get_all_values())
        self.assertEqual(self.run_silent(app.show_precursor_status)['total_cycles'],2060)
    def test_sequence(self):
        for n,c in enumerate([200,150,100]): self.save(c,str(n))
        self.assertEqual(self.run_silent(app.show_precursor_status)['total_cycles'],2310)
    def test_duplicate_and_cancel(self):
        self.save(); self.save(); self.save(150,'TEST-2','아니오')
        self.assertEqual(self.run_silent(app.show_precursor_status)['total_cycles'],2060)
    def test_missing_or_wrong_recipe_no_write(self):
        app.parsed_experiment=app.ExperimentInput(precursor=None,cycles=200,recipe_id='TMA_BASE')
        self.run_silent(app.save_experiment)
        self.assertEqual(len(self.book.worksheet('실험 일지').rows),1)
    def test_boundary(self):
        self.save(9889) # 11749 total
        self.assertFalse(self.run_silent(app.show_precursor_status)['order_needed'])
        self.save(1,'NEXT')
        self.assertTrue(self.run_silent(app.show_precursor_status)['order_needed'])
    def test_demo_read_only(self):
        before={k:v.get_all_values() for k,v in self.book.tabs.items()}
        self.run_silent(app.run_order_demo,answers=['11750','아니오'])
        self.assertEqual(before,{k:v.get_all_values() for k,v in self.book.tabs.items()})
        self.assertIn('주문을 준비할 시점',self.out.getvalue())
    def test_demo_no_alert(self):
        self.run_silent(app.run_order_demo,answers=['11749'])
        self.assertIn('아직 주문할 시점이 아닙니다',self.out.getvalue())
    def test_invalid_cycle_types(self):
        for value in [0,-1,1.5,True,'200']:
            with self.assertRaises(ValueError): app.ExperimentInput(precursor='TMA',cycles=value,recipe_id='TMA_BASE')
    def test_cancelled_flow_does_not_email(self):
        response=types.SimpleNamespace(text='{"precursor":"TMA","cycles":200,"recipe_id":"TMA_BASE"}')
        app.client=types.SimpleNamespace(models=types.SimpleNamespace(generate_content=lambda **kw:response))
        with patch.object(app,'create_order_email') as email:
            self.run_silent(app.run_lab_assistant,answers=['오늘 TMA 기본 레시피 200사이클','CANCEL','아니오'])
            email.assert_not_called()
        self.assertEqual(len(self.book.worksheet('실험 일지').rows),1)
    def test_bad_headers_stop(self):
        self.book.worksheet('실험 일지').rows=[['wrong']]
        with self.assertRaises(ValueError): self.run_silent(app.prepare_sheet,self.book)
        self.assertEqual(self.book.worksheet('실험 일지').rows,[['wrong']])
    def test_bad_recipe_in_history_stops_write(self):
        self.save()
        self.book.worksheet('실험 일지').rows[1][4]='OTHER'
        with self.assertRaises(ValueError): self.save(150,'NEXT')
        self.assertEqual(len(self.book.worksheet('실험 일지').rows),2)

if __name__=='__main__': unittest.main(verbosity=2)
