"""Smoke test: python test_smoke.py

Converts a tiny generated XLSForm with both converters (no PDF) and checks that
a missing image becomes the placeholder and that Playwright is not needed.
"""
import os
import sys
import tempfile

import openpyxl

sys.modules['playwright'] = None  # any import of playwright now raises ImportError
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), 'Questionnaire'))
import xlsform_to_printable as codebook
import xlsform_to_questionnaire as questionnaire


def make_form(path):
    wb = openpyxl.Workbook()
    survey = wb.active
    survey.title = 'survey'
    survey.append(['type', 'name', 'label', 'media::image'])
    survey.append(['text', 'q1', 'Your name?', 'missing.png'])
    survey.append(['select_one yn', 'q2', 'Agree?', ''])
    choices = wb.create_sheet('choices')
    choices.append(['list_name', 'name', 'label'])
    choices.append(['yn', '1', 'Yes'])
    choices.append(['yn', '0', 'No'])
    wb.save(path)


for module in (codebook, questionnaire):
    with tempfile.TemporaryDirectory() as tmp:
        form = os.path.join(tmp, 'form.xlsx')
        make_form(form)
        module.process_xlsform(form, generate_pdf_flag=False)
        outputs = os.listdir(tmp)
        html_files = [f for f in outputs if f.endswith('.html')]
        assert html_files, outputs
        assert any(f.endswith('.docx') for f in outputs), outputs
        html = open(os.path.join(tmp, html_files[0]), encoding='utf-8').read()
        assert 'Your name?' in html and 'Yes' in html
        assert module._PLACEHOLDER_PNG_B64[:60] in html, 'placeholder image missing from HTML'
print('ok')
