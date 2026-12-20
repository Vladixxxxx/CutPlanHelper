"""Real Tk acceptance on COPIES of the supplied launches; no server or printer."""
import copy
import hashlib
import json
import os
from pathlib import Path
import shutil
import sys
import tempfile
import traceback
from unittest import mock
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
QA = ROOT / 'qa'
REPORT = QA / 'project_folder_acceptance_20261117.json'
EXPECTED = {'942': (5, 15, 30, 0), '956': (1, 1, 1, 1), '961': (1, 1, 2, 1),
            '964': (5, 27, 1648, 17), '965': (3, 6, 414, 4), '968': (2, 4, 8, 2),
            '969': (3, 6, 31, 4), '971': (2, 2, 6, 2)}
TEMPLATE = '''<RadanSchedule xmlns="http://www.radan.com/ns/rns"><JobDetails><Units>mm</Units>
<JobName>old</JobName><NestFolder>old</NestFolder><UseProjectSheets>n</UseProjectSheets>
<SheetSource source="single"><Sheet><Material>FE37-1.8kW</Material><Thickness>1</Thickness>
<ThickUnits>mm</ThickUnits><SheetX>2500</SheetX><SheetY>1250</SheetY><SheetUnits>mm</SheetUnits>
<StockID/></Sheet></SheetSource></JobDetails><Parts count="0"/></RadanSchedule>'''


def snapshot(directories):
    return {str(path.resolve()): hashlib.sha256(path.read_bytes()).hexdigest()
            for directory in directories if directory.is_dir()
            for path in sorted(directory.rglob('*')) if path.is_file()}


def main():
    QA.mkdir(exist_ok=True)
    originals = [ROOT.parent / ('zapusk ' + number) for number in list(EXPECTED) + ['613']]
    protected = originals + [ROOT / 'data', ROOT / 'dist' / 'data', ROOT / 'dist' / 'Templates']
    before = snapshot(protected)
    protected_keys = [os.path.normcase(str(path.resolve())) for path in protected]
    violations, errors, notes = [], [], []
    report = {'passed': False, 'python': sys.version, 'projects': {}, 'errors': errors,
              'server_sym_availability_verified': False, 'real_printer_used': False,
              'tests_on_copies_only': True, 'blocked_mutations': violations}
    def guard(event, args):
        if event not in ('open', 'os.remove', 'os.rename', 'os.rmdir', 'os.mkdir') or not args:
            return
        mutation = event != 'open'
        values = args[:2] if event == 'os.rename' else args[:1]
        for value in values:
            if not isinstance(value, (str, bytes, os.PathLike)):
                continue
            raw = os.fsdecode(value)
            if raw.startswith('\\\\Srvl\\') or '2 - lr' in [p.casefold() for p in raw.replace('/', '\\').split('\\')]:
                violations.append({'event': event, 'path': raw})
                raise PermissionError('Acceptance must not access the production SYM server.')
            write = mutation
            if event == 'open':
                mode = args[1] if len(args) > 1 else ''
                flags = args[2] if len(args) > 2 else 0
                write = (isinstance(mode, str) and any(c in mode for c in 'wax+')) or bool(
                    isinstance(flags, int) and flags & (os.O_WRONLY | os.O_RDWR | os.O_CREAT | os.O_TRUNC | os.O_APPEND))
            absolute = os.path.normcase(os.path.abspath(raw))
            if write and any(absolute == key or absolute.startswith(key + os.sep) for key in protected_keys):
                violations.append({'event': event, 'path': raw})
                raise PermissionError('Acceptance cannot modify supplied projects or user data.')
    sys.addaudithook(guard)
    app = None
    try:
        with tempfile.TemporaryDirectory(prefix='project-folders-ui-', dir=str(QA)) as folder:
            base = Path(folder).resolve()
            assert QA.resolve() in base.parents
            copies = base / 'archives'; copies.mkdir()
            for original in originals:
                shutil.copytree(str(original), str(copies / original.name))
            copied_before = snapshot([copies])
            data, symbols, templates = base / 'data', base / 'symbols', base / 'Templates'
            data.mkdir(); symbols.mkdir(); templates.mkdir()
            os.environ['CUTPLAN_DATA_DIR'] = str(data)
            os.environ['CUTPLAN_TEMPLATES_DIR'] = str(templates)
            initial_root = copies / 'zapusk 969'
            future_base = base / 'future launches'
            (data / 'config.json').write_text(json.dumps({'search_drive': str(symbols), 'sym_auto_update': False,
                'base_copy_dir': str(future_base), 'project_name': 'zapusk 969',
                'target_rns_dir': str(initial_root), 'check_folder': str(initial_root),
                'last_project_excel': str(initial_root / 'Перечень_исправленный.xlsx'),
                'last_template': '', 'local_sym_dir': '', 'pdf_last_dir': ''}), encoding='utf-8')
            import ui
            import file_index
            import project_excel
            import project_settings
            import runtime_checks
            import verify_grouped
            from tkinter import messagebox
            app = ui.RadanApp(); app.withdraw()
            app.report_callback_exception = lambda kind, value, tb: errors.append(''.join(traceback.format_exception(kind, value, tb)))
            app._begin_first_tab_check = mock.Mock(wraps=app._begin_first_tab_check)
            app._project_save_now = mock.Mock(wraps=app._project_save_now)
            assert app._project_root() == str(initial_root), app._project_root()
            report['startup_saved_current_root_preserved'] = True
            with mock.patch.object(messagebox, 'showerror', side_effect=lambda title, text, **kw: errors.append(title + ': ' + str(text))), \
                    mock.patch.object(messagebox, 'showwarning', side_effect=lambda title, text, **kw: errors.append(title + ': ' + str(text))), \
                    mock.patch.object(messagebox, 'showinfo', side_effect=lambda title, text, **kw: notes.append(title + ': ' + str(text))), \
                    mock.patch.object(messagebox, 'askyesno', return_value=True):
                for number, (groups, positions, quantity, pdfs) in EXPECTED.items():
                    project = copies / ('zapusk ' + number)
                    fixed = project / 'Перечень_исправленный.xlsx'
                    app.first_tab_summary_var.set('OLD SOURCE-BOUND SUMMARY')
                    if number == '956':
                        with mock.patch.object(ui.filedialog, 'askdirectory', return_value=str(project)):
                            assert app.open_project_folder()
                    elif number == '964':
                        assert app._project_choose_root(str(project / 'Отчеты'))
                    elif number == '965':
                        assert app.pdf_panel.choose_project_folder(str(project))
                    else:
                        assert app._load_project_file(str(fixed))
                    assert app._project_root() == str(project)
                    assert app.fixed_excel_path == str(fixed)
                    assert not app._project_dirty
                    assert len(app.grouped_parts) == groups
                    assert len(app._first_tab_items()) == positions
                    assert sum(int(item['qty']) for item in app._first_tab_items()) == quantity
                    assert app.first_tab_summary_var.get() != 'OLD SOURCE-BOUND SUMMARY'
                    app.notebook.select(app.tab_check); app.update_idletasks(); app.update()
                    assert app.check_folder.get() == str(project)
                    assert app._project_dir_path() == str(project)
                    app.notebook.select(app.tab_pdf); app.update_idletasks(); app.update()
                    app.pdf_panel.set_current_project()
                    assert app.pdf_panel.input_dir.get() == str(project)
                    entry = {'groups': groups, 'positions': positions, 'quantity': quantity, 'pdf_cards': pdfs,
                             'checks': [], 'all_tabs_use_selected_root': True}
                    if pdfs:
                        runtime_checks._check_pdf_opening(app, entry, str(project))
                        assert len(app.pdf_panel.pdf_files) == pdfs
                        assert len(app.pdf_panel.processed_files) == pdfs
                        assert not app.pdf_panel.report_result['errors'], app.pdf_panel.report_result['errors']
                    else:
                        runtime_checks._wait_for_ui(app, lambda: not app.pdf_panel._loading and app.pdf_panel._file_worker_request is None,
                                                    'empty PDF archive load')
                        assert app.pdf_panel.pdf_files == []
                    counts = verify_grouped.compare_project(str(project), str(fixed), context=app._project_context(),
                                                             probe=lambda path: True)
                    entry['quantity_only_summary'] = counts['summary']
                    if number in ('956', '961', '964', '965', '968', '971'):
                        assert counts['summary']['excel'] == counts['summary']['rns'] == counts['summary']['drg'] == quantity
                        assert counts['summary']['error'] == 0, counts['rows']
                    report['projects'][number] = entry
                app._begin_first_tab_check.assert_not_called()
                app._project_save_now.assert_not_called()
                report['archives_open_without_sym_check_or_workbook_write'] = True
                archived = copies / 'zapusk 613'
                assert app._project_choose_root(str(archived))
                runtime_checks._wait_for_ui(app, lambda: not app.pdf_panel._loading and app.pdf_panel._file_worker_request is None,
                                            'archive without Excel')
                assert not app.grouped_parts and app.fixed_excel_path == ''
                assert app._first_tab_input_launch == '613' and app.last_check_result is None
                assert app.check_tree.get_children() == ()
                assert app._project_root() == str(archived)
                report['old_613_opened_without_inventing_quantities'] = True
                chosen = base / 'user selected output parent'
                app.base_copy_dir.set(str(chosen))
                assert project_settings.apply_settings(app)
                assert app._project_root() == str(archived)
                assert app.cfg['base_copy_dir'] == str(chosen)
                assert not chosen.exists()
                source_dir = base / 'incoming'; source_dir.mkdir()
                source = source_dir / '948 manufacturing list.xlsx'
                import openpyxl
                book = openpyxl.Workbook(); sheet = book.active
                sheet.append(['Запуск в производство № 948'])
                sheet.append(['Дец. №', 'Сервисные файлы', 'Кол-во по запуску, шт.', 'Технологической инструкции'])
                sheet.append(['Лист х/к 1,0х1250х2500'])
                sheet.append(['LS 10.1', 'LR 10.1', 2, ''])
                book.save(str(source)); book.close()
                source_hash = hashlib.sha256(source.read_bytes()).hexdigest()
                symbol = symbols / 'LR 10.1.sym'
                attrs = [(119, 'FE37-1.8kW'), (120, '1.0'), (121, 'mm'), (122, '7'), (162, '1000'),
                         (165, '100'), (166, '20'), (169, 'mm')]
                symbol.write_text('<RadanAttributes>' + ''.join('<Attr num="%s" value="%s"/>' % p for p in attrs) + '</RadanAttributes>', encoding='utf-8')
                app.global_file_index = {file_index.index_key(symbol.stem): [str(symbol)]}
                assert app._load_project_file(str(source))
                runtime_checks._wait_for_ui(app, lambda: not app._first_tab_check_running and not app._project_dirty,
                                            'new launch validation and working Excel save')
                target = chosen / 'zapusk 948'
                assert app._project_root() == app.target_rns_dir.get() == app.check_folder.get() == str(target)
                assert Path(app.fixed_excel_path).parent == target and Path(app.fixed_excel_path).is_file()
                assert not (source_dir / 'Перечень_исправленный.xlsx').exists()
                assert not (chosen / '2026').exists()
                assert hashlib.sha256(source.read_bytes()).hexdigest() == source_hash
                app.file_content = TEMPLATE; app.template_enc = 'utf-8'
                app._project_generate_all()
                runtime_checks._wait_for_ui(app, lambda: not app._first_tab_check_running and not app._project_batch_running,
                                            'RNS release in chosen launch folder')
                rns_files = list(target.glob('*.rns'))
                assert len(rns_files) == 1, app.first_tab_summary_var.get()
                tree = ET.fromstring(rns_files[0].read_text(encoding='utf-8'))
                ns = {'r': 'http://www.radan.com/ns/rns'}
                assert tree.findtext('r:JobDetails/r:NestFolder', namespaces=ns) == str(target)
                assert tree.findtext('r:Parts/r:Part/r:Number', namespaces=ns) == '2'
                assert tree.findtext('r:Parts/r:Part/r:Symbol', namespaces=ns) == str(symbol)
                runtime_checks._wait_for_ui(app, lambda: not app.pdf_panel._loading and app.pdf_panel._file_worker_request is None,
                                            'new launch shared PDF context')
                assert app.pdf_panel.input_dir.get() == str(target)
                assert hashlib.sha256(source.read_bytes()).hexdigest() == source_hash
                report['new_launch_selected_parent_excel_rns_shared_root'] = True
                report['supplied_project_copies_unchanged'] = snapshot([copies]) == copied_before
                assert report['supplied_project_copies_unchanged']
                app.on_closing(); app = None
    except Exception:
        errors.append(traceback.format_exc())
    finally:
        if app is not None:
            try:
                app.destroy()
            except Exception:
                pass
    report['protected_originals_and_user_data_unchanged'] = snapshot(protected) == before
    report['protected_files'] = len(before)
    report['passed'] = not errors and not violations and report['protected_originals_and_user_data_unchanged']
    REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report['passed'] else 1


if __name__ == '__main__':
    raise SystemExit(main())
