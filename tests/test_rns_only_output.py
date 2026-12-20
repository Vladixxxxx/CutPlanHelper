"""RNS-only release regressions with isolated in-memory SYM/RNS storage.

No disk fixtures, temporary directories, Tk roots or user data are opened. Only
existing Python source files are read to bind the exact release methods headlessly.
"""
import ast
import copy
import ntpath
import os
from pathlib import Path
import sys
import threading
import types
import unittest
from unittest import mock
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import project_model
import rns_generator
import rns_logic
import rns_release
import sym_parser

TEMPLATE = '''<RadanSchedule xmlns="http://www.radan.com/ns/rns"><JobDetails>
<JobName>OLD JOB</JobName><NestFolder>C:\\not-existing\\nested</NestFolder>
<Units>mm</Units><UseProjectSheets>n</UseProjectSheets><Strategy>KEEP-JOB-STRATEGY</Strategy>
<SheetSource source="single"><Sheet><Material>FE37-OLD</Material>
<Thickness>9</Thickness><ThickUnits>mm</ThickUnits><SheetX>2500</SheetX>
<SheetY>1250</SheetY><SheetUnits>mm</SheetUnits><StockID/></Sheet></SheetSource>
</JobDetails><Parts count="0"/></RadanSchedule>'''
NS = {'r': 'http://www.radan.com/ns/rns'}


def method(filename, owner_name, name, namespace):
    source = ROOT / filename
    tree = ast.parse(source.read_text(encoding='utf-8-sig'), filename=str(source))
    owner = next(node for node in tree.body if isinstance(node, ast.ClassDef) and node.name == owner_name)
    node = copy.deepcopy(next(node for node in owner.body if isinstance(node, ast.FunctionDef) and node.name == name))
    scope = dict(namespace)
    exec(compile(ast.Module(body=[node], type_ignores=[]), str(source), 'exec'), scope)
    return scope[name]


def function(filename, name, namespace):
    source = ROOT / filename
    tree = ast.parse(source.read_text(encoding='utf-8-sig'), filename=str(source))
    node = copy.deepcopy(next(node for node in tree.body if isinstance(node, ast.FunctionDef) and node.name == name))
    scope = dict(namespace)
    exec(compile(ast.Module(body=[node], type_ignores=[]), str(source), 'exec'), scope)
    return scope[name]


def variable(value=''):
    result = types.SimpleNamespace(value=value)
    result.get = lambda: result.value
    result.set = lambda selected: setattr(result, 'value', selected)
    return result


def item(path, number='10', quantity='2', status='available'):
    return {'excel_name': 'LR ' + number, 'part_name': 'LR ' + number, 'row_id': number,
            'qty': quantity, 'qty_valid': True, 'qty_sources': [{'row': 12, 'qty_raw': quantity}],
            'resolution_state': status,
            'resolution_result': {'status': status, 'path': path, 'message': 'Synthetic ' + status}}


class MemoryFiles:
    """A private virtual filesystem. Directory fixtures already exist, never mkdir."""
    def __init__(self, existing_folders):
        self.directories = {self.key(folder) for folder in existing_folders}
        self.files, self.versions = {}, {}
        path = types.SimpleNamespace(join=ntpath.join, dirname=ntpath.dirname, basename=ntpath.basename,
                                     abspath=ntpath.abspath, normpath=ntpath.normpath, splitext=ntpath.splitext,
                                     isdir=lambda name: self.key(name) in self.directories,
                                     isfile=lambda name: self.key(name) in self.files,
                                     exists=lambda name: self.key(name) in self.files or self.key(name) in self.directories)
        self.mkdir = mock.Mock(side_effect=AssertionError('A release must not create directories'))
        self.makedirs = mock.Mock(side_effect=AssertionError('A release must not create directories'))
        self.os = types.SimpleNamespace(path=path, stat=self.stat, fspath=os.fspath,
                                        getcwd=lambda: r'C:\synthetic-rns-tests', mkdir=self.mkdir, makedirs=self.makedirs)

    @staticmethod
    def key(path):
        return ntpath.normcase(ntpath.normpath(str(path)))

    def seed(self, path, text):
        key = self.key(path)
        self.files[key] = text.encode('utf-8') if isinstance(text, str) else text
        self.versions[key] = self.versions.get(key, 0) + 1

    def sym(self, path, thickness='37', units='in', material='FE37-1.8kW', x='300', y='20', orient='7', area='1000'):
        values = [(119, material), (120, thickness), (121, units), (122, orient),
                  (146, 'KEEP-SYM-STRATEGY'), (162, area), (165, x), (166, y), (169, 'mm')]
        self.seed(path, '<RadanAttributes>' + ''.join('<Attr num="%s" value="%s"/>' % pair for pair in values)
                  + '</RadanAttributes>')

    def stat(self, path):
        key = self.key(path)
        if key not in self.files:
            raise FileNotFoundError(str(path))
        return types.SimpleNamespace(st_dev=1, st_ino=hash(key), st_size=len(self.files[key]),
                                     st_mtime_ns=self.versions[key], st_ctime_ns=self.versions[key])

    def read_sym(self, path):
        return self.files.get(self.key(path), b'').decode('utf-8')

    def read_rns(self, path):
        return self.files[self.key(path)].decode('utf-8'), 'utf-8'

    def write_rns(self, path, text, encoding):
        if self.key(ntpath.dirname(path)) not in self.directories:
            raise FileNotFoundError('Missing output folder')
        if not path.lower().endswith('.rns'):
            raise AssertionError('Only RNS files may be written')
        self.seed(path, text.encode(encoding))


class RnsOnlyOutputTests(unittest.TestCase):
    def setUp(self):
        self.output = r'C:\synthetic-rns-tests\explicit-output'
        self.context = r'C:\synthetic-rns-tests\project-context'
        self.other_output = r'C:\synthetic-rns-tests\other-existing-output'
        self.missing = r'C:\synthetic-rns-tests\does-not-exist'
        self.first = r'\\synthetic-server\SYM Catalog\Nested & source\LR 10.sym'
        self.second = r'\\synthetic-server\Other source\LR 20.sym'
        self.files = MemoryFiles([self.output, self.context, self.other_output])
        self.files.sym(self.first)
        self.files.sym(self.second, thickness='0', units='unknown', material='FE37-1.3kW',
                       x='20', y='300', orient='1', area='6000')
        self.parts = [item(self.first), item(self.second, '20', '3')]
        self.info = {'family': 'fe37', 'thick': '1,8', 'folder_code': 'DO-NOT-CREATE',
                     'material_text': 'Лист х/к 1,8х1500х3000', 'sheet_size_found': True,
                     'sheet_x': 3000, 'sheet_y': 1500, 'sheet_size_text': '3000x1500',
                     'tti': True, 'film': False}
        self.cfg = {'check_sym_materials': False, 'priority_mode': 'group_relative',
                    'orientation_mode': 'long_side', 'stretch_ratio': 5,
                    'prio_enabled': True, 'orient_enabled': True}
        for patcher in (mock.patch.object(rns_release, 'os', self.files.os),
                        mock.patch.object(rns_logic, 'os', self.files.os),
                        mock.patch.object(sym_parser, 'read_sym_text', side_effect=self.files.read_sym)):
            patcher.start()
            self.addCleanup(patcher.stop)
        self.messages = mock.Mock()
        self.messages.askyesno.return_value = True
        self.dialogs = mock.Mock()
        self.dialogs.askdirectory.return_value = ''
        self.copy_file = mock.Mock(side_effect=AssertionError('No SYM/RNS copying or backups'))
        self.open_extra = mock.Mock(side_effect=AssertionError('No report/Excel file writes'))
        self.temporary = mock.Mock(side_effect=AssertionError('No auxiliary report files'))
        self.excel_write = mock.Mock(side_effect=AssertionError('No working Excel during RNS generation'))
        self.loader = mock.Mock(wraps=sym_parser.parse_sym_attributes)
        self.rules = mock.Mock(wraps=rns_logic.apply)
        self.generator = types.SimpleNamespace(
            read_rns=mock.Mock(side_effect=self.files.read_rns), write_rns=mock.Mock(side_effect=self.files.write_rns),
            build_parts_xml=mock.Mock(wraps=rns_generator.build_parts_xml),
            replace_parts=mock.Mock(wraps=rns_generator.replace_parts),
            update_sheet_dimensions=mock.Mock(wraps=rns_generator.update_sheet_dimensions),
            update_project_metadata=mock.Mock(wraps=rns_generator.update_project_metadata))
        self.namespace = {'os': self.files.os, 'ntpath': ntpath, 'copy': copy, 'threading': threading,
                          'messagebox': self.messages, 'filedialog': self.dialogs,
                          'rns_release': rns_release, 'rns_generator': self.generator, 'project_model': project_model,
                          'sym_parser': types.SimpleNamespace(parse_sym_attributes=self.loader),
                          'rns_logic': types.SimpleNamespace(apply=self.rules),
                          'shutil': types.SimpleNamespace(copy2=self.copy_file, copy=self.copy_file),
                          'tempfile': types.SimpleNamespace(NamedTemporaryFile=self.temporary), 'open': self.open_extra,
                          'project_excel': types.SimpleNamespace(write_project_excel=self.excel_write),
                          'ui_call': lambda owner, callback, *args: callback(*args)}
        self.ui_generate = method('ui.py', 'RadanApp', 'generate_rns', self.namespace)
        self.ui_save = method('ui.py', 'RadanApp', '_save_checked_rns', self.namespace)
        self.worker = method('project_workflow.py', 'ProjectWorkflow', '_project_batch_worker', self.namespace)
        self.done = method('project_workflow.py', 'ProjectWorkflow', '_project_batch_done', self.namespace)

    def ui_app(self, mode='production', path_mode='server'):
        app = types.SimpleNamespace(current_group=variable('group'), grouped_parts={'group': copy.deepcopy(self.parts)},
                                    target_rns_dir=variable(self.output), target_rns_name=variable('job.rns'),
                                    rns_mode_var=variable(mode), path_mode_var=variable(path_mode),
                                    _group_info=mock.Mock(return_value=copy.deepcopy(self.info)), cfg=copy.deepcopy(self.cfg),
                                    file_content=TEMPLATE, template_enc='utf-8', create_backup_var=variable(True),
                                    last_excel_path='synthetic-source.xlsx', btn_generate=mock.Mock(),
                                    _first_tab_qty_errors=mock.Mock(return_value=[]), open_link_dialog=mock.Mock(),
                                    _sheet_size_caption=mock.Mock(return_value='Synthetic size'),
                                    _project_save_now=self.excel_write)
        app._save_checked_rns = types.MethodType(self.ui_save, app)
        app._begin_first_tab_check = mock.Mock(side_effect=lambda on_done=None, silent=True: on_done())
        return app

    def project_app(self):
        return types.SimpleNamespace(_first_tab_dataset_generation=1, _catalog_closed=False,
                                     first_tab_summary_var=variable(), _project_batch_done=mock.Mock(),
                                     _project_batch_running=False, _project_actions=mock.Mock(),
                                     _project_save_now=self.excel_write, _notify_project_context=mock.Mock(),
                                     check_sym_materials_var=types.SimpleNamespace(get=self.open_extra),
                                     last_excel_path='synthetic-source.xlsx')

    def run_worker(self, mode='production', path_mode='server', output=None, app=None, parts=None, stop=None):
        app = self.project_app() if app is None else app
        snapshot = ({'group': copy.deepcopy(self.parts if parts is None else parts)},
                    {'group': copy.deepcopy(self.info)}, {'group': 'job.rns'})
        signature = (1, self.output if output is None else output, (('group', 'job.rns'),), mode, path_mode)
        self.worker(app, signature, snapshot, copy.deepcopy(self.cfg), TEMPLATE, 'utf-8', True,
                    threading.Event() if stop is None else stop)
        app._project_batch_done.assert_called_once()
        written, skipped = app._project_batch_done.call_args[0][1:3]
        return app, written, skipped

    def assert_no_side_outputs(self):
        for operation in (self.files.mkdir, self.files.makedirs, self.copy_file, self.open_extra,
                          self.temporary, self.excel_write):
            operation.assert_not_called()

    def assert_output(self, path, materials=None):
        root = ET.fromstring(self.files.files[self.files.key(path)].decode('utf-8'))
        sheet = root.find('r:JobDetails/r:SheetSource/r:Sheet', NS)
        self.assertEqual(sheet.findtext('r:Thickness', namespaces=NS), '1.8')
        self.assertEqual(sheet.findtext('r:SheetX', namespaces=NS), '3000')
        self.assertEqual(sheet.findtext('r:SheetY', namespaces=NS), '1500')
        self.assertEqual(sheet.findtext('r:Material', namespaces=NS), 'FE37-1.8kW')
        self.assertEqual(root.findtext('r:JobDetails/r:NestFolder', namespaces=NS), ntpath.dirname(path))
        self.assertEqual(root.findtext('r:JobDetails/r:Strategy', namespaces=NS), 'KEEP-JOB-STRATEGY')
        parts = root.findall('r:Parts/r:Part', NS)
        self.assertEqual([node.findtext('r:Symbol', namespaces=NS) for node in parts], [self.first, self.second])
        self.assertEqual([node.findtext('r:Thickness', namespaces=NS) for node in parts], ['1.8', '1.8'])
        self.assertEqual([node.findtext('r:ThickUnits', namespaces=NS) for node in parts], ['mm', 'mm'])
        self.assertEqual([node.findtext('r:Material', namespaces=NS) for node in parts], materials or ['FE37-1.8kW', 'FE37-1.3kW'])
        self.assertEqual([node.findtext('r:Orient', namespaces=NS) for node in parts], ['5', '1'])
        self.assertEqual([node.findtext('r:Priority', namespaces=NS) for node in parts], ['9', '1'])
        self.assertEqual(sum(int(node.findtext('r:Number', namespaces=NS)) for node in parts), 5)
        self.assert_no_side_outputs()

    def test_legacy_ui_local_generation_writes_only_rns_and_keeps_original_symbols(self):
        before = set(self.files.files)
        directories = set(self.files.directories)
        self.ui_generate(self.ui_app(path_mode='local'))
        self.generator.write_rns.assert_called_once()
        path = ntpath.join(self.output, 'job.rns')
        self.assertEqual(set(self.files.files) - before, {self.files.key(path)})
        self.assertEqual(self.files.directories, directories)
        self.assert_output(path)

    def test_legacy_ui_overwrite_ignores_backup_flag_and_preserves_existing_auxiliary_files(self):
        path = ntpath.join(self.output, 'job.rns')
        backup = path + '.bak'
        workbook = ntpath.join(self.output, 'Перечень_исправленный.xlsx')
        self.files.seed(path, TEMPLATE)
        self.files.seed(backup, b'KEEP BACKUP')
        self.files.seed(workbook, b'KEEP EXCEL')
        before = set(self.files.files)
        self.ui_generate(self.ui_app())
        self.assertEqual(set(self.files.files), before)
        self.assertEqual(self.files.files[self.files.key(backup)], b'KEEP BACKUP')
        self.assertEqual(self.files.files[self.files.key(workbook)], b'KEEP EXCEL')
        self.assert_output(path)

    def test_legacy_ui_draft_reports_omissions_in_dialog_not_txt(self):
        app = self.ui_app(mode='draft')
        app.grouped_parts['group'].append(item('', '30', '4', 'missing'))
        before = set(self.files.files)
        self.ui_generate(app)
        path = ntpath.join(self.output, 'job_DRAFT.rns')
        self.assertEqual(set(self.files.files) - before, {self.files.key(path)})
        self.assertIn('LR 30', self.messages.askyesno.call_args[0][1])
        self.assertIn('Synthetic missing', self.messages.askyesno.call_args[0][1])
        self.assert_output(path)

    def test_legacy_ui_missing_output_blocks_before_source_check_and_creates_nothing(self):
        app = self.ui_app()
        app.target_rns_dir.set(self.missing)
        before = dict(self.files.files)
        self.ui_generate(app)
        app._begin_first_tab_check.assert_not_called()
        self.loader.assert_not_called()
        self.generator.write_rns.assert_not_called()
        self.assertEqual(self.files.files, before)
        self.assert_no_side_outputs()

    def test_legacy_ui_removed_output_after_confirmation_is_not_recreated(self):
        self.messages.askyesno.side_effect = lambda *args: self.files.directories.remove(self.files.key(self.output)) or True
        self.ui_generate(self.ui_app())
        self.generator.write_rns.assert_not_called()
        self.messages.showerror.assert_called_once()
        self.assert_no_side_outputs()

    def test_legacy_ui_source_version_change_after_confirmation_blocks_overwrite(self):
        path = ntpath.join(self.output, 'job.rns')
        self.files.seed(path, TEMPLATE)
        original = self.files.files[self.files.key(path)]
        def changed(*args):
            self.files.versions[self.files.key(self.first)] += 1
            return True
        self.messages.askyesno.side_effect = changed
        self.ui_generate(self.ui_app())
        self.generator.write_rns.assert_not_called()
        self.assertEqual(self.files.files[self.files.key(path)], original)
        self.assertIn('SYM изменился после чтения', self.messages.showerror.call_args[0][1])
        self.assert_no_side_outputs()

    def test_legacy_ui_source_disappearance_after_confirmation_blocks_write(self):
        self.messages.askyesno.side_effect = lambda *args: self.files.files.pop(self.files.key(self.first)) and True
        self.ui_generate(self.ui_app())
        self.generator.write_rns.assert_not_called()
        self.assertIn('SYM стал недоступен', self.messages.showerror.call_args[0][1])
        self.assert_no_side_outputs()

    def test_legacy_ui_changed_target_during_confirmation_blocks_write(self):
        app = self.ui_app()
        self.messages.askyesno.side_effect = lambda *args: app.target_rns_name.set('changed.rns') or True
        self.ui_generate(app)
        self.generator.write_rns.assert_not_called()
        self.assert_no_side_outputs()

    def test_project_worker_uniform_materials_with_enabled_check_writes_only_rns(self):
        self.cfg['check_sym_materials'] = True
        self.files.sym(self.second, thickness='0', units='unknown', material='FE37-1.8kW', x='20', y='300', orient='1', area='6000')
        before, directories = set(self.files.files), set(self.files.directories)
        app, written, skipped = self.run_worker(path_mode='local')
        self.assertEqual(skipped, [])
        self.assertEqual(len(written), 1)
        path = ntpath.join(self.output, 'job.rns')
        self.assertEqual(written[0]['file'], path)
        self.assertEqual(set(self.files.files) - before, {self.files.key(path)})
        self.assertEqual(self.files.directories, directories)
        self.assert_output(path, materials=['FE37-1.8kW', 'FE37-1.8kW'])
        self.assertTrue(self.cfg['check_sym_materials'])

    def test_project_worker_overwrite_never_copies_backup_or_working_excel(self):
        path = ntpath.join(self.output, 'job.rns')
        backup = path + '.bak'
        self.files.seed(path, TEMPLATE)
        self.files.seed(backup, b'KEEP BACKUP')
        before = set(self.files.files)
        app, written, skipped = self.run_worker()
        self.assertEqual(skipped, [])
        self.assertEqual(len(written), 1)
        self.assertEqual(set(self.files.files), before)
        self.assertEqual(self.files.files[self.files.key(backup)], b'KEEP BACKUP')
        self.assert_output(path)

    def test_project_worker_draft_keeps_omissions_in_result_without_report_file(self):
        parts = self.parts + [item('', '30', '4', 'missing')]
        before = set(self.files.files)
        app, written, skipped = self.run_worker(mode='draft', parts=parts)
        self.assertEqual(skipped, [])
        self.assertEqual(len(written), 1)
        self.assertEqual(written[0]['skipped'][0]['name'], 'LR 30')
        path = ntpath.join(self.output, 'job_DRAFT.rns')
        self.assertEqual(set(self.files.files) - before, {self.files.key(path)})
        self.assert_output(path)

    def test_project_worker_missing_output_does_not_parse_or_create_directories(self):
        before = dict(self.files.files)
        app, written, skipped = self.run_worker(output=self.missing)
        self.assertEqual(written, [])
        self.assertEqual(len(skipped), 1)
        self.assertIn('Папка выхода не существует', skipped[0]['reason'])
        self.loader.assert_not_called()
        self.generator.write_rns.assert_not_called()
        self.assertEqual(self.files.files, before)
        self.assert_no_side_outputs()

    def test_project_worker_sym_change_during_xml_build_preserves_target_and_backup(self):
        path = ntpath.join(self.output, 'job.rns')
        backup = path + '.bak'
        self.files.seed(path, TEMPLATE)
        self.files.seed(backup, b'KEEP BACKUP')
        before = dict(self.files.files)
        def changed(parts):
            result = rns_generator.build_parts_xml(parts)
            self.files.versions[self.files.key(self.first)] += 1
            return result
        self.generator.build_parts_xml.side_effect = changed
        app, written, skipped = self.run_worker()
        self.assertEqual(written, [])
        self.assertIn('SYM изменился после чтения', skipped[0]['reason'])
        self.assertEqual(self.files.files, before)
        self.generator.write_rns.assert_not_called()
        self.assert_no_side_outputs()

    def test_project_worker_removed_output_during_preparation_is_not_recreated(self):
        def removed(*args):
            result = rns_generator.update_project_metadata(*args)
            self.files.directories.remove(self.files.key(self.output))
            return result
        self.generator.update_project_metadata.side_effect = removed
        app, written, skipped = self.run_worker()
        self.assertEqual(written, [])
        self.assertIn('Папка выхода не существует', skipped[0]['reason'])
        self.generator.write_rns.assert_not_called()
        self.assert_no_side_outputs()

    def test_project_worker_stop_and_dataset_change_still_cancel_before_write(self):
        stop = threading.Event()
        stop.set()
        app, written, skipped = self.run_worker(stop=stop)
        self.assertEqual(written, [])
        self.generator.write_rns.assert_not_called()
        app = self.project_app()
        def changed(parts):
            app._first_tab_dataset_generation += 1
            return rns_generator.build_parts_xml(parts)
        self.generator.build_parts_xml.side_effect = changed
        self.run_worker(app=app)
        self.generator.write_rns.assert_not_called()
        self.assert_no_side_outputs()

    def test_project_worker_invalid_excel_thickness_quantity_geometry_and_orientation_still_block(self):
        original_parts, original_info, original_cfg = copy.deepcopy(self.parts), copy.deepcopy(self.info), copy.deepcopy(self.cfg)
        for failure in ('excel-thickness', 'quantity', 'geometry', 'orientation', 'missing-symbol'):
            with self.subTest(failure=failure):
                self.parts, self.info, self.cfg = copy.deepcopy(original_parts), copy.deepcopy(original_info), copy.deepcopy(original_cfg)
                self.files.sym(self.first)
                if failure == 'excel-thickness':
                    self.info['thick'] = '0'
                elif failure == 'quantity':
                    self.parts[0]['qty'] = '1.5'
                elif failure == 'geometry':
                    self.files.sym(self.first, x='0')
                elif failure == 'orientation':
                    self.cfg.update(orient_enabled=False, prio_enabled=False)
                    self.files.sym(self.first, orient='10')
                else:
                    self.parts[0]['resolution_result']['path'] = r'\\synthetic-server\missing.sym'
                app, written, skipped = self.run_worker()
                self.assertEqual(written, [])
                self.assertEqual(len(skipped), 1)
        self.generator.write_rns.assert_not_called()
        self.assert_no_side_outputs()

    def controller(self, app):
        app.grouped_parts = {'group': copy.deepcopy(self.parts)}
        app.excel_meta = {'group_info': {'group': copy.deepcopy(self.info)}, 'rns_names': {'group': 'job.rns'}}
        app.target_rns_dir = variable(self.output)
        app.rns_mode_var, app.path_mode_var = variable('production'), variable('local')
        app._project_root = mock.Mock(return_value=self.context)
        app._project_save_now = mock.Mock(return_value=True)
        app._project_rules_cfg = mock.Mock(side_effect=lambda: copy.deepcopy(self.cfg))
        app._flush_project_rns_names = mock.Mock(return_value=True)
        app._project_batch_messages = []
        app.file_content, app.template_enc = TEMPLATE, 'utf-8'
        app.create_backup_var = variable(True)
        app._project_batch_worker = types.MethodType(self.worker, app)
        app._begin_first_tab_check = mock.Mock(side_effect=lambda on_done=None: on_done())
        def new_thread(target, args, daemon):
            return types.SimpleNamespace(start=lambda: target(*args))
        self.thread_factory = mock.Mock(side_effect=new_thread)
        namespace = dict(self.namespace, threading=types.SimpleNamespace(Event=threading.Event, Thread=self.thread_factory))
        return method('project_workflow.py', 'ProjectWorkflow', '_project_generate_all', namespace)

    def test_project_controller_uses_committed_root_and_saves_excel_before_worker(self):
        app = self.project_app()
        generate = self.controller(app)
        generate(app)
        self.assertEqual(app.target_rns_dir.get(), self.context)
        self.dialogs.askdirectory.assert_not_called()
        app._project_save_now.assert_called_once_with(silent=False)
        self.thread_factory.assert_called_once()
        self.assertFalse(self.thread_factory.call_args[1]['args'][5])
        self.assert_output(ntpath.join(self.context, 'job.rns'))

    def test_project_controller_failed_excel_save_does_not_choose_another_folder(self):
        app = self.project_app()
        generate = self.controller(app)
        app._project_root.return_value = self.missing
        app._project_save_now.return_value = False
        before = dict(self.files.files)
        generate(app)
        self.dialogs.askdirectory.assert_not_called()
        app._project_save_now.assert_called_once_with(silent=False)
        self.thread_factory.assert_not_called()
        self.assertEqual(self.files.files, before)
        self.assert_no_side_outputs()

    def test_project_controller_creates_launch_folder_through_excel_save_before_release(self):
        app = self.project_app()
        generate = self.controller(app)
        app._project_root.return_value = self.missing
        def saved(**kwargs):
            self.files.directories.add(self.files.key(self.missing))
            return True
        app._project_save_now.side_effect = saved
        generate(app)
        self.assertEqual(app.target_rns_dir.get(), self.missing)
        self.dialogs.askdirectory.assert_not_called()
        app._project_save_now.assert_called_once_with(silent=False)
        self.assert_output(ntpath.join(self.missing, 'job.rns'))

    def test_project_controller_changed_output_during_check_cancels_release(self):
        app = self.project_app()
        generate = self.controller(app)
        callbacks = []
        app._begin_first_tab_check.side_effect = lambda on_done=None: callbacks.append(on_done)
        generate(app)
        app.target_rns_dir.set(self.other_output)
        callbacks[0]()
        self.thread_factory.assert_not_called()
        self.generator.write_rns.assert_not_called()
        self.messages.showwarning.assert_called_once()
        self.assert_no_side_outputs()

    def test_project_done_shows_draft_omissions_without_files_or_context_side_effects(self):
        app = self.project_app()
        app.excel_meta = {'rns_names': {'group': 'job.rns'}}
        written = [{'group': 'group', 'file': ntpath.join(self.output, 'job_DRAFT.rns'), 'qty': 5,
                    'skipped': [{'name': 'LR 30', 'reason': 'Synthetic missing'}]}]
        self.done(app, 1, written, [], False)
        self.assertIn('пропущено позиций 1', app.first_tab_summary_var.get())
        self.assertIn('LR 30', self.messages.showinfo.call_args[0][1])
        app._notify_project_context.assert_not_called()
        self.assert_no_side_outputs()

    def test_explicit_project_excel_write_requires_existing_parent_before_workbook_creation(self):
        workbook = mock.Mock(side_effect=AssertionError('No workbook for a missing output folder'))
        namespace = dict(self.namespace, _same_file=lambda first, second: False,
                         openpyxl=types.SimpleNamespace(Workbook=workbook))
        write_excel = function('project_excel.py', 'write_project_excel', namespace)
        with self.assertRaisesRegex(ValueError, 'Папка.*Excel не существует'):
            write_excel(ntpath.join(self.missing, 'project.xlsx'), {}, {})
        workbook.assert_not_called()
        self.assert_no_side_outputs()


if __name__ == '__main__':
    unittest.main()
