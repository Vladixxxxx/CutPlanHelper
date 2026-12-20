"""First/settings audit regressions; artificial files only in a private qa root."""
import copy
import hashlib
import io
import json
import os
from pathlib import Path
import sys
import tempfile
import threading
import types
import unittest
from unittest import mock
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
AUDIT = Path(os.environ.get('CUTPLAN_AUDIT_ROOT') or ROOT / 'qa' / 'audit-first-settings-regressions')
AUDIT.mkdir(parents=True, exist_ok=True)
os.environ.setdefault('CUTPLAN_DATA_DIR', str(AUDIT / 'state'))
os.environ.setdefault('CUTPLAN_TEMPLATES_DIR', str(AUDIT / 'templates'))
sys.path.insert(0, str(ROOT))
import openpyxl
import config_store
import file_index
import project_excel
import project_model
import project_settings
import project_workflow
import rns_generator
import rns_logic
import rns_release
import sym_parser
import ui
from first_tab_workflow import FirstTabWorkflow

NS = {'r': 'http://www.radan.com/ns/rns'}
TEMPLATE = '''<RadanSchedule xmlns="http://www.radan.com/ns/rns"><JobDetails><Units>mm</Units>
<JobName>old</JobName><NestFolder>old-folder</NestFolder><Strategy>KEEP</Strategy><UseProjectSheets>n</UseProjectSheets>
<SheetSource source="single"><Sheet><Material>FE37-1.8kW</Material><Thickness>1.0</Thickness><ThickUnits>mm</ThickUnits>
<SheetX>2500</SheetX><SheetY>1250</SheetY><SheetUnits>mm</SheetUnits><StockID/></Sheet></SheetSource>
</JobDetails><Parts count="0"/></RadanSchedule>'''


class Variable:
    def __init__(self, value=''): self.value = value
    def get(self): return self.value
    def set(self, value): self.value = value


class RuleTree:
    def __init__(self, rows=()): self.rows = list(rows)
    def get_children(self): return tuple(range(len(self.rows)))
    def item(self, index, option='values'): return self.rows[index]


class HeadlessApp(project_workflow.ProjectWorkflow, FirstTabWorkflow):
    pass


def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def sheet(order=1):
    return {'group_id': 'group-%d' % order, 'material_order': order, 'family': 'fe37', 'thick': '1.0',
            'material_text': 'Лист х/к 1.0х1250х2500', 'sheet_size_found': True,
            'sheet_size_status': 'found', 'sheet_x': 2500, 'sheet_y': 1250,
            'sheet_size_text': '2500x1250', 'film': False, 'tti': False}


def position(name='LR 10.1', path=''):
    return {'row_id': name, 'excel_name': name, 'part_name': name, 'qty': '2', 'qty_valid': True,
            'qty_sources': [{'row': 2, 'qty_col': 13, 'qty_raw': '2', 'qty_value': '2',
                             'qty_valid': True, 'qty_error': '', 'normalized': True}],
            'lr_sources': [{'row': 2, 'position': 0, 'name': name}], 'status': 'ready',
            'server_name': name if path else '', 'server_path': path, 'project_path': path,
            'resolution_state': 'available' if path else 'pending',
            'resolution_result': {'status': 'available', 'path': path} if path else {}}


def model(name='LR 10.1'):
    return {'g': [position(name)]}, {'normalized': True, 'group_info': {'g': sheet()},
            'rns_names': {'g': 'manual.rns'}, 'rns_name_state': {'g': {'source': 'manual'}}}


class AuditBase(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory(prefix='case-', dir=str(AUDIT))
        self.addCleanup(temp.cleanup)
        self.base = Path(temp.name)
        state = self.base / 'state'; state.mkdir()
        self.config_path = state / 'config.json'
        for name, value in (('CONFIG_FILE', str(self.config_path)), ('DATA_DIR', str(state)),
                            ('TEMPLATES_DIR', str(self.base / 'templates'))):
            patcher = mock.patch.object(config_store, name, value)
            patcher.start(); self.addCleanup(patcher.stop)
        for name in ('showwarning', 'showerror', 'showinfo', 'askyesno'):
            patcher = mock.patch.object(project_settings.messagebox, name, return_value=False)
            value = patcher.start(); self.addCleanup(patcher.stop)
            setattr(self, name, value)

    def app(self, groups=None, meta=None):
        if groups is None: groups, meta = model()
        app = HeadlessApp()
        cfg = copy.deepcopy(config_store.DEFAULT_CONFIG)
        cfg.update(base_copy_dir=str(self.base), project_name='A', search_drive='', local_sym_dir='',
                   sym_auto_update=False, last_template='', user_marker='KEEP-UNKNOWN-SETTING')
        app.__dict__.update(cfg=cfg, grouped_parts=groups, excel_meta=meta,
            _project_workflow=True, _project_committed_root=str(self.base/'A'), _project_data_revision=0,
            _project_dirty=False, _project_loading=False, _project_save_after=None,
            _project_batch_running=False, _first_tab_check_running=False,
            _first_tab_dataset_generation=1, _first_tab_check_generation=1,
            _first_tab_check_event=threading.Event(), _first_tab_row_counter=0,
            _catalog_closed=False, _project_rns_cells={}, _project_batch_messages=[],
            _project_saved_signature=None, _project_saved_path='', _config_error='',
            _first_tab_input_launch='42', _project_source_fingerprint='synthetic',
            fixed_excel_path=str(self.base/'A'/'Перечень_исправленный.xlsx'),
            last_excel_path=str(self.base/'A'/'source.xlsx'), template_path='',
            file_content=TEMPLATE, template_enc='utf-8', current_group=Variable('g'),
            base_copy_dir=Variable(str(self.base)), project_name=Variable('A'), search_drive=Variable(''),
            local_sym_dir=Variable(''), path_mode_var=Variable('server'), create_backup_var=Variable(True),
            orientation_mode_var=Variable('long_side'), priority_mode_var=Variable('group_relative'),
            stretch_ratio_var=Variable('5'), orient_enabled_var=Variable(True), prio_enabled_var=Variable(True),
            check_sym_materials_var=Variable(False), sym_auto_update_var=Variable(False),
            accent_var=Variable('#2563EB'), skip_al_var=Variable(True), prio_reverse_var=Variable(False),
            subfolder_name=Variable('1.0'), target_rns_dir=Variable(''), target_rns_name=Variable(''),
            check_folder=Variable(''), group_full_var=Variable(''), sheet_size_info_var=Variable(''),
            first_tab_file_var=Variable(''), first_tab_launch_var=Variable(''), only_problems_var=Variable(False),
            project_save_info=Variable(), first_tab_summary_var=Variable(),
            rns_mode_var=Variable('production'), global_file_index={}, local_sym_index={},
            orient_rules_tree=RuleTree(), prio_rules_tree=RuleTree(),
            _theme_key=lambda: 'light', winfo_rgb=lambda color: (0,0,0),
            _orient_rules=mock.Mock(return_value=[]), _prio_rules=mock.Mock(return_value=[]),
            _apply_theme_now=mock.Mock(), _update_template_info=mock.Mock(),
            _notify_project_context=mock.Mock(), refresh_tree=mock.Mock(),
            _begin_first_tab_check=mock.Mock(), _project_actions=mock.Mock(),
            _flush_project_rns_names=mock.Mock(return_value=True), _update_link_status=mock.Mock(),
            _project_batch_done=mock.Mock(), _sheet_size_caption=mock.Mock(return_value='2500x1250'))
        app.scheduled = []
        app.after = lambda delay, callback: app.scheduled.append(callback) or str(len(app.scheduled))
        app.after_cancel = mock.Mock()
        app._ensure_first_tab_ids()
        return app

    def write_initial(self, app):
        # A fixture creates its own temporary output; the application never does.
        Path(app.fixed_excel_path).parent.mkdir(exist_ok=True)
        result = project_excel.write_project_excel(app.fixed_excel_path, app.grouped_parts, app.excel_meta,
                        source_file=app.last_excel_path, source_fingerprint='synthetic', backup=False)
        app._project_saved_signature = copy.deepcopy(result['signature'])
        app._project_saved_path = app.fixed_excel_path
        return result

    def symbol(self, name, area=1000, x=300, y=20, thickness='1.0', material='FE37-1.8kW', orient='7'):
        folder=self.base/'symbols'; folder.mkdir(exist_ok=True)
        path=folder/(name+'.sym')
        values=[(119,material),(120,thickness),(121,'mm'),(122,orient),(162,str(area)),
                (165,str(x)),(166,str(y)),(169,'mm')]
        path.write_text('<RadanAttributes>'+''.join('<Attr num="%s" value="%s"/>'%pair for pair in values)
                        +'</RadanAttributes>',encoding='utf-8')
        return path

    def worker(self, app, snapshot=None, mode='production', cfg=None, backup=True):
        if snapshot is None:
            snapshot=copy.deepcopy((app.grouped_parts,app.excel_meta['group_info'],app.excel_meta['rns_names']))
        with mock.patch.object(project_workflow,'ui_call',side_effect=lambda owner,callback,*args:callback(*args)):
            app._project_batch_worker((1,str(self.base/'A'),(),mode,'server'),snapshot,
                    cfg or app.cfg,TEMPLATE,'utf-8',backup,threading.Event())
        return app._project_batch_done.call_args[0][1:3]


class SettingsSafetyTests(AuditBase):
    def test_loaded_list_cannot_change_root_or_overwrite_another_project(self):
        app=self.app(); self.write_initial(app)
        other=self.base/'B'/'Перечень_исправленный.xlsx'; groups,meta=model('LR 200.1')
        other.parent.mkdir()
        project_excel.write_project_excel(str(other),groups,meta,backup=False)
        before=digest(other); old=copy.deepcopy(app.cfg); app.project_name.set('B')
        self.assertFalse(project_settings.apply_settings(app))
        self.assertEqual(app._project_root(),str(self.base/'A'))
        self.assertEqual(app.cfg,old); self.assertEqual(digest(other),before)
        self.assertFalse(Path(str(other)+'.bak').exists()); self.assertEqual(app.scheduled,[])

    def test_failed_settings_save_keeps_shared_cfg_rules_and_root(self):
        app=self.app(); original=copy.deepcopy(app.cfg); shared=app.cfg
        app.stretch_ratio_var.set('9'); app.orient_enabled_var.set(False)
        with mock.patch.object(config_store,'save_config',return_value=False):
            self.assertFalse(project_settings.apply_settings(app))
        self.assertIs(app.cfg,shared); self.assertEqual(app.cfg,original)
        self.assertEqual(app._project_rules_cfg()['stretch_ratio'],5)
        self.assertTrue(app._project_rules_cfg()['orient_enabled'])
        self.assertEqual(app._project_root(),str(self.base/'A')); self.assertEqual(app.scheduled,[])

    def test_successful_apply_commits_same_shared_cfg_only_after_disk_write(self):
        app=self.app(); shared=app.cfg; app.stretch_ratio_var.set('9')
        self.assertTrue(project_settings.apply_settings(app))
        self.assertIs(app.cfg,shared); self.assertEqual(app.cfg['stretch_ratio'],9)
        self.assertEqual(config_store.load_config()['stretch_ratio'],9)
        self.assertEqual(app.cfg['user_marker'],'KEEP-UNKNOWN-SETTING')
        self.assertTrue(app._project_dirty)

    def test_corrupt_config_and_valid_backup_are_preserved_by_auto_and_explicit_save(self):
        app=self.app(); self.config_path.write_bytes(b'{corrupt')
        backup=Path(str(self.config_path)+'.bak'); backup.write_bytes(b'{"last_valid":"KEEP"}')
        app._config_error='startup parse error'; before=copy.deepcopy(app.cfg)
        self.assertFalse(ui.RadanApp._persist(app))
        self.assertFalse(project_settings.apply_settings(app))
        self.assertEqual(self.config_path.read_bytes(),b'{corrupt')
        self.assertEqual(backup.read_bytes(),b'{"last_valid":"KEEP"}'); self.assertEqual(app.cfg,before)

    def test_later_corruption_is_detected_before_auto_overwrite(self):
        app=self.app(); self.config_path.write_bytes(b'{new damage')
        backup=Path(str(self.config_path)+'.bak'); backup.write_bytes(b'LAST VALID BACKUP')
        self.assertFalse(ui.RadanApp._persist(app)); self.assertTrue(app._config_error)
        self.assertEqual(self.config_path.read_bytes(),b'{new damage')
        self.assertEqual(backup.read_bytes(),b'LAST VALID BACKUP')

    def test_autosave_commits_material_toggle_but_not_draft_root_or_unvalidated_rules(self):
        app=self.app(); app.project_name.set('B'); app.orient_enabled_var.set(False)
        app.stretch_ratio_var.set('9'); app.check_sym_materials_var.set(True)
        self.assertTrue(ui.RadanApp._persist(app))
        self.assertEqual(app.cfg['project_name'],'A'); self.assertEqual(app.cfg['stretch_ratio'],5)
        self.assertTrue(app.cfg['orient_enabled']); self.assertTrue(app.cfg['check_sym_materials'])
        self.assertEqual(config_store.load_config()['project_name'],'A')

    def test_failed_autosave_does_not_mutate_committed_cfg(self):
        app=self.app(); old=copy.deepcopy(app.cfg); app.path_mode_var.set('local')
        with mock.patch.object(config_store,'save_config',return_value=False):
            self.assertFalse(ui.RadanApp._persist(app))
        self.assertEqual(app.cfg,old)

    def test_direct_config_save_refuses_corrupt_current_or_nonobject_without_touching_backup(self):
        for current in (b'{corrupt', b'[]'):
            self.config_path.write_bytes(current)
            backup=Path(str(self.config_path)+'.bak'); backup.write_bytes(b'LAST VALID BACKUP')
            self.assertFalse(config_store.save_config({'new':'defaults'}))
            self.assertEqual(self.config_path.read_bytes(),current)
            self.assertEqual(backup.read_bytes(),b'LAST VALID BACKUP')

    def test_direct_config_initialization_and_valid_bom_object_still_work(self):
        self.assertTrue(config_store.save_config({'project_name':'first'}))
        self.config_path.write_text(json.dumps({'project_name':'old'}),encoding='utf-8-sig')
        previous=self.config_path.read_bytes()
        self.assertTrue(config_store.save_config({'project_name':'new'}))
        self.assertEqual(config_store.load_config()['project_name'],'new')
        self.assertEqual(Path(str(self.config_path)+'.bak').read_bytes(),previous)

    def test_settings_are_frozen_during_check_or_batch(self):
        for checking,batch in ((True,False),(False,True)):
            app=self.app(); app._first_tab_check_running=checking; app._project_batch_running=batch
            old=copy.deepcopy(app.cfg)
            with mock.patch.object(config_store,'save_config') as save:
                self.assertFalse(project_settings.apply_settings(app)); save.assert_not_called()
            self.assertEqual(app.cfg,old)


class CorrectedExcelSafetyTests(AuditBase):
    def edit_corrected(self, app, name):
        book=openpyxl.load_workbook(app.fixed_excel_path); book.active['J2']=name
        book.save(app.fixed_excel_path); book.close()
        groups,_count,_launch,meta=project_excel.read_project_excel(app.fixed_excel_path)
        app.grouped_parts=groups; app.excel_meta=meta
        app._project_saved_signature=copy.deepcopy(meta['working_signature'])
        app._project_saved_path=app.fixed_excel_path; app._ensure_first_tab_ids()
        return groups['g'][0]

    def check_rows(self, app, row, paths):
        rows=[{'row_id':row['row_id'],'excel_name':row.get('lookup_name') or row['excel_name'],
               'preferred_path':row.get('confirmed_path') or row.get('project_path') or '',
               'preferred_name':row.get('confirmed_name') or row.get('server_name') or '',
               'common_needed':False,'group':'g','info':sheet()}]
        index={file_index.index_key(path.stem):[str(path)] for path in paths}
        with mock.patch.object(project_workflow,'ui_call',side_effect=lambda owner,callback,*args:callback(*args)):
            app._project_check_worker(1,1,threading.Event(),rows,index,{}, {},app.cfg,None)
        return rows

    def test_corrected_name_without_old_path_is_query_not_the_original(self):
        app=self.app(); self.write_initial(app); wanted='LR 20.1 (02-123-24)'
        row=self.edit_corrected(app,wanted)
        self.assertEqual(row['lookup_name'],wanted); self.assertEqual(row['confirmed_path'],'')
        old=self.symbol('LR 10.1'); new=self.symbol(wanted)
        rows=self.check_rows(app,row,[old,new]); self.assertEqual(rows[0]['excel_name'],wanted)
        self.assertEqual(row['resolution_state'],'available'); self.assertEqual(row['server_path'],str(new))
        book=openpyxl.load_workbook(app.fixed_excel_path,data_only=True)
        try: self.assertEqual(book.active['J2'].value,wanted)
        finally: book.close()

    def test_unavailable_corrected_name_survives_check_and_autosave(self):
        app=self.app(); self.write_initial(app); wanted='LR 20.1 (02-123-24)'
        row=self.edit_corrected(app,wanted); old=self.symbol('LR 10.1')
        self.check_rows(app,row,[old]); self.assertEqual(row['resolution_state'],'missing')
        loaded=project_excel.read_project_excel(app.fixed_excel_path)[0]['g'][0]
        self.assertEqual(loaded['part_name'],wanted); self.assertEqual(loaded['lookup_name'],wanted)

    def test_clearing_visible_symbol_path_clears_previous_confirmation(self):
        app=self.app(); path=self.symbol('LR 10.1'); row=app.grouped_parts['g'][0]
        row.update(server_name=path.stem,server_path=str(path),project_path=str(path),
                   confirmed_name=path.stem,confirmed_path=str(path))
        self.write_initial(app); book=openpyxl.load_workbook(app.fixed_excel_path)
        book.active['V2']=None; book.save(app.fixed_excel_path); book.close()
        row=project_excel.read_project_excel(app.fixed_excel_path)[0]['g'][0]
        self.assertEqual(row['confirmed_path'],''); self.assertEqual(row['project_path'],'')

    def test_signature_and_aliases_describe_last_known_bytes_not_external_new_disk(self):
        app=self.app(); saved=self.write_initial(app); old=saved['fingerprint']
        meta=project_excel.read_project_excel(app.fixed_excel_path)[3]
        self.assertEqual(meta['working_signature']['sha256'],meta['working_fingerprint'])
        self.assertEqual(meta['working_fingerprint'],digest(app.fixed_excel_path))
        book=openpyxl.load_workbook(app.fixed_excel_path); book.active['J2']='LR 99.1'
        book.save(app.fixed_excel_path); book.close()
        context=app._project_context()
        self.assertEqual(context['fixed_excel_fingerprint'],old)
        self.assertNotEqual(context['fixed_excel_fingerprint'],digest(app.fixed_excel_path))
        self.assertEqual(context['fixed_excel_signature']['sha256'],context['fixed_excel_fingerprint'])
        self.assertEqual(context['project_dirty'],context['unsaved_changes'])
        app._project_dirty=True; self.assertTrue(app._project_context()['unsaved_changes'])

    def test_successful_save_updates_identity_and_notifies_after_clearing_dirty(self):
        app=self.app(); old=self.write_initial(app)['fingerprint']
        app.excel_meta['rns_names']['g']='changed name.rns'; app._project_dirty=True
        seen=[]; app._notify_project_context=lambda:seen.append(app._project_context())
        self.assertTrue(app._project_save_now())
        self.assertFalse(app._project_dirty); self.assertEqual(len(seen),1)
        self.assertNotEqual(seen[0]['fixed_excel_fingerprint'],old)
        self.assertEqual(seen[0]['fixed_excel_fingerprint'],digest(app.fixed_excel_path))
        self.assertFalse(seen[0]['unsaved_changes'])

    def test_external_change_refuses_autosave_without_touching_file_or_backup(self):
        app=self.app(); saved=self.write_initial(app)
        backup=Path(app.fixed_excel_path+'.bak'); backup.write_bytes(b'KEEP BACKUP')
        book=openpyxl.load_workbook(app.fixed_excel_path); book.active['J2']='LR 99.1'
        book.save(app.fixed_excel_path); book.close(); external=Path(app.fixed_excel_path).read_bytes()
        app._project_dirty=True
        self.assertFalse(app._project_save_now()); self.assertTrue(app._project_dirty)
        self.assertEqual(Path(app.fixed_excel_path).read_bytes(),external)
        self.assertEqual(backup.read_bytes(),b'KEEP BACKUP')
        self.assertEqual(app._project_context()['fixed_excel_fingerprint'],saved['fingerprint'])

    def test_reopen_current_workbook_requires_explicit_discard_and_keeps_user_edit(self):
        app=self.app(); self.write_initial(app)
        book=openpyxl.load_workbook(app.fixed_excel_path); book.active['J2']='LR 99.1'
        book.save(app.fixed_excel_path); book.close(); app._project_dirty=True
        external=Path(app.fixed_excel_path).read_bytes()
        self.askyesno.return_value=False
        self.assertFalse(app._load_project_file(app.fixed_excel_path))
        self.assertEqual(Path(app.fixed_excel_path).read_bytes(),external)
        self.askyesno.return_value=True
        self.assertTrue(app._load_project_file(app.fixed_excel_path))
        self.assertEqual(app.grouped_parts['g'][0]['lookup_name'],'LR 99.1')
        self.assertEqual(app._project_context()['fixed_excel_fingerprint'],digest(app.fixed_excel_path))

    def test_writer_rechecks_version_after_temp_save_before_backup(self):
        app=self.app(); saved=self.write_initial(app); target=Path(app.fixed_excel_path)
        backup=Path(str(target)+'.bak'); backup.write_bytes(b'KEEP BACKUP')
        alternative=self.base/'external.xlsx'; other,meta=model('LR 99.1')
        project_excel.write_project_excel(str(alternative),other,meta,backup=False)
        external=alternative.read_bytes(); original_save=openpyxl.workbook.workbook.Workbook.save
        def save_then_external(book,path):
            original_save(book,path); target.write_bytes(external)
        with mock.patch.object(openpyxl.workbook.workbook.Workbook,'save',new=save_then_external):
            with self.assertRaises(ValueError):
                project_excel.write_project_excel(str(target),app.grouped_parts,app.excel_meta,
                    backup=True,expected_signature=saved['signature'])
        self.assertEqual(target.read_bytes(),external); self.assertEqual(backup.read_bytes(),b'KEEP BACKUP')
        self.assertEqual(list(target.parent.glob('.cutplan-project-*')),[])

    def test_reader_parses_the_bytes_whose_identity_it_returns(self):
        app=self.app(); self.write_initial(app); target=Path(app.fixed_excel_path); original=target.read_bytes()
        other,meta=model('LR 99.1'); alternative=self.base/'external.xlsx'
        project_excel.write_project_excel(str(alternative),other,meta,backup=False); external=alternative.read_bytes()
        original_load=openpyxl.load_workbook
        def change_disk_after_snapshot(source,**kwargs):
            self.assertIsInstance(source,io.BytesIO); target.write_bytes(external)
            return original_load(source,**kwargs)
        with mock.patch.object(project_excel.openpyxl,'load_workbook',side_effect=change_disk_after_snapshot):
            loaded=project_excel.read_project_excel(str(target))
        self.assertEqual(loaded[0]['g'][0]['excel_name'],'LR 10.1')
        self.assertEqual(loaded[3]['working_fingerprint'],hashlib.sha256(original).hexdigest())
        self.assertNotEqual(loaded[3]['working_fingerprint'],digest(target))


class ReleaseAndControllerSafetyTests(AuditBase):
    def ready_app(self):
        first=self.symbol('LR 30.1',area=1000); second=self.symbol('LR 40.1',area=9000,x=20,y=300)
        groups={'g':[position(first.stem,str(first)),position(second.stem,str(second))]}
        meta={'normalized':True,'group_info':{'g':sheet()},'rns_names':{'g':'job.rns'},
              'rns_name_state':{'g':{'source':'manual'}}}
        return self.app(groups,meta),first,second

    def test_custom_first_tab_priorities_equal_actual_rns_priorities(self):
        app,first,second=self.ready_app(); app.cfg.update(priority_mode='custom',prio_rules=[
            {'enabled':True,'area_min':0,'area_max':2000,'value':2},
            {'enabled':True,'area_min':2000,'area_max':0,'value':8}])
        rows=[{'row_id':item['row_id'],'excel_name':item['excel_name'],'preferred_path':item['server_path'],
               'preferred_name':item['part_name'],'common_needed':False,'group':'g','info':sheet()}
              for item in app.grouped_parts['g']]
        app._project_check_done=mock.Mock()
        with mock.patch.object(project_workflow,'ui_call',side_effect=lambda owner,callback,*args:callback(*args)):
            app._project_check_worker(1,1,threading.Event(),rows,{}, {},{},app.cfg,None)
        checked=[entry[2]['priority'] for entry in app._project_check_done.call_args[0][2]]
        plan=rns_release.prepare_release(app.grouped_parts['g'],'production',sheet(),'server',str(self.base),
                    app.cfg,sym_parser.parse_sym_attributes,rns_logic.apply)
        self.assertEqual(checked,['2','8']); self.assertEqual(checked,[p['priority'] for p in plan['parts']])
        self.assertFalse(plan['blocked'])

    def test_preview_recomputes_new_ratio_and_custom_priority_without_mutating_attrs(self):
        app,first,second=self.ready_app(); rules=[{'enabled':True,'area_min':0,'area_max':2000,'value':2},
            {'enabled':True,'area_min':2000,'area_max':0,'value':8}]
        for row in app.grouped_parts['g']:
            row['attributes']=rns_logic.apply(row['server_path'],app.cfg,sym_parser.parse_sym_attributes(row['server_path'],{}))
        app.priority_mode_var.set('custom'); app.stretch_ratio_var.set('20')
        app.prio_rules_tree=RuleTree([('да',0,2000,2),('да',2000,0,8)]); app._prio_rules.return_value=rules
        before=copy.deepcopy(app.grouped_parts); tree=mock.Mock(); window=mock.Mock()
        with mock.patch.object(project_workflow.tk,'Toplevel',return_value=window), \
             mock.patch.object(project_workflow.tk,'Label'), mock.patch.object(project_workflow.ttk,'Treeview',return_value=tree):
            app._project_preview_rules()
        values=[call.kwargs['values'] for call in tree.insert.call_args_list]
        self.assertEqual([row[2] for row in values],['← ↑ → ↓ (7) / 2','← ↑ → ↓ (7) / 8'])
        self.assertEqual(app.grouped_parts,before)

    def test_draft_effective_collision_blocks_controller_and_worker_before_any_write(self):
        app,first,second=self.ready_app()
        app.grouped_parts={'one':[app.grouped_parts['g'][0]],'two':[app.grouped_parts['g'][1]]}
        app.excel_meta={'group_info':{'one':sheet(1),'two':sheet(2)},
                       'rns_names':{'one':'job.rns','two':'job_DRAFT.rns'}}
        app.rns_mode_var.set('draft'); app._project_generate_all(); app._begin_first_tab_check.assert_not_called()
        self.assertFalse((self.base/'A').exists())
        written,skipped=self.worker(app,mode='draft')
        self.assertEqual(written,[]); self.assertEqual(len(skipped),2); self.assertFalse((self.base/'A').exists())

    def test_sym_change_between_attribute_and_geometry_reads_blocks_plan(self):
        app,first,second=self.ready_app(); original=sym_parser.parse_sym_attributes; calls=[0]
        def change_after_read(path,defaults):
            parsed=original(path,defaults); calls[0]+=1
            if calls[0]==1: self.symbol(first.stem,thickness='2.00',x=20,y=300)
            return parsed
        with mock.patch.object(sym_parser,'parse_sym_attributes',side_effect=change_after_read):
            plan=rns_release.prepare_release(app.grouped_parts['g'][:1],'production',sheet(),'server',str(self.base),
                    app.cfg,sym_parser.parse_sym_attributes,rns_logic.apply)
        self.assertTrue(plan['blocked']); self.assertEqual(plan['parts'],[])

    def test_sym_change_after_preparation_blocks_final_version_check(self):
        app,first,second=self.ready_app()
        plan=rns_release.prepare_release(app.grouped_parts['g'],'production',sheet(),'server',str(self.base),
                    app.cfg,sym_parser.parse_sym_attributes,rns_logic.apply)
        self.symbol(first.stem,thickness='2.00')
        with self.assertRaises(ValueError): rns_release.validate_release_sources(plan)

    def test_actual_batch_rejects_commit_time_sym_change_without_overwriting_target_or_backup(self):
        app,first,second=self.ready_app(); folder=self.base/'A'; folder.mkdir()
        target=folder/'job.rns'; target.write_text(TEMPLATE,encoding='utf-8')
        backup=Path(str(target)+'.bak'); backup.write_bytes(b'KEEP BACKUP'); original=target.read_bytes()
        build=rns_generator.build_parts_xml
        def build_then_change(parts):
            xml=build(parts); self.symbol(first.stem,thickness='2.00'); return xml
        with mock.patch.object(rns_generator,'build_parts_xml',side_effect=build_then_change):
            written,skipped=self.worker(app)
        self.assertEqual(written,[]); self.assertEqual(len(skipped),1)
        self.assertEqual(target.read_bytes(),original); self.assertEqual(backup.read_bytes(),b'KEEP BACKUP')

    def test_manual_symbol_selection_and_completion_are_refused_during_batch(self):
        app,first,second=self.ready_app(); app._project_batch_running=True
        row=app.grouped_parts['g'][0]; before=copy.deepcopy(app.grouped_parts)
        self.assertIsNone(app.choose_first_tab_symbol(row))
        self.assertIsNone(app._confirm_first_tab_symbol(row,str(second),second.stem))
        app._first_tab_manual_done(1,1,row['row_id'],str(second),second.stem,
                    {'status':'available','path':str(second),'name':second.stem})
        self.assertEqual(app.grouped_parts,before); self.assertEqual(app.scheduled,[])
        self.assertEqual(app.review_lr_duplicates(),[])

    def test_symbol_context_menu_is_disabled_during_batch(self):
        app,first,second=self.ready_app(); app._project_batch_running=True
        row=app.grouped_parts['g'][0]; app.tree=mock.Mock(); app.tree.identify_row.return_value=row['row_id']
        app.tree.selection.return_value=(row['row_id'],); app._project_group_iids={}; app.project_edit_var=Variable(True)
        menu=mock.Mock()
        with mock.patch.object(project_workflow.tk,'Menu',return_value=menu):
            app._project_context_menu(types.SimpleNamespace(y=1,x_root=1,y_root=1))
        choice=[call for call in menu.add_command.call_args_list if call.kwargs.get('label')=='Выбрать точный SYM...'][0]
        self.assertEqual(choice.kwargs['state'],'disabled')

    def test_transfer_controller_rechecks_edit_mode_before_mutating_rows(self):
        app=self.app(); target=project_model.create_subgroup(app.grouped_parts,app.excel_meta,'g',3000,1500,True,False)
        app.project_edit_var=Variable(False); before=copy.deepcopy(app.grouped_parts)
        self.assertFalse(app._move_project_rows([app.grouped_parts['g'][0]['row_id']],target))
        self.assertEqual(app.grouped_parts,before)

    def test_default_disabled_material_check_keeps_per_part_materials_and_same_native_axes(self):
        app,first,second=self.ready_app(); self.symbol(second.stem,material='FE37-1.3kW',x=20,y=300,area=9000)
        self.assertIs(app.cfg['check_sym_materials'],False)
        Path(app._project_root()).mkdir()
        written,skipped=self.worker(app); self.assertEqual(len(written),1); self.assertFalse(skipped)
        root=ET.fromstring(Path(written[0]['file']).read_text(encoding='utf-8'))
        parts=root.findall('r:Parts/r:Part',NS)
        self.assertEqual([part.findtext('r:Material',namespaces=NS) for part in parts],['FE37-1.8kW','FE37-1.3kW'])
        self.assertEqual([part.findtext('r:Orient',namespaces=NS) for part in parts],['5','6'])
        self.assertEqual([part.findtext('r:Priority',namespaces=NS) for part in parts],['9','1'])


class ModalFinalGuardTests(AuditBase):
    """Edits are draft-only; a single final commit validates the live source."""
    def case(self, duplicates=False):
        from project_edits import ProjectEditDraft
        app = self.app()
        if duplicates:
            app.grouped_parts['g'] = [position('LR 10.1 (01-123-24)'), position('LR 10.1 (02-123-24)')]
            app.grouped_parts['g'][1]['qty_sources'][0]['row'] = 3
            app.grouped_parts['g'][1]['lr_sources'][0]['row'] = 3
        app._ensure_first_tab_ids()
        for key, rows in app.grouped_parts.items():
            for item in rows:
                item['group_key'] = key
        app._project_data_changed = mock.Mock()
        app._cancel_first_tab_check = mock.Mock()
        app._project_on_group_select = mock.Mock()
        app._project_save_now = mock.Mock(side_effect=AssertionError('No automatic workbook write'))
        draft = ProjectEditDraft(app.grouped_parts, app.excel_meta, app.project_name.get())
        return app, draft, (app._first_tab_dataset_generation, app._project_data_revision)

    def change_state(self, app, kind):
        if kind == 'batch': app._project_batch_running = True
        elif kind == 'checking': app._first_tab_check_running = True
        elif kind == 'dataset': app._first_tab_dataset_generation += 1
        elif kind == 'revision': app._project_data_revision += 1
        elif kind == 'member': app.grouped_parts['g'][0] = copy.deepcopy(app.grouped_parts['g'][0])
        elif kind == 'info': app.excel_meta['group_info']['g'] = copy.deepcopy(app.excel_meta['group_info']['g'])
        elif kind == 'values': app.grouped_parts['g'][0]['note'] = 'new live edit'

    def state(self, app):
        return copy.deepcopy((app.grouped_parts, app.excel_meta, app._project_saved_signature))

    def test_quantity_commit_rechecks_epoch_busy_state_and_source_identity(self):
        for kind in ('batch', 'checking', 'dataset', 'revision', 'member', 'info', 'values'):
            with self.subTest(kind=kind):
                app, draft, epoch = self.case()
                row_id = app.grouped_parts['g'][0]['row_id']
                draft.set_position(row_id, '7', '')
                self.change_state(app, kind)
                expected = self.state(app)
                self.assertFalse(app._apply_project_draft(draft, epoch))
                self.assertEqual(self.state(app), expected)
                app._project_data_changed.assert_not_called()
                app._cancel_first_tab_check.assert_not_called()
                app._project_save_now.assert_not_called()

    def test_merge_commit_rechecks_source_members_and_epoch(self):
        for kind in ('batch', 'dataset', 'revision', 'member'):
            with self.subTest(kind=kind):
                app, draft, epoch = self.case(duplicates=True)
                draft.decide_duplicates(app.grouped_parts['g'][0]['row_id'], 'merge')
                self.change_state(app, kind)
                expected = self.state(app)
                self.assertFalse(app._apply_project_draft(draft, epoch))
                self.assertEqual(self.state(app), expected)
                app._project_data_changed.assert_not_called()
                app._project_save_now.assert_not_called()

    def test_subgroup_commit_rechecks_source_info_and_epoch(self):
        for kind in ('batch', 'checking', 'dataset', 'revision', 'info'):
            with self.subTest(kind=kind):
                app, draft, epoch = self.case()
                draft.subgroup('g', 3000, 1500, True, False)
                self.change_state(app, kind)
                expected = self.state(app)
                self.assertFalse(app._apply_project_draft(draft, epoch))
                self.assertEqual(self.state(app), expected)
                app._project_data_changed.assert_not_called()
                app._project_save_now.assert_not_called()

    def test_quantity_note_and_name_are_applied_once_without_sym_recheck(self):
        app, draft, epoch = self.case()
        old = app.grouped_parts['g'][0]
        draft.set_position(old['row_id'], '7', '', 'Информационное примечание')
        draft.rename('g', 'my edited schedule')
        self.assertEqual(old['qty'], '2')
        self.assertTrue(app._apply_project_draft(draft, epoch))
        self.assertEqual(app.grouped_parts['g'][0]['qty'], '7')
        self.assertEqual(app.excel_meta['rns_names']['g'], 'my edited schedule.rns')
        self.assertEqual(old['qty'], '2')
        app._project_data_changed.assert_called_once_with(recheck=False, row_ids=set(), groups={'g'})
        app._project_save_now.assert_not_called()

    def test_unapplied_or_cancelled_draft_never_changes_source(self):
        app, draft, epoch = self.case(duplicates=True)
        before = self.state(app)
        draft.decide_duplicates(app.grouped_parts['g'][0]['row_id'], 'merge')
        draft.subgroup('g', 3000, 1500, True, False)
        self.assertEqual(self.state(app), before)
        app._project_data_changed.assert_not_called()
        app._project_save_now.assert_not_called()

    def test_stale_noop_draft_never_cancels_new_worker(self):
        app, draft, epoch = self.case()
        app._first_tab_check_running = True
        self.assertFalse(app._apply_project_draft(draft, epoch))
        self.assertTrue(app._first_tab_check_running)
        app._cancel_first_tab_check.assert_not_called()
        app._project_save_now.assert_not_called()


if __name__ == '__main__':
    unittest.main()
