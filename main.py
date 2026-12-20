import importlib
import logging
import os
import sys
import traceback


def _log_unhandled(exc_type, exc_value, exc_tb):
    # For source runs sys.executable is the Python installation, not the app.
    store = sys.modules.get('config_store')
    base = getattr(store, 'DATA_DIR', None)
    if not base:
        app_base = (os.path.dirname(os.path.abspath(sys.executable))
                    if getattr(sys, 'frozen', False)
                    else os.path.dirname(os.path.abspath(__file__)))
        base = os.path.join(app_base, 'data')
    try:
        os.makedirs(base, exist_ok=True)
        with open(os.path.join(base, 'ошибка.log'), 'w', encoding='utf-8') as f:
            traceback.print_exception(exc_type, exc_value, exc_tb, file=f)
    except Exception:
        logging.error('Не удалось записать журнал аварийного завершения.', exc_info=True)


def _setup_logging():
    import config_store
    root = logging.getLogger()
    formatter = logging.Formatter('[%(asctime)s] %(levelname)s: %(message)s',
                                  datefmt='%d.%m.%Y %H:%M:%S')
    if root.level > logging.INFO:
        root.setLevel(logging.INFO)
    try:
        target = os.path.normcase(os.path.abspath(config_store.LOG_FILE))
        handler = next((entry for entry in root.handlers
                        if isinstance(entry, logging.FileHandler)
                        and not getattr(entry, '_closed', False)
                        and os.path.normcase(os.path.abspath(entry.baseFilename)) == target), None)
        if handler is None:
            # FileHandler encoding works on Python 3.8, unlike basicConfig encoding.
            handler = logging.FileHandler(config_store.LOG_FILE, encoding='utf-8')
            handler._cutplan_file_handler = True
            handler.setFormatter(formatter)
            handler.setLevel(logging.INFO)
            root.addHandler(handler)
        else:
            handler.setFormatter(formatter)
            handler.setLevel(logging.INFO)
        # Replace only our own stale handlers, after opening the new target.
        # Existing console/embedding/test handlers are never removed or closed.
        for previous in list(root.handlers):
            if previous is not handler and getattr(previous, '_cutplan_file_handler', False):
                root.removeHandler(previous)
                previous.close()
        return True
    except Exception:
        if not root.handlers:
            fallback = logging.StreamHandler()
            fallback.setFormatter(formatter)
            root.addHandler(fallback)
        logging.warning('Файл журнала недоступен: %s', config_store.LOG_FILE, exc_info=True)
        return False


def _fatal(msg):
    logging.critical(msg)
    try:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror('Раскрой Хелпер', msg, parent=root)
        root.destroy()
    except Exception:
        logging.error('Не удалось показать сообщение об ошибке.', exc_info=True)


def _check_dependencies():
    errors = []
    # find_spec only finds the package, but cannot detect a broken native DLL.
    for name in ('fitz', 'PIL.Image', 'PIL.ImageTk', 'openpyxl', 'tkinter'):
        try:
            importlib.import_module(name)
        except Exception as e:
            errors.append('%s: %s' % (name, e))
            logging.exception('Не удалось загрузить зависимость %s', name)
    if errors:
        _fatal('Не удалось загрузить библиотеки:\n%s\n\n'
               'Для запуска из исходников установите зависимости:\n'
               'python -m pip install -r requirements.txt\n\n'
               'Для готового EXE используйте полный комплект программы с DLL.'
               % '\n'.join(errors))
        return False
    return True


def main(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    if argv and argv[0] == '--self-test':
        if len(argv) != 2:
            return 2
        from runtime_checks import run_self_test
        return 0 if run_self_test(argv[1]) else 1

    sys.excepthook = _log_unhandled
    try:
        _setup_logging()
        logging.info('--- ПРОГРАММА ЗАПУЩЕНА ---')
        if not _check_dependencies():
            return 1
        from ui import RadanApp
        app = RadanApp()

        def gui_error(exc_type, exc_value, exc_tb):
            logging.error('Ошибка обработчика интерфейса',
                          exc_info=(exc_type, exc_value, exc_tb))
            _log_unhandled(exc_type, exc_value, exc_tb)
            from tkinter import messagebox
            messagebox.showerror('Ошибка',
                                 '%s\n\nПодробности записаны в data\\ошибка.log.' % exc_value,
                                 parent=app)

        app.report_callback_exception = gui_error
        app.mainloop()
    except Exception as e:
        logging.exception('Ошибка запуска приложения')
        _log_unhandled(*sys.exc_info())
        _fatal('Программа не смогла запуститься:\n%s\n\n'
               'Проверьте доступ к папке программы и приложите data\\ошибка.log.' % e)
        return 1
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
