"""Typed Win7 GDI PDF printing. No global printer settings are changed.

Success means EndDoc accepted a job, not that paper was physically printed.
All native entry points are injectable; regressions never open a real PrintDlg.
"""
import ctypes
from ctypes import wintypes
import os
import tempfile
from contextlib import contextmanager


class PrintCancelled(Exception):
    pass


def choose_printer(owner=None, backend=None):
    backend = backend or WindowsPrintBackend()
    return backend, backend.choose_printer(owner)


@contextmanager
def prepare_print_document(files, stop_event=None, progress=None, status=None):
    """Prepare and validate ONE private PDF before any printer submission.

    Original files are read-only. A bad/changed source or cancelled preparation
    aborts the whole batch. The temporary document lives through EndDoc only.
    """
    import fitz
    from pdf_editor import open_pdf, pdf_file_signature, is_page_blank

    def check_stop():
        if stop_event is not None and stop_event.is_set():
            raise PrintCancelled()

    with tempfile.TemporaryDirectory(prefix='cutplan-print-') as folder:
        target = os.path.join(folder, 'Карты раскроя.pdf')
        document = fitz.open()
        signatures, source_pages = {}, 0
        try:
            if status:
                status('Объединение карт раскроя...')
            for index, path in enumerate(files):
                check_stop()
                if not path.casefold().endswith('.pdf') or not os.path.isfile(path):
                    raise ValueError('PDF не найден: %s' % path)
                before = pdf_file_signature(path)
                source = None
                try:
                    source = open_pdf(path)
                    if source.needs_pass:
                        raise ValueError('PDF защищён паролем: %s' % path)
                    if not source.page_count:
                        raise ValueError('PDF без страниц: %s' % path)
                    source_pages += source.page_count
                    document.insert_pdf(source)
                except PrintCancelled:
                    raise
                except Exception as error:
                    raise ValueError('%s: %s' % (os.path.basename(path), error)) from error
                finally:
                    if source is not None:
                        source.close()
                if pdf_file_signature(path) != before:
                    raise ValueError('PDF изменился во время объединения: %s' % path)
                signatures[path] = before
                if progress:
                    progress(index + 1, len(files))
            check_stop()
            if status:
                status('Карты объединены; удаление пустых страниц...')
            keep = []
            for index in range(document.page_count):
                check_stop()
                if not is_page_blank(document[index]):
                    keep.append(index)
            if not keep:
                raise ValueError('В комплекте нет непустых страниц. Печать не начата.')
            removed = document.page_count - len(keep)
            if removed:
                document.select(keep)
            check_stop()
            document.save(target, garbage=4, deflate=True)
        finally:
            document.close()
        check_stop()
        checked = open_pdf(target)
        try:
            if checked.needs_pass or checked.page_count != len(keep):
                raise ValueError('Проверка объединённого PDF не пройдена. Печать не начата.')
        finally:
            checked.close()
        for path, signature in signatures.items():
            if pdf_file_signature(path) != signature:
                raise ValueError('PDF изменился после подготовки комплекта: %s' % path)
        check_stop()
        yield {'path': target, 'source_files': list(files), 'source_pages': source_pages,
               'pages': len(keep), 'removed_blank_pages': removed,
               'source_signatures': signatures}


def print_pdf_files(files, backend=None, owner=None, selection=None, stop_event=None, progress=None, status=None):
    """Prepare all selected cards first, then spool exactly one merged PDF job."""
    result = {'sent': [], 'failed': [], 'cancelled': False, 'skipped': [], 'printer': '',
              'prepared': {}}
    unique, seen = [], set()
    try:
        # An already-owned native selection needs cleanup on every exit.
        if selection is not None and backend is None:
            backend = WindowsPrintBackend()
        for value in files:
            path = os.path.abspath(os.fspath(value))
            key = os.path.normcase(path)
            if key not in seen:
                seen.add(key)
                unique.append(path)
        if not unique:
            return result
        if stop_event is not None and stop_event.is_set():
            raise PrintCancelled()
        backend = backend or WindowsPrintBackend()
        selection = selection if selection is not None else backend.choose_printer(owner)
        if selection is None:
            result['cancelled'] = True
            result['skipped'] = list(unique)
            return result
        result['printer'] = selection.get('printer', '') if isinstance(selection, dict) else ''
        with prepare_print_document(unique, stop_event, progress, status) as prepared:
            result['prepared'] = {key: prepared[key] for key in
                                  ('source_files', 'source_pages', 'pages', 'removed_blank_pages')}
            if stop_event is not None and stop_event.is_set():
                raise PrintCancelled()
            if status:
                status('Подготовлено %d страниц; отправка ОДНОГО документа в очередь...' % prepared['pages'])
            # Preparation is complete. No source PDF is ever submitted separately.
            from pdf_editor import pdf_file_signature
            for path, signature in prepared.get('source_signatures', {}).items():
                if pdf_file_signature(path) != signature:
                    raise ValueError('PDF изменился перед отправкой комплекта: %s' % path)
            if stop_event is not None and stop_event.is_set():
                raise PrintCancelled()
            details = backend.submit_pdf(prepared['path'], selection, stop_event)
            result['sent'].append(dict(details or {}, file=prepared['path'],
                                       source_files=list(unique)))
        if stop_event is not None and stop_event.is_set():
            # Cancellation during an accepted EndDoc cannot retract paper/jobs.
            result['cancelled'] = True
    except PrintCancelled:
        result['cancelled'] = True
        if not result['sent']:
            result['skipped'] = list(unique)
    except Exception as error:
        result['failed'].append({'file': '', 'error': str(error)})
        if not result['sent']:
            result['skipped'] = list(unique)
    finally:
        if selection is not None and backend is not None:
            try:
                backend.close_selection(selection)
            except Exception as error:
                result['failed'].append({'file': '', 'error': 'Освобождение контекста принтера: %s' % error})
    return result


class PRINTDLGW(ctypes.Structure):
    _pack_ = 1 if ctypes.sizeof(ctypes.c_void_p) == 4 else 8
    _fields_ = [
        ('lStructSize', wintypes.DWORD), ('hwndOwner', wintypes.HWND),
        ('hDevMode', wintypes.HGLOBAL), ('hDevNames', wintypes.HGLOBAL),
        ('hDC', wintypes.HDC), ('Flags', wintypes.DWORD),
        ('nFromPage', wintypes.WORD), ('nToPage', wintypes.WORD),
        ('nMinPage', wintypes.WORD), ('nMaxPage', wintypes.WORD),
        ('nCopies', wintypes.WORD), ('hInstance', wintypes.HINSTANCE),
        ('lCustData', wintypes.LPARAM), ('lpfnPrintHook', ctypes.c_void_p),
        ('lpfnSetupHook', ctypes.c_void_p), ('lpPrintTemplateName', wintypes.LPCWSTR),
        ('lpSetupTemplateName', wintypes.LPCWSTR),
        ('hPrintTemplate', wintypes.HGLOBAL), ('hSetupTemplate', wintypes.HGLOBAL),
    ]


class DOCINFOW(ctypes.Structure):
    _fields_ = [('cbSize', ctypes.c_int), ('lpszDocName', wintypes.LPCWSTR),
               ('lpszOutput', wintypes.LPCWSTR), ('lpszDatatype', wintypes.LPCWSTR),
               ('fwType', wintypes.DWORD)]


class BITMAPINFOHEADER(ctypes.Structure):
    _fields_ = [('biSize', wintypes.DWORD), ('biWidth', wintypes.LONG), ('biHeight', wintypes.LONG),
               ('biPlanes', wintypes.WORD), ('biBitCount', wintypes.WORD),
               ('biCompression', wintypes.DWORD), ('biSizeImage', wintypes.DWORD),
               ('biXPelsPerMeter', wintypes.LONG), ('biYPelsPerMeter', wintypes.LONG),
               ('biClrUsed', wintypes.DWORD), ('biClrImportant', wintypes.DWORD)]


class RGBQUAD(ctypes.Structure):
    _fields_ = [('rgbBlue', ctypes.c_ubyte), ('rgbGreen', ctypes.c_ubyte),
               ('rgbRed', ctypes.c_ubyte), ('rgbReserved', ctypes.c_ubyte)]


class BITMAPINFO(ctypes.Structure):
    _fields_ = [('bmiHeader', BITMAPINFOHEADER), ('bmiColors', RGBQUAD * 1)]


def _api_error(name):
    code = getattr(ctypes, 'get_last_error', lambda: 0)()
    return RuntimeError('%s не выполнен (Windows error %s).' % (name, code))


class WindowsPrintBackend:
    """PrintDlgW + checked StretchDIBits, with deterministic job/handle cleanup."""
    def __init__(self):
        if os.name != 'nt':
            raise RuntimeError('Native-печать доступна только в Windows.')
        self.dialog = ctypes.WinDLL('comdlg32', use_last_error=True)
        self.gdi = ctypes.WinDLL('gdi32', use_last_error=True)
        self.kernel = ctypes.WinDLL('kernel32', use_last_error=True)
        self.dialog.PrintDlgW.argtypes = [ctypes.POINTER(PRINTDLGW)]
        self.dialog.PrintDlgW.restype = wintypes.BOOL
        self.dialog.CommDlgExtendedError.argtypes = []
        self.dialog.CommDlgExtendedError.restype = wintypes.DWORD
        self.kernel.GlobalLock.argtypes = [wintypes.HGLOBAL]
        self.kernel.GlobalLock.restype = ctypes.c_void_p
        self.kernel.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
        self.kernel.GlobalUnlock.restype = wintypes.BOOL
        self.kernel.GlobalFree.argtypes = [wintypes.HGLOBAL]
        self.kernel.GlobalFree.restype = wintypes.HGLOBAL
        self.gdi.GetDeviceCaps.argtypes = [wintypes.HDC, ctypes.c_int]
        self.gdi.GetDeviceCaps.restype = ctypes.c_int
        self.gdi.StartDocW.argtypes = [wintypes.HDC, ctypes.POINTER(DOCINFOW)]
        self.gdi.StartDocW.restype = ctypes.c_int
        for name in ('StartPage', 'EndPage', 'EndDoc', 'AbortDoc', 'DeleteDC'):
            function = getattr(self.gdi, name)
            function.argtypes = [wintypes.HDC]
            function.restype = ctypes.c_int
        self.gdi.SetStretchBltMode.argtypes = [wintypes.HDC, ctypes.c_int]
        self.gdi.SetStretchBltMode.restype = ctypes.c_int
        self.gdi.SetBrushOrgEx.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int, ctypes.POINTER(wintypes.POINT)]
        self.gdi.SetBrushOrgEx.restype = wintypes.BOOL
        self.gdi.StretchDIBits.argtypes = [wintypes.HDC] + [ctypes.c_int] * 8 + [
            ctypes.c_void_p, ctypes.POINTER(BITMAPINFO), wintypes.UINT, wintypes.DWORD]
        self.gdi.StretchDIBits.restype = ctypes.c_int

    def choose_printer(self, owner=None):
        dialog = PRINTDLGW()
        dialog.lStructSize = ctypes.sizeof(PRINTDLGW)
        dialog.hwndOwner = int(owner or 0)
        # All pages; driver-owned per-job DEVMODE controls copies/collation.
        dialog.Flags = 0x100 | 0x4 | 0x8 | 0x40000
        dialog.nMinPage, dialog.nMaxPage, dialog.nCopies = 1, 65535, 1
        selection = {'dialog': dialog, 'printer': 'выбранный принтер'}
        try:
            if not self.dialog.PrintDlgW(ctypes.byref(dialog)):
                error = self.dialog.CommDlgExtendedError()
                self.close_selection(selection)
                if error:
                    raise RuntimeError('Ошибка диалога печати Windows: 0x%08X' % error)
                return None
            pointer = self.kernel.GlobalLock(dialog.hDevNames) if dialog.hDevNames else None
            if pointer:
                try:
                    offsets = (wintypes.WORD * 4).from_address(pointer)
                    selection['printer'] = ctypes.wstring_at(pointer + offsets[1] * ctypes.sizeof(ctypes.c_wchar))
                finally:
                    self.kernel.GlobalUnlock(dialog.hDevNames)
            return selection
        except Exception:
            self.close_selection(selection)
            raise

    def close_selection(self, selection):
        dialog = selection.get('dialog') if isinstance(selection, dict) else None
        if dialog is None:
            return
        errors = []
        if dialog.hDC:
            try:
                if self.gdi.DeleteDC(dialog.hDC):
                    dialog.hDC = None
                else:
                    errors.append(str(_api_error('DeleteDC')))
            except Exception as error:
                errors.append('DeleteDC: %s' % error)
        for attribute in ('hDevMode', 'hDevNames'):
            handle = getattr(dialog, attribute)
            if handle:
                try:
                    if not self.kernel.GlobalFree(handle):
                        setattr(dialog, attribute, None)
                    else:
                        errors.append(str(_api_error('GlobalFree ' + attribute)))
                except Exception as error:
                    errors.append('GlobalFree %s: %s' % (attribute, error))
        if errors:
            raise RuntimeError('; '.join(errors))

    def _draw_page(self, dc, page, width, height, dpi_x, dpi_y, stop_event):
        from PIL import Image
        import fitz
        fit = min(width / (page.rect.width * dpi_x / 72.0),
                  height / (page.rect.height * dpi_y / 72.0))
        target_w = max(1, int(page.rect.width * dpi_x / 72.0 * fit))
        target_h = max(1, int(page.rect.height * dpi_y / 72.0 * fit))
        render_scale = min(4.0, target_w / page.rect.width, target_h / page.rect.height)
        pix = page.get_pixmap(matrix=fitz.Matrix(render_scale, render_scale), colorspace=fitz.csRGB, alpha=False)
        try:
            raster_width, raster_height = pix.width, pix.height
            image = Image.frombytes('RGB', (raster_width, raster_height), pix.samples)
        finally:
            # frombytes owns its copy; do not retain the native RGB raster.
            pix = None
        try:
            if stop_event is not None and stop_event.is_set():
                raise PrintCancelled()
            pixels = image.tobytes('raw', 'BGRX')  # 32-bit rows are naturally DWORD aligned.
        finally:
            image.close()
            image = None
        try:
            byte_count = len(pixels)
            buffer = ctypes.create_string_buffer(pixels)
        finally:
            # The ctypes buffer now owns the only live copy passed to GDI.
            pixels = None
        old_mode, old_origin, origin_set = 0, wintypes.POINT(), False
        try:
            info = BITMAPINFO()
            info.bmiHeader.biSize = ctypes.sizeof(BITMAPINFOHEADER)
            info.bmiHeader.biWidth, info.bmiHeader.biHeight = raster_width, -raster_height
            info.bmiHeader.biPlanes, info.bmiHeader.biBitCount = 1, 32
            info.bmiHeader.biCompression, info.bmiHeader.biSizeImage = 0, byte_count  # BI_RGB
            old_mode = self.gdi.SetStretchBltMode(dc, 4)  # HALFTONE
            if not old_mode:
                raise _api_error('SetStretchBltMode')
            if not self.gdi.SetBrushOrgEx(dc, 0, 0, ctypes.byref(old_origin)):
                raise _api_error('SetBrushOrgEx')
            origin_set = True
            left, top = (width - target_w) // 2, (height - target_h) // 2
            getattr(ctypes, 'set_last_error', lambda value: None)(0)
            copied = self.gdi.StretchDIBits(dc, left, top, target_w, target_h, 0, 0,
                raster_width, raster_height, ctypes.addressof(buffer), ctypes.byref(info),
                0, 0x00CC0020)  # DIB_RGB_COLORS, SRCCOPY
            if copied <= 0:  # 0 or GDI_ERROR(-1): no raster was accepted.
                raise _api_error('StretchDIBits')
            if stop_event is not None and stop_event.is_set():
                raise PrintCancelled()
        finally:
            # Also release the raster when an exception keeps this frame alive.
            buffer = None
            try:
                if origin_set:
                    self.gdi.SetBrushOrgEx(dc, old_origin.x, old_origin.y, None)
            finally:
                if old_mode:
                    self.gdi.SetStretchBltMode(dc, old_mode)

    def submit_pdf(self, path, selection, stop_event=None):
        from pdf_editor import open_pdf
        dc = selection['dialog'].hDC
        if not dc:
            raise RuntimeError('Не получен контекст выбранного принтера.')
        width, height = self.gdi.GetDeviceCaps(dc, 8), self.gdi.GetDeviceCaps(dc, 10)
        dpi_x, dpi_y = self.gdi.GetDeviceCaps(dc, 88), self.gdi.GetDeviceCaps(dc, 90)
        if min(width, height, dpi_x, dpi_y) <= 0:
            raise RuntimeError('Драйвер не сообщил допустимый размер печати.')
        document, started, finished = None, False, False
        try:
            if stop_event is not None and stop_event.is_set():
                raise PrintCancelled()
            document = open_pdf(path)
            if not document.page_count:
                raise ValueError('PDF не содержит страниц.')
            info = DOCINFOW(ctypes.sizeof(DOCINFOW), os.path.basename(path), None, None, 0)
            job_id = self.gdi.StartDocW(dc, ctypes.byref(info))
            if job_id <= 0:
                raise _api_error('StartDocW')
            started = True
            for page in document:
                if stop_event is not None and stop_event.is_set():
                    raise PrintCancelled()
                if self.gdi.StartPage(dc) <= 0:
                    raise _api_error('StartPage')
                self._draw_page(dc, page, width, height, dpi_x, dpi_y, stop_event)
                if stop_event is not None and stop_event.is_set():
                    raise PrintCancelled()
                if self.gdi.EndPage(dc) <= 0:
                    raise _api_error('EndPage')
            if stop_event is not None and stop_event.is_set():
                raise PrintCancelled()
            if self.gdi.EndDoc(dc) <= 0:
                raise _api_error('EndDoc')
            finished = True
            return {'pages': document.page_count, 'job_id': job_id}
        finally:
            try:
                if started and not finished and self.gdi.AbortDoc(dc) <= 0:
                    raise _api_error('AbortDoc')
            finally:
                if document is not None:
                    document.close()
