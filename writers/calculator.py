"""Automates Excel via COM on Windows to recalculate workbooks and refresh cached formulas."""

import gc
import os
import time


class ExcelCalculator:
    """Automates Excel via COM on Windows to recalculate full workbook and refresh cached formulas."""

    COM_RETRY_ATTEMPTS = 40
    COM_RETRY_DELAY_SECONDS = 0.25
    COM_MAX_RETRY_DELAY_SECONDS = 1.0
    INSTANCE_RETRY_ATTEMPTS = 3
    SERVER_EXEC_RETRY_ATTEMPTS = 2
    CALC_WAIT_TIMEOUT_SECONDS = 120.0

    RPC_E_CALL_REJECTED = -2147418111
    RPC_E_SERVERCALL_RETRYLATER = -2147417846
    CO_E_SERVER_EXEC_FAILURE = -2146959355
    COM_RETRYABLE_ERRORS = {RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER}
    COM_DISCONNECTED_ERRORS = {-2147417848, -2147023174}

    @classmethod
    def _retry_excel_call(cls, operation, com_error_type):
        for attempt in range(cls.COM_RETRY_ATTEMPTS):
            try:
                return operation()
            except com_error_type as exc:
                code = exc.args[0] if exc.args else None
                if code not in cls.COM_RETRYABLE_ERRORS:
                    raise
                if attempt == cls.COM_RETRY_ATTEMPTS - 1:
                    raise
                delay = min(
                    cls.COM_RETRY_DELAY_SECONDS * (1 + attempt // 8),
                    cls.COM_MAX_RETRY_DELAY_SECONDS,
                )
                time.sleep(delay)

    @classmethod
    def _acquire_excel_application(cls, win32com_client, com_error_type):
        """Return (excel_app, owns_instance).

        Prefers an isolated DispatchEx instance. If Windows rejects spawning a new
        COM server with CO_E_SERVER_EXEC_FAILURE (common when Excel is already open,
        elevated differently, or busy with add-ins), falls back to attaching to an
        already-running Excel instance without hiding or quitting the user's session.
        """
        try:
            excel = cls._retry_excel_call(
                lambda: win32com_client.DispatchEx("Excel.Application"),
                com_error_type,
            )
            return excel, True
        except com_error_type as exc:
            code = exc.args[0] if exc.args else None
            if code != cls.CO_E_SERVER_EXEC_FAILURE:
                raise
            try:
                excel = cls._retry_excel_call(
                    lambda: win32com_client.GetActiveObject("Excel.Application"),
                    com_error_type,
                )
                return excel, False
            except Exception:
                raise exc

    @classmethod
    def _recalculate_once(cls, abs_path: str) -> None:
        import pythoncom
        import pywintypes
        import win32com.client

        com_error_type = pywintypes.com_error
        pythoncom.CoInitialize()
        excel = None
        owns_excel = True
        saved_attrs = {}
        wb = None
        try:
            excel, owns_excel = cls._acquire_excel_application(
                win32com.client, com_error_type
            )
            if owns_excel:
                cls._retry_excel_call(
                    lambda: setattr(excel, "Visible", False), com_error_type
                )
            # Prevent hidden modal prompts (macros, link updates, workbook events, overwrite alerts)
            desired_attrs = (
                ("DisplayAlerts", False),
                ("ScreenUpdating", False),
                ("AskToUpdateLinks", False),
                ("EnableEvents", False),
                ("AlertBeforeOverwriting", False),
                ("AutomationSecurity", 3),  # msoAutomationSecurityForceDisable
            )
            for attr, val in desired_attrs:
                if not owns_excel:
                    try:
                        saved_attrs[attr] = cls._retry_excel_call(
                            lambda a=attr: getattr(excel, a), com_error_type
                        )
                    except Exception:
                        pass
                try:
                    cls._retry_excel_call(
                        lambda a=attr, v=val: setattr(excel, a, v), com_error_type
                    )
                except Exception:
                    pass

            wb = cls._retry_excel_call(
                lambda: excel.Workbooks.Open(
                    abs_path,
                    UpdateLinks=0,
                    ReadOnly=False,
                    IgnoreReadOnlyRecommended=True,
                ),
                com_error_type,
            )
            cls._retry_excel_call(lambda: excel.CalculateFullRebuild(), com_error_type)

            # Wait until Excel finishes asynchronous calculation (xlDone == 0)
            deadline = time.monotonic() + cls.CALC_WAIT_TIMEOUT_SECONDS
            while time.monotonic() < deadline:
                try:
                    state = cls._retry_excel_call(
                        lambda: excel.CalculationState, com_error_type
                    )
                    if state == 0:
                        break
                except Exception:
                    break
                time.sleep(0.1)

            cls._retry_excel_call(lambda: wb.Save(), com_error_type)
            cls._retry_excel_call(lambda: wb.Close(SaveChanges=True), com_error_type)
            wb = None
        finally:
            if wb is not None:
                try:
                    cls._retry_excel_call(
                        lambda: wb.Close(SaveChanges=False), com_error_type
                    )
                except Exception:
                    pass
                wb = None
            if excel is not None:
                if owns_excel:
                    try:
                        cls._retry_excel_call(lambda: excel.Quit(), com_error_type)
                    except Exception:
                        pass
                else:
                    for attr, original_val in saved_attrs.items():
                        try:
                            cls._retry_excel_call(
                                lambda a=attr, v=original_val: setattr(excel, a, v),
                                com_error_type,
                            )
                        except Exception:
                            pass
                excel = None
            gc.collect()
            pythoncom.CoUninitialize()

    @classmethod
    def recalculate(cls, workbook_path: str) -> None:
        abs_path = os.path.abspath(workbook_path)
        try:
            import pywintypes
            import win32com.client  # noqa: F401
        except ImportError:
            raise RuntimeError("pywin32 is required for Excel calculation on Windows.")

        last_error = None
        for instance_attempt in range(1, cls.INSTANCE_RETRY_ATTEMPTS + 1):
            try:
                cls._recalculate_once(abs_path)
                return
            except pywintypes.com_error as exc:
                code = exc.args[0] if exc.args else None
                last_error = exc
                if code == cls.CO_E_SERVER_EXEC_FAILURE:
                    if instance_attempt < cls.SERVER_EXEC_RETRY_ATTEMPTS:
                        time.sleep(3.0)
                        continue
                    raise RuntimeError(
                        f"Excel COM recalculation failed: {exc}. "
                        "Windows could not start Microsoft Excel (CO_E_SERVER_EXEC_FAILURE). "
                        "Open Microsoft Excel manually once to clear any sign-in, activation, "
                        "or recovery popup, close any stuck EXCEL.EXE processes in Task Manager, "
                        "ensure Excel is not running as Administrator, or run Microsoft Office Quick Repair."
                    ) from exc
                is_recoverable = (
                    code in cls.COM_RETRYABLE_ERRORS
                    or code in cls.COM_DISCONNECTED_ERRORS
                )
                if not is_recoverable or instance_attempt >= cls.INSTANCE_RETRY_ATTEMPTS:
                    raise RuntimeError(f"Excel COM recalculation failed: {exc}") from exc
                time.sleep(1.5 * instance_attempt)
            except Exception as exc:
                raise RuntimeError(f"Excel COM recalculation failed: {exc}") from exc

        raise RuntimeError(f"Excel COM recalculation failed: {last_error}")
