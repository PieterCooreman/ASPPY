"""Execution context for a single ASP request."""

from __future__ import annotations

from ASPPY.vb_err import VBErr
from ASPPY.vm.values import VBEmpty
from typing import Any


class ExecutionContext:
    def __init__(self, response, request=None, server=None, session=None, application=None, err=None):
        self.Response = response
        self.Request = request
        self.Server = server
        self.Session = session
        self.Application = application
        self.Err = err if err is not None else VBErr()
        self.Interpreter: Any = None

    def _getref(self, name):
        n = str(name).upper() # explicit call, ensure upper
        interp = getattr(self, 'Interpreter', None)
        if interp is None:
            return VBEmpty
        try:
            # Fallback to global proc table; include current frame to pick up
            # ASP-page-level function declarations.
            if hasattr(interp, '_procs') and n in interp._procs:
                return interp._procs[n]
            try:
                proc = interp._get_proc(n)
                if proc is not None:
                    return proc
            except Exception:
                pass
            v = interp._get_var_raw(n)
        except Exception:
            v = None
        # GetRef of a name that is not a Sub/Function is Invalid procedure
        # call or argument (5) on IIS - it never returns Empty.
        from ..vb_errors import raise_runtime
        if v is None or v is VBEmpty or isinstance(v, (str, int, float, bool)):
            raise_runtime('INVALID_PROC_CALL')
        return v
