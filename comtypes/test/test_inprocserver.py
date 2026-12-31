import logging
import sys
import unittest as ut
import winreg
from unittest import mock

from comtypes import GUID
from comtypes.logutil import NTDebugHandler
from comtypes.server import inprocserver
from comtypes.server.inprocserver import ClassFactory

CLSID = GUID("{2F2B5B5E-0F8A-4C1D-9D21-7A3C4E5F6A7B}")
DEFAULT_FORMAT = "(Thread %(thread)s):%(levelname)s:%(message)s"
LOGGER_NAME = "comtypes.test.test_inprocserver.configured"


def _registry(values: dict[str, tuple[object, int]]) -> mock.Mock:
    """A `winreg` stand-in whose `QueryValueEx` reads from `values`."""
    _winreg = mock.Mock(spec=winreg)
    _winreg.HKEY_CLASSES_ROOT = winreg.HKEY_CLASSES_ROOT
    _winreg.REG_SZ = winreg.REG_SZ
    _winreg.REG_MULTI_SZ = winreg.REG_MULTI_SZ
    _winreg.OpenKey.return_value = mock.Mock(spec=winreg.HKEYType)

    def query_value(key: object, name: str) -> tuple[object, int]:
        if name not in values:
            raise FileNotFoundError(2, "The system cannot find the file specified")
        return values[name]

    _winreg.QueryValueEx.side_effect = query_value
    return _winreg


class Test_setup_logging(ut.TestCase):
    def setUp(self):
        self.addCleanup(setattr, inprocserver, "_logging_configured", False)
        inprocserver._logging_configured = False
        handlers = list(logging.root.handlers)
        self.addCleanup(setattr, logging.root, "handlers", handlers)
        logger = logging.getLogger(LOGGER_NAME)
        self.addCleanup(logger.setLevel, logger.level)

    def _setup_logging(self, values: dict[str, tuple[object, int]]) -> None:
        with mock.patch.object(inprocserver, "winreg", _registry(values)):
            inprocserver._setup_logging(CLSID)

    def _added_handler(self) -> NTDebugHandler:
        (handler,) = [h for h in logging.root.handlers if isinstance(h, NTDebugHandler)]
        return handler

    def _levels(self) -> tuple[list[str], int]:
        return ([f"{LOGGER_NAME}=DEBUG"], winreg.REG_MULTI_SZ)

    def test_applies_format_and_levels(self):
        fmt = "%(levelname)s:%(name)s:%(message)s"
        self._setup_logging({"format": (fmt, winreg.REG_SZ), "levels": self._levels()})
        self.assertEqual(self._added_handler().formatter._fmt, fmt)
        self.assertEqual(logging.getLogger(LOGGER_NAME).level, logging.DEBUG)

    def test_absent_format_uses_default_and_applies_levels(self):
        # `register.py -l <name>=<level>` without `-f` writes no `format`.
        self._setup_logging({"levels": self._levels()})
        self.assertEqual(self._added_handler().formatter._fmt, DEFAULT_FORMAT)
        self.assertEqual(logging.getLogger(LOGGER_NAME).level, logging.DEBUG)

    def test_invalid_format_uses_default_and_applies_levels(self):
        # `-f` stores the string as given, without validating it.
        self._setup_logging(
            {"format": ("%(levelname", winreg.REG_SZ), "levels": self._levels()}
        )
        self.assertEqual(self._added_handler().formatter._fmt, DEFAULT_FORMAT)
        self.assertEqual(logging.getLogger(LOGGER_NAME).level, logging.DEBUG)

    def test_absent_levels_keeps_the_handler(self):
        fmt = "%(levelname)s:%(message)s"
        self._setup_logging({"format": (fmt, winreg.REG_SZ)})
        self.assertEqual(self._added_handler().formatter._fmt, fmt)
        self.assertEqual(logging.getLogger(LOGGER_NAME).level, logging.NOTSET)


class Test_inproc_find_class(ut.TestCase):
    PYTHONCLASS = (f"{ClassFactory.__module__}.{ClassFactory.__name__}", winreg.REG_SZ)

    def setUp(self):
        self.addCleanup(setattr, sys, "path", list(sys.path))

    def _find_class(self, values: dict[str, tuple[object, int]]) -> type:
        with mock.patch.object(inprocserver, "winreg", _registry(values)):
            return inprocserver.inproc_find_class(CLSID)

    def test_inserts_pythonpath_and_returns_class(self):
        pathdir = r"C:\comtypes-test-inprocserver-pythonpath"
        found = self._find_class(
            {"PythonPath": (pathdir, winreg.REG_SZ), "PythonClass": self.PYTHONCLASS}
        )
        self.assertIs(found, ClassFactory)
        self.assertEqual(sys.path[0], pathdir)

    def test_absent_pythonpath_still_returns_class(self):
        before = list(sys.path)
        found = self._find_class({"PythonClass": self.PYTHONCLASS})
        self.assertIs(found, ClassFactory)
        self.assertEqual(sys.path, before)


if __name__ == "__main__":
    ut.main()
