"""Out-parameter structures whose string field the caller must free.

`IShellFolder::GetDisplayNameOf` returns a `STRRET`. When its `uType` is
`STRRET_WSTR`, `pOleStr` points to a `CoTaskMemAlloc` buffer that the caller
must free with `CoTaskMemFree`. The viewpoint under test is the
`__ctypes_from_outparam__` copy-and-free pattern for such a structure:
conversion copies the text into storage the caller owns, frees the callee's
allocation, and leaves a value that stays readable on repeated field access
and after being stored in another structure.
The remaining `IShellFolder` methods are exercised once each so the definitions
here are checked as declared.
"""

import ctypes
import os
import tempfile
import unittest
import zipfile
from ctypes import HRESULT, POINTER, OleDLL, Structure, Union, byref
from pathlib import Path
from typing import TYPE_CHECKING, TypeVar

from comtypes import COMMETHOD, GUID, IUnknown
from comtypes.malloc import _CoTaskMemAlloc, _CoTaskMemFree
from comtypes.test.find_memleak import find_memleak
from comtypes.util import cast_field

if TYPE_CHECKING:
    from _ctypes import _CField
    from ctypes import Array as _CArray
    from ctypes import _SimpleCData

    from comtypes import hints  # type: ignore

    _CIntLikeT = TypeVar("_CIntLikeT", bound=_SimpleCData[int])
    _CIntLikeField = _CField[_CIntLikeT, int, _CIntLikeT | int]
    PCUITEMID_CHILD_ARRAY = _CArray[ctypes.c_void_p]


STRRET_WSTR = 0x0
STRRET_OFFSET = 0x1
STRRET_CSTR = 0x2

SHGDN_FORPARSING = 0x8000


class STRRET(Structure):
    # https://learn.microsoft.com/en-us/windows/win32/api/shtypes/ns-shtypes-strret
    class _U(Union):
        if TYPE_CHECKING:
            pOleStr: _CField[
                ctypes.c_wchar_p, str | None, str | ctypes.c_wchar_p | None
            ]
            uOffset: _CIntLikeField[ctypes.c_uint]
            cStr: _CField[_CArray[ctypes.c_char], bytes, bytes]

        _fields_ = [
            ("pOleStr", ctypes.c_wchar_p),
            ("uOffset", ctypes.c_uint),
            ("cStr", ctypes.c_char * 260),
        ]

    _anonymous_ = ["_u"]
    _fields_ = [("uType", ctypes.c_uint), ("_u", _U)]

    if TYPE_CHECKING:
        pOleStr = _U.pOleStr
        uOffset = _U.uOffset
        cStr = _U.cStr
        uType: _CIntLikeField[ctypes.c_uint]

    # If `STRRET` came from a generated module instead of being
    # defined here, this method could not be defined on the class
    # itself. As a workaround available to user code, attach it
    # with `@patcher.Patch(STRRET)` on a throwaway class, which
    # copies the method onto `STRRET`:
    # @patcher.Patch(STRRET)
    # class _:
    #     def __ctypes_from_outparam__(self) -> "hints.Self":
    def __ctypes_from_outparam__(self) -> "hints.Self":
        if self.uType != STRRET_WSTR:
            raise NotImplementedError(
                "STRRET_CSTR and STRRET_OFFSET are Windows 95 era "
                "formats that current shell folders do not return; "
                "their handling cannot be verified against a real "
                "subject"
            )
        # Ownership transition, from the callee to the caller: when
        # `uType` is `STRRET_WSTR`, the callee hands over a
        # `CoTaskMemAlloc` buffer in `pOleStr` that the caller must
        # free with `CoTaskMemFree`. This conversion takes that
        # obligation from the caller: it copies the buffer's text
        # into a `ctypes`-owned buffer in the returned `STRRET`,
        # frees the callee's allocation, and clears `self` so it no
        # longer points into freed memory. The caller receives a
        # value independent of the allocation.
        result = type(self)()
        result.uType = self.uType
        # Reading `pOleStr` decodes the callee's buffer into a
        # Python `str`, independent of the allocation.
        value = self.pOleStr
        pointer = cast_field(self, "pOleStr", ctypes.c_void_p)
        # Detach `self` from the allocation before freeing it, so
        # no later read can touch freed memory. `CoTaskMemFree`
        # on NULL does nothing, but freeing an already-freed
        # pointer is undefined behaviour, so clearing the field
        # also keeps a repeated conversion from double-freeing.
        self.pOleStr = None
        try:
            # Assigning the Python `str` gives `result` its own
            # `ctypes`-owned buffer holding the text.
            result.pOleStr = value
        finally:
            # Discharge the caller's obligation even if the
            # assignment above fails.
            _CoTaskMemFree(pointer)
        return result


class _StrRetContainer(Structure):
    if TYPE_CHECKING:
        value: _CField[STRRET, STRRET, STRRET]

    _fields_ = [("value", STRRET)]


# `IBindCtx` is not defined here; `IUnknown` stands in for it so
# callers can pass a bind context where the signature allows one.
IBindCtx = IUnknown


class IShellFolder(IUnknown):
    # https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nn-shobjidl_core-ishellfolder
    _iid_ = GUID("{000214E6-0000-0000-C000-000000000046}")

    if TYPE_CHECKING:

        def ParseDisplayName(
            self,
            hwnd: int | None,
            pbc: IBindCtx | None,
            pszDisplayName: str,
            pchEaten: int | None,
            pdwAttributes: int | None,
        ) -> int | None: ...
        def EnumObjects(self, hwnd: int | None, grfFlags: int) -> "IEnumIDList": ...
        def BindToObject(
            self, pidl: int | None, pbc: IBindCtx | None, riid: GUID
        ) -> IUnknown: ...
        def BindToStorage(
            self, pidl: int | None, pbc: IBindCtx | None, riid: GUID
        ) -> IUnknown: ...
        def CompareIDs(
            self, lParam: int, pidl1: int | None, pidl2: int | None
        ) -> hints.Hresult: ...
        def CreateViewObject(self, hwnd: int | None, riid: GUID) -> IUnknown: ...
        def GetAttributesOf(
            self, cidl: int, apidl: PCUITEMID_CHILD_ARRAY, rgfInOut: int
        ) -> int: ...
        def GetUIObjectOf(
            self,
            hwndOwner: int | None,
            cidl: int,
            apidl: PCUITEMID_CHILD_ARRAY,
            riid: GUID,
            rgfReserved: int,
        ) -> tuple[int, IUnknown]: ...
        def GetDisplayNameOf(self, pidl: int | None, uFlags: int) -> STRRET: ...
        def SetNameOf(
            self, hwnd: int | None, pidl: int | None, pszName: str | None, uFlags: int
        ) -> int | None: ...


class IEnumIDList(IUnknown):
    _iid_ = GUID("{000214F2-0000-0000-C000-000000000046}")
    if TYPE_CHECKING:

        def Next(self, celt: int) -> tuple[int | None, int]: ...
        def Skip(self, celt: int) -> hints.Hresult: ...
        def Reset(self) -> hints.Hresult: ...
        def Clone(self) -> "IEnumIDList": ...


IEnumIDList._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "Next",
        (["in"], ctypes.c_ulong, "celt"),
        (["out"], POINTER(ctypes.c_void_p), "rgelt"),
        (["out"], POINTER(ctypes.c_ulong), "pceltFetched"),
    ),
    COMMETHOD([], HRESULT, "Skip", (["in"], ctypes.c_ulong, "celt")),
    COMMETHOD([], HRESULT, "Reset"),
    COMMETHOD([], HRESULT, "Clone", (["out"], POINTER(POINTER(IEnumIDList)), "ppenum")),
]

IShellFolder._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "ParseDisplayName",
        (["in"], ctypes.c_void_p, "hwnd"),
        (["in"], POINTER(IBindCtx), "pbc"),
        (["in"], ctypes.c_wchar_p, "pszDisplayName"),
        (["in"], ctypes.c_void_p, "pchEaten"),
        (["out"], POINTER(ctypes.c_void_p), "ppidl"),
        (["in"], ctypes.c_void_p, "pdwAttributes"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "EnumObjects",
        (["in"], ctypes.c_void_p, "hwnd"),
        (["in"], ctypes.c_uint, "grfFlags"),
        (["out"], POINTER(POINTER(IEnumIDList)), "ppenumIDList"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "BindToObject",
        (["in"], ctypes.c_void_p, "pidl"),
        (["in"], POINTER(IBindCtx), "pbc"),
        (["in"], POINTER(GUID), "riid"),
        (["out"], POINTER(POINTER(IUnknown)), "ppv"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "BindToStorage",
        (["in"], ctypes.c_void_p, "pidl"),
        (["in"], POINTER(IBindCtx), "pbc"),
        (["in"], POINTER(GUID), "riid"),
        (["out"], POINTER(POINTER(IUnknown)), "ppv"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "CompareIDs",
        (["in"], ctypes.c_ssize_t, "lParam"),
        (["in"], ctypes.c_void_p, "pidl1"),
        (["in"], ctypes.c_void_p, "pidl2"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "CreateViewObject",
        (["in"], ctypes.c_void_p, "hwnd"),
        (["in"], POINTER(GUID), "riid"),
        (["out"], POINTER(POINTER(IUnknown)), "ppv"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "GetAttributesOf",
        (["in"], ctypes.c_uint, "cidl"),
        (["in"], POINTER(ctypes.c_void_p), "apidl"),
        (["in", "out"], POINTER(ctypes.c_ulong), "rgfInOut"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "GetUIObjectOf",
        (["in"], ctypes.c_void_p, "hwndOwner"),
        (["in"], ctypes.c_uint, "cidl"),
        (["in"], POINTER(ctypes.c_void_p), "apidl"),
        (["in"], POINTER(GUID), "riid"),
        (["in", "out"], POINTER(ctypes.c_uint), "rgfReserved"),
        (["out"], POINTER(POINTER(IUnknown)), "ppv"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "GetDisplayNameOf",
        (["in"], ctypes.c_void_p, "pidl"),
        (["in"], ctypes.c_ulong, "uFlags"),
        (["out"], POINTER(STRRET), "lpName"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "SetNameOf",
        (["in"], ctypes.c_void_p, "hwnd"),
        (["in"], ctypes.c_void_p, "pidl"),
        (["in"], ctypes.c_wchar_p, "pszName"),
        (["in"], ctypes.c_ulong, "uFlags"),
        (["out"], POINTER(ctypes.c_void_p), "ppidlOut"),
    ),
]


_shell32 = OleDLL("shell32")
_SHGetDesktopFolder = _shell32.SHGetDesktopFolder
_SHGetDesktopFolder.argtypes = [POINTER(POINTER(IShellFolder))]
_SHGetDesktopFolder.restype = HRESULT


def _get_desktop_folder() -> IShellFolder:
    folder = POINTER(IShellFolder)()
    _SHGetDesktopFolder(byref(folder))
    return folder  # type: ignore


class Test_STRRET(unittest.TestCase):
    def check_leaks(self, func):
        # The leak under test is a `CoTaskMemAlloc` buffer, so track
        # COM allocations directly instead of the working set.
        leaked = find_memleak(func, (5, 10), target="mallocspy")
        self.assertFalse(leaked, "Leaks %d bytes" % leaked)

    def setUp(self):
        self.desktop = _get_desktop_folder()
        # The system drive root is only a known-existing parsing
        # name; nothing about the local machine is recorded.
        self.root = os.environ.get("SystemDrive", "C:") + "\\"
        self.pidl = self.desktop.ParseDisplayName(None, None, self.root, None, None)
        self.addCleanup(_CoTaskMemFree, self.pidl)

    def test_get_display_name_of(self):
        name = self.desktop.GetDisplayNameOf(self.pidl, SHGDN_FORPARSING)
        # The shell folder may return a `STRRET` type other than the
        # requested one, but the desktop folder returns `STRRET_WSTR`
        # for a parsing name. Asserting it keeps the freeing branch
        # from silently losing coverage if that ever changes.
        self.assertEqual(name.uType, STRRET_WSTR)
        # Avoid echoing the local path if an assertion fails.
        # Repeated field access reads the converted value each
        # time; conversion itself ran once, on return.
        self.assertTrue(name.pOleStr == self.root)
        self.assertTrue(name.pOleStr == self.root)
        self.assertTrue(name.pOleStr == self.root)

        def doit():
            name = self.desktop.GetDisplayNameOf(self.pidl, SHGDN_FORPARSING)
            _ = name.pOleStr

        doit()
        self.check_leaks(doit)

    def test_container_copy_retains_text(self):
        # ctypes storage rule: assigning a structure into a field
        # copies its bytes and transfers retention of the buffer
        # backing `pOleStr`, so the container stays readable after
        # the standalone result is dropped. Reading the field is a
        # view; it does not rerun the out-parameter conversion.
        name = self.desktop.GetDisplayNameOf(self.pidl, SHGDN_FORPARSING)
        container = _StrRetContainer(name)
        self.assertTrue(container.value.pOleStr == self.root)
        self.assertTrue(container.value.pOleStr == self.root)
        self.assertTrue(container.value.pOleStr == self.root)


class Test_IShellFolder(unittest.TestCase):
    def setUp(self):
        self.desktop = _get_desktop_folder()
        self.root = os.environ.get("SystemDrive", "C:") + "\\"
        self.pidl = self.desktop.ParseDisplayName(None, None, self.root, None, None)
        self.addCleanup(_CoTaskMemFree, self.pidl)

    def test_enum_objects(self):
        SHCONTF_FOLDERS = 0x20
        enum = self.desktop.EnumObjects(None, SHCONTF_FOLDERS)
        child, fetched = enum.Next(1)
        self.assertEqual(fetched, 1)
        _CoTaskMemFree(child)

    def test_bind_to_object(self):
        folder = self.desktop.BindToObject(self.pidl, None, IShellFolder._iid_)
        self.assertTrue(folder)

    def test_bind_to_storage(self):
        IID_IStorage = GUID("{0000000B-0000-0000-C000-000000000046}")
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "archive.zip"
            with zipfile.ZipFile(path, "w") as archive:
                archive.writestr("file.txt", "")
            pidl = self.desktop.ParseDisplayName(None, None, str(path), None, None)
            self.addCleanup(_CoTaskMemFree, pidl)
            storage = self.desktop.BindToStorage(pidl, None, IID_IStorage)
            self.assertTrue(storage)

    def test_compare_ids(self):
        self.assertEqual(self.desktop.CompareIDs(0, self.pidl, self.pidl), 0)

    def test_create_view_object(self):
        IID_IShellView = GUID("{000214E3-0000-0000-C000-000000000046}")
        view = self.desktop.CreateViewObject(None, IID_IShellView)
        self.assertTrue(view)

    def test_get_attributes_of(self):
        SFGAO_FOLDER = 0x20000000
        apidl = (ctypes.c_void_p * 1)(self.pidl)
        attributes = self.desktop.GetAttributesOf(1, apidl, SFGAO_FOLDER)
        self.assertTrue(attributes & SFGAO_FOLDER)

    def test_get_ui_object_of(self):
        IID_IContextMenu = GUID("{000214E4-0000-0000-C000-000000000046}")
        apidl = (ctypes.c_void_p * 1)(self.pidl)
        # `rgfReserved` is inout, so it comes back alongside the menu.
        _, menu = self.desktop.GetUIObjectOf(None, 1, apidl, IID_IContextMenu, 0)
        self.assertTrue(menu)

    def test_set_name_of(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "before.txt"
            path.touch()
            dir_pidl = self.desktop.ParseDisplayName(None, None, tmp, None, None)
            self.addCleanup(_CoTaskMemFree, dir_pidl)
            folder = self.desktop.BindToObject(
                dir_pidl, None, IShellFolder._iid_
            ).QueryInterface(IShellFolder)
            pidl = folder.ParseDisplayName(None, None, "before.txt", None, None)
            self.addCleanup(_CoTaskMemFree, pidl)
            new_pidl = folder.SetNameOf(None, pidl, "after.txt", SHGDN_FORPARSING)
            self.addCleanup(_CoTaskMemFree, new_pidl)
            self.assertTrue((Path(tmp) / "after.txt").exists())
            del folder


class Test_STRRET_from_outparam(unittest.TestCase):
    def test_wstr_is_copied_and_freed(self):
        text = "C:\\"
        buffer = ctypes.create_unicode_buffer(text)
        pointer = _CoTaskMemAlloc(ctypes.sizeof(buffer))
        ctypes.memmove(pointer, buffer, ctypes.sizeof(buffer))
        name = STRRET()
        name.uType = STRRET_WSTR
        name.pOleStr = ctypes.cast(pointer, ctypes.c_wchar_p)
        result = name.__ctypes_from_outparam__()
        self.assertEqual(result.pOleStr, text)
        self.assertIsNone(name.pOleStr)

    def test_cstr_is_not_implemented(self):
        name = STRRET()
        name.uType = STRRET_CSTR
        name.cStr = b"C:\\"
        with self.assertRaises(NotImplementedError):
            name.__ctypes_from_outparam__()

    def test_offset_is_not_implemented(self):
        name = STRRET()
        name.uType = STRRET_OFFSET
        name.uOffset = 8
        with self.assertRaises(NotImplementedError):
            name.__ctypes_from_outparam__()


if __name__ == "__main__":
    unittest.main()
