import os
import sys
import tempfile
import unittest as ut
from ctypes import byref
from pathlib import Path
from unittest import mock

import comtypes.client
import comtypes.gen
from comtypes import GUID, automation, typeinfo

# The type library that defines `IUnknown`, the base of `IMyInterface`.
STDOLE_TLB = "stdole2.tlb"


class Test_CoClassName(ut.TestCase):
    def setUp(self):
        td = tempfile.TemporaryDirectory()
        self.addCleanup(td.cleanup)
        # A type library refers to another one that is not registered by its filename.
        self.addCleanup(os.chdir, os.getcwd())
        os.chdir(td.name)
        self.typelib_path = Path(td.name) / "test.tlb"
        self.other_typelib_path = Path(td.name) / "other.tlb"
        # Keep the generated modules in memory and drop them after the test.
        for patcher in (
            mock.patch.object(comtypes.client, "gen_dir", None),
            mock.patch.dict(sys.modules),
            mock.patch.dict(vars(comtypes.gen)),
        ):
            patcher.start()
            self.addCleanup(patcher.stop)

    def _create_typelib(self, coclass_name: str) -> GUID:
        """Creates a type library that has an `IMyInterface` interface and a
        coclass that implements it, and returns the CLSID of the coclass.
        """
        stdole = typeinfo.LoadTypeLibEx(STDOLE_TLB)
        iunknown = stdole.GetTypeInfoOfGuid(comtypes.IUnknown._iid_)
        clsid = GUID.create_new()
        ctlib = typeinfo.CreateTypeLib(str(self.typelib_path))
        ctlib.SetName("MyTestTypeLib")
        ctlib.SetGuid(GUID.create_new())
        itf = ctlib.CreateTypeInfo("IMyInterface", typeinfo.TKIND_INTERFACE)
        itf.SetGuid(GUID.create_new())
        itf.AddImplType(0, itf.AddRefTypeInfo(iunknown))
        itf.LayOut()
        coclass = ctlib.CreateTypeInfo(coclass_name, typeinfo.TKIND_COCLASS)
        coclass.SetGuid(clsid)
        itf_tinfo = itf.QueryInterface(typeinfo.ITypeInfo)
        coclass.AddImplType(0, coclass.AddRefTypeInfo(itf_tinfo))
        coclass.LayOut()
        ctlib.SaveAllChanges()
        return clsid

    def _create_other_typelib(self, clsid: GUID) -> None:
        """Creates a type library that has an alias of the coclass."""
        coclass = typeinfo.LoadTypeLibEx(str(self.typelib_path))
        ctlib = typeinfo.CreateTypeLib(str(self.other_typelib_path))
        ctlib.SetName("MyOtherTestTypeLib")
        ctlib.SetGuid(GUID.create_new())
        alias = ctlib.CreateTypeInfo("MyAlias", typeinfo.TKIND_ALIAS)
        tdesc = typeinfo.TYPEDESC(vt=automation.VT_USERDEFINED)
        tdesc.hreftype = alias.AddRefTypeInfo(coclass.GetTypeInfoOfGuid(clsid))
        alias.SetTypeDescAlias(byref(tdesc))
        alias.LayOut()
        ctlib.SaveAllChanges()

    def _test_coclass(self, name_in_typelib: str, name_in_module: str):
        clsid = self._create_typelib(name_in_typelib)
        self._create_other_typelib(clsid)
        mod = comtypes.client.GetModule(str(self.typelib_path))
        other_mod = comtypes.client.GetModule(str(self.other_typelib_path))
        coclass = getattr(mod, name_in_module)
        self.assertEqual(coclass.__name__, name_in_module)
        self.assertEqual(coclass._reg_clsid_, clsid)
        self.assertEqual(coclass._com_interfaces_, [mod.IMyInterface])
        self.assertIs(other_mod.MyAlias, coclass)

    def test_identifier(self):
        self._test_coclass("MyCoClass", "MyCoClass")

    def test_starts_with_digit(self):
        # https://github.com/enthought/comtypes/issues/217
        self._test_coclass("103205609", "_103205609")


if __name__ == "__main__":
    ut.main()
