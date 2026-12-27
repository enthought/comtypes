import unittest
from ctypes import HRESULT, POINTER, byref, c_int, c_void_p, memmove, sizeof

from comtypes import BSTR, COMMETHOD, GUID, COMObject, IUnknown, hresult
from comtypes.automation import VARIANT, VT_ERROR


class IOptionalOut(IUnknown):
    _iid_ = GUID("{5A9E3C1B-6B0D-4C8E-9F43-2C1D7E0B8A64}")
    _methods_ = [
        COMMETHOD([], HRESULT, "GetVariant", (["out", "optional"], POINTER(VARIANT))),
        COMMETHOD([], HRESULT, "GetInt", (["out", "optional"], POINTER(c_int), "i", 0)),
        COMMETHOD(
            [],
            HRESULT,
            "GetUnknown",
            (["out", "optional"], POINTER(POINTER(IUnknown)), "unk", 0),
        ),
        COMMETHOD([], HRESULT, "GetBstr", (["out", "optional"], POINTER(BSTR))),
        COMMETHOD([], HRESULT, "GetVoid", (["out", "optional"], c_void_p)),
    ]


class OptionalOut(COMObject):
    _com_interfaces_ = [IOptionalOut]

    def GetVariant(self):
        return "spam"

    def GetInt(self):
        return 42

    def GetUnknown(self):
        return self.QueryInterface(IUnknown)

    def GetBstr(self, this, p):
        self.received = p
        return 0

    def GetVoid(self, this, p):
        self.received = p
        return 0


class Test_Call(unittest.TestCase):
    def setUp(self):
        self.impl = OptionalOut()
        self.ptr = self.impl.QueryInterface(IOptionalOut)

    def test_variant(self):
        # Restore the shared constant if the call overwrites it.
        missing = VARIANT.missing
        self.addCleanup(memmove, byref(missing), bytes(missing), sizeof(missing))
        self.assertEqual(self.ptr.GetVariant(), "spam")
        self.assertEqual(missing.vt, VT_ERROR)
        self.assertEqual(missing._.scode, hresult.DISP_E_PARAMNOTFOUND)

    def test_integer_default(self):
        self.assertEqual(self.ptr.GetInt(), 42)
        self.assertEqual(self.ptr.GetUnknown(), self.ptr.QueryInterface(IUnknown))

    def test_no_default_sends_null(self):
        for method in (self.ptr.GetBstr, self.ptr.GetVoid):
            with self.subTest(method=method):
                self.impl.received = "nothing"
                self.assertFalse(method())
                self.assertFalse(self.impl.received)


class Test_ParamFlags(unittest.TestCase):
    def test_kept_defaults(self):
        for flags, typ, default in [
            (["optional"], POINTER(c_int), 0),
            (["in", "optional"], POINTER(c_int), 0),
            (["in", "out", "optional"], POINTER(c_int), 0),
            (["out", "optional"], POINTER(c_int), c_int(5)),
            (["out", "optional"], c_void_p, 0),
        ]:
            with self.subTest(flags=flags, typ=typ, default=default):
                spec = COMMETHOD([], HRESULT, "Spam", (flags, typ, "x", default))
                self.assertEqual(spec.paramflags[0][1:], ("x", default))

    def test_variant_pointer_defaults_to_missing(self):
        for flags in (["in", "optional"], ["in", "out", "optional"]):
            with self.subTest(flags=flags):
                spec = COMMETHOD([], HRESULT, "Spam", (flags, POINTER(VARIANT)))
                self.assertEqual(spec.paramflags[0][2][0].vt, VT_ERROR)


if __name__ == "__main__":
    unittest.main()
