import unittest

from comtypes import GUID, CoCreateInstance
from comtypes.automation import DISPATCH_PROPERTYGET
from comtypes.client import CreateObject, GetModule

MSCORLIB_LIBID = "{BED7F4EA-1A96-11D2-8F08-00A0C9A6186D}"

try:
    GetModule((MSCORLIB_LIBID,))
    from comtypes.gen import mscorlib

    IMPORT_FAILED = False
except (ImportError, OSError):
    IMPORT_FAILED = True


CLSID_ArrayList = GUID("{6896B49D-7AFB-34DC-934E-5ADD38EEEE39}")


def _is_mscorlib_activation_available() -> bool:
    # Whether these types can be activated depends on the installed runtimes and
    # on the activation policy of the host process, so just try it.
    try:
        CoCreateInstance(CLSID_ArrayList)
    except OSError:
        return False
    return True


MSCORLIB_ACTIVATION_AVAILABLE = _is_mscorlib_activation_available()


@unittest.skipIf(
    IMPORT_FAILED, "This depends on the mscorlib type library being registered."
)
@unittest.skipUnless(
    MSCORLIB_ACTIVATION_AVAILABLE,
    "This depends on mscorlib types being activatable "
    "(.NET Framework 3.5 or legacy CLR v2 activation).",
)
class Test_ArrayList(unittest.TestCase):
    # The interface has to be specified explicitly to call the methods directly.
    # `GetTypeInfo(0)` on the object returns the type information of `_ArrayList`,
    # which lists only the methods of `IUnknown` and `IDispatch`. `CreateObject`
    # cannot find `Add` or `Count` there, with or without `dynamic=True`.

    def test_createobject_ilist(self):
        # `IList` defines its methods in the type library, so they can be called
        # directly. `Count` belongs to `ICollection`.
        lst = CreateObject("System.Collections.ArrayList", interface=mscorlib.IList)
        col = lst.QueryInterface(mscorlib.ICollection)
        self.assertEqual(col.Count, 0)
        self.assertEqual(lst.Add("foo"), 0)
        self.assertEqual(lst.Add(3), 1)
        self.assertEqual(col.Count, 2)
        self.assertEqual(lst.Item[0], "foo")
        self.assertEqual(lst.Item[1], 3)

    def test_createobject_arraylist(self):
        # `_ArrayList` is the class interface of `ArrayList`. The type library
        # does not describe its members, so the generated interface has none.
        obj = CreateObject(
            "System.Collections.ArrayList", interface=mscorlib._ArrayList
        )
        with self.assertRaises(AttributeError):
            obj.Add
        with self.assertRaises(AttributeError):
            obj.Count
        # Calling by name through the inherited `IDispatch` works.
        (add_id,) = obj.GetIDsOfNames("Add")
        (count_id,) = obj.GetIDsOfNames("Count")
        self.assertEqual(obj.Invoke(add_id, "foo"), 0)
        self.assertEqual(obj.Invoke(count_id, _invkind=DISPATCH_PROPERTYGET), 1)


if __name__ == "__main__":
    unittest.main()
