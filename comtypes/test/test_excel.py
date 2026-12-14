import datetime
import sys
import unittest
from typing import ClassVar

from comtypes import automation, hresult
from comtypes.client import CreateObject, GetModule
from comtypes.safearray import _midlSAFEARRAY

################################################################
#
# TODO:
#
# It seems bad that only external test like this
# can verify the behavior of `comtypes` implementation.
# Find a different built-in win32 API to use.
#
################################################################

try:
    GetModule(("{00020813-0000-0000-C000-000000000046}",))  # Excel libUUID
    from comtypes.gen.Excel import xlRangeValueDefault

    IMPORT_FAILED = False
except (ImportError, OSError):
    IMPORT_FAILED = True


class BaseBindTest:
    # `dynamic = True/False` must be defined in subclasses!
    dynamic: ClassVar[bool]

    def setUp(self):
        self.xl = CreateObject("Excel.Application", dynamic=self.dynamic)

    def tearDown(self):
        # Close all open workbooks without saving, then quit excel.
        for wb in self.xl.Workbooks:
            wb.Close(0)
        self.xl.Quit()
        del self.xl

    def test(self):
        xl = self.xl
        xl.Visible = 0
        self.assertEqual(xl.Visible, False)  # type: ignore
        xl.Visible = 1
        self.assertEqual(xl.Visible, True)  # type: ignore

        wb = xl.Workbooks.Add()

        # Test with empty-tuple argument
        xl.Range["A1", "C1"].Value[()] = (
            10,
            "20",
            31.4,
        )  # XXX: in Python >= 3.8.x, cannot set values to A1:C1
        xl.Range["A2:C2"].Value[()] = ("x", "y", "z")
        # Test with empty slice argument
        xl.Range["A3:C3"].Value[:] = ("3", "2", "1")
        # not implemented:
        #     xl.Range["A4:C4"].Value = ("3", "2" ,"1")

        # call property to retrieve value
        expected_values = ((10.0, 20.0, 31.4), ("x", "y", "z"), (3.0, 2.0, 1.0))
        # XXX: in Python >= 3.8.x, fails below
        self.assertEqual(xl.Range["A1:C3"].Value(), expected_values)  # type: ignore
        # index with empty tuple
        self.assertEqual(xl.Range["A1:C3"].Value[()], expected_values)  # type: ignore
        # index with empty slice
        self.assertEqual(xl.Range["A1:C3"].Value[:], expected_values)  # type: ignore
        self.assertEqual(  # type: ignore
            xl.Range["A1:C3"].Value[xlRangeValueDefault], expected_values
        )
        self.assertEqual(  # type: ignore
            xl.Range["A1", "C3"].Value[()], expected_values
        )

        # Test for iteration support in "Range" interface
        iter(xl.Range["A1:C3"])
        self.assertEqual(  # type: ignore
            [c.Value() for c in xl.Range["A1:C3"]],
            [10.0, 20.0, 31.4, "x", "y", "z", 3.0, 2.0, 1.0],
        )

        # With pywin32, one could write xl.Cells(a, b)
        # With comtypes, one must write xl.Cells.Item(1, b)

        for i in range(20):
            val = "Hi %d" % i
            xl.Cells.Item[i + 1, i + 1].Value[()] = val
            self.assertEqual(  # type: ignore
                xl.Cells.Item[i + 1, i + 1].Value[()], val
            )

        for i in range(20):
            val = "Hi %d" % i
            xl.Cells(i + 1, i + 1).Value[()] = val
            self.assertEqual(xl.Cells(i + 1, i + 1).Value[()], val)  # type: ignore

        # test dates out with Excel
        xl.Range["A5"].Value[()] = "Excel time"
        xl.Range["B5"].Formula = "=Now()"
        self.assertEqual(xl.Cells.Item[5, 2].Formula, "=NOW()")  # type: ignore

        xl.Range["A6"].Calculate()
        excel_time = xl.Range["B5"].Value[()]
        self.assertEqual(type(excel_time), datetime.datetime)  # type: ignore
        python_time = datetime.datetime.now()

        self.assertTrue(python_time >= excel_time)  # type: ignore
        self.assertTrue(  # type: ignore
            python_time - excel_time < datetime.timedelta(seconds=1)
        )

        # some random code, grabbed from c.l.p
        sh = wb.Worksheets[1]

        sh.Cells.Item[1, 1].Value[()] = "Hello World!"
        sh.Cells.Item[3, 3].Value[()] = "Hello World!"
        sh.Range[sh.Cells.Item[1, 1], sh.Cells.Item[3, 3]].Copy(sh.Cells.Item[4, 1])
        sh.Range[sh.Cells.Item[4, 1], sh.Cells.Item[6, 3]].Select()

        # Error Variant
        err_rng = sh.Range("A1")
        err_rng.Formula = "=1/0"
        self.assertIsInstance(err_rng.Value(), automation.VARIANT)  # type: ignore
        self.assertEqual(  # type: ignore
            err_rng.Value()._.scode, hresult.signed32bithex_to_int("0x800A07D7")
        )

        create_vararr = _midlSAFEARRAY(automation.VARIANT).create_rectangular
        # Test 2D array assignment to Range.Value using index notation
        xl.Range["A1:C3"].Value[()] = create_vararr(((1, 2, 3), (4, 5, 6), (7, 8, 9)))
        self.assertEqual(
            xl.Range["A1:C3"].Value[()],
            ((1.0, 2.0, 3.0), (4.0, 5.0, 6.0), (7.0, 8.0, 9.0)),
        )
        # Test with mixed types
        xl.Range["A5:C6"].Value[()] = create_vararr(((1, "two", 3.0), (4, "five", 6.0)))
        self.assertEqual(
            xl.Range["A5:C6"].Value[()], ((1.0, "two", 3.0), (4.0, "five", 6.0))
        )
        # Test single row 2D array (1 x N)
        xl.Range["A8:C8"].Value[()] = create_vararr((("a", "b", "c"),))
        self.assertEqual(xl.Range["A8:C8"].Value[()], (("a", "b", "c"),))
        # Test single column 2D array (N x 1)
        xl.Range["A10:A12"].Value[()] = create_vararr(((1,), (2,), (3,)))
        self.assertEqual(xl.Range["A10:A12"].Value[()], ((1.0,), (2.0,), (3.0,)))
        # Test with empty slice notation as well
        xl.Range["A14:B16"].Value[:] = create_vararr(((10, 20), (30, 40), (50, 60)))
        self.assertEqual(
            xl.Range["A14:B16"].Value[:], ((10.0, 20.0), (30.0, 40.0), (50.0, 60.0))
        )


PY_VER = "Python {0}.{1}.{2}".format(*sys.version_info[:3])


@unittest.skipIf(IMPORT_FAILED, "This depends on Excel.")
@unittest.skipIf(
    (sys.version_info[:2] == (3, 10) and sys.version_info < (3, 10, 10))
    or (sys.version_info[:2] == (3, 11) and sys.version_info < (3, 11, 2)),
    f"This fails in {PY_VER}. See https://github.com/enthought/comtypes/issues/212",
)
class Test_EarlyBind(BaseBindTest, unittest.TestCase):
    dynamic = False


@unittest.skipIf(IMPORT_FAILED, "This depends on Excel.")
class Test_LateBind(BaseBindTest, unittest.TestCase):
    dynamic = True


if __name__ == "__main__":
    unittest.main()
