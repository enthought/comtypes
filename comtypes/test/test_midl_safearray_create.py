import decimal
import unittest
from collections import deque
from ctypes import HRESULT, POINTER, c_double, c_int, c_long, cast, pointer
from typing import NamedTuple

import comtypes
import comtypes.safearray
import comtypes.typeinfo
from comtypes import CLSCTX_INPROC_SERVER, CLSCTX_LOCAL_SERVER, safearray
from comtypes._safearray import (
    SafeArrayGetDim,
    SafeArrayGetLBound,
    SafeArrayGetUBound,
    tagSAFEARRAY,
)
from comtypes.automation import VARIANT, _midlSAFEARRAY, tagCY, tagDEC
from comtypes.client import CreateObject, GetModule
from comtypes.test.find_memleak import find_memleak

GetModule("UIAutomationCore.dll")
from comtypes.gen.UIAutomationClient import CUIAutomation, IUIAutomation

ComtypesCppTestSrvLib_GUID = "{07D2AEE5-1DF8-4D2C-953A-554ADFD25F99}"

try:
    GetModule((ComtypesCppTestSrvLib_GUID, 1, 0, 0))
    from comtypes.gen.ComtypesCppTestSrvLib import (
        IDispSafearrayParamTest,
        StructRecordParamTest,
    )

    IMPORT_FAILED = False
except (ImportError, OSError):
    IMPORT_FAILED = True


class Test_midlSAFEARRAY_create(unittest.TestCase):
    def test_iunk(self):
        extra = pointer(IUIAutomation._iid_)
        iuia = CreateObject(
            CUIAutomation().IPersist_GetClassID(),
            interface=IUIAutomation,
            clsctx=CLSCTX_INPROC_SERVER,
        )
        sa_type = comtypes.safearray._midlSAFEARRAY(POINTER(IUIAutomation))
        for ptn, sa in [
            ("with extra", sa_type.create([iuia], extra=extra)),
            ("without extra", sa_type.create([iuia])),
        ]:
            with self.subTest(ptn=ptn):
                (unpacked,) = sa.unpack()
                self.assertIsInstance(unpacked, POINTER(IUIAutomation))

    @unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
    def test_idisp(self):
        extra = pointer(IDispSafearrayParamTest._iid_)
        idisp = CreateObject(
            "Comtypes.DispSafearrayParamTest",
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=IDispSafearrayParamTest,
        )
        sa_type = comtypes.safearray._midlSAFEARRAY(POINTER(IDispSafearrayParamTest))
        for ptn, sa in [
            ("with extra", sa_type.create([idisp], extra=extra)),
            ("without extra", sa_type.create([idisp])),
        ]:
            with self.subTest(ptn=ptn):
                (unpacked,) = sa.unpack()
                self.assertIsInstance(unpacked, POINTER(IDispSafearrayParamTest))

    @unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
    def test_record(self):
        extra = comtypes.typeinfo.GetRecordInfoFromGuids(
            *StructRecordParamTest._recordinfo_
        )
        record = StructRecordParamTest()
        record.question = "The meaning of life, the universe and everything?"
        record.answer = 42
        record.needs_clarification = True
        sa_type = comtypes.safearray._midlSAFEARRAY(StructRecordParamTest)
        for ptn, sa in [
            ("with extra", sa_type.create([record], extra=extra)),
            ("without extra", sa_type.create([record])),
        ]:
            with self.subTest(ptn=ptn):
                (unpacked,) = sa.unpack()
                self.assertIsInstance(unpacked, StructRecordParamTest)
                self.assertEqual(
                    unpacked.question,
                    "The meaning of life, the universe and everything?",
                )
                self.assertEqual(unpacked.answer, 42)
                self.assertEqual(unpacked.needs_clarification, True)

    def test_HRESULT(self):
        hr = HRESULT(1)
        sa_type = comtypes.safearray._midlSAFEARRAY(HRESULT)
        with self.assertRaises(TypeError):
            sa_type.create([hr], extra=None)
        with self.assertRaises(TypeError):
            sa_type.create([hr])

    def test_ctype(self):
        extra = None
        cdata = c_int(1)
        sa_type = comtypes.safearray._midlSAFEARRAY(c_int)
        for ptn, sa in [
            ("with extra", sa_type.create([cdata], extra=extra)),
            ("without extra", sa_type.create([cdata])),
        ]:
            with self.subTest(ptn=ptn):
                (unpacked,) = sa.unpack()
                self.assertIsInstance(unpacked, int)
                self.assertEqual(unpacked, 1)

    def test_tagCY(self):
        """Test SAFEARRAY(tagCY) creation and unpacking.

        Unpacking returns Decimal for easier use (tagCY.as_decimal()).
        """
        cy_val = tagCY.from_decimal(decimal.Decimal("123.45"))
        sa_type = comtypes.safearray._midlSAFEARRAY(tagCY)
        sa = sa_type.create([cy_val])
        (unpacked,) = sa.unpack()
        self.assertIsInstance(unpacked, decimal.Decimal)
        self.assertEqual(unpacked, decimal.Decimal("123.45"))

    def test_tagDEC(self):
        """Test SAFEARRAY(tagDEC) creation and unpacking.

        Unpacking returns Decimal for easier use (tagDEC.as_decimal()).
        """
        dec_val = tagDEC.from_decimal(decimal.Decimal("3.14"))
        sa_type = comtypes.safearray._midlSAFEARRAY(tagDEC)
        sa = sa_type.create([dec_val])
        (unpacked,) = sa.unpack()
        self.assertIsInstance(unpacked, decimal.Decimal)
        self.assertEqual(unpacked, decimal.Decimal("3.14"))

    def test_fill_error_does_not_leak(self):
        sa_type = _midlSAFEARRAY(c_long)

        def func():
            with self.assertRaises(TypeError):
                sa_type.from_param([1, 2, "not an int"])

        bytes = find_memleak(func, target="mallocspy")
        self.assertFalse(bytes, "Leaks %d bytes" % bytes)


class Point(NamedTuple):
    x: int
    y: int


class Row(NamedTuple):
    a: int
    b: int


class Row3(NamedTuple):
    a: int
    b: int
    c: int


class Test_get_nested_shape(unittest.TestCase):
    def test_rectangular(self):
        for name, obj, expected in [
            ("empty_list", [], (0,)),
            ("empty_tuple", (), (0,)),
            ("1d_list", [1, 2, 3], (3,)),
            ("1d_tuple", (1, 2, 3), (3,)),
            ("2d_list", [[1, 2], [3, 4], [5, 6]], (3, 2)),
            ("2d_tuple", ((1, 2), (3, 4)), (2, 2)),
            ("list_tuple_mixed", [(1, 2), [3, 4]], (2, 2)),
            ("3d", [[[1, 2], [3, 4]], [[5, 6], [7, 8]]], (2, 2, 2)),
            ("single_element_nest", [[[1]]], (1, 1, 1)),
            ("empty_inner", [[], []], (2, 0)),
            ("single_empty_inner", [[]], (1, 0)),
            ("str_elements_are_leaves", ["ab", "cde"], (2,)),
            ("deque_leaves", [deque([1, 2]), deque([3])], (2,)),
            ("dict_leaves", [{"a": 1}, {"b": 2, "c": 3}], (2,)),
            # namedtuple is a tuple subclass, so it's treated as a container
            ("namedtuple_as_container", [Point(1, 2), Point(3, 4)], (2, 2)),
        ]:
            with self.subTest(name=name):
                result = safearray.get_nested_shape(obj)
                self.assertEqual(result, expected)
                # Return type must be tuple, not list
                self.assertIsInstance(result, tuple)

    def test_scalar_returns_empty_tuple(self):
        for name, obj in [
            ("int", 1),
            ("none", None),
            ("str", "abc"),
            ("bytes", b"abc"),
        ]:
            with self.subTest(name=name):
                result = safearray.get_nested_shape(obj)
                self.assertEqual(result, ())
                # Return type must be tuple, not list
                self.assertIsInstance(result, tuple)

    def test_jagged(self):
        for name, obj in [
            ("different_lengths", [[1, 2], [3]]),
            ("leaf_and_list", [1, [2]]),
            ("list_and_leaf", [[1, 2], 3]),
            ("empty_and_nonempty", [[], [1]]),
            ("nonempty_and_empty", [[1], []]),
            ("empty_vs_deeper_empty", [[], [[]]]),
            ("deeper_in_the_middle", [[[1], [2]], [[3], 4]]),
            ("jagged_in_last_element", [[1, 2], [3, 4], [5, 6, 7]]),
            ("depth_mismatch", [[[1, 2]], [[3, 4]], [5, 6]]),
            ("tuple_jagged", ((1, 2), (3,))),
            ("list_tuple_mixed_jagged", [(1, 2), [3]]),
            ("namedtuple_jagged", [Row(1, 2), Row3(3, 4, 5)]),
        ]:
            with self.subTest(name=name):
                self.assertIsNone(safearray.get_nested_shape(obj))

    def test_self_referential_list_returns_none(self):
        a = []
        a.append(a)
        self.assertIsNone(safearray.get_nested_shape(a))

    def test_cyclic_container_returns_none(self):
        # A tuple cannot directly contain itself, but a list inside a tuple can
        # form a cycle: t -> a -> t.
        a = []
        t = (a,)
        a.append(t)
        self.assertIsNone(safearray.get_nested_shape(t))


class Test_midlSAFEARRAY_create_rectangular(unittest.TestCase):
    def test_1d_array(self):
        sa_type = _midlSAFEARRAY(c_long)
        sa = sa_type.create_rectangular([1, 2, 3, 4, 5])
        result = sa.unpack()
        self.assertEqual(result, (1, 2, 3, 4, 5))
        self.assertEqual(SafeArrayGetDim(sa), 1)

    def test_1d_tuple(self):
        sa_type = _midlSAFEARRAY(c_long)
        sa = sa_type.create_rectangular((1, 2, 3))
        result = sa.unpack()
        self.assertEqual(result, (1, 2, 3))
        self.assertEqual(SafeArrayGetDim(sa), 1)

    def test_2d_array(self):
        sa_type = _midlSAFEARRAY(c_long)
        value = [[1, 2, 3], [4, 5, 6]]
        sa = sa_type.create_rectangular(value)
        result = sa.unpack()
        self.assertEqual(result, ((1, 2, 3), (4, 5, 6)))
        self.assertEqual(SafeArrayGetDim(sa), 2)

    def test_lbounds_are_zero(self):
        sa_type = _midlSAFEARRAY(c_long)
        sa = sa_type.create_rectangular([[1, 2, 3], [4, 5, 6]])
        self.assertEqual(SafeArrayGetLBound(sa, 1), 0)
        self.assertEqual(SafeArrayGetUBound(sa, 1), 1)
        self.assertEqual(SafeArrayGetLBound(sa, 2), 0)
        self.assertEqual(SafeArrayGetUBound(sa, 2), 2)

    def test_2d_non_square(self):
        sa_type = _midlSAFEARRAY(c_long)
        # 3 rows, 2 columns
        value = [[1, 2], [3, 4], [5, 6]]
        sa = sa_type.create_rectangular(value)
        result = sa.unpack()
        self.assertEqual(result, ((1, 2), (3, 4), (5, 6)))
        self.assertEqual(SafeArrayGetDim(sa), 2)

    def test_2d_non_square_transposed(self):
        sa_type = _midlSAFEARRAY(c_long)
        # 2 rows, 3 columns
        value = [[1, 2, 3], [4, 5, 6]]
        sa = sa_type.create_rectangular(value)
        result = sa.unpack()
        self.assertEqual(result, ((1, 2, 3), (4, 5, 6)))
        self.assertEqual(SafeArrayGetDim(sa), 2)

    def test_3d_array(self):
        sa_type = _midlSAFEARRAY(c_long)
        value = [[[1, 2], [3, 4]], [[5, 6], [7, 8]]]
        sa = sa_type.create_rectangular(value)
        result = sa.unpack()
        self.assertEqual(result, (((1, 2), (3, 4)), ((5, 6), (7, 8))))
        self.assertEqual(SafeArrayGetDim(sa), 3)

    def test_3d_non_cubic(self):
        sa_type = _midlSAFEARRAY(c_long)
        # Create a 2x3x4 array with unique values: value[i][j][k] = i*100 + j*10 + k
        value = []
        for i in range(2):
            plane = []
            for j in range(3):
                row = []
                for k in range(4):
                    row.append(i * 100 + j * 10 + k)
                plane.append(row)
            value.append(plane)

        sa = sa_type.create_rectangular(value)
        result = sa.unpack()

        # Verify each element by index
        for i in range(2):
            for j in range(3):
                for k in range(4):
                    expected = i * 100 + j * 10 + k
                    self.assertEqual(
                        result[i][j][k],
                        expected,
                        f"Mismatch at [{i}][{j}][{k}]: expected {expected}, got {result[i][j][k]}",
                    )
        self.assertEqual(SafeArrayGetDim(sa), 3)

    def test_empty_1d(self):
        sa_type = _midlSAFEARRAY(c_long)
        sa = sa_type.create_rectangular([])
        result = sa.unpack()
        self.assertEqual(result, ())
        self.assertEqual(SafeArrayGetDim(sa), 1)

    def test_empty_2d_outer(self):
        sa_type = _midlSAFEARRAY(c_long)
        sa = sa_type.create_rectangular([])
        # Actually this is 1D empty. For 2D empty outer, we need [[]]
        # But [[]] has shape (1, 0). Let's test that.
        sa = sa_type.create_rectangular([[]])
        result = sa.unpack()
        self.assertEqual(result, ((),))
        self.assertEqual(SafeArrayGetDim(sa), 2)

    def test_empty_2d_inner(self):
        sa_type = _midlSAFEARRAY(c_long)
        sa = sa_type.create_rectangular([[], []])
        result = sa.unpack()
        self.assertEqual(result, ((), ()))
        self.assertEqual(SafeArrayGetDim(sa), 2)

    def test_list_tuple_mixed(self):
        sa_type = _midlSAFEARRAY(c_long)
        value = [(1, 2), [3, 4], (5, 6)]
        sa = sa_type.create_rectangular(value)
        result = sa.unpack()
        self.assertEqual(result, ((1, 2), (3, 4), (5, 6)))
        self.assertEqual(SafeArrayGetDim(sa), 2)

    def test_variant_type(self):
        sa_type = _midlSAFEARRAY(VARIANT)
        value = [[1, "two", 3.0], [4, "five", 6.0]]
        sa = sa_type.create_rectangular(value)
        result = sa.unpack()
        self.assertEqual(result, ((1, "two", 3.0), (4, "five", 6.0)))
        self.assertEqual(SafeArrayGetDim(sa), 2)

    def test_c_double_type(self):
        sa_type = _midlSAFEARRAY(c_double)
        value = [[1.5, 2.5], [3.5, 4.5]]
        sa = sa_type.create_rectangular(value)
        result = sa.unpack()
        self.assertEqual(result, ((1.5, 2.5), (3.5, 4.5)))
        self.assertEqual(SafeArrayGetDim(sa), 2)

    def test_namedtuple_as_container(self):
        sa_type = _midlSAFEARRAY(c_long)
        # Row is a namedtuple with fields a, b - treated as container
        value = [Row(1, 2), Row(3, 4), Row(5, 6)]
        sa = sa_type.create_rectangular(value)
        result = sa.unpack()
        self.assertEqual(result, ((1, 2), (3, 4), (5, 6)))
        self.assertEqual(SafeArrayGetDim(sa), 2)

    def test_jagged_raises_value_error(self):
        sa_type = _midlSAFEARRAY(c_long)
        with self.assertRaises(ValueError) as cm:
            sa_type.create_rectangular([[1, 2], [3]])
        self.assertIn("Jagged", str(cm.exception))

    def test_scalar_raises_value_error(self):
        sa_type = _midlSAFEARRAY(c_long)
        with self.assertRaises(ValueError) as cm:
            sa_type.create_rectangular(42)  # type: ignore
        self.assertIn("Scalar", str(cm.exception))

    def test_string_raises_value_error(self):
        sa_type = _midlSAFEARRAY(c_long)
        with self.assertRaises(ValueError) as cm:
            sa_type.create_rectangular("abc")
        self.assertIn("Scalar", str(cm.exception))

    def test_hresult_raises_type_error(self):
        from comtypes import HRESULT

        sa_type = _midlSAFEARRAY(HRESULT)
        with self.assertRaises(TypeError) as cm:
            sa_type.create_rectangular([HRESULT(1)])
        self.assertIn("VT_HRESULT", str(cm.exception))

    def test_roundtrip_unpack(self):
        sa_type = _midlSAFEARRAY(c_long)
        original = [[1, 2, 3], [4, 5, 6], [7, 8, 9]]
        sa = sa_type.create_rectangular(original)
        result = sa.unpack()
        self.assertEqual(result, tuple(tuple(row) for row in original))
        self.assertEqual(SafeArrayGetDim(sa), 2)

    def test_roundtrip_3d(self):
        sa_type = _midlSAFEARRAY(c_long)
        original = [[[1, 2], [3, 4]], [[5, 6], [7, 8]]]
        sa = sa_type.create_rectangular(original)
        result = sa.unpack()
        self.assertEqual(result, (((1, 2), (3, 4)), ((5, 6), (7, 8))))
        self.assertEqual(SafeArrayGetDim(sa), 3)

    # Wrapping Variant
    def _dim_of_variant(self, variant):
        # `variant._.pparray` holds the SAFEARRAY pointer stored in the union.
        return SafeArrayGetDim(cast(variant._.pparray, POINTER(tagSAFEARRAY)))

    def test_2d_variant_keeps_two_dimensions(self):
        sa_type = _midlSAFEARRAY(c_long)
        sa = sa_type.create_rectangular([[1, 2, 3], [4, 5, 6]])
        variant = VARIANT(sa)
        self.assertEqual(self._dim_of_variant(variant), 2)
        self.assertEqual(variant.value, ((1, 2, 3), (4, 5, 6)))

    def test_3d_variant_keeps_three_dimensions(self):
        sa_type = _midlSAFEARRAY(c_long)
        sa = sa_type.create_rectangular([[[1, 2], [3, 4]], [[5, 6], [7, 8]]])
        variant = VARIANT(sa)
        self.assertEqual(self._dim_of_variant(variant), 3)
        self.assertEqual(variant.value, (((1, 2), (3, 4)), ((5, 6), (7, 8))))

    def test_2d_variant_value_is_rectangular(self):
        sa_type = _midlSAFEARRAY(c_long)
        sa = sa_type.create_rectangular([[1, 2, 3], [4, 5, 6]])
        variant = VARIANT(sa)
        self.assertEqual(self._dim_of_variant(variant), 2)
        self.assertEqual(variant.value, ((1, 2, 3), (4, 5, 6)))

    def test_3d_variant_value_is_rectangular(self):
        sa_type = _midlSAFEARRAY(c_long)
        sa = sa_type.create_rectangular([[[1, 2], [3, 4]], [[5, 6], [7, 8]]])
        variant = VARIANT(sa)
        self.assertEqual(self._dim_of_variant(variant), 3)
        self.assertEqual(variant.value, (((1, 2), (3, 4)), ((5, 6), (7, 8))))

    def test_no_leak(self):
        sa_type = _midlSAFEARRAY(c_long)

        def func():
            sa = sa_type.create_rectangular([[1, 2, 3], [4, 5, 6]])
            VARIANT(sa)

        bytes = find_memleak(func, target="mallocspy")
        self.assertFalse(bytes, "Leaks %d bytes" % bytes)

    def test_fill_error_does_not_leak(self):
        sa_type = _midlSAFEARRAY(c_long)

        def func():
            with self.assertRaises(TypeError):
                sa_type.create_rectangular([[1, 2], [3, "not an int"]])

        bytes = find_memleak(func, target="mallocspy")
        self.assertFalse(bytes, "Leaks %d bytes" % bytes)


if __name__ == "__main__":
    unittest.main()
