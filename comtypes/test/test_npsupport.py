import ctypes
import datetime
import functools
import importlib
import inspect
import unittest
from ctypes import POINTER, c_double, c_long, c_longlong, pointer
from decimal import Decimal

import comtypes._npsupport
from comtypes import IUnknown
from comtypes._safearray import (
    SafeArrayGetDim,
    SafeArrayGetLBound,
    SafeArrayGetUBound,
    SafeArrayGetVartype,
)
from comtypes.automation import (
    BSTR,
    VARIANT,
    VARIANT_BOOL,
    VT_BSTR,
    VT_DATE,
    VT_I4,
    VT_I8,
    VT_VARIANT,
    _midlSAFEARRAY,
)
from comtypes.safearray import safearray_as_ndarray

try:
    import numpy

    IMPORT_NUMPY_FAILED = False
except ImportError:
    IMPORT_NUMPY_FAILED = True


def setUpModule():
    """Only run the module if we can import numpy."""
    if IMPORT_NUMPY_FAILED:
        raise unittest.SkipTest("Skipping test_npsupport as numpy not installed.")


def get_ndarray(sa):
    """Get an array from a safe array type"""
    with safearray_as_ndarray:
        return sa[0]


def com_refcnt(o):
    """Return the COM refcount of an interface pointer"""
    import gc

    gc.collect()
    gc.collect()
    o.AddRef()
    return o.Release()


def enabled_disabled(disabled_error):
    """Decorator for testing which will replace the original test method with
    two new methods in the same local frame, one will be called where npsupport
    is enabled, the other where it is disabled. For the disabled version, it is
    expected that disabled_error will be raised by the function.
    """
    frame_locals = inspect.currentframe().f_back.f_locals

    def decorator_enabled_disabled(func):
        @functools.wraps(func)
        def call_enabled(self):
            from comtypes import npsupport

            npsupport.enable()
            func(self)

        @functools.wraps(func)
        def call_disabled(self):
            from comtypes import npsupport

            if npsupport.enabled:
                raise OSError("Expected numpy interop not to be enabled but it is.")
            with self.assertRaises(disabled_error):
                func(self)

        frame_locals[func.__name__ + "_enabled"] = call_enabled
        frame_locals[func.__name__ + "_disabled"] = call_disabled

    return decorator_enabled_disabled


class NumpySupportTestCase(unittest.TestCase):
    def setUp(self):
        # we reload the module in between tests to disable the previously
        # enabled interop functionality
        importlib.reload(comtypes._npsupport)
        comtypes.npsupport = comtypes._npsupport.interop

    def test_typecodes(self):
        comtypes.npsupport.enable()
        for fmt, typ in [
            ("|i1", ctypes.c_byte),
            ("|u1", ctypes.c_ubyte),
            ("<i2", ctypes.c_short),
            ("<u2", ctypes.c_ushort),
            ("<i4", ctypes.c_long),
            ("<u4", ctypes.c_ulong),
            ("<i8", ctypes.c_longlong),
            ("<u8", ctypes.c_ulonglong),
            ("<f4", ctypes.c_float),
            ("<f8", ctypes.c_double),
            ("|b1", ctypes.c_bool),
        ]:
            with self.subTest(fmt=fmt, typ=typ):
                self.assertIs(comtypes.npsupport.typecodes[fmt], typ)

    def test_numeric_ndarray_dtype_1d(self):
        comtypes.npsupport.enable()
        for typ, dtype in [
            (ctypes.c_byte, "int8"),
            (ctypes.c_ubyte, "uint8"),
            (ctypes.c_short, "int16"),
            (ctypes.c_ushort, "uint16"),
            (ctypes.c_long, "int32"),
            (ctypes.c_ulong, "uint32"),
            (ctypes.c_longlong, "int64"),
            (ctypes.c_ulonglong, "uint64"),
            (ctypes.c_float, "float32"),
            (ctypes.c_double, "float64"),
        ]:
            with self.subTest(typ=typ):
                data = numpy.arange(6, dtype=dtype).reshape((6,))
                sa = _midlSAFEARRAY(typ).from_param(data)
                expected_tuple = (0, 1, 2, 3, 4, 5)
                self.assertEqual(sa[0], expected_tuple)
                result = get_ndarray(sa)
                self.assertEqual(result.dtype, numpy.dtype(dtype))
                numpy.testing.assert_array_equal(result, data)
                result.flat[0] = 99
                # The returned ndarray owns a copy: mutating it cannot change
                # the SAFEARRAY, and destroying the SAFEARRAY leaves it valid.
                self.assertEqual(sa[0], expected_tuple)
                del sa
                numpy.testing.assert_array_equal(result, (99, 1, 2, 3, 4, 5))
                # Mutate the original input to a different value to detect any
                # shared storage, rather than comparing two matching mutations.
                data.flat[0] = 77
                numpy.testing.assert_array_equal(result, (99, 1, 2, 3, 4, 5))

    def test_numeric_ndarray_dtype_2d(self):
        comtypes.npsupport.enable()
        for typ, dtype in [
            (ctypes.c_byte, "int8"),
            (ctypes.c_ubyte, "uint8"),
            (ctypes.c_short, "int16"),
            (ctypes.c_ushort, "uint16"),
            (ctypes.c_long, "int32"),
            (ctypes.c_ulong, "uint32"),
            (ctypes.c_longlong, "int64"),
            (ctypes.c_ulonglong, "uint64"),
            (ctypes.c_float, "float32"),
            (ctypes.c_double, "float64"),
        ]:
            with self.subTest(typ=typ):
                data = numpy.arange(6, dtype=dtype).reshape((2, 3))
                sa = _midlSAFEARRAY(typ).from_param(data)
                expected_tuple = ((0, 1, 2), (3, 4, 5))
                self.assertEqual(sa[0], expected_tuple)
                result = get_ndarray(sa)
                self.assertEqual(result.dtype, numpy.dtype(dtype))
                numpy.testing.assert_array_equal(result, data)
                result.flat[0] = 99
                # The returned ndarray owns a copy: mutating it cannot change
                # the SAFEARRAY, and destroying the SAFEARRAY leaves it valid.
                self.assertEqual(sa[0], expected_tuple)
                del sa
                numpy.testing.assert_array_equal(result, ((99, 1, 2), (3, 4, 5)))
                # Mutate the original input to a different value to detect any
                # shared storage, rather than comparing two matching mutations.
                data.flat[0] = 77
                numpy.testing.assert_array_equal(result, ((99, 1, 2), (3, 4, 5)))

    @enabled_disabled(disabled_error=ImportError)
    def test_not_imported_imported(self):
        np = comtypes.npsupport.numpy
        self.assertEqual(np, numpy)

    def test_nested_contexts(self):
        t = _midlSAFEARRAY(BSTR)
        sa = t.from_param(["a", "b", "c"])

        first = sa[0]
        with safearray_as_ndarray:
            second = sa[0]
            with safearray_as_ndarray:
                third = sa[0]
            fourth = sa[0]
        fifth = sa[0]

        self.assertTrue(isinstance(first, tuple))
        self.assertTrue(isinstance(second, numpy.ndarray))
        self.assertTrue(isinstance(third, numpy.ndarray))
        self.assertTrue(isinstance(fourth, numpy.ndarray))
        self.assertTrue(isinstance(fifth, tuple))

    def test_datetime64_ndarray(self):
        comtypes.npsupport.enable()
        dates = numpy.array(
            [
                numpy.datetime64("2000-01-01T05:30:00", "s"),
                numpy.datetime64("1800-01-01T05:30:00", "ms"),
                numpy.datetime64("2014-03-07T00:12:56", "us"),
                numpy.datetime64("2000-01-01T12:34:56", "ns"),
            ]
        )

        t = _midlSAFEARRAY(VARIANT)
        sa = t.from_param(dates)
        arr = get_ndarray(sa).astype(dates.dtype)
        self.assertTrue((dates == arr).all())

    @unittest.skip(
        "This fails with a 'library not registered' error.  Need to figure "
        "out how to register TestComServerLib (without admin if possible)."
    )
    def test_UDT_ndarray(self):
        from comtypes.gen.TestComServerLib import MYCOLOR

        t = _midlSAFEARRAY(MYCOLOR)
        self.assertTrue(t is _midlSAFEARRAY(MYCOLOR))

        sa = t.from_param([MYCOLOR(0, 0, 0), MYCOLOR(1, 2, 3)])
        arr = get_ndarray(sa)

        self.assertTrue(isinstance(arr, numpy.ndarray))
        # The conversion code allows numpy to choose the dtype of
        # structured data.  This dtype is structured under numpy 1.5, 1.7 and
        # 1.8, and object in 1.6. Instead of assuming either of these, check
        # the array contents based on the chosen type.
        if arr.dtype is numpy.dtype(object):
            data = [(x.red, x.green, x.blue) for x in arr]
        else:
            float_dtype = numpy.dtype("float64")
            self.assertIs(arr.dtype[0], float_dtype)
            self.assertIs(arr.dtype[1], float_dtype)
            self.assertIs(arr.dtype[2], float_dtype)
            data = [tuple(x) for x in arr]
        self.assertEqual(data, [(0.0, 0.0, 0.0), (1.0, 2.0, 3.0)])

    def test_VT_BOOL_ndarray(self):
        t = _midlSAFEARRAY(VARIANT_BOOL)

        sa = t.from_param([True, False, True, False])
        arr = get_ndarray(sa)
        self.assertEqual(numpy.dtype(numpy.bool_), arr.dtype)
        self.assertTrue(isinstance(arr, numpy.ndarray))
        self.assertTrue((arr == (True, False, True, False)).all())

    def test_VT_BSTR_ndarray(self):
        t = _midlSAFEARRAY(BSTR)

        sa = t.from_param(["a", "b", "c"])
        arr = get_ndarray(sa)

        self.assertTrue(isinstance(arr, numpy.ndarray))
        self.assertEqual(numpy.dtype("<U1"), arr.dtype)
        self.assertTrue((arr == ("a", "b", "c")).all())
        self.assertEqual(SafeArrayGetVartype(sa), VT_BSTR)

    @enabled_disabled(disabled_error=ValueError)
    def test_VT_I4_ndarray(self):
        t = _midlSAFEARRAY(c_long)

        in_arr = numpy.array([11, 22, 33], dtype=numpy.int32)
        sa = t.from_param(in_arr)

        arr = get_ndarray(sa)

        self.assertTrue(isinstance(arr, numpy.ndarray))
        self.assertEqual(numpy.dtype("int32"), arr.dtype)
        self.assertTrue((arr == in_arr).all())
        self.assertEqual(SafeArrayGetVartype(sa), VT_I4)

    @enabled_disabled(disabled_error=ValueError)
    def test_VT_I8_ndarray(self):
        t = _midlSAFEARRAY(c_longlong)

        in_arr = numpy.array([11, 22, 33], dtype=numpy.int64)
        sa = t.from_param(in_arr)

        arr = get_ndarray(sa)

        self.assertTrue(isinstance(arr, numpy.ndarray))
        self.assertEqual(numpy.dtype("int64"), arr.dtype)
        self.assertTrue((arr == in_arr).all())
        self.assertEqual(SafeArrayGetVartype(sa), VT_I8)

    @enabled_disabled(disabled_error=ValueError)
    def test_array(self):
        t = _midlSAFEARRAY(c_double)
        pat = pointer(t())

        pat[0] = numpy.zeros(32, dtype=float)
        arr = get_ndarray(pat[0])
        self.assertTrue(isinstance(arr, numpy.ndarray))
        self.assertEqual(numpy.dtype(float), arr.dtype)
        self.assertTrue((arr == (0.0,) * 32).all())

        data = ((1.0, 2.0, 3.0), (4.0, 5.0, 6.0), (7.0, 8.0, 9.0))
        a = numpy.array(data, dtype=float)
        pat[0] = a
        arr = get_ndarray(pat[0])
        self.assertTrue(isinstance(arr, numpy.ndarray))
        self.assertEqual(numpy.dtype(float), arr.dtype)
        self.assertTrue((arr == data).all())

        data = ((1.0, 2.0), (3.0, 4.0), (5.0, 6.0))
        a = numpy.array(data, dtype=float, order="F")
        pat[0] = a
        arr = get_ndarray(pat[0])
        self.assertTrue(isinstance(arr, numpy.ndarray))
        self.assertEqual(numpy.dtype(float), arr.dtype)
        self.assertEqual(pat[0][0], data)

    @unittest.skip(
        "Skipping because creating an ndarray from ctypes pointer to c_void_p "
        "is not currently supported."
    )
    def test_VT_UNKNOWN_multi_ndarray(self):
        a = _midlSAFEARRAY(POINTER(IUnknown))
        t = _midlSAFEARRAY(POINTER(IUnknown))
        self.assertTrue(a is t)

        from comtypes.typeinfo import CreateTypeLib

        # will never be saved to disk
        punk = CreateTypeLib("spam").QueryInterface(IUnknown)

        # initial refcount
        initial = com_refcnt(punk)

        # This should increase the refcount by 4
        sa = t.from_param((punk,) * 4)
        self.assertEqual(initial + 4, com_refcnt(punk))

        # Unpacking the array must not change the refcount, and must
        # return an equal object. Creating an ndarray may change the
        # refcount.
        arr = get_ndarray(sa)
        self.assertTrue(isinstance(arr, numpy.ndarray))
        self.assertEqual(numpy.dtype(object), arr.dtype)
        self.assertTrue((arr == (punk,) * 4).all())
        self.assertEqual(initial + 8, com_refcnt(punk))

        del arr
        self.assertEqual(initial + 4, com_refcnt(punk))

        del sa
        self.assertEqual(initial, com_refcnt(punk))

        # This should increase the refcount by 2
        sa = t.from_param((punk, None, punk, None))
        self.assertEqual(initial + 2, com_refcnt(punk))

        null = POINTER(IUnknown)()
        arr = get_ndarray(sa)
        self.assertTrue(isinstance(arr, numpy.ndarray))
        self.assertEqual(numpy.dtype(object), arr.dtype)
        self.assertTrue((arr == (punk, null, punk, null)).all())

        del sa
        del arr
        self.assertEqual(initial, com_refcnt(punk))

    def test_VT_VARIANT_ndarray_create(self):
        # Regression test for #213: creating a VARIANT SAFEARRAY from an
        # ndarray failed because NumPy cannot convert ctypes VARIANTs.
        comtypes.npsupport.enable()
        sa_type = _midlSAFEARRAY(VARIANT)
        # 2x3 rather than 2x2: with a square shape a transposition mistake in
        # the element order can go unnoticed, a non-square one makes it visible
        # in the round-tripped values.
        for array in [
            numpy.array([[False, True, True], [True, False, True]]),
            numpy.array([[0, 1, 2], [3, 4, 5]], dtype=numpy.int8),
            numpy.array([[0, 1, 2], [3, 4, 5]], dtype=numpy.int16),
            numpy.array([[0, 1, 2], [3, 4, 5]], dtype=numpy.int32),
            numpy.array([[0, 1, 2], [3, 4, 5]], dtype=numpy.int64),
            numpy.array([[0, 1, 2], [3, 4, 5]], dtype=numpy.uint8),
            numpy.array([[0, 1, 2], [3, 4, 5]], dtype=numpy.uint16),
            numpy.array([[0, 1, 2], [3, 4, 5]], dtype=numpy.uint32),
            numpy.array([[0, 1, 2], [3, 4, 5]], dtype=numpy.uint64),
            numpy.array([[0.0, 0.5, 1.0], [1.5, 2.0, 2.5]], dtype=numpy.float32),
            numpy.array([[0.0, 0.5, 1.0], [1.5, 2.0, 2.5]], dtype=numpy.float64),
            numpy.array([["ab", "cd", "ef"], ["gh", "ij", "kl"]], dtype="U2"),
            numpy.array([["a", "b", "c"], ["d", "e", "f"]], dtype=object),
        ]:
            with self.subTest(dtype=array.dtype):
                sa = sa_type.create(array)
                self.assertEqual(SafeArrayGetVartype(sa), VT_VARIANT)
                self.assertEqual(
                    sa.unpack(), tuple(tuple(row) for row in array.tolist())
                )

        # 1-D input takes the same element-by-element conversion path.
        array = numpy.array([1, 2, 3, 4], dtype=numpy.int32)
        sa = sa_type.create(array)
        self.assertEqual(SafeArrayGetVartype(sa), VT_VARIANT)
        self.assertEqual(sa.unpack(), tuple(array.tolist()))

    def test_VT_VARIANT_ndarray(self):
        comtypes.npsupport.enable()
        t = _midlSAFEARRAY(VARIANT)

        now = datetime.datetime.now()
        inarr = numpy.array(
            [11, "22", "33", 44.0, None, True, now, Decimal("3.14")]
        ).reshape(2, 4)
        sa = t.from_param(inarr)
        arr = get_ndarray(sa)
        self.assertEqual(numpy.dtype(object), arr.dtype)
        self.assertTrue(isinstance(arr, numpy.ndarray))
        self.assertTrue((arr == inarr).all())
        self.assertEqual(SafeArrayGetVartype(sa), VT_VARIANT)


class Test_midlSAFEARRAY_create_from_ndarray(unittest.TestCase):
    def test_lbound(self):
        comtypes.npsupport.enable()
        sa_type = _midlSAFEARRAY(c_double)
        for shape, lbound in [
            ((3,), 0),
            ((3,), 1),
            ((2, 3), 1),
            ((2, 3), -3),
            ((2, 2, 2), 5),
        ]:
            with self.subTest(shape=shape, lbound=lbound):
                size = 1
                for dim_size in shape:
                    size *= dim_size
                arr = numpy.arange(size, dtype=numpy.float64).reshape(shape)
                sa = sa_type.create_from_ndarray(arr, None, lBound=lbound)
                # `create_from_ndarray` does not set this; the returned
                # array owns itself, so let `__del__` destroy it.
                sa._needsfree = True
                self.assertEqual(SafeArrayGetDim(sa), len(shape))
                for dim, dim_size in enumerate(shape, start=1):
                    self.assertEqual(SafeArrayGetLBound(sa, dim), lbound)
                    self.assertEqual(SafeArrayGetUBound(sa, dim), lbound + dim_size - 1)
                numpy.testing.assert_array_equal(sa.unpack(), arr)


class NumpyVariantTest(unittest.TestCase):
    def setUp(self):
        # we reload the module in between tests to disable the previously
        # enabled interop functionality
        importlib.reload(comtypes._npsupport)
        comtypes.npsupport = comtypes._npsupport.interop

    @enabled_disabled(disabled_error=ValueError)
    def test_double(self):
        for dtype in ("float32", "float64"):
            # because of FLOAT rounding errors, whi will only work for
            # certain values!
            a = numpy.array([1.0, 2.0, 3.0, 4.5], dtype=dtype)
            v = VARIANT()
            v.value = a
            self.assertTrue((v.value == a).all())

    @enabled_disabled(disabled_error=ValueError)
    def test_int(self):
        for dtype in (
            "int8",
            "int16",
            "int32",
            "int64",
            "uint8",
            "uint16",
            "uint32",
            "uint64",
        ):
            a = numpy.array((1, 1, 1, 1), dtype=dtype)
            v = VARIANT()
            v.value = a
            self.assertTrue((v.value == a).all())

    @enabled_disabled(disabled_error=ValueError)
    def test_datetime64(self):
        dates = [
            numpy.datetime64("2000-01-01T05:30:00", "s"),
            numpy.datetime64("1800-01-01T05:30:00", "ms"),
            numpy.datetime64("2000-01-01T12:34:56", "us"),
        ]

        for date in dates:
            v = VARIANT()
            v.value = date
            self.assertEqual(v.vt, VT_DATE)
            self.assertEqual(v.value, date.astype(datetime.datetime))

    def test_mixed(self):
        comtypes.npsupport.enable()
        now = datetime.datetime.now()
        a = numpy.array([11, "22", None, True, now, Decimal("3.14")]).reshape(2, 3)
        v = VARIANT()
        v.value = a
        self.assertTrue((v.value == a).all())


if __name__ == "__main__":
    unittest.main()
