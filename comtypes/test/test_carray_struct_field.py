"""Tests for records with fixed-size (C) array members of several dimensions."""

import unittest
from ctypes import Structure, c_double, c_long, c_short, sizeof

from comtypes import CLSCTX_LOCAL_SERVER
from comtypes.client import CreateObject, GetModule

ComtypesCppTestSrvLib_GUID = "{07D2AEE5-1DF8-4D2C-953A-554ADFD25F99}"

try:
    GetModule((ComtypesCppTestSrvLib_GUID, 1, 0, 0))
    import comtypes.gen.ComtypesCppTestSrvLib as ComtypesCppTestSrvLib

    IMPORT_FAILED = False
except (ImportError, OSError):
    # Server type library not registered; tests depending on it will be skipped.
    IMPORT_FAILED = True


# The native layout of `StructCArrayStructFieldTest` in `source/CppTestSrv/SERVER.IDL`:
#     LONG values1d[5]; DOUBLE values2d[4][3]; SHORT values3d[2][3][4];
class ExpectedLayout(Structure):
    _fields_ = [
        ("values1d", c_long * 5),
        ("values2d", c_double * 3 * 4),
        ("values3d", c_short * 4 * 3 * 2),
    ]


def _create_server() -> "ComtypesCppTestSrvLib.ICArrayStructFieldTest":
    return CreateObject(
        "Comtypes.CArrayStructFieldTest",
        clsctx=CLSCTX_LOCAL_SERVER,
        interface=ComtypesCppTestSrvLib.ICArrayStructFieldTest,
    )


def _fill(rec) -> None:
    """Write the values that the server's `GetRecord` writes."""
    for i in range(5):
        rec.values1d[i] = 100 + i
    for i in range(4):
        for j in range(3):
            rec.values2d[i][j] = i * 10 + j + 0.5
    for i in range(2):
        for j in range(3):
            for k in range(4):
                rec.values3d[i][j][k] = -(i * 100 + j * 10 + k)


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class TestGeneratedTypes(unittest.TestCase):
    def setUp(self):
        self.fields = dict(ComtypesCppTestSrvLib.StructCArrayStructFieldTest._fields_)

    def test_one_dimensional_array(self):
        """A 1-dimensional array is generated as before: `c_long * 5`."""
        typ = self.fields["values1d"]
        self.assertIs(typ._type_, c_long)
        self.assertEqual(typ._length_, 5)

    def test_two_dimensional_array_keeps_declaration_order(self):
        """`DOUBLE values2d[4][3]` is generated as `c_double * 3 * 4`,
        i.e. 4 rows of 3 elements, as in C."""
        typ = self.fields["values2d"]
        self.assertEqual(typ._length_, 4)
        self.assertEqual(typ._type_._length_, 3)
        self.assertIs(typ._type_._type_, c_double)

    def test_three_dimensional_array(self):
        """`SHORT values3d[2][3][4]` is generated as `c_short * 4 * 3 * 2`."""
        typ = self.fields["values3d"]
        self.assertEqual(typ._length_, 2)
        self.assertEqual(typ._type_._length_, 3)
        self.assertEqual(typ._type_._type_._length_, 4)
        self.assertIs(typ._type_._type_._type_, c_short)

    def test_structure_size_and_offsets_match_native_layout(self):
        generated = ComtypesCppTestSrvLib.StructCArrayStructFieldTest
        self.assertEqual(sizeof(generated), sizeof(ExpectedLayout))
        for name in ("values1d", "values2d", "values3d"):
            with self.subTest(field=name):
                self.assertEqual(
                    getattr(generated, name).offset,
                    getattr(ExpectedLayout, name).offset,
                )
                self.assertEqual(
                    getattr(generated, name).size,
                    getattr(ExpectedLayout, name).size,
                )


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class TestServerBehavior(unittest.TestCase):
    def test_get_record_returns_every_element(self):
        """Elements written by native code are read back at the same indices."""
        rec = _create_server().GetRecord()
        self.assertIsInstance(rec, ComtypesCppTestSrvLib.StructCArrayStructFieldTest)
        self.assertEqual(list(rec.values1d), [100, 101, 102, 103, 104])
        self.assertEqual(
            [list(row) for row in rec.values2d],
            [
                [0.5, 1.5, 2.5],
                [10.5, 11.5, 12.5],
                [20.5, 21.5, 22.5],
                [30.5, 31.5, 32.5],
            ],
        )
        self.assertEqual(
            [[list(row) for row in plane] for plane in rec.values3d],
            [
                [
                    [0, -1, -2, -3],
                    [-10, -11, -12, -13],
                    [-20, -21, -22, -23],
                ],
                [
                    [-100, -101, -102, -103],
                    [-110, -111, -112, -113],
                    [-120, -121, -122, -123],
                ],
            ],
        )

    def test_verify_record_accepts_record_built_in_python(self):
        """A record filled in Python has the layout native code expects."""
        rec = ComtypesCppTestSrvLib.StructCArrayStructFieldTest()
        _fill(rec)
        self.assertTrue(_create_server().VerifyRecord(rec))

    def test_verify_record_detects_a_changed_element(self):
        rec = ComtypesCppTestSrvLib.StructCArrayStructFieldTest()
        _fill(rec)
        rec.values2d[3][2] = 0.0
        self.assertFalse(_create_server().VerifyRecord(rec))


if __name__ == "__main__":
    unittest.main()
