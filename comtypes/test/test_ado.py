import struct
import tempfile
import unittest
import winreg
from ctypes import byref, memmove, sizeof
from pathlib import Path

from comtypes import COMError, hresult
from comtypes.automation import VARIANT, VT_ERROR
from comtypes.client import CreateObject


def _find_provider():
    # Jet ships with Windows, but only as a 32-bit library. 64-bit processes
    # need ACE, which comes with Office or its redistributable, so it is not
    # on every machine. Without a provider there is nothing to test against,
    # and that is not a defect of `comtypes`, so the test is skipped.
    if struct.calcsize("P") == 4:
        candidates = ("Microsoft.Jet.OLEDB.4.0",)
    else:
        candidates = ("Microsoft.ACE.OLEDB.16.0", "Microsoft.ACE.OLEDB.12.0")
    for name in candidates:
        try:
            winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, name + r"\CLSID"))
        except OSError:
            continue
        return name
    return None


PROVIDER = _find_provider()


def _probe_ado():
    """Return whether ADOX can create a database with `PROVIDER`.

    The ProgID can be registered when the provider cannot be loaded, for
    example because only the library for the other bitness is installed.

    This must not call `Connection.Execute`. If the bug is back, that call
    overwrites `VARIANT.missing` before the test runs.
    """
    if PROVIDER is None:
        return False
    try:
        with tempfile.TemporaryDirectory() as tmp:
            catalog = CreateObject("ADOX.Catalog")
            connection = catalog.Create(
                f"Provider={PROVIDER};Data Source={Path(tmp) / 'probe.mdb'}"
            )
            connection.Close()
    except (COMError, OSError):
        return False
    return True


ADO_AVAILABLE = _probe_ado()


@unittest.skipUnless(ADO_AVAILABLE, "This depends on the Jet or ACE OLE DB provider.")
class Test_Connection_Execute(unittest.TestCase):
    def setUp(self):
        td = tempfile.TemporaryDirectory()
        self.addCleanup(td.cleanup)
        catalog = CreateObject("ADOX.Catalog")
        self.connection = catalog.Create(
            f"Provider={PROVIDER};Data Source={Path(td.name) / 'test.mdb'}"
        )
        self.addCleanup(self.connection.Close)
        table = CreateObject("ADOX.Table")
        table.Name = "spam"
        table.Columns.Append("n", 3)  # adInteger
        catalog.Tables.Append(table)

    def test_records_affected(self):
        # Restore the shared constant if the call overwrites it.
        missing = VARIANT.missing
        self.addCleanup(memmove, byref(missing), bytes(missing), sizeof(missing))

        # HRESULT Execute(
        #     [in] BSTR CommandText,
        #     [out, optional] VARIANT* RecordsAffected,
        #     [in, optional, defaultvalue(-1)] long Options,
        #     [out, retval] _Recordset** ppiRset);
        records_affected, _ = self.connection.Execute("INSERT INTO spam VALUES (42)")
        self.assertEqual(records_affected[0].value, 1)
        self.assertEqual(missing.vt, VT_ERROR)
        self.assertEqual(missing._.scode, hresult.DISP_E_PARAMNOTFOUND)

        # `Restrictions` and `SchemaID` are omitted optional `VARIANT`s.
        schema = self.connection.OpenSchema(20)  # adSchemaTables
        self.assertFalse(schema.EOF)

        # Each method has its own `VARIANT`, so a call to another method
        # does not change the first result.
        command = CreateObject("ADODB.Command")
        command.ActiveConnection = self.connection
        command.CommandText = "DELETE FROM spam WHERE n = 0"
        deleted, _ = command.Execute()
        self.assertEqual(deleted[0].value, 0)
        self.assertEqual(records_affected[0].value, 1)


if __name__ == "__main__":
    unittest.main()
