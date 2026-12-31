import gc
import tempfile
import time
import unittest as ut
from _ctypes import COMError
from collections.abc import Sequence
from ctypes import HRESULT, byref, pointer
from ctypes.wintypes import MSG
from pathlib import Path

import comtypes
from comtypes import COMMETHOD, GUID, CoClass, COMObject, IUnknown
from comtypes.automation import DISPID, IDispatch
from comtypes.client import CreateObject, GetEvents
from comtypes.client._events import FindOutgoingInterface
from comtypes.connectionpoints import (
    IConnectionPoint,
    IConnectionPointContainer,
    IEnumConnectionPoints,
)
from comtypes.hresult import (
    E_INVALIDARG,
    E_NOTIMPL,
    E_POINTER,
    E_UNEXPECTED,
    S_FALSE,
    S_OK,
)
from comtypes.messageloop import (
    PM_REMOVE,
    DispatchMessage,
    PeekMessage,
    TranslateMessage,
)
from comtypes.typeinfo import GUIDKIND_DEFAULT_SOURCE_DISP_IID, IProvideClassInfo2

# The primary goal is to verify how `GetEvents` behaves when the
# `interface` argument is explicitly specified versus when it is omitted,
# using an object that has multiple outgoing event interfaces.


class IPropertyNotifySink(IUnknown):
    # https://learn.microsoft.com/en-us/windows/win32/api/ocidl/nn-ocidl-ipropertynotifysink
    _iid_ = GUID("{9BFBBC02-EFF1-101A-84ED-00AA00341D07}")
    _methods_ = [
        # Called when a property has changed.
        COMMETHOD([], HRESULT, "OnChanged", (["in"], DISPID, "dispid")),
        # Called when an object wants to know if it's okay to change a property.
        COMMETHOD([], HRESULT, "OnRequestEdit", (["in"], DISPID, "dispid")),
    ]


class EventSink:
    def __init__(self):
        self._events = []

    # Events from the default dispatch interface
    def onreadystatechange(self, this, *args):
        self._events.append("onreadystatechange")

    def ondataavailable(self, this, *args):
        self._events.append("ondataavailable")

    # Events from `IPropertyNotifySink`
    def OnChanged(self, this, *args):
        self._events.append("OnChanged")

    def OnRequestEdit(self, this, *args):
        self._events.append("OnRequestEdit")


def PumpWaitingMessages():
    msg = MSG()
    while PeekMessage(byref(msg), 0, 0, 0, PM_REMOVE):
        TranslateMessage(byref(msg))
        DispatchMessage(byref(msg))


class Test_MSXML(ut.TestCase):
    def setUp(self):
        # We use `Msxml2.DOMDocument` because it is a built-in Windows
        # component that supports both a default source interface and the
        # `IPropertyNotifySink` connection point.
        self.doc = CreateObject("Msxml2.DOMDocument")
        self.doc.async_ = True

    def tearDown(self):
        del self.doc
        # Force garbage collection and wait slightly to ensure COM resources
        # are released properly between tests.
        gc.collect()
        time.sleep(2)

    def test_default_eventinterface(self):
        # Verify that `GetEvents` automatically connects to the default source
        # interface (dispatch events like `onreadystatechange`) when no
        # interface is explicitly requested.
        sink = EventSink()
        conn = GetEvents(self.doc, sink)
        self.doc.loadXML("<root/>")

        # Give the message loop time to process incoming events.
        for _ in range(50):
            PumpWaitingMessages()
            time.sleep(0.1)
        # Should receive events from the default dispatch interface, but not
        # events from `IPropertyNotifySink`.
        self.assertIn("onreadystatechange", sink._events)
        self.assertNotIn("OnChanged", sink._events)

        del conn

    def test_nondefault_eventinterface(self):
        # Verify that `GetEvents` can connect to a non-default interface
        # (like `IPropertyNotifySink`) when it is explicitly provided.
        sink = EventSink()

        conn = GetEvents(self.doc, sink, interface=IPropertyNotifySink)

        self.doc.loadXML("<root/>")

        # Give the message loop time to process incoming events.
        for _ in range(50):
            PumpWaitingMessages()
            time.sleep(0.1)
        # Should receive events from `IPropertyNotifySink`, but not events from
        # the default dispatch interface.
        self.assertNotIn("onreadystatechange", sink._events)
        self.assertIn("OnChanged", sink._events)

        del conn


class Test_MSHTML(ut.TestCase):
    def test_retrieved_outgoing_iid_is_guid_null(self):
        doc = CreateObject("htmlfile")
        sink = object()
        # MSHTML's HTMLDocument (which is what `CreateObject('htmlfile')`
        # returns) does not expose a valid default source interface through
        # `IProvideClassInfo2`.
        with self.assertRaises(NotImplementedError):
            GetEvents(doc, sink)


class Test_IMAPI2FS(ut.TestCase):
    def setUp(self):
        CLSID_MsftFileSystemImage = GUID("{2C941FC5-975B-59BE-A960-9A2A262853A5}")
        self.image = CreateObject(CLSID_MsftFileSystemImage)
        self.image.FileSystemsToCreate = 1  # FsiFileSystemISO9660
        td = tempfile.TemporaryDirectory()
        self.tmp_dir = Path(td.name)
        self.addCleanup(td.cleanup)

    def tearDown(self):
        del self.image
        # Force garbage collection and wait slightly to ensure COM resources
        # are released properly between tests.
        gc.collect()
        time.sleep(2)

    def test_event_methods_lack_dispids(self):
        sink = object()
        # The default event interface for IMAPI2's FileSystemImage is
        # `DFileSystemImageEvents`. Although it inherits from `IDispatch`,
        # it is a custom interface (`TKIND_INTERFACE`), not a dual or pure
        # dispatch interface (`TKIND_DISPATCH`); therefore, its methods
        # do not have DISPIDs.
        with self.assertRaises(NotImplementedError):
            GetEvents(self.image, sink)


class _SingleEventInterface(IDispatch):
    _iid_ = GUID("{5A2F8B41-3C1E-4D7A-9B0E-1F2E3D4C5B6A}")
    _methods_ = []


class _OtherEventInterface(IDispatch):
    _iid_ = GUID("{6B3A9C52-4D2F-5E8B-AC1F-2E3F4A5B6C7D}")
    _methods_ = []


_UNREGISTERED_EVENT_IID = GUID("{7C4B0D63-5E30-6F9C-BD20-3F405B6C7D8E}")


class _ConnectionPoint(COMObject):
    _com_interfaces_ = [IConnectionPoint]

    def __init__(self, iid: GUID) -> None:
        super().__init__()
        self._iid = iid

    def IConnectionPoint_GetConnectionInterface(self, this, pIID):
        pIID[0] = self._iid
        return S_OK


class _EnumConnectionPoints(COMObject):
    _com_interfaces_ = [IEnumConnectionPoints]

    def __init__(self, cps: Sequence[_ConnectionPoint]) -> None:
        super().__init__()
        self._cps = list(cps)
        self._index = 0

    def IEnumConnectionPoints_Next(self, this, cConnections, ppCP, pcFetched):
        if not ppCP or (cConnections != 1 and not pcFetched):
            return E_POINTER
        if cConnections == 0 or self._index >= len(self._cps):
            if pcFetched:
                pcFetched[0] = 0
            return S_FALSE
        cp = self._cps[self._index]
        self._index += 1
        hr = cp.IUnknown_QueryInterface(None, pointer(IConnectionPoint._iid_), ppCP)
        if hr != S_OK:
            return hr
        if pcFetched:
            pcFetched[0] = 1
        return S_OK if cConnections == 1 else S_FALSE


class _ContainerOnlySource(COMObject):
    _com_interfaces_ = [IConnectionPointContainer]

    def __init__(self, iids: Sequence[GUID], *, enum_hresult: int = S_OK) -> None:
        super().__init__()
        self._cps = [_ConnectionPoint(iid) for iid in iids]
        self._enum_hresult = enum_hresult

    def IConnectionPointContainer_EnumConnectionPoints(self, this, ppEnum):
        if not ppEnum:
            return E_POINTER
        if self._enum_hresult != S_OK:
            return self._enum_hresult
        enum = _EnumConnectionPoints(self._cps)
        return enum.IUnknown_QueryInterface(
            None, pointer(IEnumConnectionPoints._iid_), ppEnum
        )


class _ProvideClassInfoSource(_ContainerOnlySource):
    _com_interfaces_ = [IProvideClassInfo2, IConnectionPointContainer]

    def __init__(
        self, default_iid: GUID, iids: Sequence[GUID], *, enum_hresult: int = S_OK
    ) -> None:
        super().__init__(iids, enum_hresult=enum_hresult)
        self._default_iid = default_iid

    def IProvideClassInfo2_GetGUID(self, dwGuidKind: int) -> GUID:
        if dwGuidKind != GUIDKIND_DEFAULT_SOURCE_DISP_IID:
            raise OSError(E_INVALIDARG)
        return self._default_iid


class _ProvideClassInfoOnlySource(COMObject):
    _com_interfaces_ = [IProvideClassInfo2]

    def __init__(self, default_iid: GUID) -> None:
        super().__init__()
        self._default_iid = default_iid

    def IProvideClassInfo2_GetGUID(self, dwGuidKind: int) -> GUID:
        if dwGuidKind != GUIDKIND_DEFAULT_SOURCE_DISP_IID:
            raise OSError(E_INVALIDARG)
        return self._default_iid


class Test_FindOutgoingInterface(ut.TestCase):
    def test_guid_null_with_single_connection_point(self):
        source = _ProvideClassInfoSource(
            GUID(), [_SingleEventInterface._iid_]
        ).QueryInterface(IUnknown)
        self.assertIs(FindOutgoingInterface(source), _SingleEventInterface)

    def test_guid_null_with_zero_connection_points(self):
        source = _ProvideClassInfoSource(GUID(), []).QueryInterface(IUnknown)
        with self.assertRaises(NotImplementedError):
            FindOutgoingInterface(source)

    def test_guid_null_with_multiple_connection_points(self):
        source = _ProvideClassInfoSource(
            GUID(), [_SingleEventInterface._iid_, _OtherEventInterface._iid_]
        ).QueryInterface(IUnknown)
        with self.assertRaises(NotImplementedError):
            FindOutgoingInterface(source)

    def test_guid_null_with_unregistered_single_connection_point(self):
        source = _ProvideClassInfoSource(
            GUID(), [_UNREGISTERED_EVENT_IID]
        ).QueryInterface(IUnknown)
        with self.assertRaises(NotImplementedError):
            FindOutgoingInterface(source)

    def test_guid_null_without_connection_point_container(self):
        source = _ProvideClassInfoOnlySource(GUID()).QueryInterface(IUnknown)
        with self.assertRaises(NotImplementedError):
            FindOutgoingInterface(source)

    def test_enum_connection_points_not_implemented(self):
        for obj, expected_error, message in (
            (
                _ProvideClassInfoSource(GUID(), [], enum_hresult=E_NOTIMPL),
                NotImplementedError,
                "retrieved outgoing interface IID is GUID_NULL",
            ),
            (
                _ContainerOnlySource([], enum_hresult=E_NOTIMPL),
                TypeError,
                "cannot determine source interface",
            ),
        ):
            with self.subTest(source=type(obj)):
                source = obj.QueryInterface(IUnknown)
                with self.assertLogs("comtypes.client._events", level="DEBUG") as logs:
                    with self.assertRaisesRegex(expected_error, message):
                        FindOutgoingInterface(source)
                self.assertTrue(
                    any("EnumConnectionPoints failed" in log for log in logs.output)
                )

    def test_enum_connection_points_unexpected_error(self):
        for obj in (
            _ProvideClassInfoSource(GUID(), [], enum_hresult=E_UNEXPECTED),
            _ContainerOnlySource([], enum_hresult=E_UNEXPECTED),
        ):
            with self.subTest(source=type(obj)):
                source = obj.QueryInterface(IUnknown)
                with self.assertLogs("comtypes.client._events", level="DEBUG") as logs:
                    with self.assertRaises(COMError) as caught:
                        FindOutgoingInterface(source)
                self.assertEqual(caught.exception.hresult, E_UNEXPECTED)
                self.assertTrue(
                    any("EnumConnectionPoints failed" in log for log in logs.output)
                )

    def test_non_null_guid_from_provide_class_info2(self):
        source = _ProvideClassInfoSource(
            _SingleEventInterface._iid_, [_OtherEventInterface._iid_]
        ).QueryInterface(IUnknown)
        self.assertIs(FindOutgoingInterface(source), _SingleEventInterface)

    def test_clsid_registry_route_unchanged(self):
        clsid = "{8D5C1E74-6F41-40AD-CE31-40516C7D8E9F}"

        class _FakeCoClass(CoClass):
            _reg_clsid_ = GUID(clsid)
            _outgoing_interfaces_ = [_SingleEventInterface]

        self.addCleanup(comtypes.com_coclass_registry.pop, clsid, None)
        source = _ContainerOnlySource([_OtherEventInterface._iid_]).QueryInterface(
            IUnknown
        )
        setattr(source, "__clsid", clsid)
        self.assertIs(FindOutgoingInterface(source), _SingleEventInterface)

    def test_fallback_without_provide_class_info2_single_connection_point(self):
        source = _ContainerOnlySource([_SingleEventInterface._iid_]).QueryInterface(
            IUnknown
        )
        self.assertIs(FindOutgoingInterface(source), _SingleEventInterface)

    def test_fallback_without_provide_class_info2_zero_multiple_and_unregistered(self):
        for iids in (
            [],
            [_SingleEventInterface._iid_, _OtherEventInterface._iid_],
            [_UNREGISTERED_EVENT_IID],
        ):
            with self.subTest(iids=iids):
                source = _ContainerOnlySource(iids).QueryInterface(IUnknown)
                with self.assertRaises(TypeError):
                    FindOutgoingInterface(source)


if __name__ == "__main__":
    ut.main()
