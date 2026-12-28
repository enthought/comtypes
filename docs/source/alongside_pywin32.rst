################################
Using comtypes alongside pywin32
################################

|comtypes| and `pywin32 <https://pypi.org/project/pywin32/>`_ can both
use COM objects from Python.  Neither is a drop-in replacement for the
other.  This page is about using each library where it fits, not about
moving a project from one to the other.


Choosing one or using both
**************************

Both libraries can operate automation objects, which are the objects
that expose their methods and properties through ``IDispatch``.  If one
library covers everything a project needs, using only that one keeps
the code simpler.

|comtypes| can also define custom COM interfaces in Python, so it is
not limited to dispatch based ones.  See :doc:`com_interfaces`.

``pywin32`` covers a large part of the Windows API besides COM.  A
project that already depends on it can keep using it there, and use
|comtypes| for the COM objects that need it.


Similar code is not interchangeable
***********************************

Code for the two libraries can look the same, but the objects behind
it are different.  ``dic_ct`` is a |comtypes| interface pointer, and
``dic_pw`` is a ``pywin32`` wrapper object.  Code that works with one
may not work with the other, even when the COM object is the same:

.. sourcecode:: pycon

    >>> import comtypes.client
    >>> import win32com.client
    >>> dic_ct = comtypes.client.CreateObject("Scripting.Dictionary")
    >>> dic_ct.Add("key", 1)  # returns the HRESULT
    0
    >>> dic_ct.Item["key"]
    1
    >>> dic_pw = win32com.client.Dispatch("Scripting.Dictionary")
    >>> dic_pw.Add("key", 1)
    >>> dic_pw.Item("key")
    1
    >>> dic_pw.Item["key"]
    Traceback (most recent call last):
      ...
    TypeError: 'method' object is not subscriptable

The ``0`` after the |comtypes| ``Add`` call is the ``HRESULT`` the
method returned.


Using both in one project
*************************

Choose one library to be responsible for each COM object.  Create the
object and call its methods with that library only.

Pass plain data between the two sides, such as strings and numbers, and
not COM objects:

.. sourcecode:: pycon

    >>> import comtypes.client
    >>> import win32com.client
    >>> fso = comtypes.client.CreateObject("Scripting.FileSystemObject")
    >>> path = fso.GetFolder("C:\\").Path
    >>> path
    'C:\\'
    >>> dic = win32com.client.Dispatch("Scripting.Dictionary")
    >>> dic.Add("path", path)
    >>> dic.Item("path")
    'C:\\'

Here |comtypes| is responsible for ``fso``, ``pywin32`` for ``dic``,
and only the string ``path`` crosses between them.

Do not pass ``fso`` itself to ``dic.Add``.  An object that belongs to
one library is not a COM object for the other.  The call may raise an
error, or it may succeed and store a value that is not the object.


Modules generated from a type library
*************************************

Both libraries generate Python modules from a COM type library, but
the modules have a different shape.  The examples below use the same
``Scripting`` type library on both sides.

|comtypes|
----------

:func:`GetModule` generates two modules: a wrapper module named after
the type library GUID, and a friendly module such as
``comtypes.gen.Scripting``.  The friendly module contains the interface
classes, coclasses, constants, structures, and enumerations of the type
library.  :func:`GetModule` takes a ``(libid, major, minor, lcid)``
tuple, or a string naming a file that contains a type library, such as
``GetModule("scrrun.dll")``.

.. sourcecode:: pycon

    >>> from comtypes.client import CreateObject, GetModule
    >>> GetModule(("{420B2830-E718-11CF-893D-00A0C9054228}", 1, 0, 0))
    <module 'comtypes.gen.Scripting' ...>
    >>> from comtypes.gen import Scripting
    >>> Scripting.BinaryCompare
    0
    >>> dic = CreateObject(Scripting.Dictionary,
    ...                    interface=Scripting.IDictionary)
    >>> dic
    <POINTER(IDictionary) ptr=... at ...>
    >>> dic.Add("key", 1)  # returns the HRESULT
    0
    >>> dic("key")
    1

The friendly module may not exist before it is generated, so importing
it can fail.  Call :func:`GetModule` first to make sure it exists, and
then import it with a static ``import`` statement.  Static type
analysis can use that import, but not a module held in a variable from
the return value of :func:`GetModule`.  See :doc:`type_checking`.

Calling a coclass directly, as in ``Scripting.Dictionary()``, does not
give a pointer to a COM interface.  It gives an instance of
``Dictionary``, a subclass of ``comtypes.CoClass``, which is the server
side shape for implementing a COM object in Python and does not suit
client use.  For client use, pass the coclass to :func:`CreateObject`
as above.

When a type library defines custom interfaces, which derive from
``IUnknown`` and not from ``IDispatch``, :func:`GetModule` also
generates interface classes for them that a client can use.  See
:doc:`com_interfaces`.  For example, ``IUIAutomation`` in the UI
Automation type library is a custom interface:

.. sourcecode:: pycon

    >>> GetModule("UIAutomationCore.dll")
    <module 'comtypes.gen.UIAutomationClient' ...>
    >>> from comtypes.gen import UIAutomationClient
    >>> CreateObject(UIAutomationClient.CUIAutomation,
    ...              interface=UIAutomationClient.IUIAutomation)
    <POINTER(IUIAutomation) ptr=... at ...>

``pywin32``
-----------

``win32com.client.gencache.EnsureModule`` generates the support module
if necessary, imports it, and returns it.  Its arguments are in the
order ``(typelibCLSID, lcid, major, minor)``, which differs from the
|comtypes| tuple.  The module can also be obtained with
``GetModuleForProgID``, ``GetModuleForCLSID``, or
``GetModuleForTypelib``.

.. sourcecode:: pycon

    >>> from win32com.client import constants, gencache
    >>> mod = gencache.EnsureModule(
    ...     "{420B2830-E718-11CF-893D-00A0C9054228}", 0, 1, 0)
    >>> mod
    <module 'win32com.gen_py.420B2830-...x0x1x0' ...>
    >>> constants.BinaryCompare
    0
    >>> dic = mod.Dictionary()
    >>> dic
    <win32com.gen_py.None.Dictionary>
    >>> dic.Add("key", 1)
    >>> dic("key")
    1

The generated module is named after the type library GUID, and not
needing to know that name is a design goal of ``pywin32``.  The name
starts with a digit and contains hyphens, so it cannot be written in an
``import`` statement, and the static import and use as a type that the
|comtypes| friendly module allows do not work in the same form here.

When the generated module is imported, as ``EnsureModule`` does, its
constants are registered in ``win32com.client.constants`` and can be
read as in ``constants.BinaryCompare``.  Constants from different type
libraries are merged into that one place.

Even when a type library defines custom interfaces, the generated
module contains no client side class for them.  The coclass is there,
but calling it fails:

.. sourcecode:: pycon

    >>> mod = gencache.EnsureModule(
    ...     "{944DE083-8FB8-45CF-BCB7-C477ACB2F897}", 0, 1, 0)
    >>> mod.CUIAutomation
    <class 'win32com.gen_py.944DE083-...x0x1x0.CUIAutomation'>
    >>> mod.CUIAutomation()
    Traceback (most recent call last):
      ...
    pywintypes.com_error: (-2147467262, 'No such interface supported', None, None)

This comes from the design of each library.  ``pywin32`` is built
around ``IDispatch``: the classes it generates call methods through
``IDispatch``, and calling a generated coclass creates the object and
asks it for ``IDispatch``.  ``CUIAutomation`` implements the custom
``IUIAutomation`` interface and not ``IDispatch``, so the request fails
with ``E_NOINTERFACE``.  |comtypes| is built on ``ctypes`` and calls the
methods of an interface through its vtable, so a client can use an
interface that does not support ``IDispatch``.


Creating COM objects and binding
********************************

:func:`CreateObject` and ``win32com.client.Dispatch`` are the usual entry
points from a ProgID.  ``CreateObject(..., dynamic=True)`` looks like
``Dispatch``, but they differ: both return a wrapper holding ``IDispatch``,
yet ``Dispatch`` first tries to connect to a running object and uses a
generated class when one can be loaded (without generating one), while
:func:`CreateObject` always creates a new object and with ``dynamic=True``
neither generates nor uses a generated class.

Both libraries have early-bound and dynamic dispatch paths; early or dynamic
is not a difference between them.  A dynamic dispatch object wraps
``IDispatch`` without a generated class and may read type info lazily.

|comtypes|
----------

With ``interface=None``, :func:`CreateObject` generates a type library
wrapper module and returns a useful interface when type information is
available (see :doc:`client` for :func:`CreateObject`,
:func:`GetActiveObject`, and :func:`CoGetObject`).  With ``dynamic=True``,
it does not generate the type library wrapper module and returns a dynamic
dispatch object holding ``IDispatch`` in ``_comobj``.

:func:`CreateObject` also accepts a coclass from a generated module (see
`Modules generated from a type library`_).  Without ``interface=``, it uses
the first entry of ``_com_interfaces_`` (default interface first) and
returns a pointer to that interface; with ``dynamic=True``, that entry is
unused and it returns a dynamic dispatch object as above:

.. sourcecode:: pycon

    >>> from comtypes.client import CreateObject
    >>> CreateObject("Scripting.Dictionary")
    <POINTER(IDictionary) ptr=... at ...>
    >>> dyn = CreateObject("Scripting.Dictionary", dynamic=True)
    >>> dyn
    <comtypes.client.lazybind.Dispatch object at ...>
    >>> dyn._comobj
    <POINTER(IDispatch) ptr=... at ...>
    >>> from comtypes.gen import Scripting
    >>> CreateObject(Scripting.Dictionary)
    <POINTER(IDictionary) ptr=... at ...>
    >>> CreateObject(Scripting.Dictionary, dynamic=True)
    <comtypes.client.lazybind.Dispatch object at ...>

``pywin32``
-----------

``win32com.client.Dispatch`` tries to connect to a running object first and
creates one only if that fails; whether it finds one depends on the
application.  It does not generate a wrapper class: it returns a generated
class instance when one can be loaded, or a dynamic dispatch object
otherwise, both holding ``IDispatch`` in ``_oleobj_``.

``win32com.client.gencache.EnsureDispatch`` calls ``Dispatch`` first, so how
the object is obtained is the same.  If the result is not a generated
wrapper instance, it generates that class and rewraps the same object; the
difference is forcing generation on the spot, not how creation works:

.. sourcecode:: pycon

    >>> from win32com.client import Dispatch, gencache
    >>> dyn = Dispatch("Scripting.Dictionary")  # no generated class yet
    >>> dyn
    <COMObject Scripting.Dictionary>
    >>> dyn._oleobj_
    <PyIDispatch at ... with obj at ...>
    >>> gen = gencache.EnsureDispatch("Scripting.Dictionary")
    >>> gen
    <win32com.gen_py.Microsoft Scripting Runtime.IDictionary instance at ...>
    >>> gen._oleobj_
    <PyIDispatch at ... with obj at ...>
    >>> Dispatch("Scripting.Dictionary")  # generated class now cached
    <win32com.gen_py.Microsoft Scripting Runtime.IDictionary instance at ...>

See `Modules generated from a type library`_ for constants and type checking.


Calling special methods and Pythonic access
*******************************************

Interfaces with collection-like members often support Pythonic syntax such
as ``obj[key]``, ``obj[key] = value``, ``len(obj)``, iteration, and calling
the object itself (``obj(key)``).  Interfaces without those members do not.
Which operations work depends on both the library and whether the wrapper
is generated or dynamic.

|comtypes|
----------

For generated interfaces, the interface metaclass installs special methods
by member name rather than by the interface's *default member* (the member
marked with ``DISPID_VALUE``, invoked when the object is called directly as
``obj(...)``):

* ``Count`` enables ``len(obj)``.
* ``Item`` enables ``obj[key]``, ``obj[key] = value`` (when ``Item`` is
  assignable), and ``obj(key)``.  ``obj[key]`` also accepts tuple keys and
  ``obj[:]`` (calling ``Item`` with no arguments), and turns
  ``DISP_E_BADINDEX`` into ``IndexError``.
* ``_NewEnum`` enables iteration.

Enumeration interfaces (``IEnum*`` with ``Next``, ``Skip``, ``Reset``, and
``Clone``) receive ``__iter__``, ``__next__``, and ``__getitem__`` from
code generation.  Generated type annotations mirror the same rules.

Dynamic dispatch objects (see :func:`CreateObject` with ``dynamic=True``)
are separate implementations and do not define ``len(obj)``:

* When type information is available (``comtypes.client.lazybind.Dispatch``),
  ``obj(key)``, ``obj[key]``, and ``obj[key] = value`` go through the default
  member (``DISPID_VALUE``), with iteration as a fallback for ``obj[key]``.
* When type information is unavailable (``comtypes.client.dynamic._Dispatch``),
  ``obj[index]`` reads the enumeration at that index; there is no
  ``obj[key] = value`` and no calling the object itself.

.. sourcecode:: pycon

    >>> from comtypes.client import CreateObject
    >>> gen = CreateObject("Scripting.Dictionary")
    >>> gen["a"] = 1
    >>> gen.Add("b", 2)  # returns the HRESULT
    0
    >>> gen["b"], gen("b"), len(gen), list(gen)
    (2, 2, 2, ['a', 'b'])
    >>> dyn = CreateObject("Scripting.Dictionary", dynamic=True)
    >>> dyn["a"] = 1
    >>> dyn.Add("b", 2)
    >>> dyn["b"], dyn("b"), list(dyn)
    (2, 2, ['a', 'b'])
    >>> len(dyn)
    Traceback (most recent call last):
      ...
    TypeError: object of type 'Dispatch' has no len()

``pywin32``
-----------

For dynamic dispatch (``win32com.client.dynamic.CDispatch``), the special
methods look members up at runtime:

* ``len(obj)`` looks for ``Count`` and raises ``TypeError`` if absent.
* ``obj[key]`` with an integer key tries enumeration through ``_NewEnum``
  first and falls back to ``Item``.
* ``obj[key] = value`` assigns through the default member, not ``Item``.

For generated classes, code generation emits ``__call__`` for a default
member (``DISPID_VALUE``), ``__len__`` for ``Count``, and ``__iter__``
(which tries ``_NewEnum`` at runtime and raises ``TypeError`` if
unsupported).  Because ``pywin32`` generates ``__getitem__`` only for an
``Item`` member that is not the default member, and ``IDictionary.Item`` is
marked as the default member, the generated ``Scripting.Dictionary`` wrapper
supports ``gen("b")`` but does **not** implement ``__getitem__`` or
``__setitem__``:

.. sourcecode:: pycon

    >>> import win32com.client.dynamic, win32com.client.gencache
    >>> dyn = win32com.client.dynamic.Dispatch("Scripting.Dictionary")
    >>> dyn["a"] = 1
    >>> dyn.Add("b", 2)
    >>> dyn["b"], dyn("b"), len(dyn), list(dyn)
    (2, 2, 2, ['a', 'b'])
    >>> gen = win32com.client.gencache.EnsureDispatch("Scripting.Dictionary")
    >>> gen.Add("b", 2)
    >>> gen("b"), len(gen), list(gen)
    (2, 1, ['b'])
    >>> gen["b"]
    Traceback (most recent call last):
      ...
    TypeError: 'IDictionary' object is not subscriptable
    >>> gen["a"] = 1
    Traceback (most recent call last):
      ...
    TypeError: 'IDictionary' object does not support item assignment


.. |comtypes| replace:: ``comtypes``
