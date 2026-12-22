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

``GetModule`` generates two modules: a wrapper module named after the
type library GUID, and a friendly module such as
``comtypes.gen.Scripting``.  The friendly module contains the interface
classes, coclasses, constants, structures, and enumerations of the type
library.  ``GetModule`` takes a ``(libid, major, minor, lcid)`` tuple,
or a string naming a file that contains a type library, such as
``GetModule("scrrun.dll")``.  See :doc:`client` for the details.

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
it can fail.  Call ``GetModule`` first to make sure it exists, and then
import it with a static ``import`` statement.  Static type analysis can
use that import, but not a module held in a variable from the return
value of ``GetModule``.  See :doc:`type_checking`.

Calling a coclass directly, as in ``Scripting.Dictionary()``, does not
give a pointer to a COM interface.  It gives an instance of
``Dictionary``, a subclass of ``comtypes.CoClass``, which is the server
side shape for implementing a COM object in Python and does not suit
client use.  For client use, pass the coclass to ``CreateObject`` as
above.

When a type library defines custom interfaces, ``GetModule`` also
generates interface classes for them that a client can use.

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

After support for a type library has been generated, its constants can
be read from ``win32com.client.constants``, as in
``constants.BinaryCompare``.  Constants from different type libraries
are merged into that one place.

Even when a type library defines custom interfaces, the generated
module contains no client side class for them.


.. |comtypes| replace:: ``comtypes``
