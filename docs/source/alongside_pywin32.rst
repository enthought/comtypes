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

Code for the two libraries can look the same:

.. sourcecode:: python

    import comtypes.client
    import win32com.client

    dic_ct = comtypes.client.CreateObject("Scripting.Dictionary")
    dic_ct.Add("key", 1)

    dic_pw = win32com.client.Dispatch("Scripting.Dictionary")
    dic_pw.Add("key", 1)

The objects behind it are different.  ``dic_ct`` is a |comtypes|
interface pointer, and ``dic_pw`` is a ``pywin32`` wrapper object.  Code
that works with one may not work with the other, even when the COM
object is the same.  For example, ``dic_ct.Item["key"]`` returns ``1``,
while ``dic_pw.Item["key"]`` raises a ``TypeError``.


Using both in one project
*************************

Choose one library to be responsible for each COM object.  Create the
object, call its methods and release it with that library only.

Pass plain data between the two sides, such as strings and numbers, and
not COM objects:

.. sourcecode:: python

    import comtypes.client
    import win32com.client

    # comtypes is responsible for this object.
    fso = comtypes.client.CreateObject("Scripting.FileSystemObject")
    path = fso.GetFolder("C:\\").Path  # a plain ``str``

    # pywin32 is responsible for this one.
    dic = win32com.client.Dispatch("Scripting.Dictionary")
    dic.Add("path", path)

Do not pass ``fso`` itself to ``dic.Add``.  An object that belongs to
one library is not a COM object for the other.  The call may raise an
error, or it may succeed and store a value that is not the object.


.. |comtypes| replace:: ``comtypes``
