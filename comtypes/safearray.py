import array
import itertools
import math
import threading
from collections.abc import Iterator, Sequence
from contextlib import contextmanager
from ctypes import POINTER, Structure, byref, c_long, cast, memmove, pointer, sizeof
from typing import TYPE_CHECKING, Any, Callable, ParamSpec

import comtypes
from comtypes import IUnknown, _safearray, com_interface_registry
from comtypes.patcher import Patch

if TYPE_CHECKING:
    from ctypes import Array, _Pointer
    from typing import TypeVar

    from comtypes import hints  # type: ignore

    _CT = TypeVar("_CT", bound=comtypes._CData)

_P = ParamSpec("_P")

_safearray_type_cache = {}


class _SafeArrayAsNdArrayContextManager:
    """Context manager allowing safe arrays to be extracted as ndarrays.

    This is thread-safe.

    Example
    -------

    This works in python >= 2.5
    >>> with safearray_as_ndarray:
    >>>     my_arr = com_object.AsSafeArray
    >>> type(my_arr)
    numpy.ndarray

    """

    thread_local = threading.local()

    def __enter__(self):
        comtypes.npsupport.enable()
        try:
            self.thread_local.count += 1
        except AttributeError:
            self.thread_local.count = 1

    def __exit__(self, exc_type, exc_value, traceback):
        self.thread_local.count -= 1

    def __bool__(self):
        """True if context manager is currently entered on given thread."""
        return bool(getattr(self.thread_local, "count", 0))

    __nonzero__ = __bool__  # for Py2.7 compatibility


# Global _SafeArrayAsNdArrayContextManager
safearray_as_ndarray = _SafeArrayAsNdArrayContextManager()


################################################################
# This is THE PUBLIC function: the gateway to the SAFEARRAY functionality.
def _midlSAFEARRAY(itemtype: "type[_CT]") -> "type[hints.LP_SAFEARRAY[_CT]]":
    """This function mimics the 'SAFEARRAY(aType)' IDL idiom.  It
    returns a subtype of SAFEARRAY, instances will be built with a
    typecode VT_...  corresponding to the aType, which must be one of
    the supported ctypes.
    """
    try:
        return POINTER(_safearray_type_cache[itemtype])  # type: ignore
    except KeyError:
        sa_type = _make_safearray_type(itemtype)
        _safearray_type_cache[itemtype] = sa_type
        return POINTER(sa_type)  # type: ignore


def _make_safearray_type(itemtype):
    # Create and return a subclass of tagSAFEARRAY
    meta = type(_safearray.tagSAFEARRAY)
    sa_type = meta(f"SAFEARRAY_{itemtype.__name__}", (_safearray.tagSAFEARRAY,), {})

    if itemtype in _ctype_to_vartype:
        vartype = _ctype_to_vartype[itemtype]
        extra = None
    elif issubclass(itemtype, SupportsRecordInfo):
        extra = GetRecordInfoFromGuids(*itemtype._recordinfo_)
        vartype = VT_RECORD
    elif issubclass(itemtype, POINTER(IDispatch)):
        vartype = VT_DISPATCH
        extra = pointer(itemtype._iid_)
    elif issubclass(itemtype, POINTER(IUnknown)):
        vartype = VT_UNKNOWN
        extra = pointer(itemtype._iid_)
    else:
        raise TypeError(itemtype)

    @Patch(POINTER(sa_type))
    class _:
        # Should explain the ideas how SAFEARRAY is used in comtypes
        _itemtype_ = itemtype  # a ctypes type
        _vartype_ = vartype  # a VARTYPE value: VT_...
        _needsfree = False

        @classmethod
        def create(cls, value, extra=extra):
            """Create a POINTER(SAFEARRAY_...) instance of the correct
            type; value is an object containing the items to store.

            Python lists, tuples, and array.array instances containing
            compatible item types can be passed to create
            one-dimensional arrays.  To create multidimensional arrays,
            numpy arrays must be passed.
            """
            if cls._vartype_ == VT_HRESULT:
                raise TypeError(
                    # There are COM type libraries that define the
                    # `_midlSAFEARRAY(HRESULT)` type; however, creating `HRESULT`
                    # safearray pointer instance does not work.
                    # See also: https://github.com/enthought/comtypes/issues/668
                    "Cannot create SAFEARRAY type VT_HRESULT."
                )

            if comtypes.npsupport.isndarray(value):
                return cls.create_from_ndarray(value, extra)

            # For VT_UNKNOWN or VT_DISPATCH, extra must be a pointer to
            # the GUID of the interface.
            #
            # For VT_RECORD, extra must be a pointer to an IRecordInfo
            # describing the record.

            # XXX How to specify the lbound (3. parameter to CreateVectorEx)?
            # XXX How to write tests for lbound != 0?
            with cls._create_locked(
                SafeArrayCreateVectorEx, cls._vartype_, 0, len(value), extra
            ) as (self, ptr):
                if isinstance(value, array.array):
                    addr, n = value.buffer_info()
                    nbytes = len(value) * sizeof(cls._itemtype_)
                    memmove(ptr, addr, nbytes)
                else:
                    for index, item in enumerate(value):
                        ptr[index] = item
            return self

        @classmethod
        def create_rectangular(cls, value, extra=extra):
            """Create a rectangular (non-jagged) multidimensional SAFEARRAY from
            a nested list/tuple.

            The nesting depth determines the number of dimensions. All inner
            sequences at the same depth must have the same length. Only list
            and tuple are treated as containers.

            Args:
                value: Nested list/tuple with rectangular shape.
                extra: Optional IRecordInfo for VT_RECORD, or interface GUID
                    pointer for VT_UNKNOWN/VT_DISPATCH.

            Returns:
                POINTER(SAFEARRAY_...) instance.

            Raises:
                ValueError: If value is not a list/tuple, or if the nesting
                    is jagged (inner sequences have different lengths or depths).
                TypeError: If VT_RECORD is used without IRecordInfo.
                MemoryError: If SafeArrayCreateEx fails.
            """
            if cls._vartype_ == VT_HRESULT:
                raise TypeError("Cannot create SAFEARRAY type VT_HRESULT.")
            # Validate shape and get dimensions
            shape = get_nested_shape(value)
            if shape is None:
                raise ValueError(
                    "Jagged array detected. Use create() for jagged arrays "
                    "(VT_ARRAY of VT_VARIANT of VT_ARRAY...)."
                )
            if not shape:
                raise ValueError(
                    "Scalar value provided. create_rectangular() requires a "
                    "list or tuple (at least 1-dimensional)."
                )
            ndim = len(shape)
            # Build the vector of bounds (lower bounds are 0).
            rgsa = create_rgsabound(*((size, 0) for size in shape))
            # Fill the data - SAFEARRAY uses column-major (Fortran) order.
            # The first dimension (rgsa[0]) varies fastest in memory.
            # Our nested list has the outermost index first, so we need to
            # compute the flat index accordingly.
            #
            # Memory layout mapping:
            # - rgsa[0] (fastest varying) corresponds to the innermost list index
            #   (e.g., value[r][c] -> c is rgsa[0], r is rgsa[1]).
            # - For a 2D array value[row][col], the SAFEARRAY has:
            #     rgsa[0].cElements = number of columns
            #     rgsa[1].cElements = number of rows
            # - When passed to Excel Range.Value, value[row][col] maps to
            #   row `row` (1-based) and column `col` (1-based) in the worksheet.
            with cls._create_locked(
                SafeArrayCreateEx, cls._vartype_, ndim, rgsa, extra
            ) as (self, ptr):
                # Reverse the dimensions so the first index varies fastest.
                for flat_index, indices in enumerate(
                    itertools.product(*(range(size) for size in reversed(shape)))
                ):
                    node = value
                    for index in reversed(indices):
                        node = node[index]
                    ptr[flat_index] = node
            # The returned array owns itself: destroy it when the Python
            # wrapper is garbage collected, so a caller that does not
            # explicitly destroy it does not leak it.
            self._needsfree = True
            return self

        @classmethod
        def create_from_ndarray(cls, value, extra, lBound=0):
            # If processing VARIANT, makes sure the array type is correct.
            fill_variants = False
            if cls._itemtype_ is VARIANT:
                if value.dtype != comtypes.npsupport.VARIANT_dtype:
                    if comtypes.npsupport.numpy.issubdtype(
                        value.dtype, comtypes.npsupport.datetime64
                    ):
                        value = _datetime64_ndarray_to_variant_array(value)
                    else:
                        # NumPy cannot convert ctypes VARIANT instances into a
                        # structured dtype (the VARIANT union contains
                        # c_void_p fields), so the elements are converted one
                        # by one after the SAFEARRAY has been created.  The
                        # SAFEARRAY then owns the converted VARIANTs.
                        fill_variants = True
            else:
                ai = value.__array_interface__
                if ai["version"] != 3:
                    raise TypeError("only __array_interface__ version 3 supported")
                if cls._itemtype_ != comtypes.npsupport.typecodes[ai["typestr"]]:
                    raise TypeError("Wrong array item type")

            # SAFEARRAYs have Fortran order; convert the numpy array if needed
            if not value.flags.f_contiguous:
                value = comtypes.npsupport.numpy.array(value, order="F")

            # For VT_UNKNOWN or VT_DISPATCH, extra must be a pointer to
            # the GUID of the interface.
            #
            # For VT_RECORD, extra must be a pointer to an IRecordInfo
            # describing the record.
            rgsa = create_rgsabound(*((size, lBound) for size in value.shape))
            nitems = math.prod(value.shape)
            with cls._create_locked(
                SafeArrayCreateEx, cls._vartype_, value.ndim, rgsa, extra
            ) as (self, ptr):
                if fill_variants:
                    # SAFEARRAY data is stored in column-major (Fortran) order.
                    for index, item in enumerate(value.ravel(order="F")):
                        if isinstance(item, comtypes.npsupport.numpy.generic):
                            item = item.item()
                        ptr[index] = item
                else:
                    nbytes = nitems * sizeof(cls._itemtype_)
                    memmove(ptr, value.ctypes.data, nbytes)
            return self

        @classmethod
        def from_param(cls, value):
            if not isinstance(value, cls):
                value = cls.create(value, extra)
                value._needsfree = True
            return value

        def __getitem__(self, index):
            # pparray[0] returns the whole array contents.
            if index != 0:
                raise IndexError("Only index 0 allowed")
            return self.unpack()

        def __setitem__(self, index, value):
            # XXX Need this to implement [in, out] safearrays in COM servers!
            # print "__setitem__", index, value
            raise TypeError("Setting items not allowed")

        def __ctypes_from_outparam__(self):
            self._needsfree = True
            return self[0]

        def __del__(self, _SafeArrayDestroy=_safearray.SafeArrayDestroy):
            if self._needsfree:
                _SafeArrayDestroy(self)

        def _get_size(self, dim):
            "Return the number of elements for dimension 'dim'"
            ub = _safearray.SafeArrayGetUBound(self, dim) + 1
            lb = _safearray.SafeArrayGetLBound(self, dim)
            return ub - lb

        def unpack(self):
            """Unpack a POINTER(SAFEARRAY_...) into a Python tuple or ndarray."""
            dim = _safearray.SafeArrayGetDim(self)

            if dim == 0:
                if safearray_as_ndarray:
                    return comtypes.npsupport.numpy.array()
                return tuple()
            elif dim == 1:
                num_elements = self._get_size(1)
                result = self._get_elements_raw(num_elements)
                if safearray_as_ndarray:
                    return comtypes.npsupport.numpy.asarray(result)
                return tuple(result)
            elif dim == 2:
                # get the number of elements in each dimension
                rows, cols = self._get_size(1), self._get_size(2)
                # get all elements
                result = self._get_elements_raw(rows * cols)
                # this must be reshaped and transposed because it is
                # flat, and in VB order
                if safearray_as_ndarray:
                    return (
                        comtypes.npsupport.numpy.asarray(result).reshape((cols, rows)).T
                    )
                result = [tuple(result[r::rows]) for r in range(rows)]
                return tuple(result)
            else:
                lowerbounds = [
                    _safearray.SafeArrayGetLBound(self, d) for d in range(1, dim + 1)
                ]
                indexes = (c_long * dim)(*lowerbounds)
                upperbounds = [
                    _safearray.SafeArrayGetUBound(self, d) for d in range(1, dim + 1)
                ]
                row = self._get_row(0, indexes, lowerbounds, upperbounds)
                if safearray_as_ndarray:
                    return comtypes.npsupport.numpy.asarray(row)
                return row

        @classmethod
        @contextmanager
        def _create_locked(
            cls,
            func: Callable[_P, "_Pointer[_safearray.tagSAFEARRAY]"],
            *args: _P.args,
            **kwargs: _P.kwargs,
        ) -> Iterator[tuple["hints.LP_SAFEARRAY[_CT]", "_Pointer[_CT]"]]:
            """Create a `SAFEARRAY`, lock its data, and yield the array together
            with a pointer to its elements.

            `func` is the creation function and `args`/`kwargs` are its arguments.

            The yielded pointer is valid only inside the `with` block.  The array
            data is unlocked when the block exits.  If the body of the block raises
            an exception, this context manager also destroys the array.
            This cleanup prevents the allocated memory from leaking if filling the
            array fails.
            """
            pa = func(*args, **kwargs)
            # We now have a POINTER(tagSAFEARRAY) instance which we must cast
            # to the correct type:
            self = cast(pa, cls)  # type: ignore
            # `self._needsfree` is still the class default `False` here, so
            # `__del__` will not destroy the array.  This is deliberate:
            # Setting `self._needsfree = True` before the body runs would
            # double-free the array on a fill error.
            # Lock the array data and expose a pointer to the elements.
            ptr = POINTER(cls._itemtype_)()
            _safearray.SafeArrayAccessData(self, byref(ptr))
            try:
                yield self, ptr  # type: ignore
            # Cleanup must also run for `KeyboardInterrupt`, `SystemExit`, and
            # other exceptions that do not inherit from Exception.
            except BaseException:
                # Unlock before destroying: `SafeArrayDestroy` fails on a
                # locked array, so the array would otherwise leak.
                _safearray.SafeArrayUnaccessData(self)
                _safearray.SafeArrayDestroy(self)
                raise
            else:
                _safearray.SafeArrayUnaccessData(self)

        def _get_elements_raw(self, num_elements):
            """Returns a flat list or ndarray containing ALL elements in
            the safearray."""
            if self._vartype_ == VT_RECORD:
                return self._get_records(num_elements)
            # XXX Not sure this is true:
            # For VT_UNKNOWN and VT_DISPATCH, we should retrieve the
            # interface iid by SafeArrayGetIID().
            ptr = POINTER(self._itemtype_)()  # container for the values
            _safearray.SafeArrayAccessData(self, byref(ptr))
            try:
                if self._itemtype_ == VARIANT:
                    # We have to loop over each item, so we get no
                    # speedup by creating an ndarray here.
                    return [i.value for i in ptr[:num_elements]]
                elif issubclass(self._itemtype_, POINTER(IUnknown)):
                    iid = _safearray.SafeArrayGetIID(self)
                    itf = com_interface_registry[str(iid)]
                    # COM interface pointers retrieved from array
                    # must be AddRef()'d if non-NULL.
                    elems = ptr[:num_elements]
                    result = []
                    # We have to loop over each item, so we get no
                    # speedup by creating an ndarray here.
                    for p in elems:
                        if bool(p):
                            # The array element is borrowed. Own the AddRef separately.
                            p = cast(p, self._itemtype_)
                            p.AddRef()
                            result.append(p.QueryInterface(itf))
                        else:
                            # return a NULL-interface pointer.
                            result.append(POINTER(itf)())
                    return result
                elif self._itemtype_ == tagCY:
                    # Convert tagCY to Decimal for easier use
                    return [x.as_decimal() for x in ptr[:num_elements]]
                elif self._itemtype_ == tagDEC:
                    # Convert tagDEC to Decimal for easier use
                    return [x.as_decimal() for x in ptr[:num_elements]]
                else:
                    # If the safearray element are NOT native python
                    # objects, the containing safearray must be kept
                    # alive until all the elements are destroyed.
                    if not issubclass(self._itemtype_, Structure):
                        # Create an ndarray if requested. This is where
                        # we can get the most speed-up.
                        # XXX Only try to convert types known to
                        #     numpy.ctypeslib.
                        # typecodes maps NumPy dtype strings to ctypes, so
                        # compare against its values (see issue #551).
                        if safearray_as_ndarray and self._itemtype_ in list(
                            comtypes.npsupport.typecodes.values()
                        ):
                            arr = comtypes.npsupport.numpy.ctypeslib.as_array(
                                ptr, (num_elements,)
                            )
                            return arr.copy()
                        return ptr[:num_elements]

                    # A Structure subtype without `_recordinfo_` cannot represent
                    # a valid COM SAFEARRAY of VT_RECORD: the COM specification
                    # requires IRecordInfo to describe the record layout.
                    # Reaching here means the type was constructed outside the
                    # normal COM codegen path.  No safe extraction strategy
                    # exists, so raise rather than silently returning corrupt data.
                    raise NotImplementedError(
                        f"{self._itemtype_!r} is a Structure without"
                        " _recordinfo_; safe extraction from SAFEARRAY is not"
                        " supported."
                    )
            finally:
                _safearray.SafeArrayUnaccessData(self)

        def _get_records(self, num_elements: int) -> Sequence[SupportsRecordInfo]:
            """Extract element records as a flat list while avoiding double-free
            crashes.

            The source `SAFEARRAY` may be destroyed at any time by COM.
            Without proper lifetime management, returned elements would suffer
            use-after-free, or the array would double-free when its Python
            instance is finalized.

            We avoid this by deep-copying the `SAFEARRAY`. The returned
            (copied) element record instances each hold a reference to the
            copied array instance, keeping the copied array alive until all
            returned element records are gone.

            Once the array and all element records are GC'd in Python, the
            copied array is automatically `SafeArrayDestroy`ed, which destroys
            the array descriptor and all data: `IRecordInfo::RecordClear` on
            records.
            """
            ptr = POINTER(self._itemtype_)()  # container for the values
            # Make an independent `SAFEARRAY` so its data does not depend on
            # the lifetime of the source `SAFEARRAY`, which is `self`.
            # `SafeArrayCopy` returns a plain `POINTER(tagSAFEARRAY)`, whose
            # class has no `__del__` that calls `SafeArrayDestroy`.  Cast it to
            # this `SAFEARRAY` type so that it does; otherwise `_needsfree`
            # below has no effect and the copied array (descriptor, data and
            # `BSTR` elements) leaks.
            copied = cast(_safearray.SafeArrayCopy(self), type(self))  # type: ignore
            # Setting this flag makes `__del__` call `SafeArrayDestroy`
            # when the Python wrapper is finalized.
            copied._needsfree = True
            # Lock the copied `SAFEARRAY` and get its native record storage.
            # A direct `ptr` avoids making a separately owned record copy.
            _safearray.SafeArrayAccessData(copied, byref(ptr))
            try:

                def keep_safearray(v):
                    v1 = v.__class__()
                    # Copy bytes, not pointed-to data; `copied` owns that data.
                    memmove(byref(v1), byref(v), sizeof(v))
                    # This strong reference keeps `copied` alive while `v1`
                    # is alive, so `copied.__del__` cannot run and destroy
                    # the SAFEARRAY. A weak reference would not do this.
                    v1.__keepref = copied
                    return v1

                # Return only the requested number of records.
                # Each result keeps the `copied` wrapper alive.
                return [keep_safearray(x) for x in ptr[:num_elements]]
            finally:
                # Unlock the native SAFEARRAY storage; this does not destroy it.
                _safearray.SafeArrayUnaccessData(copied)

        def _get_row(self, dim, indices, lowerbounds, upperbounds):
            # loop over the index of dimension 'dim'
            # we have to restore the index of the dimension we're looping over
            restore = indices[dim]

            result = []
            obj = self._itemtype_()
            pobj = byref(obj)
            if dim + 1 == len(indices):
                # It should be faster to lock the array and get a whole row at once?
                # How to calculate the pointer offset?
                for i in range(indices[dim], upperbounds[dim] + 1):
                    indices[dim] = i
                    _safearray.SafeArrayGetElement(self, indices, pobj)
                    result.append(obj.value)
            else:
                for i in range(indices[dim], upperbounds[dim] + 1):
                    indices[dim] = i
                    result.append(
                        self._get_row(dim + 1, indices, lowerbounds, upperbounds)
                    )
            indices[dim] = restore
            return tuple(result)  # for compatibility with pywin32.

    @Patch(POINTER(POINTER(sa_type)))
    class __:
        @classmethod
        def from_param(cls, value):
            if isinstance(value, cls._type_):
                return byref(value)
            return byref(cls._type_.create(value, extra))

        def __setitem__(self, index, value):
            # create an LP_SAFEARRAY_... instance
            pa = self._type_.create(value, extra)
            # XXX Must we destroy the currently contained data?
            # fill it into self
            super(POINTER(POINTER(sa_type)), self).__setitem__(index, pa)

    return sa_type


def _datetime64_ndarray_to_variant_array(value):
    """Convert an ndarray of datetime64 to VARIANT_dtype array"""
    # The OLE automation date format is a floating point value, counting days
    # since midnight 30 December 1899. Hours and minutes are represented as
    # fractional days.
    numpy = comtypes.npsupport.numpy
    value = numpy.array(value, "datetime64[ns]")
    value = value - comtypes.npsupport.com_null_date64
    # Convert to days
    value = value / numpy.timedelta64(1, "D")
    varr = numpy.zeros(value.shape, comtypes.npsupport.VARIANT_dtype, order="F")
    varr["vt"] = VT_DATE
    varr["_"]["VT_R8"].flat = value.flat
    return varr


def SafeArrayCreateEx(
    vt: int,
    cDims: int,
    rgsabound: "Array[_safearray.SAFEARRAYBOUND]",
    pvExtra: Any,
) -> "_Pointer[_safearray.SAFEARRAY]":
    """Creates and returns a safe array descriptor from the specified `VARTYPE`,
    number of dimensions and bounds.

    This is a validated wrapper around the low-level function, which may
    return NULL on failure. The NULL result is checked and converted to an
    appropriate Python exception.

    https://learn.microsoft.com/en-us/windows/win32/api/oleauto/nf-oleauto-safearraycreateex
    """
    psa = _safearray.SafeArrayCreateEx(vt, cDims, rgsabound, pvExtra)
    if not psa:
        if vt == VT_RECORD and not pvExtra:
            raise TypeError(
                "Cannot create SAFEARRAY type VT_RECORD without IRecordInfo."
            )
        # Hm, there may be other reasons why the creation fails...
        raise MemoryError("SafeArrayCreateEx returned NULL.")
    return psa


def SafeArrayCreateVectorEx(
    vt: int, lLbound: int, cElements: int, pvExtra: Any
) -> "_Pointer[_safearray.SAFEARRAY]":
    """Creates and returns a one-dimensional safe array of the specified
    `VARTYPE` and bounds.

    This is a validated wrapper around the low-level function, which may
    return NULL on failure. The NULL result is checked and converted to an
    appropriate Python exception.

    https://learn.microsoft.com/en-us/windows/win32/api/oleauto/nf-oleauto-safearraycreatevectorex
    """
    psa = _safearray.SafeArrayCreateVectorEx(vt, lLbound, cElements, pvExtra)
    if not psa:
        if vt == VT_RECORD and not pvExtra:
            raise TypeError(
                "Cannot create SAFEARRAY type VT_RECORD without IRecordInfo."
            )
        # Hm, there may be other reasons why the creation fails...
        raise MemoryError("SafeArrayCreateVectorEx returned NULL.")
    return psa


# `SAFEARRAY.cDims` is a USHORT, so a SAFEARRAY can have at most 65535D.
_MAX_SAFEARRAY_DIMS = 65535


def get_nested_shape(obj: Any) -> tuple[int, ...] | None:
    """Return the shape of a nested list/tuple if it is rectangular (non-jagged).
    Only list and tuple are treated as containers.

    Returns:
        tuple of dimension sizes if rectangular, None if jagged.
        A scalar (non-list/tuple) returns an empty tuple ().
    """
    # 1. Walk down the first element to determine the expected shape.
    shape: list[int] = []
    node = obj
    while isinstance(node, (list, tuple)):
        if len(shape) >= _MAX_SAFEARRAY_DIMS:
            # Too deep to be a valid SAFEARRAY.  This also stops a
            # self-referential container from looping forever.
            return None
        shape.append(len(node))
        if not node:  # empty container - stop here
            break
        node = node[0]
    ndim = len(shape)
    if ndim == 0:
        # A scalar (non-list/tuple) has no dimensions.
        return ()
    # 2. Verify all nodes match the expected shape (iterative, no recursion).
    stack = [(obj, 0)]
    while stack:
        node, depth = stack.pop()
        # Every node popped here is expected to be a container of the
        # right length for its depth.
        if not isinstance(node, (list, tuple)) or len(node) != shape[depth]:
            return None
        if depth == ndim - 1:
            # This is the deepest container level, so its children sit at
            # depth ndim and must be leaves.  Check them here instead of
            # pushing them onto the stack.
            for child in node:
                if isinstance(child, (list, tuple)):
                    return None
        else:
            stack.extend((child, depth + 1) for child in node)
    return tuple(shape)


def create_rgsabound(
    *bounds: tuple[int, int],
) -> "Array[_safearray.SAFEARRAYBOUND]":
    """Create the SAFEARRAYBOUND vector for the given dimensions."""
    vector = (_safearray.SAFEARRAYBOUND * len(bounds))()
    for bound, (c_elements, l_lbound) in zip(vector, bounds):
        bound.cElements = c_elements
        bound.lLbound = l_lbound
    return vector


# Load after defining _midlSAFEARRAY; _automation uses this factory at runtime.
from comtypes._automation import (
    VARIANT,
    VT_DATE,
    VT_DISPATCH,
    VT_HRESULT,
    VT_RECORD,
    VT_UNKNOWN,
    _ctype_to_vartype,
    tagCY,
    tagDEC,
)
from comtypes.automation import IDispatch
from comtypes.recordinfo import GetRecordInfoFromGuids, SupportsRecordInfo
