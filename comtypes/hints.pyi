# This stub contains...
# - symbols those what might occur recursive imports in runtime.
# - utilities for type hints.
import ctypes
import sys
from collections.abc import Callable, Iterator, Sequence
from ctypes import _CData, _CDataType
from typing import Annotated as Annotated
from typing import Any as Any
from typing import ClassVar, Generic, NoReturn, Protocol, overload

if sys.version_info >= (3, 10):
    from typing import Concatenate, ParamSpec, TypeAlias
else:
    from typing_extensions import Concatenate, ParamSpec, TypeAlias
if sys.version_info >= (3, 11):
    from typing import Self as Self
    from typing import Unpack as Unpack
else:
    from typing_extensions import Self as Self
    from typing_extensions import Unpack as Unpack
# Using a `TypeVar` with infer_variance that is compatible with PEP 695
# style annotations helps to reduce differences between type checkers.
if sys.version_info >= (3, 12):
    from typing import TypeVar
else:
    from typing_extensions import TypeVar
if sys.version_info >= (3, 13):
    from typing import TypeIs as TypeIs
else:
    from typing_extensions import TypeIs as TypeIs

import comtypes
from comtypes import IUnknown as IUnknown, COMObject as COMObject, GUID as GUID
from comtypes.automation import IDispatch as IDispatch, VARIANT as VARIANT
from comtypes.recordinfo import IRecordInfo as IRecordInfo
from comtypes.server import IClassFactory as IClassFactory
from comtypes.server import localserver as localserver
from comtypes.typeinfo import ITypeInfo as ITypeInfo
from comtypes.typeinfo import ITypeLib as ITypeLib
from comtypes._safearray import tagSAFEARRAY as tagSAFEARRAY

Incomplete: TypeAlias = Any
"""The type symbol is used temporarily until the COM library parsers or
code generators are enhanced to annotate detailed type hints.
"""

Hresult: TypeAlias = int
"""The value returned when calling a method with no `[out]` or `[out, retval]`
arguments and with `HRESULT` as its return type in its COM method definition.
"""

LP_LP_Vtbl: TypeAlias = ctypes._Pointer[ctypes._Pointer[ctypes.Structure]]
"""A pointer to a pointer to a virtual function table."""

_CT = TypeVar("_CT", bound=_CData, infer_variance=True)
_T_IUnknown = TypeVar("_T_IUnknown", bound=IUnknown, infer_variance=True)
_T_Struct = TypeVar("_T_Struct", bound=ctypes.Structure, infer_variance=True)

class LP_SAFEARRAY(ctypes._Pointer[tagSAFEARRAY], Generic[_CT]):
    contents: tagSAFEARRAY
    _itemtype_: ClassVar[_CT]  # type: ignore
    _vartype_: ClassVar[int]
    _needsfree: bool

    @overload
    @classmethod
    def create(
        cls: type[LP_SAFEARRAY[ctypes._Pointer[_T_IUnknown]]],
        value: Sequence[_T_IUnknown],
        extra: ctypes._Pointer[GUID] = ...,
    ) -> LP_SAFEARRAY[ctypes._Pointer[_T_IUnknown]]: ...
    @overload
    @classmethod
    def create(cls, value: Sequence[_CT], extra: Any = ...) -> LP_SAFEARRAY[_CT]: ...
    @classmethod
    def create_rectangular(
        cls,
        value: Sequence[Any]
        | Sequence[Sequence[Any]]
        | Sequence[Sequence[Sequence[Any]]],
        extra: Any = ...,
    ) -> LP_SAFEARRAY[Any]: ...
    @classmethod
    def create_from_ndarray(
        cls, value: Any, extra: Any, lBound: int = ...
    ) -> LP_SAFEARRAY[_CT]: ...
    @overload
    def unpack(
        self: LP_SAFEARRAY[ctypes._Pointer[_T_IUnknown]],
    ) -> Sequence[_T_IUnknown]: ...
    @overload
    def unpack(self: LP_SAFEARRAY[_T_Struct]) -> Sequence[_T_Struct]: ...
    @overload
    def unpack(self) -> Sequence[Any]: ...
    @classmethod
    def from_param(cls, value: Any, /) -> Self: ...

_T_coclass = TypeVar("_T_coclass", bound=comtypes.CoClass, infer_variance=True)

class FirstComItfOf(Generic[_T_coclass]):
    """When the type assigned to the parameter marked as `'out'` is `CoClass`,
    the return type of that method at runtime becomes `_com_interface_[0]`
    due to the metaclass.
    This is used as `Annotated` metadata for such parameters, taking `CoClass`
    as an argument.
    """

_P_Put = ParamSpec("_P_Put")
_R_Put = TypeVar("_R_Put", infer_variance=True)
_P_PutRef = ParamSpec("_P_PutRef")
_R_PutRef = TypeVar("_R_PutRef", infer_variance=True)

def put_or_putref(
    put: Callable[_P_Put, _R_Put], putref: Callable[_P_PutRef, _R_PutRef]
) -> Callable[_P_Put, _R_Put] | Callable[_P_PutRef, _R_PutRef]: ...

_T_Inst = TypeVar("_T_Inst", infer_variance=True)
_T_SetVal = TypeVar("_T_SetVal", infer_variance=True)
_P_Get = ParamSpec("_P_Get")
_R_Get = TypeVar("_R_Get", infer_variance=True)
_P_Set = ParamSpec("_P_Set")

class _GetSetNormalProperty(Generic[_T_Inst, _R_Get, _T_SetVal]):
    fget: Callable[[_T_Inst], Any]
    fset: Callable[[_T_Inst, _T_SetVal], Any]

    @overload
    def __get__(self, instance: None, owner: type[_T_Inst], /) -> Self: ...
    @overload
    def __get__(self, instance: _T_Inst, owner: type[_T_Inst] | None, /) -> _R_Get: ...
    def __set__(self, instance: _T_Inst, value: _T_SetVal, /) -> None: ...

class _GetOnlyNormalProperty(Generic[_T_Inst, _R_Get]):
    fget: Callable[[_T_Inst], Any]

    @overload
    def __get__(self, instance: None, owner: type[_T_Inst], /) -> Self: ...
    @overload
    def __get__(self, instance: _T_Inst, owner: type[_T_Inst] | None, /) -> _R_Get: ...
    def __set__(self, instance: _T_Inst, value: Any, /) -> NoReturn: ...

class _SetOnlyNormalProperty(Generic[_T_Inst, _T_SetVal]):
    fget: Callable[[_T_Inst], Any]
    fset: Callable[[_T_Inst, _T_SetVal], Any]

    @overload
    def __get__(self, instance: None, owner: type[_T_Inst], /) -> Self: ...
    @overload
    def __get__(
        self, instance: _T_Inst, owner: type[_T_Inst] | None, /
    ) -> NoReturn: ...
    def __set__(self, instance: _T_Inst, value: _T_SetVal, /) -> None: ...

@overload
def normal_property(
    fget: Callable[[_T_Inst], _R_Get],
) -> _GetOnlyNormalProperty[_T_Inst, _R_Get]: ...
@overload
def normal_property(
    *, fset: Callable[[_T_Inst, _T_SetVal], Any]
) -> _SetOnlyNormalProperty[_T_Inst, _T_SetVal]: ...
@overload
def normal_property(
    fget: Callable[[_T_Inst], _R_Get], fset: Callable[[_T_Inst, _T_SetVal], Any]
) -> _GetSetNormalProperty[_T_Inst, _R_Get, _T_SetVal]: ...

class _GetSetBoundNamedProperty(Generic[_T_Inst, _P_Get, _R_Get, _P_Set]):
    name: str
    fget: Callable[Concatenate[_T_Inst, _P_Get], _R_Get]
    fset: Callable[Concatenate[_T_Inst, _P_Set], Any]
    __doc__: str | None
    def __getitem__(self, index: Any, /) -> _R_Get: ...
    def __call__(self, *args: _P_Get.args, **kwargs: _P_Get.kwargs) -> _R_Get: ...
    def __setitem__(self, index: Any, value: Any, /) -> None: ...
    def __iter__(self) -> NoReturn: ...

class _GetSetNamedProperty(Generic[_T_Inst, _P_Get, _R_Get, _P_Set]):
    name: str
    fget: Callable[Concatenate[_T_Inst, _P_Get], _R_Get]
    fset: Callable[Concatenate[_T_Inst, _P_Set], Any]
    __doc__: str | None

    @overload
    def __get__(self, instance: None, owner: type[_T_Inst], /) -> Self: ...
    @overload
    def __get__(
        self, instance: _T_Inst, owner: type[_T_Inst] | None, /
    ) -> _GetSetBoundNamedProperty[_T_Inst, _P_Get, _R_Get, _P_Set]: ...
    def __set__(self, instance: _T_Inst, value: Any, /) -> NoReturn: ...

class _GetOnlyBoundNamedProperty(Generic[_T_Inst, _P_Get, _R_Get]):
    name: str
    fget: Callable[Concatenate[_T_Inst, _P_Get], _R_Get]
    __doc__: str | None
    def __getitem__(self, index: Any, /) -> _R_Get: ...
    def __call__(self, *args: _P_Get.args, **kwargs: _P_Get.kwargs) -> _R_Get: ...
    def __setitem__(self, index: Any, value: Any, /) -> NoReturn: ...
    def __iter__(self) -> NoReturn: ...

class _GetOnlyNamedProperty(Generic[_T_Inst, _P_Get, _R_Get]):
    name: str
    fget: Callable[Concatenate[_T_Inst, _P_Get], _R_Get]
    __doc__: str | None

    @overload
    def __get__(self, instance: None, owner: type[_T_Inst], /) -> Self: ...
    @overload
    def __get__(
        self, instance: _T_Inst, owner: type[_T_Inst] | None, /
    ) -> _GetOnlyBoundNamedProperty[_T_Inst, _P_Get, _R_Get]: ...
    def __set__(self, instance: _T_Inst, value: Any, /) -> NoReturn: ...

class _SetOnlyBoundNamedProperty(Generic[_T_Inst, _P_Set]):
    name: str
    fset: Callable[Concatenate[_T_Inst, _P_Set], Any]
    __doc__: str | None
    def __getitem__(self, index: Any, /) -> NoReturn: ...
    def __call__(self, *args: Any, **kwargs: Any) -> NoReturn: ...
    def __setitem__(self, index: Any, value: Any, /) -> None: ...
    def __iter__(self) -> NoReturn: ...

class _SetOnlyNamedProperty(Generic[_T_Inst, _P_Set]):
    name: str
    fset: Callable[Concatenate[_T_Inst, _P_Set], Any]
    __doc__: str | None

    @overload
    def __get__(self, instance: None, owner: type[_T_Inst], /) -> Self: ...
    @overload
    def __get__(
        self, instance: _T_Inst, owner: type[_T_Inst] | None, /
    ) -> _SetOnlyBoundNamedProperty[_T_Inst, _P_Set]: ...
    def __set__(self, instance: _T_Inst, value: Any, /) -> NoReturn: ...

@overload
def named_property(
    name: str, fget: Callable[Concatenate[_T_Inst, _P_Get], _R_Get]
) -> _GetOnlyNamedProperty[_T_Inst, _P_Get, _R_Get]: ...
@overload
def named_property(
    name: str, *, fset: Callable[Concatenate[_T_Inst, _P_Set], Any]
) -> _SetOnlyNamedProperty[_T_Inst, _P_Set]: ...
@overload
def named_property(
    name: str,
    fget: Callable[Concatenate[_T_Inst, _P_Get], _R_Get],
    fset: Callable[Concatenate[_T_Inst, _P_Set], Any],
) -> _GetSetNamedProperty[_T_Inst, _P_Get, _R_Get, _P_Set]: ...

# for dunder methods those what be patched to ComInterface by metaclasses.

class _Descriptor(Protocol[_T_Inst, _R_Get]):
    @overload
    def __get__(self, instance: None, owner: type[_T_Inst], /) -> Self: ...
    @overload
    def __get__(self, instance: _T_Inst, owner: type[_T_Inst] | None, /) -> _R_Get: ...

# `__len__` for objects with `Count`
@overload
def to_dunder_len(count: _Descriptor[_T_Inst, int]) -> Callable[[_T_Inst], int]: ...
@overload
def to_dunder_len(count: Any) -> Callable[..., NoReturn]: ...

# `__iter__` for objects with `_NewEnum`
_T_E = TypeVar("_T_E", infer_variance=True)

@overload
def to_dunder_iter(
    newenum: _Descriptor[_T_Inst, Iterator[_T_E]] | Callable[[_T_Inst], Iterator[_T_E]],
) -> Callable[[_T_Inst], Iterator[_T_E]]: ...
@overload
def to_dunder_iter(newenum: Any) -> Callable[..., NoReturn]: ...

# ... for objects with `Item`
# `__call__`
@overload
def to_dunder_call(
    item: _GetSetNamedProperty[_T_Inst, _P_Get, _R_Get, ...]
    | _GetOnlyNamedProperty[_T_Inst, _P_Get, _R_Get]
    | Callable[Concatenate[_T_Inst, _P_Get], _R_Get],
) -> Callable[Concatenate[_T_Inst, _P_Get], _R_Get]: ...
@overload
def to_dunder_call(item: Any) -> Callable[..., NoReturn]: ...

# `__getitem__`
@overload
def to_dunder_getitem(
    item: _GetSetNamedProperty[_T_Inst, _P_Get, _R_Get, ...]
    | _GetOnlyNamedProperty[_T_Inst, _P_Get, _R_Get]
    | Callable[Concatenate[_T_Inst, _P_Get], _R_Get],
) -> Callable[Concatenate[_T_Inst, _P_Get], _R_Get]: ...
@overload
def to_dunder_getitem(item: Any) -> Callable[..., NoReturn]: ...

# `__setitem__`
@overload
def to_dunder_setitem(
    item: _GetSetNamedProperty[_T_Inst, ..., Any, _P_Set]
    | _SetOnlyNamedProperty[_T_Inst, _P_Set],
) -> Callable[Concatenate[_T_Inst, _P_Set], Any]: ...
@overload
def to_dunder_setitem(item: Any) -> Callable[..., NoReturn]: ...

_PosParamFlagType: TypeAlias = tuple[int, str | None]
_OptParamFlagType: TypeAlias = tuple[int, str | None, Any]
ParamFlagType: TypeAlias = _PosParamFlagType | _OptParamFlagType
_ResArgSpecElmType: TypeAlias = tuple[list[str], type[_CDataType]]
_PosArgSpecElmType: TypeAlias = tuple[list[str], type[_CDataType], str]
_OptArgSpecElmType: TypeAlias = tuple[list[str], type[_CDataType], str, Any]
ArgSpecElmType: TypeAlias = _ResArgSpecElmType | _PosArgSpecElmType | _OptArgSpecElmType
