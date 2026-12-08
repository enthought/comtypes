/*
 * CoCArrayStructFieldTest.cpp - Component for fixed-size array record tests
 *
 * See CoCArrayStructFieldTest.h for the purpose of this test double.
 */

#include <objbase.h>
#include <string.h>

#include "Iface.h"
#include "Util.h"
#include "CUnknown.h"
#include "CFactory.h" // Needed for module handle
#include "CoCArrayStructFieldTest.h"

static inline void trace(const char* msg)
	{ Util::Trace("CoCArrayStructFieldTest", msg, S_OK); }

// Array lengths, as declared for StructCArrayStructFieldTest in SERVER.IDL.
static const int DIM1D = 5;
static const int DIM2D_0 = 4, DIM2D_1 = 3;
static const int DIM3D_0 = 2, DIM3D_1 = 3, DIM3D_2 = 4;

// Expected element values, distinct for every element and dimension.
static inline LONG Value1d(int i)
	{ return 100 + i; }
static inline DOUBLE Value2d(int i, int j)
	{ return i * 10 + j + 0.5; }
static inline SHORT Value3d(int i, int j, int k)
	{ return static_cast<SHORT>(-(i * 100 + j * 10 + k)); }

///////////////////////////////////////////////////////////
//
// CCArrayStructFieldTest - Implementation
//

CCArrayStructFieldTest::CCArrayStructFieldTest(IUnknown* pUnknownOuter)
	: CUnknown(pUnknownOuter)
{
	// Empty
}

CCArrayStructFieldTest::~CCArrayStructFieldTest()
{
	trace("Destroy self.");
}

HRESULT CCArrayStructFieldTest::CreateInstance(IUnknown* pUnknownOuter,
                                               CUnknown** ppNewComponent)
{
	if (pUnknownOuter != NULL)
	{
		// Don't allow aggregation.
		return CLASS_E_NOAGGREGATION;
	}

	*ppNewComponent = new CCArrayStructFieldTest(pUnknownOuter);
	return S_OK;
}

HRESULT __stdcall CCArrayStructFieldTest::NondelegatingQueryInterface(
	const IID& iid, void** ppv)
{
	if (iid == IID_ICArrayStructFieldTest)
	{
		return FinishQI(static_cast<ICArrayStructFieldTest*>(this), ppv);
	}
	return CUnknown::NondelegatingQueryInterface(iid, ppv);
}

HRESULT CCArrayStructFieldTest::Init()
{
	// This interface is not a dual interface, so no type information is
	// needed.
	return S_OK;
}

///////////////////////////////////////////////////////////
//
// Interface ICArrayStructFieldTest - Implementation
//

HRESULT __stdcall CCArrayStructFieldTest::GetRecord(StructCArrayStructFieldTest* rec)
{
	trace("GetRecord called");
	if (rec == NULL)
	{
		return E_POINTER;
	}
	memset(rec, 0, sizeof(StructCArrayStructFieldTest));

	for (int i = 0; i < DIM1D; ++i)
	{
		rec->values1d[i] = Value1d(i);
	}
	for (int i = 0; i < DIM2D_0; ++i)
	{
		for (int j = 0; j < DIM2D_1; ++j)
		{
			rec->values2d[i][j] = Value2d(i, j);
		}
	}
	for (int i = 0; i < DIM3D_0; ++i)
	{
		for (int j = 0; j < DIM3D_1; ++j)
		{
			for (int k = 0; k < DIM3D_2; ++k)
			{
				rec->values3d[i][j][k] = Value3d(i, j, k);
			}
		}
	}
	return S_OK;
}

HRESULT __stdcall CCArrayStructFieldTest::VerifyRecord(
	StructCArrayStructFieldTest* rec, VARIANT_BOOL* result)
{
	trace("VerifyRecord called");
	if (rec == NULL || result == NULL)
	{
		return E_POINTER;
	}
	*result = VARIANT_FALSE;

	for (int i = 0; i < DIM1D; ++i)
	{
		if (rec->values1d[i] != Value1d(i))
		{
			return S_OK;
		}
	}
	for (int i = 0; i < DIM2D_0; ++i)
	{
		for (int j = 0; j < DIM2D_1; ++j)
		{
			if (rec->values2d[i][j] != Value2d(i, j))
			{
				return S_OK;
			}
		}
	}
	for (int i = 0; i < DIM3D_0; ++i)
	{
		for (int j = 0; j < DIM3D_1; ++j)
		{
			for (int k = 0; k < DIM3D_2; ++k)
			{
				if (rec->values3d[i][j][k] != Value3d(i, j, k))
				{
					return S_OK;
				}
			}
		}
	}
	*result = VARIANT_TRUE;
	return S_OK;
}
