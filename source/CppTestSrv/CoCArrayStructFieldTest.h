/*
 * CoCArrayStructFieldTest.h - Component for fixed-size array record tests
 *
 * ICArrayStructFieldTest passes StructCArrayStructFieldTest, a record whose members are
 * fixed-size arrays of one, two and three dimensions, so that tests can
 * check that comtypes generates every dimension in the right order and
 * that the generated structure matches the native memory layout.
 */

#ifndef __CoCArrayStructFieldTest_h__
#define __CoCArrayStructFieldTest_h__

#include "Iface.h"
#include "CUnknown.h"

///////////////////////////////////////////////////////////
//
// Component for fixed-size array record tests
//
class CCArrayStructFieldTest : public CUnknown,
                               public ICArrayStructFieldTest
{
public:
	// Creation
	static HRESULT CreateInstance(IUnknown* pUnknownOuter,
	                              CUnknown** ppNewComponent);

private:
	// Declare the delegating IUnknown.
	DECLARE_IUNKNOWN

	// IUnknown
	virtual HRESULT __stdcall NondelegatingQueryInterface(const IID& iid,
	                                                      void** ppv);

	// Interface ICArrayStructFieldTest
	virtual HRESULT __stdcall GetRecord(StructCArrayStructFieldTest* rec);
	virtual HRESULT __stdcall VerifyRecord(
		StructCArrayStructFieldTest* rec, VARIANT_BOOL* result);

	// Initialization
	virtual HRESULT Init();

	// Constructor
	CCArrayStructFieldTest(IUnknown* pUnknownOuter);

	// Destructor
	~CCArrayStructFieldTest();
};

#endif
