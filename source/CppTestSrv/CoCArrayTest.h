/*
 * CoCArrayTest.h - Component for fixed-size array record tests
 *
 * ICArrayTest passes StructCArrayTest, a record whose members are
 * fixed-size arrays of one, two and three dimensions, so that tests can
 * check that comtypes generates every dimension in the right order and
 * that the generated structure matches the native memory layout.
 */

#ifndef __CoCArrayTest_h__
#define __CoCArrayTest_h__

#include "Iface.h"
#include "CUnknown.h"

///////////////////////////////////////////////////////////
//
// Component for fixed-size array record tests
//
class CCArrayTest : public CUnknown,
                    public ICArrayTest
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

	// Interface ICArrayTest
	virtual HRESULT __stdcall GetRecord(StructCArrayTest* rec);
	virtual HRESULT __stdcall VerifyRecord(StructCArrayTest* rec,
	                                       VARIANT_BOOL* result);

	// Initialization
	virtual HRESULT Init();

	// Constructor
	CCArrayTest(IUnknown* pUnknownOuter);

	// Destructor
	~CCArrayTest();
};

#endif
