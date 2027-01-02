#pragma once

#include "MdType.h"

#define INVOKE_TYPE			(aFlags & IT_BITMASK)
#define IS_INVOKE_SET		(aFlags & IT_SET)
#define IS_INVOKE_GET		(INVOKE_TYPE == IT_GET)
#define IS_INVOKE_CALL		(aFlags & IT_CALL)

#define INVOKE_NOT_HANDLED	CONDITION_FALSE

//
// ObjectBase - Common base class, implements reference counting.
//

class DECLSPEC_NOVTABLE ObjectBase : public IObjectComCompatible
{
protected:
	ULONG mRefCount;
#ifdef _WIN64
	// Used by Object, but defined here on (x64 builds only) to utilize the space
	// that would otherwise just be padding, due to alignment requirements.
	UINT mFlags; 
#endif
	
	virtual bool Delete()
	{
		delete this; // Derived classes MUST be instantiated with 'new' or override this function.
		return true; // See Release() for comments.
	}

public:
	ULONG STDMETHODCALLTYPE AddRef()
	{
		return ++mRefCount;
	}

	ULONG STDMETHODCALLTYPE Release()
	{
		if (mRefCount <= 1) // mRefCount == 0 is a special case used to handle circular references; see Object::Delete().
		{
			// If an object is implemented by script, it may need to run cleanup code before the object
			// is deleted.  This introduces the possibility that before it is deleted, the object ref
			// is copied to another variable (AddRef() is called).  To gracefully handle this, let
			// implementors decide when to delete and just decrement mRefCount if it doesn't happen.
			if (Delete())
				return 0; // Object was deleted, so cannot check or decrement --mRefCount.
			// If the object is implemented correctly, false was returned because:
			//  a) mRefCount > 1; e.g. __delete has "resurrected" the object by storing a reference.
			//  b) There are no more counted references to this object, but its lifetime is tied to
			//     another object, which can "resurrect" this one.  The other object must have some
			//     way to delete this one when appropriate, such as by calling AddRef() & Release().
			// Implementor has ensured Delete() returns false only if delete wasn't called (due to
			// remaining references to this), so we must assume mRefCount > 1.  If Delete() really
			// deletes the object and (erroneously) returns false, checking if mRefCount is still
			// 1 may be just as unsafe as decrementing mRefCount as per usual.
		}
		return --mRefCount;
	}

	ULONG RefCount() { return mRefCount; }

	ObjectBase() : mRefCount(1) {}

	// Declare a virtual destructor for correct 'delete this' behaviour in Delete(),
	// and because it is likely to be more convenient and reliable than overriding
	// Delete(), especially with a chain of derived types.
	virtual ~ObjectBase() {}

	bool IsOfType(Object *aPrototype) override;

	ResultType Invoke(IObject_Invoke_PARAMS_DECL);
};


//
// Helpers for IObject::Invoke implementations.
//

typedef BuiltInFunctionType ObjectCtor;
typedef void (IObject::*ObjectMethod)(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
struct ObjectMember
{
	LPTSTR name;
	ObjectMethod method;
	UCHAR id, invokeType, minParams, maxParams;
};

#define Object_Member(name, impl, id, invokeType, ...) \
	{ _T(#name), static_cast<ObjectMethod>(&impl), id, invokeType, __VA_ARGS__ }
#define Object_Method_(name, minP, maxP, impl, id) Object_Member(name, impl,   id,       IT_CALL, minP, maxP)
#define Object_Method(name, minP, maxP)            Object_Member(name, Invoke, M_##name, IT_CALL, minP, maxP)
#define Object_Method1(name, minP, maxP)           Object_Member(name, name,   0,        IT_CALL, minP, maxP)
#define Object_Property_get(name, ...)             Object_Member(name, Invoke, P_##name, IT_GET, __VA_ARGS__)
#define Object_Property_get_set(name, ...)         Object_Member(name, Invoke, P_##name, IT_SET, __VA_ARGS__)
#define MAXP_VARIADIC 255


struct ObjectMemberMd
{
	LPCTSTR name;
	void *method;
	UCHAR invokeType;
	MdType argtype[23];
};

struct ObjectMemberListType
{
	ObjectMember *duck = nullptr; // Duck-typed members.
	ObjectMemberMd *meta = nullptr; // Metadata-based members.
	int count = 0;
	ObjectMemberListType() {}
	ObjectMemberListType(ObjectMember* aList, int N) : duck(aList), count(N) {}
	ObjectMemberListType(ObjectMemberMd* aList, int N) : meta(aList), count(N) {}
	template<size_t N>
	ObjectMemberListType(ObjectMember(&aList)[N]) : duck(aList), count(N) {}
	template<size_t N>
	ObjectMemberListType(ObjectMemberMd(&aList)[N]) : meta(aList), count(N) {}
};


// Helper for predefined classes
typedef Object* (*NewObjectProc)(void*);
struct ClassFactoryDef
{
	void *call;
	UINT object_size;
	UCHAR min_params, max_params, is_variadic;
	bool is_bif;
	ClassFactoryDef(BuiltInFunctionType aCall, int aMin, int aMax, bool aVariadic = false) : call(aCall), min_params(aMin), max_params(aMax), is_variadic(aVariadic), is_bif(true) {}
	ClassFactoryDef(BuiltInFunctionType aCall = nullptr) : ClassFactoryDef(aCall, 1, 1, true) {}
	ClassFactoryDef(nullptr_t) : ClassFactoryDef((BuiltInFunctionType)nullptr) {}

	// Object size is inferred from the return type of the parameter,
	// so the return type must be the exact type this factory constructs.
	template<class T>
	ClassFactoryDef(T* (*New)(void*)) : call(New), object_size(sizeof(T)), min_params(1), max_params(1), is_variadic(true), is_bif(false) {}
};


//
// FlatVector - utility class.
//

template <typename T, typename index_t = ::size_t>
class FlatVector
{
	struct Data
	{
		index_t size;
		index_t length;
	};
	Data *data;
	
	struct OneT : public Data { char zero_buf[sizeof(T)]; }; // zero_buf guarantees zero-termination when used for strings (fixes an issue observed in debug mode).
	static OneT Empty;

	void FreeRange(index_t i, index_t count)
	{
		auto v = Value();
		for (auto j = i + count; i < j; ++i)
			v[i].~T();
	}

public:
	FlatVector<T, index_t>() { data = &Empty; }
	~FlatVector<T, index_t>() { Free(); }
	
	void Free()
	{
		if (data->size)
		{
			FreeRange(0, data->length);
			free(data);
			data = &Empty;
		}
	}

	bool SetCapacity(index_t new_size)
	{
		index_t length = data->length;
		ASSERT(new_size > 0 && new_size >= length);
		Data *d = data->size ? data : nullptr;
		if (  !(d = (Data *)realloc(d, new_size * sizeof(T) + sizeof(Data)))  )
			return false;
		data = d;
		data->size = new_size;
		data->length = length; // Only strictly necessary if NULL was passed to realloc.
		return true;
	}

	T *InsertUninitialized(index_t i, index_t count)
	{
		ASSERT(i >= 0 && i <= data->length && count + data->length <= data->size);
		auto p = Value() + i;
		if (i < data->length)
			memmove(p + count, p, (data->length - i) * sizeof(T));
		data->length += count;
		return p;
	}

	void Remove(index_t i, index_t count)
	{
		auto v = Value();
		ASSERT(i >= 0 && i + count <= data->length);
		FreeRange(i, count);
		memmove(v + i, v + i + count, (data->length - i - count) * sizeof(T));
		data->length -= count;
	}

	index_t &Length() { return data->length; }
	index_t Capacity() { return data->size; }
	T *Value() { return (T *)(data + 1); }
	operator T *() { return Value(); }
};

template <typename T, typename index_t>
typename FlatVector<T, index_t>::OneT FlatVector<T, index_t>::Empty;


//
// Property: Invoked when a derived object gets/sets the corresponding key.
//

class Property
{
	IObject *mGet = nullptr, *mSet = nullptr, *mCall = nullptr;

	void SetEtter(IObject *&aMemb, IObject *aFunc)
	{
		if (aFunc) aFunc->AddRef();
		if (aMemb) aMemb->Release();
		aMemb = aFunc;
	}

public:
	// Whether the property should be skipped by OwnProps two-param mode; i.e. because it requires parameters.
	// Should be false if MinParams is non-zero or undetermined.
	bool NoEnumGet = false;
	// Whether to invoke the getter without parameters first, then invoke the returned value with parameters.
	// Should be false if MaxParams is non-zero or undetermined, or IsVariadic is true.
	bool NoParamSet = false, NoParamGet = false;

	Property() {}
	~Property()
	{
		if (mGet)
			mGet->Release();
		if (mSet)
			mSet->Release();
		if (mCall)
			mCall->Release();
	}

	IObject *Getter() { return mGet; }
	IObject *Setter() { return mSet; }
	IObject *Method() { return mCall; }

	void SetGetter(IObject *aFunc) { SetEtter(mGet, aFunc); }
	void SetSetter(IObject *aFunc) { SetEtter(mSet, aFunc); }
	void SetMethod(IObject *aFunc) { SetEtter(mCall, aFunc); }
};


struct TypedProperty
{
	struct {
		MdType type = MdType::Void;
		UCHAR pack = 0;
		bool anonymous = false;
		bool exclude_from_new_args = false;
	};
	Object *class_object = nullptr;
	Object *pointed_proto = nullptr;
	size_t data_offset = 0;
	union {
		size_t object_offset = 0;
		TypedProperty *original_field;
	};
	TypedProperty *next_field = nullptr, *prev_field = nullptr;
	LPTSTR name = nullptr;
	~TypedProperty();
};


//
// Object - Scriptable associative array.
//

//#define ObjParseIntKey(s, endptr) Exp32or64(UorA(wcstol,strtol),UorA(_wcstoi64,_strtoi64))(s, endptr, 10) // Convert string to IntKeyType, setting errno = ERANGE if overflow occurs.
#define ObjParseIntKey(s, endptr) UorA(_wcstoi64,_strtoi64)(s, endptr, 10) // Convert string to IntKeyType, setting errno = ERANGE if overflow occurs.

struct DYNAPARM;
class Array;
class Map;

class Object : public ObjectBase
{
public:
	// The type of an array element index or count.
	// Use unsigned to avoid the need to check for negatives.
	typedef UINT index_t;

protected:
	typedef LPTSTR name_t;
	typedef FlatVector<TCHAR> String;

	struct Variant
	{
		union { // Which of its members is used depends on the value of symbol, below.
			__int64 n_int64;	// for SYM_INTEGER
			double n_double;	// for SYM_FLOAT
			IObject *object;	// for SYM_OBJECT
			String string;		// for SYM_STRING
			Property *prop;		// for SYM_DYNAMIC
			TypedProperty *tprop; // SYM_TYPED_FIELD
		};
		SymbolType symbol;
		// key_c contains the first character of key.s. This utilizes space that would
		// otherwise be unused due to 8-byte alignment. See FindField() for explanation.
		TCHAR key_c;
		bool enumerable;

		Variant() = delete;
		~Variant() { Free(); }

		void Minit(); // Perform minimum initialization.
		bool Assign(LPTSTR str, size_t len = -1, bool exact_size = false);
		void AssignEmptyString();
		void AssignMissing();
		bool Assign(ExprTokenType &val);
		bool Assign(ExprTokenType *val) { return Assign(*val); }
		bool InitCopy(Variant &val);
		void ReturnRef(ResultToken &result);
		void ReturnMove(ResultToken &result);
		void Free();
	
		inline void ToToken(ExprTokenType &aToken); // Used when we want the value as is, in a token.  Does not AddRef() or copy strings.
	};

	struct FieldType : Variant
	{
		name_t name;

		FieldType() = delete;
		~FieldType()
		{
			if (symbol == SYM_TYPED_FIELD)
				tprop->name = nullptr;
			free(name);
		}
	};

	enum class StructKind : UCHAR
	{
		None,
		Invalid,
		Struct,
		Union,
		Number,
		Ptr,
		Array
	};

	struct StructInfo
	{
		NewObjectProc ctor;
		size_t size;
		size_t align;
		size_t nested_object_size;
		size_t item_count;
		TypedProperty *first_field, *last_field;
		Object *pointed_class;
		Object *pointer_class;
		Map *array_class_map;
		UINT object_size;
		MdType native_type;
		UCHAR dllcall_type;
		bool is_unsigned;
		StructKind kind;

		bool IsPointerType() { return kind == StructKind::Ptr; }
		bool IsValidPropertyType() { return (UCHAR)kind >= (UCHAR)StructKind::Struct; }
		size_t SizeWhenNested() { return IsPointerType() ? sizeof(Object*) : object_size + nested_object_size + sizeof(void*); }
		template<typename T = void>
		T *DataSuffix(void *a) { return (T*)((char*)a + object_size + nested_object_size); }
	};

	ResultType GetEnumProp(UINT &aIndex, Var *aName, Var *aVal, int aVarCount);

#ifndef _WIN64
	// This is defined in ObjectBase on x64 builds to save space (due to alignment requirements).
	UINT mFlags;
#endif
	enum Flags : decltype(mFlags)
	{
		ClassPrototype			=   0x1,
		NativeClassPrototype	=   0x2,
		ObjectIsClass			=   0x4,
		DataIsSuffix			=  0x10,
		DataIsSuffixPtr			=  0x20,
		StructInfoClosed		=  0x40,
		NoCallDelete			= 0x100,
		CannotOwnProps			= 0x200,
		OuterIsSeparate			= 0x400,
		LastObjectFlag			= 0x400
	};

	Object *CloneTo(Object &aTo);
	Object(UINT aFlags) { mFlags = aFlags; }
	~Object();
	bool Delete() override;

private:
	Object *mBase = nullptr;
	FlatVector<FieldType, index_t> mFields;
	Object *mOuter = nullptr;

	FieldType *FindField(name_t name, index_t &insert_pos);
	FieldType *FindField(name_t name)
	{
		index_t insert_pos;
		return FindField(name, insert_pos);
	}
	
	FieldType *Insert(name_t name, index_t at);

	bool SetInternalCapacity(index_t new_capacity);
	bool Expand()
	// Expands mFields by at least one field.
	{
		return SetInternalCapacity(mFields.Capacity() ? mFields.Capacity() * 2 : 4);
	}
	
	StructInfo *GetStructInfo();
	StructInfo *CloseStructInfo();
	bool PrototypeHasFields() { ASSERT(mFlags & ClassPrototype);  return ((StructInfo*)(this + 1))->last_field != nullptr; }

protected:
	ResultType GetProperty(ResultToken &aResultToken, int aFlags, name_t aName, ExprTokenType &aThisToken, ExprTokenType *aParam[], int aParamCount);
	ResultType SetProperty(ResultToken &aResultToken, int aFlags, name_t aName, ExprTokenType &aThisToken, ExprTokenType *aParam[], int aParamCount);
	ResultType CallProperty(ResultToken &aResultToken, int aFlags, name_t aName, ExprTokenType &aThisToken, ExprTokenType *aParam[], int aParamCount);

	ResultType GetFieldValue(ResultToken &aResultToken, int aFlags, FieldType &aField, ExprTokenType &aThisToken);
	ResultType GetMethodValue(ResultToken &aResultToken, int aFlags, name_t aName, ExprTokenType &aThisToken);

	Object *GetThisForTypedValue(ResultToken &aResultToken, int aFlags, name_t aName, ExprTokenType &aThisToken);
	ResultType GetTypedValue(ResultToken &aResultToken, int aFlags, TypedProperty &aProp);
	ResultType SetTypedValue(ResultToken &aResultToken, int aFlags, TypedProperty &aProp, ExprTokenType &aValue);
	ResultType GetBoxedPointer(ResultToken &aResultToken, UINT_PTR aPtr, Object *aPrototype, size_t aNestOffset);
	ResultType SetBoxedPointer(ResultToken &aResultToken, ExprTokenType &aValue, UINT_PTR &aPtr, Object *aPrototype, size_t aNestOffset, Object *aPointerClass);

	ResultType CallEtter(ResultToken &aResultToken, int aFlags, IObject *aEtter, ExprTokenType &aThisToken, ExprTokenType *aParam[], int aParamCount);
	ResultType CallAsMethod(ExprTokenType &aFunc, ResultToken &aResultToken, ExprTokenType &aThisToken, ExprTokenType *aParam[], int aParamCount);
	
	ResultType CallMeta(LPTSTR aName, ResultToken &aResultToken, ExprTokenType &aThisToken, ExprTokenType *aParam[], int aParamCount);
	ResultType CallMetaVarg(int aFlags, LPTSTR aName, ResultToken &aResultToken, ExprTokenType &aThisToken, ExprTokenType *aParam[], int aParamCount);
	void CallMetaDelete();
	ResultType NestedNew(ResultToken &aResultToken, UINT_PTR aPtr, Object *aBase);
	ResultType NestedSparseInit(ResultToken& aResultToken, TypedProperty& aProp, UINT_PTR aPtr);
	ResultType CArrayNew(ResultToken &aResultToken, StructInfo *si);
	void CArrayGetItemInfo(TypedProperty &aProp, size_t &aItemCount, size_t &aItemDataSize, size_t &aItemObjectSize);

	static Object *Create(Object *aBase, StructInfo &si, UINT aFlags = DataIsSuffix);
	static Object *Create(Object *aBase, StructInfo &si, UINT aFlags, size_t suffix);
	
public:

	void *operator new(size_t aObjectSize);
	void *operator new(size_t aObjectSize, size_t aAdditional);
	void operator delete(void *p);
	void operator delete(void *p, size_t);

	Object() { mFlags = 0; }
	static Object *Create();
	static Object *Create(ExprTokenType *aParam[], int aParamCount, ResultToken *apResultToken = nullptr);
	static Object *CreateStructPtr(Object *aBase, UINT_PTR aPtr, bool aCallDelete = false);
	static Object *CreateStructCopyNoDelete(Object *aBase, UINT_PTR aPtr);
	static ResultType CreateStruct(ResultToken &aResultToken, Object *aBase, ExprTokenType *aParam[] = nullptr, int aParamCount = 0);
	static void NewInstance(ResultToken &aResultToken, ExprTokenType *aParam[], int aParamCount);
	
	static bool IsCArrayOf(IObject *aCandidate, Object *aPrototype);

	static ResultType ApplyParams(ResultToken &aThisResultToken, int aFlags, ExprTokenType *aParam[], int aParamCount);

	ResultType Initialize(ResultToken &aResultToken, ExprTokenType *aParam[], int aParamCount);
	ResultType CallInitNew(ResultToken &aResultToken, ExprTokenType *aParam[], int aParamCount);
	ResultType CallNew(ResultToken &aResultToken, ExprTokenType *aParam[], int aParamCount, ExprTokenType &aThisToken);

	void KeepAlive(Object *aObject)
	{
		ASSERT(!mOuter);
		mOuter = aObject;
		aObject->AddRef();
		mFlags |= OuterIsSeparate;
	}

	class PropEnum;

	bool HasProp(name_t aName);
	bool HasMethod(name_t aName);
	IObject *GetMethod(name_t name);

	bool CanOwnProps() { return (mFlags & CannotOwnProps) == 0; }
	bool HasOwnProps() { return mFields.Length(); }
	bool HasOwnProp(name_t aName)
	{
		return FindField(aName) != nullptr;
	}

	enum class PropType
	{
		None = 0,
		Value,
		Object,
		Typed,
		Dynamic,
		DynamicWithMethod
	};
	PropType GetOwnPropType(name_t aName)
	{
		auto field = FindField(aName);
		if (!field)
			return PropType::None;
		switch (field->symbol)
		{
		case SYM_OBJECT:
			return PropType::Object;
		case SYM_DYNAMIC:
			// Current callers don't care whether there's a Setter or Getter, so those aren't checked.
			return field->prop->Method() ? PropType::DynamicWithMethod : PropType::Dynamic;
		default:
			return PropType::Value;
		case SYM_TYPED_FIELD: return PropType::Typed;
		}
	}

	bool GetOwnProp(ExprTokenType &aToken, name_t aName)
	{
		auto field = FindField(aName);
		if (!field)
			return false;
		field->ToToken(aToken);
		return true;
	}
	
	LPTSTR GetOwnPropString(name_t aName)
	{
		auto field = FindField(aName);
		if (!field || field->symbol != SYM_STRING)
			return nullptr;
		return field->string.Value();
	}

	__int64 GetOwnPropInt64(name_t aName)
	{
		auto field = FindField(aName);
		if (!field)
			return 0;
		switch (field->symbol)
		{
		case SYM_INTEGER: return field->n_int64;
		case SYM_FLOAT: return (__int64)field->n_double;
		case SYM_STRING: return ATOI(field->string);
		}
		return 0;
	}
	
	IObject *GetOwnPropObj(name_t aName)
	{
		auto field = FindField(aName);
		return field && field->symbol == SYM_OBJECT ? field->object : nullptr;
	}
	
	IObject *GetOwnPropMethod(name_t name)
	{
		auto field = FindField(name);
		return field && field->symbol == SYM_DYNAMIC ? field->prop->Method() : nullptr;
	}

	IObject *GetOwnPropGetter(name_t name)
	{
		auto field = FindField(name);
		return field && field->symbol == SYM_DYNAMIC ? field->prop->Getter() : nullptr;
	}

	bool SetOwnProp(name_t aName, ExprTokenType &aValue, bool aEnumerable = true)
	{
		index_t insert_pos;
		auto field = FindField(aName, insert_pos);
		if (!field && !(field = Insert(aName, insert_pos)))
			return false;
		field->enumerable = aEnumerable;
		return field->Assign(aValue);
	}

	bool SetOwnProp(name_t aName, __int64 aValue) { return SetOwnProp(aName, ExprTokenType(aValue)); }
	bool SetOwnProp(name_t aName, IObject *aValue) { return SetOwnProp(aName, ExprTokenType(aValue)); }
	bool SetOwnProp(name_t aName, LPCTSTR aValue) { return SetOwnProp(aName, ExprTokenType(const_cast<LPTSTR>(aValue))); }

	void DeleteOwnProp(name_t aName)
	{
		auto field = FindField(aName);
		if (field)
			mFields.Remove((index_t)(field - mFields), 1);
	}
	
	Property *DefineProperty(name_t aName, bool aEnumerable = true);
	TypedProperty *NewTypedProperty();
	TypedProperty *DefineTypedProperty(name_t aName, bool aEnumerable = true);
	FResult DefineTypedProperty(name_t aName, Object *aClass, UCHAR aPack, ExprTokenType &aOffset, bool aEnumerable = true);
	static bool IsValidStructPack(__int64 aPack);
	bool DefineMethod(name_t aName, IObject *aFunc);
	void DefineClass(name_t aName, Object *aClass, bool aIsAlreadyConstructed = false);
	
	static void CreatePtrClass(ResultToken &aResultToken, ExprTokenType &aToClass);
	static Object *CreatePtrClass(Object *sc, Object *sp, StructInfo *spsi);
	static void CreateCArrayClass(ResultToken &aResultToken, ExprTokenType &aOfClass, size_t aCount);

	bool HasData() { return mFlags & (DataIsSuffix | DataIsSuffixPtr); }
	UINT_PTR DataPtr();
	UINT_PTR StructSize();
	UINT_PTR LockStructSize() { return CloseStructInfo()->size; }

	bool GetStructArgInfo(DYNAPARM &aType, Object *&aPointedClass);
	bool GetNumGetArgInfo(size_t &aSize, BOOL &aIsInt, BOOL &aIsSigned);
	bool GetStructCallbackArgInfo(MdType &aType, Object *&aStructProto);
	ClassKeyword GetStructKeyword();

	bool CanSetBase(); // Can Base be changed for this Object?
	bool CanSetBase(Object *aNewBase); // Is aNewBase a valid Base for this Object?
	ResultType SetBase(Object *aNewBase, ResultToken &aResultToken);
	void SetBase(Object *aNewBase)
	{ 
		if (aNewBase)
			aNewBase->AddRef();
		if (mBase)
			mBase->Release();
		mBase = aNewBase;
	}

	bool CanConstruct() { return CloseStructInfo()->ctor != nullptr; }

	bool IsClassPrototype() { return mFlags & ClassPrototype; }
	bool IsNativeClassPrototype() { return mFlags & NativeClassPrototype; }

	Object *GetNativeBase();
	Object *Base() 
	{
		return mBase; // Callers only want to call Invoke(), so no AddRef is done.
	}

	LPTSTR Type() override;
	bool IsOfType(Object *aPrototype) override;
	bool IsDerivedFrom(IObject *aBase); // Always false for non-Object objects, but IObject* allows dynamic_cast to be avoided.

	Object *ClassGetPrototype() { return (mFlags & ObjectIsClass) ? *(Object**)(this + 1) : nullptr; }
	Object *ClassGetPrototypeBackwardCompatible();
	void DefinePrototypeGetter();

	void EndClassDefinition();
	void RemoveMissingProperties();
	
	ResultType Invoke(IObject_Invoke_PARAMS_DECL);

	static ObjectMember sMembers[];
	static ObjectMember sErrorMembers[], sOSErrorMembers[];
	static Object *sPrototype, *sClass, *sClassPrototype;
	static IObject *sObjectCall;
	
	static ObjectMember sStructMembers[], sPtrMembers[], sCArrayMembers[];
	static Object *sStructClass, *sStructPrototype, *sPtrClass, *sPtrPrototype, *sCArrayClass, *sCArrayPrototype, *sUnionClass, *sUnionPrototype;
	static Object *sPrimitiveClass[(int)MdType::LastSupportedPropertyType];

	static void CreateRootPrototypes();
	static Object *CreateClass(Object *aPrototype, Object *aBase = Object::sClassPrototype);
	static Object *CreatePrototype(LPTSTR aClassName, Object *aBase = nullptr);
	static Object *CreatePrototype(LPTSTR aClassName, Object *aBase, ObjectMember aMember[], int aMemberCount);
	static Object *CreatePrototype(LPTSTR aClassName, Object *aBase, ObjectMemberMd aMember[], int aMemberCount);
	static Object *CreatePrototype(LPTSTR aClassName, Object *aBase, ObjectMemberListType aMember);
	static Object *DefineMembers(Object *aObject, LPTSTR aClassName, ObjectMember aMember[], int aMemberCount);
	static Object *DefineMetadataMembers(Object *obj, LPCTSTR aClassName, ObjectMemberMd aMember[], int aMemberCount);
	static Object *CreateClass(LPTSTR aClassName, Object *aBase, Object *aPrototype, ClassFactoryDef aFactory);

	void CallBuiltin(int aID, ResultToken &aResultToken, ExprTokenType *aParam[], int aParamCount);

	// Only available as functions:
	void GetCapacity(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void SetCapacity(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void PropCount(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	FResult SetDataPtr(UINT_PTR aPtr);
	FResult GetDataPtr(UINT_PTR &aPtr);

	// Methods and functions:
	void DeleteProp(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void DefineProp(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void GetOwnPropDesc(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void HasOwnProp(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void OwnProps(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void Clone(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void __Ref(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);

	enum { M_Error__New, M_OSError__New };
	void Error__New(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void Error_Show(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);

	enum { M_Struct_Ptr, M_Struct_Size, M_CArray_Length };
	void StructNew(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	bool StructNewSub(ResultToken &aResultToken, Object *aProto, int &aIndex, ExprTokenType *aParam[], int aParamCount);
	void StructGet(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void StructPtrInvoke(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void CArrayItem(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);

	// For pseudo-objects:
	static Object *sAnyPrototype, *sPrimitivePrototype, *sStringPrototype
		, *sNumberPrototype, *sIntegerPrototype, *sFloatPrototype;
	static Object *sVarRefPrototype;

	// For COM object wrappers:
	static Object *sComObjectPrototype, *sComValuePrototype, *sComArrayPrototype, *sComRefPrototype;

	static Object *ValueBase(ExprTokenType &aValue);
	static bool HasBase(ExprTokenType &aValue, IObject *aBase);

	static LPTSTR sMetaFuncName[];

#ifdef CONFIG_DEBUGGER
	void DebugWriteProperty(IDebugProperties *, int aPage, int aPageSize, int aMaxDepth);
	friend class Debugger;
#endif
};


// This has some overlap with BoundFunc, but is separate since we don't want the extra Func members.
class PropRef : public ObjectBase
{
	IObject *mThat;
	LPTSTR mMember;

public:
	static Object *sPrototype;
	static ObjectMember sMembers[];

	PropRef(IObject *that, LPTSTR member) : mThat(that), mMember(member) {}

	~PropRef()
	{
		mThat->Release();
		free(mMember);
	}

	IObject_Type_Impl("PropRef");
	Object *Base() { return sPrototype; }

	void __Value(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
};


//
// Array
//

class Array : public Object
{
private:
	Variant *mItem = nullptr;
	index_t mLength = 0, mCapacity = 0;

	ResultType SetCapacity(index_t aNewCapacity);
	ResultType EnsureCapacity(index_t aRequired);

	index_t ParamToZeroIndex(ExprTokenType &aParam);

public:
	enum : index_t
	{
		BadIndex = UINT_MAX, // Always >= mLength.
		BadIndexType = UINT_MAX - 1,
		MaxIndex = INT_MAX // This would need 32GB RAM just for mItem, assuming 16 bytes per element.  Not exceeding INT_MAX might avoid some issues.
	};

	index_t Length() { return mLength; }
	index_t Capacity() { return mCapacity; }
	
	ResultType SetLength(index_t aNewLength);

	template<typename TokenT>
	ResultType InsertAt(index_t aIndex, TokenT aValue[], index_t aCount);
	void       RemoveAt(index_t aIndex, index_t aCount);

	bool Append(ExprTokenType &aValue);
	bool Append(LPCTSTR aValue, size_t aValueLength = -1) { return Append(const_cast<LPTSTR>(aValue), aValueLength); }
	bool Append(LPTSTR aValue, size_t aValueLength = -1) { return Append(ExprTokenType(aValue, aValueLength)); }
	bool Append(__int64 aValue) { return Append(ExprTokenType(aValue)); }

	Array *Clone();

	bool ItemToToken(index_t aIndex, ExprTokenType &aToken);
	ResultType GetEnumItem(UINT &aIndex, Var *, Var *, int);

	Array() {}
	~Array();
	static Array *Create(ExprTokenType *aValue[] = nullptr, index_t aCount = 0);
	static Array *FromArgV(LPTSTR *aArgV, int aArgC);
	static Array *FromEnumerable(ExprTokenType &aEnum);
	ResultType ToStrings(LPTSTR *aStrings, int &aStringCount, int aStringsMax);
	void ToParams(ExprTokenType *token, ExprTokenType **param_list, ExprTokenType **aParam, int aParamCount);

	enum MemberID
	{
		P___Item,
		M_Get,
		P_Length,
		P_Capacity,
		M_InsertAt,
		M_Push,
		M_RemoveAt,
		M_Pop,
		M_Has,
		M_Delete,
		M_Clone,
		M___Enum
	};
	static ObjectMember sMembers[];
	static Object *sPrototype;
	void Invoke(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
};


//
// Map
//

class Map : public Object
{
	union Key // Which of its members is used depends on the field's position in the mItem array.
	{
		LPTSTR s;
		IntKeyType i;
		IObject *p;
	};
	struct Pair : Variant
	{
		Key key;

		Pair() = delete;
		~Pair() = delete;
	};

	enum MapOption : decltype(mFlags)
	{
		MapCaseless = LastObjectFlag << 1,
		MapUseLocale = MapCaseless << 1
	};

	Pair *mItem = nullptr;
	index_t mCount = 0, mCapacity = 0;

	// Holds the index of the first key of a given type within mItem.  Must be in the order: int, object, string.
	// Compared to storing the key-type with each key-value pair, this approach saves 4 bytes per key (excluding
	// the 8 bytes taken by the two fields below) and speeds up lookups since only the section within mItem
	// with the appropriate type of key needs to be searched (and no need to check the type of each key).
	// mKeyOffsetObject should be set to mKeyOffsetInt + the number of int keys.
	// mKeyOffsetString should be set to mKeyOffsetObject + the number of object keys.
	// mKeyOffsetObject-1, mKeyOffsetString-1 and mFieldCount-1 indicate the last index of each prior type.
	static const index_t mKeyOffsetInt = 0;
	index_t mKeyOffsetObject = 0, mKeyOffsetString = 0;

	void Clear();
	~Map()
	{
		Clear();
		free(mItem);
	}
	 
	Pair *FindItem(LPTSTR val, index_t left, index_t right, index_t &insert_pos);
	Pair *FindItem(IntKeyType val, index_t left, index_t right, index_t &insert_pos);
	Pair *FindItem(SymbolType key_type, Key key, index_t &insert_pos);	
	Pair *FindItem(ExprTokenType &key_token, LPTSTR aBuf, SymbolType &key_type, Key &key, index_t &insert_pos);

	void ConvertKey(ExprTokenType &key_token, LPTSTR buf, SymbolType &key_type, Key &key);

	Pair *Insert(SymbolType key_type, Key key, index_t at);

	bool SetInternalCapacity(index_t new_capacity);
	
	// Expands mItem by at least one field.
	bool Expand()
	{
		return SetInternalCapacity(mCapacity ? mCapacity * 2 : 4);
	}

	Map *CloneTo(Map &aTo);

	ResultType GetEnumItem(UINT &aIndex, Var *, Var *, int);

public:
	Map() {}
	static Map *Create();

	bool HasItem(ExprTokenType &aKey)
	{
		return GetItem(ExprTokenType(), aKey); // Conserves code size vs. calling FindItem() directly and is unlikely to perform worse.
	}

	bool GetItem(ExprTokenType &aToken, ExprTokenType &aKey)
	{
		index_t insert_pos;
		TCHAR buf[MAX_NUMBER_SIZE];
		SymbolType key_type;
		Key key;
		auto item = FindItem(aKey, buf, key_type, key, insert_pos);
		if (!item)
			return false;
		item->ToToken(aToken);
		return true;
	}

	bool GetItem(ExprTokenType &aToken, LPTSTR aKey)
	{
		ExprTokenType key;
		key.symbol = SYM_STRING;
		key.marker = aKey;
		return GetItem(aToken, key);
	}

	bool SetItem(ExprTokenType &aKey, ExprTokenType &aValue)
	{
		index_t insert_pos;
		TCHAR buf[MAX_NUMBER_SIZE];
		SymbolType key_type;
		Key key;
		auto item = FindItem(aKey, buf, key_type, key, insert_pos);
		if (!item && !(item = Insert(key_type, key, insert_pos))) // Relies on short-circuit boolean evaluation.
			return false;
		return item->Assign(aValue);
	}

	bool SetItem(ExprTokenType &aKey, IObject *aValue)
	{
		return SetItem(aKey, ExprTokenType(aValue));
	}

	ResultType ValidateKey(ResultToken &aResultToken, ExprTokenType &aKey);
	ResultType SetItem(ResultToken &aResultToken, ExprTokenType &aKey, ExprTokenType &aValue);
	ResultType SetItems(ResultToken &aResultToken, ExprTokenType *aParam[], int aParamCount);

	// Methods callable by script.
	void __Item(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void Set(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void Capacity(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void Count(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void CaseSense(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void Clear(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void Delete(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void __Enum(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void Has(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	void Clone(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);

	static ObjectMember sMembers[];
	static Object *sPrototype;
};


//
// RegExMatchObject:  Returned by RegExMatch via UnquotedOutputVar.
//
class RegExMatchObject : public Object
{
	LPTSTR mHaystack;
	int mHaystackStart;
	int *mOffset;
	LPTSTR *mPatternName;
	int mPatternCount;
	LPTSTR mMark;

	ResultType GetEnumItem(UINT &aIndex, Var *, Var *, int);

	RegExMatchObject() : mHaystack(NULL), mOffset(NULL), mPatternName(NULL), mPatternCount(0), mMark(NULL) {}
	
	~RegExMatchObject()
	{
		if (mHaystack)
			free(mHaystack);
		if (mOffset)
			free(mOffset);
		if (mPatternName)
		{
			// Free the strings:
			for (int p = 1; p < mPatternCount; ++p) // Start at 1 since 0 never has a name.
				if (mPatternName[p])
					free(mPatternName[p]);
			// Free the array:
			free(mPatternName);
		}
		if (mMark)
			free(mMark);
	}

public:
	static ResultType Create(LPCTSTR aHaystack, int *aOffset, LPCTSTR *aPatternName
		, int aPatternCount, int aCapturedPatternCount, LPCTSTR aMark, IObject *&aNewObject);
	
	enum MemberID
	{
		M___Get,
		M_Value,
		M_Pos,
		M_Len,
		M_Name,
		M_Count,
		M_Mark,
		M___Enum
	};
	static ObjectMember sMembers[];
	static Object *sPrototype;
	void Invoke(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
};


//
// Buffer
//

class BufferObject : public Object
{
private:
	static void *getVTable()
	{
		BufferObject sBuffer(0, 0);
		return *(void **)&sBuffer;
	}

protected:
	void *mData;
	size_t mSize;

public:
	void *Data() { return mData; }
	size_t Size() { return mSize; }
	ResultType Resize(size_t aNewSize);

	BufferObject(void *aData = nullptr, size_t aSize = 0) : mData(aData), mSize(aSize) {}
	~BufferObject() { free(mData); }

	enum MemberID
	{
		P_Ptr,
		P_Size,
		M___New = P_Size,
	};
	static ObjectMember sMembers[];
	static Object *sPrototype;
	static BufferObject *Create(void *aData = nullptr, size_t aSize = 0);
	void Invoke(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);

	static void *sVTable;
	static bool IsInstanceExact(IObject *aObj) { return *(void **)aObj == sVTable; } // Benchmarked a little faster than aObj->IsOfType(BufferObject::sPrototype);
};


//
// ClipboardAll: Represents a blob of clipboard data (all formats retrieved from clipboard).
//

class ClipboardAll : public BufferObject
{
public:
	ClipboardAll() : BufferObject() {}
	static ObjectMember sMembers[];
	static Object *sPrototype;
	void __New(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
};



void DefineComPrototypeMembers();
void DefineFileClass();



namespace ErrorPrototype
{
	extern Object *Error, *Memory, *Type, *Value, *OS, *ZeroDivision;
	extern Object *Target, *Unset, *Member, *Property, *Method, *Index, *UnsetItem;
	extern Object *Timeout;
}



ResultType GetEnumerator(IObject *&aEnumerator, ExprTokenType &aEnumerable, int aVarCount, bool aDisplayError);
ResultType CallEnumerator(IObject *aEnumerator, ExprTokenType *aParam[], int aParamCount, bool aDisplayError);


struct NestedClassInfo
{
	Object *class_object;
	bool constructed;
};
BIF_DECL(Class_Prototype);
BIF_DECL(Class_GetNestedClass);
BIF_DECL(Class_CallNestedClass);
BIF_DECL(Class_New);

BIF_DECL(Any___Init);

BIF_DECL(PropRef_Call);
