#pragma once


enum class ExecutionPhase : UCHAR
{
	Unspecified,
	Lazy,
	None,
	Started
};


struct ScriptImport
{
	LPTSTR names = nullptr, mod_path = nullptr, mod_name = nullptr, var_name = nullptr;
	ScriptModule *mod = nullptr;
	ScriptImport *next = nullptr; // Linked list of all imports in definition order.
	ScriptImport *prev = nullptr; // Linked list of all imports in this or an outer scope, in reverse definition order.
	UserFunc *scope = nullptr;
	ScriptModule *into_module = nullptr, *file_module = nullptr;
	LineNumberType line_number = 0;
	FileIndexType file_index = 0;
	bool wildcard = false;
	bool is_export = false;
	ExecutionPhase execution = ExecutionPhase::Unspecified;

	ScriptImport() {}
	ScriptImport(ScriptModule *aMod) : mod(aMod), names(_T("*")), wildcard(true) {}

	void *operator new(size_t aBytes) {return SimpleHeap::Alloc(aBytes);}
	void *operator new[](size_t aBytes) {return SimpleHeap::Alloc(aBytes);}
	void operator delete(void *aPtr) {}
	void operator delete[](void *aPtr) {}
};


class ScriptModule : public ObjectBase
{
public:
	LPCTSTR mName = nullptr;
	Line *mFirstLine = nullptr, *mLastLine = nullptr;
	Label *mFirstLabel = nullptr, *mLastLabel = nullptr;
	ScriptImport *mLastGlobalImport = nullptr;
	ScriptModule *mNext = nullptr;
	VarList mVars;
	UnresolvedBaseClass *mUnresolvedBaseClass = nullptr;
	FileIndexType *mFiles = nullptr, mFilesCount = 0, mFilesCountMax = 0;
	LineNumberType mDirectiveLineNumber = 0;
	FileIndexType mFileIndex = 0;
	FileIndexType mDirectiveFileIndex = INVALID_FILE_INDEX;
	ExecutionPhase mExecution = ExecutionPhase::Unspecified;
	bool mIsFileModule = false;
	bool mIsBuiltinModule = false;
	bool mHasWildcardExports = false;
	bool mBackCompatMode = true; // Compatibility mode for module startup code.  true = requires v2.0, false = requires v2.1
	bool mBackCompatModeWasSet = false;
	UCHAR mStructPack = 0; // Preserves the top-level #StructPack for closing/reopening the module.

	HotkeyDirectives mHK; // Settings from hotkey directives parsed within this module; only mDefaultModule.mHK is used at runtime.

	// #Warn settings
	WarnMode Warn_LocalSameAsGlobal = WARNMODE_OFF;
	WarnMode Warn_Unreachable = WARNMODE_ON;
	WarnMode Warn_VarUnset = WARNMODE_ON;

	bool IsFileModule() const { return mIsFileModule; }
	bool IsFileMain(FileIndexType aFile) const { return mIsFileModule ? mFileIndex == aFile : mDirectiveFileIndex == aFile; }

	bool HasFileIndex(FileIndexType aFile);
	ResultType AddFileIndex(FileIndexType aFile);

	IObject *FindGlobalObject(LPCTSTR aName);
	Var *FindImportedVar(LPCTSTR aName, bool aForceAlias = false);
	Var *FindImportableVar(LPCTSTR aName, bool aAllowCreate = false);
	Var *AddNewImportVar(LPTSTR aVarName, Var *aAliasFor, ScriptImport &aImp);

	ScriptModule() {}
	ScriptModule(LPCTSTR aName, bool aIsFileModule)
		: mName(aName), mIsFileModule(aIsFileModule) {}

	void *operator new(size_t aBytes) {return SimpleHeap::Alloc(aBytes);}
	void *operator new[](size_t aBytes) {return SimpleHeap::Alloc(aBytes);}
	void operator delete(void *aPtr) {}
	void operator delete[](void *aPtr) {}

	IObject_Type_Impl("Module");
	ResultType Invoke(IObject_Invoke_PARAMS_DECL) override;
	void __Ref(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount);
	Object *Base() override { return sPrototype; }
	static Object *sPrototype;
	static ObjectMember sMembers[];
};

typedef ScriptItemList<ScriptModule, 16> ScriptModuleList;
