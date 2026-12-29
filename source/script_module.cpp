#include "stdafx.h"
#include "script.h"
#include "globaldata.h"


Object *ScriptModule::sPrototype;


ResultType ScriptModule::Invoke(IObject_Invoke_PARAMS_DECL)
{
	Var *var = aName ? FindImportableVar(aName) : nullptr;
	if (!var)
		return ObjectBase::Invoke(IObject_Invoke_PARAMS);

	if (IS_INVOKE_SET && aParamCount == 1)
		return var->Assign(*aParam[0]);

	if (var->IsUninitialized())
	{
		if (var->CanSelfInitialize()) // Uninitialized class or import.
		{
			auto result = var->SelfInitialize();
			if (result == FAIL || result == EARLY_EXIT)
				return result;
		}
		if (var->IsUninitialized())
			return g_script.VarUnsetError(var);
	}

	var->Get(aResultToken);
	if (aResultToken.Exited() || aParamCount == 0 && IS_INVOKE_GET)
		return aResultToken.Result();

	return Object::ApplyParams(aResultToken, aFlags, aParam, aParamCount);
}


void ScriptModule::__Ref(ResultToken &aResultToken, int aID, int aFlags, ExprTokenType *aParam[], int aParamCount)
{
	auto name = TokenToString(*aParam[0]);
	Var *var = FindImportableVar(name);
	auto ref = var ? var->GetRef() : nullptr;
	if (ref)
	{
		// GetRef() returns an uncounted reference (kept alive by var->mObject),
		// but a method result is owned by the caller, which releases it.
		ref->AddRef();
		_o_return(ref);
	}
	_o_return_unset;
}


ScriptModule *Script::FindDirectiveModule(LPCTSTR aName, ScriptModule *aFileModule)
{
	if (aFileModule)
		for (auto mod = aFileModule->mNext; mod && !mod->IsFileModule(); mod = mod->mNext)
			if (!_tcsicmp(aName, mod->mName))
				return mod;
	if (!_tcsicmp(aName, _T("AHK")))
		return &mBuiltinModule;
	if (*aName == '_')
	{
		if (!_tcsicmp(aName, _T("__Init")))
			return aFileModule;
		if (!_tcsicmp(aName, _T("__Main")))
			return &mDefaultModule;
	}
	return nullptr;
}


ResultType Script::ParseModuleDirective(LPTSTR aName)
{
	auto outer = mLoadingModule;
	ScriptModule *mod = nullptr;

	ExecutionPhase execution = ExecutionPhase::Unspecified;

	auto name_end = find_identifier_end(aName);
	if (IS_SPACE_OR_TAB(*name_end) || *aName == '*')
	{
		auto suffix = omit_leading_whitespace(name_end);
		if (ParseModuleOption(suffix, execution) && !*suffix)
		{
			if (aName == name_end)
				mod = mLoadingModule;
			else
				*name_end = '\0'; // Terminate name within caller's buffer.
		}
	}

	if (!mod)
	{
		mod = FindDirectiveModule(aName, outer);
	}
	if (!mod)
	{
		if (!Var::ValidateName(aName, DISPLAY_MODULE_ERROR))
			return FAIL;

		mod = CreateModule(SimpleHeap::Alloc(aName), false);
		mod->mDirectiveFileIndex = mCurrFileIndex;
		mod->mDirectiveLineNumber = mCombinedLineNumber;
		mod->mFileIndex = outer->mFileIndex;
		mod->mBackCompatMode = outer->mBackCompatMode; // Mode for startup code.  Set default based on __Init module.
		mBackCompatMode = mod->mBackCompatMode; // Mode for function definitions to inherit.

		// Let any previous #Warn settings carry over from the previous module, by default.
		mod->Warn_LocalSameAsGlobal = mCurrentModule->Warn_LocalSameAsGlobal;
		mod->Warn_Unreachable = mCurrentModule->Warn_Unreachable;
		mod->Warn_VarUnset = mCurrentModule->Warn_VarUnset;
	}
	else if (mCombinedLineNumber == mod->mDirectiveLineNumber && mCurrFileIndex == mod->mDirectiveFileIndex)
	{
		return ScriptError(_T("#Module in duplicate #Include."));
	}
	if (execution != ExecutionPhase::Unspecified)
	{
		if (mod->IsFileModule() || mod->mIsBuiltinModule) // Valid only for sub-modules.
			return ScriptError(ERR_PARAM1_INVALID, aName);
		mod->mExecution = execution;
	}
	if (mod != mCurrentModule)
	{
		ReopenModule(mod);
	}
	return CONDITION_TRUE;
}


ResultType Script::ParseImportDirective(LPTSTR aBuf)
{
	bool is_export = false;
	if (!g->CurrentFunc && !_tcsnicmp(aBuf, _T("Export"), 6) && IS_SPACE_OR_TAB(aBuf[6]))
	{
		auto cp = omit_leading_whitespace(aBuf + 7);
		if ( !(*cp == '{' || !_tcsnicmp(cp, _T("as"), 2) && IS_SPACE_OR_TAB(cp[2])) )
		{
			is_export = true;
			aBuf = cp;
		}
	}

	LPTSTR cp = aBuf;
	LPTSTR mod_name = nullptr, mod_name_end = nullptr;
	LPTSTR var_name = nullptr, var_name_end = nullptr;
	LPTSTR names = nullptr, names_end = nullptr;
	bool import_file = false, import_wildcard = false;
	ExecutionPhase execution = ExecutionPhase::Unspecified;

	if (import_file = (*cp == '"' || *cp == '\''))
	{
		mod_name = cp + 1;
		cp += FindTextDelim(cp, *cp, 1);
		if (!*cp)
			return FAIL;
		mod_name_end = cp++;
	}
	else
	{
		mod_name = cp;
		mod_name_end = cp = find_identifier_end(cp);
		if (cp == mod_name)
			return FAIL;
		if (*cp)
			++cp;
	}
	if (*cp) // There's a character after the module name/path.
	{
		cp = omit_leading_whitespace(cp);
		if (!_tcsnicmp(cp, _T("as"), 2) && IS_SPACE_OR_TAB(cp[2]))
		{
			var_name = omit_leading_whitespace(cp + 3);
			var_name_end = find_identifier_end(var_name);
			if (var_name_end == var_name)
				return FAIL;
			cp = omit_leading_whitespace(var_name_end);
		}

		// Parse optional execution option.
		if (ParseModuleOption(cp, execution))
			cp = omit_leading_whitespace(cp);

		if (*cp == '{')
		{
			names = cp + 1;
			cp += FindExprDelim(cp, '}', 1);
			if (!*cp || cp[1])
				return FAIL;
			names_end = cp;
		}
		else if (*cp)
			return FAIL;
	}

	auto imp = new ScriptImport();
	imp->names = SimpleHeap::Alloc(names, names_end - names);
	imp->mod_path = SimpleHeap::Alloc(mod_name, mod_name_end - mod_name);
	if (import_file)
	{
		for (cp = mod_name_end - 1; cp > mod_name && IS_IDENTIFIER_CHAR(*cp); --cp);
		if (*cp == ':') // The last non-word character is ':'.
		{
			imp->mod_path[cp - mod_name] = '\0';
			imp->mod_name = imp->mod_path + (cp - mod_name) + 1;
		}
		ConvertEscapeSequences(imp->mod_path);
	}
	if (var_name)
		imp->var_name = SimpleHeap::Alloc(var_name, var_name_end - var_name);
	else if (!import_file)
		imp->var_name = imp->mod_path;
	imp->wildcard = import_wildcard;
	imp->is_export = is_export;
	imp->line_number = mCombinedLineNumber;
	imp->file_index = mCurrFileIndex;
	imp->scope = g->CurrentFunc;
	imp->into_module = mCurrentModule;
	imp->file_module = mLoadingModule;
	if (execution != ExecutionPhase::Unspecified)
		imp->execution = execution;
	// Reverse list of imports in current scope.
	auto &last = imp->scope ? imp->scope->mImports : mCurrentModule->mLastGlobalImport;
	imp->prev = last;
	last = imp;
	// Forward list of all imports.
	if (mLastParsedImport)
		mLastParsedImport->next = imp;
	else
		mFirstParsedImport = imp;
	mLastParsedImport = imp;
	return OK;
}


bool Script::ParseModuleOption(LPTSTR &aBuf, ExecutionPhase &aPhase)
{
	auto cp = aBuf + (*aBuf == '*');
	if (!_tcsnicmp(cp, _T("NoRun"), 5))
	{
		cp += 5;
		aPhase = ExecutionPhase::None;
	}
	else if (!_tcsnicmp(cp, _T("Lazy"), 4))
	{
		cp += 4;
		aPhase = ExecutionPhase::Lazy;
	}
	else
		return false;
	// If a match is found, caller will validate the next character.
	aBuf = cp;
	return true;
}


Var *Script::FindImportedVar(LPCTSTR aVarName)
{
	return CurrentModule()->FindImportedVar(aVarName);
}


Var *ScriptModule::FindImportedVar(LPCTSTR aVarName, bool aForceAlias)
{
	if (*aVarName == '_')
		return nullptr;
	auto scope = g->CurrentFunc;
	if (scope && scope->mModule != this) // Searching another module's wildcard exports: only its global imports apply.
		scope = nullptr;
	for (auto imp = scope ? scope->mImports : mLastGlobalImport; ; imp = imp->prev)
	{
		while (!imp)
		{
			if (!scope)
				return nullptr;
			scope = scope->mOuterFunc;
			imp = scope ? scope->mImports : mLastGlobalImport;
		}
		if (imp->wildcard && imp->mod) // mod can be null during DerefInclude().
		{
			auto var = imp->mod->mVars.Find(aVarName);
			if (!var && imp->mod->mHasWildcardExports)
			{
				bool hwe = mHasWildcardExports;
				mHasWildcardExports = false; // Prevent infinite recursion.
				var = imp->mod->FindImportedVar(aVarName);
				mHasWildcardExports = hwe;
			}
			if (var && var->IsExported())
			{
				if (!aForceAlias && (imp->execution == ExecutionPhase::None // #Import *NoRun.
					|| imp->mod->mExecution == ExecutionPhase::Started)) // Module has started executing.
					return var;
				// AddNewImportVar must be used to support executing the module on first reference.
				return AddNewImportVar(var->mName, var, *imp);
			}
		}
	}
}


Var *ScriptModule::FindImportableVar(LPCTSTR aVarName, bool aAllowCreate)
{
	int at;
	auto var = mVars.Find(aVarName, &at);
	if (var)
		return var;
	if (!var && mIsBuiltinModule)
		var = g_script.FindOrAddBuiltInVar(aVarName, true, nullptr);
	if (!var)
		var = FindImportedVar(aVarName);
	if (!var && aAllowCreate)
	{
		// Since ResolveImports() does everything in one stage, imported names for some
		// modules don't exist yet.  Undeclared (but assigned) global variables also do
		// not exist at this stage.  The following allows both to be imported.
		var = new Var(const_cast<LPTSTR>(aVarName), VAR_GLOBAL);
		if (!var || !mVars.Insert(var, at))
			return nullptr;
	}
	return var;
}


// Add a new Var to the current module.
// Raises an error if a conflicting declaration exists.
// May use an existing Var if not previously marked as declared, such as if created by Export.
// Caller provides persistent memory for aVarName.
Var *ScriptModule::AddNewImportVar(LPTSTR aVarName, Var *aAliasFor, ScriptImport &aImp)
{
	ASSERT(aVarName && aImp.mod);
	int at;
	auto &vars = aImp.scope ? aImp.scope->mStaticVars : mVars;
	auto var = vars.Find(aVarName, &at);
	if (!var && aImp.scope) // Check for conflicting local declarations.
		var = aImp.scope->mVars.Find(aVarName);
	if (var)
	{
		// mVars should contain only declared or exported variables at this point.
		if (var->IsDeclared() || aAliasFor && aAliasFor->ResolveAlias() == var)
		{
			if (aAliasFor ? var->IsAlias() && var->GetAliasFor() == aAliasFor : var->ToObject() == aImp.mod)
				return var; // Already imported.
			g_script.ConflictingDeclarationError(_T("import"), var);
			return nullptr;
		}
		ASSERT(!var->IsAssignedSomewhere());
		var->Scope() |= VAR_DECLARED;
	}
	else
		var = new Var(aVarName, VAR_DECLARE_GLOBAL);
	if (!vars.Insert(var, at))
	{
		delete var;
		MemoryError();
		return nullptr;
	}
	var->SetImport(aImp.mod, aAliasFor, !(aImp.execution == ExecutionPhase::None || aImp.mod->mExecution == ExecutionPhase::Started));
	if (!aImp.is_export)
		var->Scope() |= VAR_IMPORTED;
	return var;
}


void Script::ResolveIndirectImports()
{
	// Check any variables which have been added by other modules explicitly importing them
	// from this module, to see if they should be imported from some other module via wildcard.
	// This must be done after modules are resolved and assignments are parsed, since only an
	// unassigned var should implicitly import via wildcard.
	for (int i = 0; i < mCurrentModule->mVars.mCount; ++i)
	{
		auto var = mCurrentModule->mVars.mItem[i];
		if (!var->IsDeclared() && !var->IsAssignedSomewhere())
		{
			ASSERT(!var->IsAlias() && !var->IsDirectConstant());
			auto alias = mCurrentModule->FindImportedVar(var->mName, true);
			ASSERT(!alias || alias == var); // If null, a VarUnset warning will be issued later.
		}
	}
}


ResultType Script::ResolveImports()
{
	for (auto imp = mFirstParsedImport; imp; imp = imp->next)
	{
		mCurrentModule = imp->into_module;
		mLoadingModule = imp->file_module;
		if (!ResolveImports(*imp))
			return FAIL;
	}
	return OK;
}


ResultType Script::ResolveImports(ScriptImport &imp)
{
	if (!imp.mod_name)
	{
		// #Import mod_path
		imp.mod = FindDirectiveModule(imp.mod_path, imp.file_module);
	}
	if (!imp.mod)
	{
		// #Import mod_path
		// #Import "mod_path"
		// #Import "mod_path:mod_name"
		// #Import ":mod_name"
		FileIndexType file_index;
		switch (FindModuleFileIndex(imp.mod_path, file_index, imp.file_index))
		{
		case FAIL:	return FAIL;
		case OK:	break;
		default:
			mCurrLine = nullptr;
			mCurrFileIndex = imp.file_index;
			mCombinedLineNumber = imp.line_number;
			return ScriptError(_T("Module not found"), imp.mod_path);
		}
		// Search by file index, which corresponds to the file's full path.
		for (auto m = mFirstModule; m; m = m->mNext)
		{
			if (m->mFileIndex != file_index)
				continue;
			if (m->IsFileModule())
			{
				imp.mod = m;
				break;
			}
		}
		if (!imp.mod)
		{
			auto path = Line::sSourceFile[file_index];
			imp.mod = mLoadingModule = mCurrentModule = CreateModule(imp.mod_name, true);
			imp.mod->mFileIndex = file_index;
			imp.mod->mIsFileModule = true;
			if (!LoadIncludedFile(path, false, false))
				return FAIL;
			if (!CloseCurrentModule())
				return FAIL;
			mCurrentModule = imp.into_module; // Reset for maintainability (mightn't be used after this point).
			mLoadingModule = imp.file_module; //
		}
		if (imp.mod && imp.mod_name && *imp.mod_name) // #Import "file:submodule"
		{
			// Now that "file" has been resolved and loaded, resolve "submodule".
			imp.mod = FindDirectiveModule(imp.mod_name, imp.mod);
			if (!imp.mod)
			{
				mCurrLine = nullptr;
				mCurrFileIndex = imp.file_index;
				mCombinedLineNumber = imp.line_number;
				return ScriptError(_T("Module not found"), imp.mod_name);
			}
		}
	}

	// Set in case of error.
	mCurrLine = nullptr;
	mCombinedLineNumber = imp.line_number;
	mCurrFileIndex = imp.file_index;

	if (imp.var_name)
	{
		auto var = imp.into_module->AddNewImportVar(imp.var_name, nullptr, imp);
		if (!var)
			return FAIL;
	}

	if (imp.names)
	{
		for (LPTSTR cp = imp.names; *(cp = omit_leading_whitespace(cp)); ++cp)
		{
			TCHAR c;
			if (*cp == '*')
			{
				if (imp.mod != imp.into_module)
				{
					imp.wildcard = true;
					if (imp.is_export)
						imp.into_module->mHasWildcardExports = true;
					cp = omit_leading_whitespace(cp + 1);
				}
				c = *cp;
			}
			else
			{
				LPTSTR var_name = cp, mod_name = cp;
				c = *(cp = find_identifier_end(cp));
				*cp = '\0';
				while (IS_SPACE_OR_TAB(c)) c = *++cp; // Find next non-whitespace.
				if (!_tcsnicmp(cp, _T("as"), 2) && IS_SPACE_OR_TAB(cp[2]))
				{
					var_name = omit_leading_whitespace(cp + 3);
					cp = find_identifier_end(var_name);
					c = *cp;
					*cp = '\0';
					while (IS_SPACE_OR_TAB(c)) c = *++cp; // Find next non-whitespace.
				}
				auto exported = imp.mod->FindImportableVar(mod_name, true);
				if (!exported)
					return MemoryError();
				auto imported = imp.into_module->AddNewImportVar(var_name, exported, imp);
				if (!imported)
					return FAIL;
			}
			if (!c)
				break;
			if (c != ',')
			{
				*cp = c;
				return ScriptError(_T("Invalid import"), cp);
			}
		}
	}

	return OK;
}


ResultType Script::CloseCurrentModule()
{
	// Reset these so they don't affect the next module.
	g->HotCriterion = nullptr;
	*mClassStructPack = 0;

	mCurrentModule->mLastLine = mLastLine;
	mLastLine = nullptr; // Start a new linked list of lines.
	mPendingRelatedLine = nullptr;
	return OK;
}


void Script::ReopenModule(ScriptModule *aMod)
{
	ASSERT(mCurrentModule != aMod);
	CloseCurrentModule();
	mCurrentModule = aMod;
	mLastLine = aMod->mLastLine; // Null unless we reopened an existing module.
	if (mLastLine)
		mPendingRelatedLine = mLastLine->mParentLine;
	g->HotCriterion = mCurrentModule->mHK.HotIf;
	*mClassStructPack = mCurrentModule->mStructPack;
}


ScriptModule *Script::CreateModule(LPCTSTR aName, bool aIsFileModule)
{
	auto mod = new ScriptModule(aName, aIsFileModule);
	mLastModule->mNext = mod;
	mLastModule = mod;
	return mod;
}


bool ScriptModule::HasFileIndex(FileIndexType aFile)
{
	for (int i = 0; i < mFilesCount; ++i)
		if (mFiles[i] == aFile)
			return true;
	return false;
}


ResultType ScriptModule::AddFileIndex(FileIndexType aFile)
{
	if (mFilesCount == mFilesCountMax)
	{
		auto new_size = mFilesCount ? mFilesCount * 2 : 8;
		auto new_files = (FileIndexType*)realloc(mFiles, new_size * sizeof(FileIndexType));
		if (!new_files)
			return MemoryError();
		mFiles = new_files;
		mFilesCountMax = new_size;
	}
	mFiles[mFilesCount++] = aFile;
	return OK;
}


IObject *ScriptModule::FindGlobalObject(LPCTSTR aName)
{
	if (auto var = mVars.Find(aName))
	{
		ASSERT(!var->IsVirtual());
		return var->ToObject();
	}
	return nullptr;
}


LPCTSTR Script::GetSearchPath(SearchPathForType aFor)
{
	if (mSearchPath && mSearchPathFor == aFor && mSearchPathFileIndex == mLoadingModule->mFileIndex)
		return mSearchPath;
	
	// The size of this buffer sets the total limit for the entire list of directories, resolved to full paths.
	// This is enough for extreme cases, up to the total limit for all environment variables (32767 chars).
	constexpr DWORD BufferSize = MAX_WIDE_PATH;
	if (!mSearchPath)
		mSearchPath = tmalloc(BufferSize);
	mSearchPathFor = aFor;
	mSearchPathFileIndex = mLoadingModule->mFileIndex;
	
	TCHAR *buf = mSearchPath, path_spec[MAX_WIDE_PATH];
	LPTSTR d, cp, last_dir = nullptr;
	DWORD len, space;

	LPCTSTR default_prefix = DefaultImportPathPrefix
		  , default_suffix = DefaultImportPathSuffix;
	if (aFor == SearchPathForInclude)
	{
		default_prefix = DefaultIncludePathPrefix;
		default_suffix = DefaultIncludePathSuffix;
	}
	// Combine forced initial directories (prefix) with env var or default list (suffix).
	_tcscpy(path_spec, default_prefix);
	cp = _tcschr(path_spec, '\0');
	space = _countof(path_spec) - (DWORD)(cp - path_spec);
	len = GetEnvironmentVariable(AhkLibPathEnvVar, cp, space);
	if (!len)
		_tcscpy(cp, default_suffix);
	else if (len >= space)
		len = *cp = 0; // Too large; content at cp is undefined.

	// Make paths relative to the current module's directory.
	LPCTSTR module_dir = mFileDir;
	auto module_file = Line::sSourceFile[mSearchPathFileIndex];
	d = _tcsrchr(module_file, '\\');
	if (d && d - module_file < BufferSize)
	{
		tmemcpy(buf, module_file, d - module_file + 1);
		buf[d - module_file + 1] = '\0';
		module_dir = buf;
	}
	SetCurrentDirectory(module_dir);

	// Ensure a consistent result if A_LineFile is used.
	auto prev_file_index = mCurrFileIndex;
	auto prev_line_number = mCombinedLineNumber;
	mCurrFileIndex = mSearchPathFileIndex;
	mCombinedLineNumber = 0;

	LPTSTR deref_path;
	auto deref_result = DerefInclude(deref_path, path_spec);

	// Restore these for error-reporting and for searching the directory of the current file.
	mCurrFileIndex = prev_file_index;
	mCombinedLineNumber = prev_line_number;

	if (!deref_result)
		return _T("");

	cp = buf;
	for (auto p = deref_path; *p; p = d)
	{
		for (d = p; *d && *d != ';'; ++d);
		if (*d)
			*d++ = '\0'; // Terminate within deref_path.
		if (!*p)
			continue; // Ignore empty items.
		ASSERT(BufferSize >= (DWORD)(cp - buf));
		space = BufferSize - (DWORD)(cp - buf);
		len = GetFullPathName(p, space, cp, nullptr);
		if (!len || len + 1 >= space)
			break; // Ignore this and any remaining items.
		// Discard repeats to optimize common cases where the current module
		// is in the same directory as the main script and/or EXE.
		if (last_dir && !_tcsicmp(last_dir, cp))
			continue;
		// Ignore nonexistent directories so each Import won't do unnecessary checks.
		DWORD attr = GetFileAttributes(cp);
		if (attr == INVALID_FILE_ATTRIBUTES || !(attr & FILE_ATTRIBUTE_DIRECTORY))
			continue; // Ignore this item.
		last_dir = cp; // Only after confirming the item is kept.
		cp += len + 1; // Write the next item after the null terminator.
	}
	if (cp == buf) // No items; could happen in the case of a malformed env var.
		*cp++ = '\0'; // Ensure double-null termination.
	*cp++ = '\0';
	
	free(deref_path);
	return buf;
}


ResultType Script::FindModuleFileIndex(LPCTSTR aName, FileIndexType &aFileIndex, FileIndexType aLocalFileIndex)
{
	return FindIncludeFileIndex(aName, GetSearchPath(SearchPathForImport), aFileIndex, aLocalFileIndex, true);
}


ResultType Script::FindIncludeFileIndex(LPCTSTR aName, LPCWSTR aSearchPath, FileIndexType &aFileIndex, FileIndexType aLocalFileIndex, bool aModule)
{
	if (!*aName)
	{
		if (!aModule)
			return CONDITION_FALSE;
		aFileIndex = mLoadingModule->mFileIndex;
		return OK;
	}

	if (*aName == '*') // *Resource name or stdin.
		return SourceFileIndex(aName, aFileIndex);

	const auto suffix = EXT_AUTOHOTKEY;
	const auto suffix_length = _countof(EXT_AUTOHOTKEY) - 1;
	const auto dir_suffix = _T("\\__Init") EXT_AUTOHOTKEY;
	const auto dir_suffix_length = _countof(_T("\\__Init") EXT_AUTOHOTKEY) - 1;

	TCHAR buf[T_MAX_PATH];

	bool compat = !aModule && LoadTimeBackCompatMode();

	// Search the directory of the current file first (excluding #Include in v2.0 mode).
	LPCTSTR dir = aSearchPath;
	auto line_file = Line::sSourceFile[aLocalFileIndex];
	if (*line_file != '*' && !compat)
	{
		auto p = _tcsrchr(line_file, '\\');
		if (p && p - line_file < _countof(buf))
		{
			tmemcpy(buf, line_file, p - line_file + 1);
			buf[p - line_file + 1] = '\0';
			dir = buf;
		}
	}

	auto name_length = _tcslen(aName);
	if (name_length + dir_suffix_length >= _countof(buf))
		return CONDITION_FALSE;

	for (LPCTSTR next_dir; *dir; dir = next_dir)
	{
		if (dir == buf)
			next_dir = aSearchPath;
		else
			next_dir = dir + _tcslen(dir) + 1;

		if (!SetCurrentDirectory(dir))
			continue; // Ignore this item.

		tmemcpy(buf, aName, name_length + 1);

		DWORD attr = INVALID_FILE_ATTRIBUTES;
		if (!compat)
		{
			// Try exact aName first.
			attr = GetFileAttributes(buf);
		}
		auto p = buf + name_length;
		if ((attr & FILE_ATTRIBUTE_DIRECTORY) && attr != INVALID_FILE_ATTRIBUTES && aModule)
		{
			// Try aName\__Init.ahk.
			tmemcpy(p, dir_suffix, dir_suffix_length + 1);
			attr = GetFileAttributes(buf);
		}
		if (attr & FILE_ATTRIBUTE_DIRECTORY) // No file found yet.
		{
			// Try aName.ahk.
			tmemcpy(p, suffix, suffix_length + 1);
			attr = GetFileAttributes(buf);
		}
		if ((attr & FILE_ATTRIBUTE_DIRECTORY) == 0) // File exists and is not a directory.
			return SourceFileIndex(buf, aFileIndex);
	}
	return CONDITION_FALSE;
}
