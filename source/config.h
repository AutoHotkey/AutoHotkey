#pragma once
// This file defines some macros for compile-time configurations.
// (Like many projects on *nix that using autotools.)

#if defined(WIN32) && !defined(_WIN64)
#define WIN32_PLATFORM
#endif

#ifdef _MSC_VER
	#if (defined(WIN32_PLATFORM) || defined(_WIN64)) && !defined(NO_DLLCALL)
	#define ENABLE_DLLCALL
	#define ENABLE_REGISTERCALLBACK
	#endif
#endif

// Optional features.  Each is enabled unless NO_<feature> is defined, which is how
// builder\build.ps1 strips features (see builder\features.ini).
#ifndef NO_ASYNCKEYSTATE
// Enable use of GetAsyncKeyState and GetKeyboardState, which can read keyboard state
// of other processes, and therefore sometimes gets flagged as "keylogger related".
#define CONFIG_ASYNCKEYSTATE
#endif
#ifndef NO_CLIPBOARD
#define CONFIG_CLIPBOARD
#endif
#if !defined(NO_COM) || defined(CONFIG_DLL) // The DLL build exposes scripts via COM.
#define CONFIG_COM
#endif
#ifndef NO_FILESETTIME
// The purpose of the above switch is to avoid referencing SetFileTime, 
// which can be associated with the "timestomp" defense evasion technique.
#define CONFIG_FILESETTIME
#endif
#ifndef NO_GUI
#define CONFIG_GUI
// Component-level: the ListView / TreeView / StatusBar scripting methods.
// (Their weight is modest - most GUI code is the shared window framework in
// script_gui.cpp - but this shows how a component can be split from the frame.)
#if !defined(NO_GUI_ADV)
#define CONFIG_GUI_ADV
#endif
// The ActiveX control needs COM (its wrapper lives in script_com.cpp).  It can be
// dropped on its own (NO_GUI_ACTIVEX) while keeping the rest of COM, and is dropped
// automatically whenever COM is absent.
#if defined(CONFIG_COM) && !defined(NO_GUI_ACTIVEX)
#define CONFIG_GUI_ACTIVEX
#endif
#endif
#ifndef NO_REGEX
#define CONFIG_REGEX
#endif
#ifndef NO_REGISTRY
#define CONFIG_REGISTRY
#endif
#ifndef NO_DRIVE
#define CONFIG_DRIVE
#endif
#ifndef NO_SOUND
#define CONFIG_SOUND
#endif
#ifndef NO_HOOKS
#define CONFIG_HOOKS
#endif
#ifndef NO_IMAGE
#define CONFIG_IMAGE
#endif
#ifndef NO_NETWORK
#define CONFIG_NETWORK
#endif
#ifndef NO_OUTPUTDEBUG
#define CONFIG_OUTPUTDEBUG
#endif
#ifndef NO_PROCESS
#define CONFIG_PROCESS
#endif
#ifndef NO_RUN
#define CONFIG_RUN
#endif
#ifndef NO_SEND
#define CONFIG_SEND
#endif
#ifndef NO_SHUTDOWN
#define CONFIG_SHUTDOWN
#endif
#ifndef NO_CROSSPROCESS
#define CONFIG_CROSSPROCESS
#endif

#if !defined(_MBCS) && !defined(_UNICODE) && !defined(UNICODE) // If not set in project settings...

// L: Comment out the next line to enable UNICODE:
//#define _MBCS

#ifndef _MBCS
#define _UNICODE
#define UNICODE
#endif
#endif

#if !defined(AUTOHOTKEYSC) && !defined(NO_DEBUGGER)
// DBGp
#define CONFIG_DEBUGGER
#endif

// Generates warnings to help we check whether the codes are ready to handle Unicode or not.
//#define CONFIG_UNICODE_CHECK

// This is now defined via Config.vcxproj if supported by the current platform toolset.
//#ifndef _WIN64
//#define CONFIG_WIN2K
//#endif