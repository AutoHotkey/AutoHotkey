;///////////////////////////////////////////////////////////////////////
;
;	Windows x64 RegisterCallback stub
;	written by fincs, modified by lexikos
;
;///////////////////////////////////////////////////////////////////////

.code

CallbackFunctionOffset = 8*3
FloatReturnFieldOffset = CallbackFunctionOffset + 8

RegisterCallbackAsmStub proc frame
	option prologue:none, epilogue:none
.allocstack 8*9
.endprolog

	; Save the parameters in our spill area for use by the C stub
	mov qword ptr[rsp+8*1], rcx
	mov qword ptr[rsp+8*2], rdx
	mov qword ptr[rsp+8*3], r8
	mov qword ptr[rsp+8*4], r9
	
	; Save floating-point registers to the left of the return address
	movd qword ptr[rsp-8*1], xmm0
	movd qword ptr[rsp-8*2], xmm1
	movd qword ptr[rsp-8*3], xmm2
	movd qword ptr[rsp-8*4], xmm3

	; Set parameters for the upcoming function call
	lea rcx, [rsp+8] ; UINT_PTR* aParams
	mov rdx, rax ; RCCallbackFunc* cbAddress

	; Call callback stub function
	sub rsp, 8*9 ; padding + xmm registers + C stub's spill area
	call qword ptr[rax+CallbackFunctionOffset]
	add rsp, 8*9

	; Copy return value into xmm0 in case it is float/double
	movd xmm0, rax

	; Return
	ret
RegisterCallbackAsmStub endp

end
