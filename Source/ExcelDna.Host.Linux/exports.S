# The f0..f9999 exports the managed loader registers add-in functions against (exports64.asm on Windows):
# each jumps through the thunk table entry the loader fills with the marshalled managed delegate.
	.text
	.altmacro
	.macro dna_expf i
	.globl f\i
	.type f\i,@function
f\i:
	jmp *thunks+8*\i(%rip)
	.endm
	.set n, 0
	.rept 10000
	dna_expf %n
	.set n, n+1
	.endr
	.section .note.GNU-stack,"",@progbits
