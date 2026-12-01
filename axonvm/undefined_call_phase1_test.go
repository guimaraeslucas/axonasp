/*
 * AxonASP Server
 * Copyright (C) 2026 G3pix Ltda. All rights reserved.
 *
 * Developed by Lucas Guimarães - G3pix Ltda
 * Contact: https://g3pix.com.br
 * Project URL: https://g3pix.com.br/axonasp
 *
 * This Source Code Form is subject to the terms of the Mozilla Public
 * License, v. 2.0. If a copy of the MPL was not distributed with this
 * file, You can obtain one at https://mozilla.org/MPL/2.0/.
 *
 * Attribution Notice:
 * If this software is used in other projects, the name "AxonASP Server"
 * must be cited in the documentation or "About" section.
 *
 * Contribution Policy:
 * Modifications to the core source code of AxonASP Server must be
 * made available under this same license terms.
 */

package axonvm

import (
	"bytes"
	"errors"
	"fmt"
	"testing"

	"g3pix.com.br/axonasp/v2/vbscript"
)

// runASPSourceForPhase1 compiles and runs an ASP script in ModeASP and returns its output and runtime error.
func runASPSourceForPhase1(t *testing.T, source string) (string, error) {
	t.Helper()
	compiler := NewASPCompiler(source)
	if err := compiler.Compile(); err != nil {
		t.Fatalf("compile failed: %v\nsource:\n%s", err, source)
	}
	vm := NewVMFromCompiler(compiler)
	host := NewMockHost()
	var output bytes.Buffer
	host.SetOutput(&output)
	vm.SetHost(host)
	err := vm.Run()
	host.Response().Flush()
	return output.String(), err
}

// TestUndefinedProcedureCallsTrapped verifies Phase 1 runtime Type mismatch (ERR 13 / 0x800A000D)
// under On Error Resume Next without Option Explicit, ensuring LHS preservation.
func TestUndefinedProcedureCallsTrapped(t *testing.T) {
	wantErrNum := fmt.Sprintf("%d", vbscript.HRESULTFromVBScriptCode(vbscript.TypeMismatch))
	tests := []struct {
		name   string
		source string
		want   string
	}{
		{
			name: "assign_zero_arg_function",
			source: `<%
On Error Resume Next
Dim x
x = "keep"
Err.Clear
x = NoSuchFunction()
Response.Write Err.Number & "|" & x
%>`,
			want: wantErrNum + "|keep",
		},
		{
			name: "assign_multi_arg_function",
			source: `<%
On Error Resume Next
Dim x
x = "keep"
Err.Clear
x = NoSuchFunction(1, 2)
Response.Write Err.Number & "|" & x
%>`,
			want: wantErrNum + "|keep",
		},
		{
			name: "call_keyword_bare",
			source: `<%
On Error Resume Next
Err.Clear
Call NoSuchSub
Response.Write Err.Number
%>`,
			want: wantErrNum,
		},
		{
			name: "call_keyword_paren",
			source: `<%
On Error Resume Next
Err.Clear
Call NoSuchSub(1)
Response.Write Err.Number
%>`,
			want: wantErrNum,
		},
		{
			name: "bare_sub_no_args",
			source: `<%
On Error Resume Next
Err.Clear
NoSuchSub
Response.Write Err.Number
%>`,
			want: wantErrNum,
		},
		{
			name: "bare_sub_with_arg",
			source: `<%
On Error Resume Next
Err.Clear
NoSuchSub 1
Response.Write Err.Number
%>`,
			want: wantErrNum,
		},
		{
			name: "declared_scalar_called_as_function",
			source: `<%
On Error Resume Next
Dim a, x
a = 5
x = "keep"
Err.Clear
x = a(1)
Response.Write Err.Number & "|" & x
%>`,
			want: wantErrNum + "|keep",
		},
		{
			name: "declared_scalar_called_bare",
			source: `<%
On Error Resume Next
Dim a
a = 5
Err.Clear
a
Response.Write Err.Number
%>`,
			want: wantErrNum,
		},
		{
			name: "declared_scalar_called_with_call",
			source: `<%
On Error Resume Next
Dim a
a = 5
Err.Clear
Call a
Response.Write Err.Number
%>`,
			want: wantErrNum,
		},
	}

	for _, tc := range tests {
		t.Run(tc.name, func(t *testing.T) {
			got, err := runASPSourceForPhase1(t, tc.source)
			if err != nil {
				t.Fatalf("expected trapped error, got uncaught: %v", err)
			}
			if got != tc.want {
				t.Fatalf("got %q, want %q", got, tc.want)
			}
		})
	}
}

// TestUndefinedProcedureCallsUncaught verifies that all six undefined procedure call forms
// raise an uncaught *VMError with vbscript.TypeMismatch when On Error Resume Next is inactive.
func TestUndefinedProcedureCallsUncaught(t *testing.T) {
	tests := []struct {
		name   string
		source string
	}{
		{
			name:   "assign_zero_arg_function",
			source: "<%\nDim x\nx = NoSuchFunction()\n%>",
		},
		{
			name:   "assign_multi_arg_function",
			source: "<%\nDim x\nx = NoSuchFunction(1, 2)\n%>",
		},
		{
			name:   "call_keyword_bare",
			source: "<%\nCall NoSuchSub\n%>",
		},
		{
			name:   "call_keyword_paren",
			source: "<%\nCall NoSuchSub(1)\n%>",
		},
		{
			name:   "bare_sub_no_args",
			source: "<%\nNoSuchSub\n%>",
		},
		{
			name:   "bare_sub_with_arg",
			source: "<%\nNoSuchSub 1\n%>",
		},
	}

	for _, tc := range tests {
		t.Run(tc.name, func(t *testing.T) {
			_, err := runASPSourceForPhase1(t, tc.source)
			if err == nil {
				t.Fatalf("expected uncaught TypeMismatch error, got nil")
			}
			var vmErr *VMError
			if !errors.As(err, &vmErr) {
				t.Fatalf("expected *VMError, got %T: %v", err, err)
			}
			if vmErr.Code != vbscript.TypeMismatch {
				t.Fatalf("expected error code %d (TypeMismatch), got %d (%s)", vbscript.TypeMismatch, vmErr.Code, vmErr.Msg)
			}
		})
	}
}

// TestPhase1NonRegressionCases verifies implicit variables, dynamic arrays, forward/backward Call,
// single-line If Else boundaries, and class method Call dispatch remain intact.
func TestPhase1NonRegressionCases(t *testing.T) {
	t.Run("implicit_variable_reads_without_option_explicit", func(t *testing.T) {
		source := `<%
x = NoSuchVar
y = NoSuchVar + 1
Response.Write IsEmpty(x) & "|" & y
%>`
		got, err := runASPSourceForPhase1(t, source)
		if err != nil {
			t.Fatalf("unexpected error: %v", err)
		}
		if got != "True|1" {
			t.Fatalf("got %q, want %q", got, "True|1")
		}
	})

	t.Run("dynamic_array_indexing", func(t *testing.T) {
		source := `<%
Dim a, x
a = Array(10, 20)
x = a(1)
Response.Write x
%>`
		got, err := runASPSourceForPhase1(t, source)
		if err != nil {
			t.Fatalf("unexpected error: %v", err)
		}
		if got != "20" {
			t.Fatalf("got %q, want %q", got, "20")
		}
	})

	t.Run("forward_and_backward_call_target_sub", func(t *testing.T) {
		source := `<%
Dim logStr
logStr = ""

Sub BackwardSub()
	logStr = logStr & "B"
End Sub

Sub CallerProc()
	Call BackwardSub
	Call ForwardSub
End Sub

Call BackwardSub
Call ForwardSub
Call CallerProc

Sub ForwardSub()
	logStr = logStr & "F"
End Sub

Response.Write logStr
%>`
		got, err := runASPSourceForPhase1(t, source)
		if err != nil {
			t.Fatalf("unexpected error: %v", err)
		}
		if got != "BFBF" {
			t.Fatalf("got %q, want %q", got, "BFBF")
		}
	})

	t.Run("single_line_if_else_bare_call", func(t *testing.T) {
		source := `<%
On Error Resume Next
Dim x
x = 0
Err.Clear
If True Then Call NoSuchSub Else x = 1
Response.Write Err.Number & "|" & x
%>`
		got, err := runASPSourceForPhase1(t, source)
		if err != nil {
			t.Fatalf("unexpected error: %v", err)
		}
		want := fmt.Sprintf("%d|0", vbscript.HRESULTFromVBScriptCode(vbscript.TypeMismatch))
		if got != want {
			t.Fatalf("got %q, want %q", got, want)
		}
	})

	t.Run("class_method_call_including_inline_if", func(t *testing.T) {
		source := `<%
Class Greeter
	Private out

	Private Sub Class_Initialize
		out = ""
	End Sub

	Private Sub Ping
		out = out & "P"
	End Sub

	Public Function Run(flag)
		Call Ping
		If flag Then Call Ping Else out = out & "E"
		Run = out
	End Function
End Class

Dim g
Set g = New Greeter
Response.Write g.Run(True) & "|" & g.Run(False)
%>`
		got, err := runASPSourceForPhase1(t, source)
		if err != nil {
			t.Fatalf("unexpected error: %v", err)
		}
		if got != "PP|PPPE" {
			t.Fatalf("got %q, want %q", got, "PP|PPPE")
		}
	})
}
