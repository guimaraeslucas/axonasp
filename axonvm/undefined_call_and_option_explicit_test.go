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
	"os"
	"path/filepath"
	"strconv"
	"testing"

	"g3pix.com.br/axonasp/v2/vbscript"
)

// compileAndRunASP compiles source from an optional sourcePath and runs it with a fresh MockHost.
func compileAndRunASP(t *testing.T, source string, sourcePath string) (string, error) {
	t.Helper()
	compiler := NewASPCompiler(source)
	if sourcePath != "" {
		compiler.SetSourceName(sourcePath)
	}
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

// runCachedProgram runs a CachedProgram against a fresh MockHost without pooling.
func runCachedProgram(t *testing.T, program CachedProgram) (string, error) {
	t.Helper()
	vm := NewVMFromCachedProgram(program)
	host := NewMockHost()
	var output bytes.Buffer
	host.SetOutput(&output)
	vm.SetHost(host)
	err := vm.Run()
	host.Response().Flush()
	return output.String(), err
}

// assertVMRuntimeCode verifies that err is a *VMError matching expectedCode.
func assertVMRuntimeCode(t *testing.T, err error, expectedCode vbscript.VBSyntaxErrorCode) {
	t.Helper()
	if err == nil {
		t.Fatalf("expected runtime error code %d, got nil", expectedCode)
	}
	var vme *VMError
	if !errors.As(err, &vme) {
		t.Fatalf("expected *VMError with code %d, got %T (%v)", expectedCode, err, err)
	}
	if vme.Code != expectedCode {
		t.Fatalf("unexpected VMError code: got %d (%s), want %d (%s)", vme.Code, vme.Msg, expectedCode, expectedCode.String())
	}
}

// TestUndefinedCallAndOptionExplicitParityMatrix verifies the 8-row x 2-mode IIS 10.0 parity
// matrix for undefined procedure calls and undeclared variable accesses, both uncaught and
// trapped via On Error Resume Next.
func TestUndefinedCallAndOptionExplicitParityMatrix(t *testing.T) {
	type modeExpectation struct {
		expectErr  bool
		errCode    vbscript.VBSyntaxErrorCode
		trappedOut string
	}

	cases := []struct {
		name      string
		needsDimX bool
		stmt      string
		readExpr  string
		noOE      modeExpectation
		withOE    modeExpectation
	}{
		{
			name:      "FuncCall0Args",
			needsDimX: true,
			stmt:      "x = NoSuchFunction()",
			noOE:      modeExpectation{expectErr: true, errCode: vbscript.TypeMismatch},
			withOE:    modeExpectation{expectErr: true, errCode: vbscript.VariableNotDefined},
		},
		{
			name:      "FuncCall2Args",
			needsDimX: true,
			stmt:      "x = NoSuchFunction(1, 2)",
			noOE:      modeExpectation{expectErr: true, errCode: vbscript.TypeMismatch},
			withOE:    modeExpectation{expectErr: true, errCode: vbscript.VariableNotDefined},
		},
		{
			name:   "CallBareSub",
			stmt:   "Call NoSuchSub",
			noOE:   modeExpectation{expectErr: true, errCode: vbscript.TypeMismatch},
			withOE: modeExpectation{expectErr: true, errCode: vbscript.VariableNotDefined},
		},
		{
			name:   "CallParenSub1Arg",
			stmt:   "Call NoSuchSub(1)",
			noOE:   modeExpectation{expectErr: true, errCode: vbscript.TypeMismatch},
			withOE: modeExpectation{expectErr: true, errCode: vbscript.VariableNotDefined},
		},
		{
			name:   "BareSub0Args",
			stmt:   "NoSuchSub",
			noOE:   modeExpectation{expectErr: true, errCode: vbscript.TypeMismatch},
			withOE: modeExpectation{expectErr: true, errCode: vbscript.VariableNotDefined},
		},
		{
			name:   "BareSub1Arg",
			stmt:   "NoSuchSub 1",
			noOE:   modeExpectation{expectErr: true, errCode: vbscript.TypeMismatch},
			withOE: modeExpectation{expectErr: true, errCode: vbscript.VariableNotDefined},
		},
		{
			name:      "ReadUndeclaredVar",
			needsDimX: true,
			stmt:      "x = NoSuchVar",
			readExpr:  "IsEmpty(x)",
			noOE:      modeExpectation{expectErr: false, trappedOut: "0|True"},
			withOE:    modeExpectation{expectErr: true, errCode: vbscript.VariableNotDefined},
		},
		{
			name:      "ReadUndeclaredVarPlusOne",
			needsDimX: true,
			stmt:      "x = NoSuchVar + 1",
			readExpr:  "x",
			noOE:      modeExpectation{expectErr: false, trappedOut: "0|1"},
			withOE:    modeExpectation{expectErr: true, errCode: vbscript.VariableNotDefined},
		},
	}

	modes := []struct {
		label       string
		header      string
		expectation func(c int) modeExpectation
	}{
		{
			label:  "OptionExplicitOFF",
			header: "",
			expectation: func(i int) modeExpectation {
				return cases[i].noOE
			},
		},
		{
			label:  "OptionExplicitON",
			header: "Option Explicit\n",
			expectation: func(i int) modeExpectation {
				return cases[i].withOE
			},
		},
	}

	for i, tc := range cases {
		for _, mode := range modes {
			exp := mode.expectation(i)
			t.Run(tc.name+"/"+mode.label, func(t *testing.T) {
				dimDecl := ""
				if mode.header != "" && tc.needsDimX {
					dimDecl = "Dim x\n"
				}

				uncaughtSource := "<%\n" + mode.header + dimDecl + tc.stmt + "\n%>"
				_, uncaughtErr := compileAndRunASP(t, uncaughtSource, "")
				if exp.expectErr {
					assertVMRuntimeCode(t, uncaughtErr, exp.errCode)
				} else if uncaughtErr != nil {
					t.Fatalf("unexpected runtime error: %v", uncaughtErr)
				}

				writeExpr := "Err.Number"
				wantTrapped := "0"
				if exp.expectErr {
					wantTrapped = strconv.Itoa(vbscript.HRESULTFromVBScriptCode(exp.errCode))
				} else if tc.readExpr != "" {
					writeExpr = "Err.Number & \"|\" & " + tc.readExpr
					wantTrapped = exp.trappedOut
				}

				trappedSource := "<%\n" + mode.header + dimDecl + "On Error Resume Next\n" + tc.stmt + "\nResponse.Write " + writeExpr + "\n%>"
				gotTrapped, trappedErr := compileAndRunASP(t, trappedSource, "")
				if trappedErr != nil {
					t.Fatalf("unexpected error under On Error Resume Next: %v", trappedErr)
				}
				if gotTrapped != wantTrapped {
					t.Fatalf("trapped output mismatch: got %q, want %q", gotTrapped, wantTrapped)
				}
			})
		}
	}
}

// TestOptionExplicitRuntimeSemantics verifies runtime Option Explicit behavior for writes,
// untaken branches, For loops without Dim, LHS preservation on error, and optimizer/fast-path guards.
func TestOptionExplicitRuntimeSemantics(t *testing.T) {
	t.Run("WriteUndeclared", func(t *testing.T) {
		_, err := compileAndRunASP(t, "<%\nOption Explicit\nNoSuchVar = 1\n%>", "")
		assertVMRuntimeCode(t, err, vbscript.VariableNotDefined)

		got, trapErr := compileAndRunASP(t, "<%\nOption Explicit\nOn Error Resume Next\nNoSuchVar = 1\nResponse.Write Err.Number\n%>", "")
		if trapErr != nil {
			t.Fatalf("unexpected error under On Error Resume Next: %v", trapErr)
		}
		want := strconv.Itoa(vbscript.HRESULTFromVBScriptCode(vbscript.VariableNotDefined))
		if got != want {
			t.Fatalf("got %q, want %q", got, want)
		}
	})

	t.Run("UntakenBranch", func(t *testing.T) {
		got, err := compileAndRunASP(t, "<%\nOption Explicit\nIf False Then\n\tNoSuchVar = 1\nEnd If\nResponse.Write \"ok\"\n%>", "")
		if err != nil {
			t.Fatalf("untaken branch should not error: %v", err)
		}
		if got != "ok" {
			t.Fatalf("got %q, want %q", got, "ok")
		}
	})

	t.Run("ForLoopWithoutDim", func(t *testing.T) {
		_, err := compileAndRunASP(t, "<%\nOption Explicit\nFor i = 1 To 3\nNext\n%>", "")
		assertVMRuntimeCode(t, err, vbscript.VariableNotDefined)

		trappedSrc := `<%
Option Explicit
On Error Resume Next
For i = 1 To 3
	Response.Write "body|"
Next
Response.Write Err.Number
%>`
		got, trapErr := compileAndRunASP(t, trappedSrc, "")
		if trapErr != nil {
			t.Fatalf("unexpected error under On Error Resume Next: %v", trapErr)
		}
		want := "body|" + strconv.Itoa(vbscript.HRESULTFromVBScriptCode(vbscript.VariableNotDefined))
		if got != want {
			t.Fatalf("got %q, want %q", got, want)
		}
	})

	t.Run("LHSPreservedOnError", func(t *testing.T) {
		cases := []struct {
			name   string
			source string
			want   string
		}{
			{
				name: "OptionExplicitReadUndeclaredVar",
				source: `<%
Option Explicit
Dim x
x = "keep"
On Error Resume Next
x = NoSuchVar
Response.Write x & "|" & Err.Number
%>`,
				want: "keep|" + strconv.Itoa(vbscript.HRESULTFromVBScriptCode(vbscript.VariableNotDefined)),
			},
			{
				name: "OptionExplicitCallUndefinedFunc",
				source: `<%
Option Explicit
Dim x
x = "keep"
On Error Resume Next
x = NoSuchFunction()
Response.Write x & "|" & Err.Number
%>`,
				want: "keep|" + strconv.Itoa(vbscript.HRESULTFromVBScriptCode(vbscript.VariableNotDefined)),
			},
			{
				name: "NoOptionExplicitCallUndefinedFunc",
				source: `<%
x = "keep"
On Error Resume Next
x = NoSuchFunction()
Response.Write x & "|" & Err.Number
%>`,
				want: "keep|" + strconv.Itoa(vbscript.HRESULTFromVBScriptCode(vbscript.TypeMismatch)),
			},
		}

		for _, tc := range cases {
			t.Run(tc.name, func(t *testing.T) {
				got, err := compileAndRunASP(t, tc.source, "")
				if err != nil {
					t.Fatalf("unexpected error: %v", err)
				}
				if got != tc.want {
					t.Fatalf("got %q, want %q", got, tc.want)
				}
			})
		}
	})

	t.Run("GlobalFastPathsAndOptimizerGuards", func(t *testing.T) {
		sources := []struct {
			name   string
			source string
		}{
			{
				name: "FusedJumpGlobalIfFalse",
				source: `<%
Option Explicit
If NoSuchFlag Then
	Response.Write "bad"
End If
%>`,
			},
			{
				name: "GlobalIncrementAssign",
				source: `<%
Option Explicit
NoSuchCount = NoSuchCount + 1
%>`,
			},
			{
				name: "InPlaceSubGlobalConst",
				source: `<%
Option Explicit
NoSuchCount = NoSuchCount - 2
%>`,
			},
		}

		for _, tc := range sources {
			t.Run(tc.name, func(t *testing.T) {
				_, err := compileAndRunASP(t, tc.source, "")
				assertVMRuntimeCode(t, err, vbscript.VariableNotDefined)
			})
		}
	})
}

// TestUndefinedCallAndOptionExplicitIntegrations covers forward declarations across #include,
// arrays vs scalars, ExecuteGlobal, JScript interop, Classes/With/Default properties, and
// cached/pooled VM isolation.
func TestUndefinedCallAndOptionExplicitIntegrations(t *testing.T) {
	t.Run("ForwardSubFunctionAndInclude", func(t *testing.T) {
		dir := t.TempDir()
		incPath := filepath.Join(dir, "helpers.inc")
		mainPath := filepath.Join(dir, "main.asp")

		incBody := `<%
Sub IncSub(ByRef target)
	target = "inc-sub"
End Sub

Function IncFunc(n)
	IncFunc = n + 10
End Function
%>`
		if err := os.WriteFile(incPath, []byte(incBody), 0600); err != nil {
			t.Fatalf("write include failed: %v", err)
		}

		mainBody := `<% Option Explicit %>
<!--#include file="helpers.inc"-->
<%
Dim a, b, c
IncSub a
Call LocalForwardSub(b)
c = IncFunc(5) & "|" & LocalForwardFunc(7)
Response.Write a & "|" & b & "|" & c

Sub LocalForwardSub(ByRef out)
	out = "local-sub"
End Sub

Function LocalForwardFunc(v)
	LocalForwardFunc = v * 2
End Function
%>`
		got, err := compileAndRunASP(t, mainBody, mainPath)
		if err != nil {
			t.Fatalf("forward/include execution failed: %v", err)
		}
		if got != "inc-sub|local-sub|15|14" {
			t.Fatalf("got %q, want %q", got, "inc-sub|local-sub|15|14")
		}
	})

	t.Run("ArraysVsScalarCall", func(t *testing.T) {
		okSource := `<%
Option Explicit
Dim fixedArr(2), dynArr
fixedArr(0) = "x"
fixedArr(1) = "y"
dynArr = Array("a", "b")
Response.Write fixedArr(1) & "|" & dynArr(0)
%>`
		got, err := compileAndRunASP(t, okSource, "")
		if err != nil {
			t.Fatalf("array indexing failed under Option Explicit: %v", err)
		}
		if got != "y|a" {
			t.Fatalf("got %q, want %q", got, "y|a")
		}

		scalarSource := `<%
Option Explicit
Dim s, y
s = 5
y = s(1)
%>`
		_, err = compileAndRunASP(t, scalarSource, "")
		assertVMRuntimeCode(t, err, vbscript.TypeMismatch)

		emptySource := `<%
Option Explicit
Dim e, y
y = e(1)
%>`
		_, err = compileAndRunASP(t, emptySource, "")
		assertVMRuntimeCode(t, err, vbscript.TypeMismatch)
	})

	t.Run("ExecuteGlobalDynamicDeclarations", func(t *testing.T) {
		source := `<%
Option Explicit
ExecuteGlobal "Dim dynVal : dynVal = 99 : Function DynDouble(v) : DynDouble = v * 2 : End Function"
Response.Write dynVal & "|" & DynDouble(dynVal)
%>`
		got, err := compileAndRunASP(t, source, "")
		if err != nil {
			t.Fatalf("ExecuteGlobal under Option Explicit failed: %v", err)
		}
		if got != "99|198" {
			t.Fatalf("got %q, want %q", got, "99|198")
		}
	})

	t.Run("CrossLanguageJScriptUnderOptionExplicit", func(t *testing.T) {
		source := `<% Option Explicit %>
<script language="JScript" runat="server">
function jsAdd(a, b) { return a + b; }
var jsConst = "js-ok";
</script>
<%
Response.Write jsAdd(20, 22) & "|" & jsConst & "|" & Math.ceil(2.1)
%>`
		got, err := compileAndRunASP(t, source, "")
		if err != nil {
			t.Fatalf("JScript interop under Option Explicit failed: %v", err)
		}
		if got != "42|js-ok|3" {
			t.Fatalf("got %q, want %q", got, "42|js-ok|3")
		}
	})

	t.Run("ClassMethodsWithAndDefaultProperties", func(t *testing.T) {
		source := `<%
Option Explicit
Class Box
	Public Label
	Public Default Property Get Item(k)
		Item = Label & ":" & k
	End Property
	Function Compute()
		implicitLocal = "cls-local"
		Compute = implicitLocal
	End Function
End Class

Dim b, dict
Set b = New Box
With b
	.Label = "box"
End With
Set dict = Server.CreateObject("Scripting.Dictionary")
dict.Add "k", "dict-val"
Response.Write b.Compute() & "|" & b("k") & "|" & dict("k")
%>`
		got, err := compileAndRunASP(t, source, "")
		if err != nil {
			t.Fatalf("Class/With/Default property failed under Option Explicit: %v", err)
		}
		if got != "cls-local|box:k|dict-val" {
			t.Fatalf("got %q, want %q", got, "cls-local|box:k|dict-val")
		}
	})

	t.Run("CachedProgramAndPooledVMReuse", func(t *testing.T) {
		declaredSrc := `<%
Option Explicit
Dim declaredVal
declaredVal = "cached-ok"
Response.Write declaredVal
%>`
		declCompiler := NewASPCompiler(declaredSrc)
		if err := declCompiler.Compile(); err != nil {
			t.Fatalf("compile failed: %v", err)
		}
		declProg := cachedProgramFromCompiler(declCompiler)

		got, err := runCachedProgram(t, declProg)
		if err != nil {
			t.Fatalf("in-memory cached program failed: %v", err)
		}
		if got != "cached-ok" {
			t.Fatalf("got %q, want %q", got, "cached-ok")
		}

		// Simulate disk-deserialized CachedProgram where legacy GlobalNames is nil and
		// symbol metadata comes from GlobalPreludeNames + UserGlobalNames + UserDeclaredGlobals.
		diskProg := declProg
		diskProg.GlobalNames = nil
		gotDisk, err := runCachedProgram(t, diskProg)
		if err != nil {
			t.Fatalf("disk-mode cached program failed: %v", err)
		}
		if gotDisk != "cached-ok" {
			t.Fatalf("disk-mode got %q, want %q", gotDisk, "cached-ok")
		}

		undefCompiler := NewASPCompiler("<%\nOption Explicit\nResponse.Write NoSuchCachedVar\n%>")
		if err := undefCompiler.Compile(); err != nil {
			t.Fatalf("compile failed: %v", err)
		}
		undefProg := cachedProgramFromCompiler(undefCompiler)
		_, err = runCachedProgram(t, undefProg)
		assertVMRuntimeCode(t, err, vbscript.VariableNotDefined)
		undefDiskProg := undefProg
		undefDiskProg.GlobalNames = nil
		_, err = runCachedProgram(t, undefDiskProg)
		assertVMRuntimeCode(t, err, vbscript.VariableNotDefined)

		// Verify pooled VM reuse does not leak ExecuteGlobal declarations across requests.
		poolSource := `<%
Option Explicit
If Request.QueryString("define") = "1" Then
	ExecuteGlobal "Dim dynPool : dynPool = 7"
End If
Response.Write dynPool
%>`
		poolCompiler := NewASPCompiler(poolSource)
		if err := poolCompiler.Compile(); err != nil {
			t.Fatalf("compile failed: %v", err)
		}
		poolProg := cachedProgramFromCompiler(poolCompiler)
		PurgeVMProgramPools()
		defer PurgeVMProgramPools()

		vm1 := AcquireVMFromCachedProgram(poolProg)
		host1 := NewMockHost()
		var out1 bytes.Buffer
		host1.SetOutput(&out1)
		host1.Request().QueryString.Add("define", "1")
		vm1.SetHost(host1)
		err1 := vm1.Run()
		host1.Response().Flush()
		vm1.Release()
		if err1 != nil {
			t.Fatalf("first pooled request failed: %v", err1)
		}
		if out1.String() != "7" {
			t.Fatalf("first pooled request got %q, want %q", out1.String(), "7")
		}

		vm2 := AcquireVMFromCachedProgram(poolProg)
		defer vm2.Release()
		host2 := NewMockHost()
		var out2 bytes.Buffer
		host2.SetOutput(&out2)
		host2.Request().QueryString.Add("define", "0")
		vm2.SetHost(host2)
		err2 := vm2.Run()
		host2.Response().Flush()
		assertVMRuntimeCode(t, err2, vbscript.VariableNotDefined)
	})
}
