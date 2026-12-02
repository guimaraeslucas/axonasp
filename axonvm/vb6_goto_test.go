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
	"strings"
	"testing"

	"g3pix.com.br/axonasp/v2/vbscript"
)

func TestVB6GoToAndLabels(t *testing.T) {
	// Test basic backward jump
	source1 := `<%
	Dim x
	x = 0
	MyLabel:
	x = x + 1
	If x < 5 Then GoTo MyLabel
	Response.Write x
	%>`
	out1 := runVBSAndGetOutput(t, source1)
	if out1 != "5" {
		t.Fatalf("Backward jump failed: expected '5', got %q", out1)
	}

	// Test basic forward jump
	source2 := `<%
	Response.Write "Start "
	GoTo SkipMe
	Response.Write "Middle "
	SkipMe:
	Response.Write "End"
	%>`
	out2 := runVBSAndGetOutput(t, source2)
	if out2 != "Start End" {
		t.Fatalf("Forward jump failed: expected 'Start End', got %q", out2)
	}

	// Test nested GoTo in Sub
	source3 := `<%
	Sub TestGoTo()
		Dim i
		i = 1
		Again:
		Response.Write i
		i = i + 1
		If i <= 3 Then GoTo Again
	End Sub
	TestGoTo()
	%>`
	out3 := runVBSAndGetOutput(t, source3)
	if out3 != "123" {
		t.Fatalf("Nested GoTo in Sub failed: expected '123', got %q", out3)
	}

	// Test label scoping (should fail if label is in another Sub)
	source4 := `<%
	Sub Sub1()
		MyLabelInSub1:
		Response.Write "In Sub1"
	End Sub
	Sub Sub2()
		GoTo MyLabelInSub1
	End Sub
	Sub2()
	%>`
	compiler := NewASPCompiler(source4)
	err := compiler.Compile()
	if err == nil {
		t.Fatal("Expected compile error for cross-procedure GoTo, but it compiled successfully")
	}
	if !strings.Contains(err.Error(), "Label 'mylabelinsub1' not defined in procedure 'Sub2'") {
		t.Fatalf("Expected scoping error message, got: %v", err)
	}
}

func TestVB6MultipleLabelsOnSameLine(t *testing.T) {
	source := `<%
	GoTo Label2
	Label1: Response.Write "1" : GoTo Label3
	Label2: Response.Write "2" : GoTo Label1
	Label3: Response.Write "3"
	%>`
	out := runVBSAndGetOutput(t, source)
	if out != "213" {
		t.Fatalf("Multiple labels on same line failed: expected '213', got %q", out)
	}
}

func TestVB6NumericLabels(t *testing.T) {
	// VB6 supports numeric line numbers as labels
	source := `<%
	Dim x
	x = 1
	GoTo 100
	x = 2
	100:
	Response.Write x
	%>`
	out := runVBSAndGetOutput(t, source)
	if out != "1" {
		t.Fatalf("Numeric labels failed: expected '1', got %q", out)
	}
}

func TestVB6OnErrorGoToLabelCore(t *testing.T) {
	t.Run("DivisionByZeroAndErrRaise", func(t *testing.T) {
		source := `<%
		Dim x, log
		log = ""
		On Error GoTo ErrHandler
		log = log & "before|"
		x = 1 / 0
		log = log & "never|"
		GoTo Done
		ErrHandler:
		log = log & "caught:" & Err.Number & ":" & Err.Description & "|"
		Err.Clear
		log = log & "cleared:" & Err.Number & "|"
		Done:
		On Error GoTo ErrRaiseHandler
		Err.Raise 1001, "Custom.Source", "Custom failure"
		log = log & "never2|"
		GoTo Finish
		ErrRaiseHandler:
		log = log & "raised:" & Err.Number & ":" & Err.Source & ":" & Err.Description
		Finish:
		Response.Write log
		%>`
		got := runVBSAndGetOutput(t, source)
		want := "before|caught:-2146828277:Division by zero|cleared:0|raised:1001:Custom.Source:Custom failure"
		if got != want {
			t.Fatalf("got %q, want %q", got, want)
		}
	})

	t.Run("ProcedureAndClassScope", func(t *testing.T) {
		source := `<%
		Function SafeDiv(a, b)
			On Error GoTo Handler
			SafeDiv = a / b
			Exit Function
		Handler:
			SafeDiv = -999
			Err.Clear
		End Function

		Class Worker
			Private val
			Public Property Let Value(v)
				On Error GoTo PropErr
				If v < 0 Then Err.Raise 5001, "Worker", "Negative"
				val = v
				Exit Property
			PropErr:
				val = 0
				Err.Clear
			End Property
			Public Function Compute(d)
				On Error GoTo MethodErr
				Compute = val / d
				Exit Function
			MethodErr:
				Compute = -1
				Err.Clear
			End Function
		End Class

		Dim w
		Set w = New Worker
		w.Value = -5
		Response.Write SafeDiv(10, 0) & "|" & SafeDiv(10, 2) & "|" & w.Compute(0)
		%>`
		got := runVBSAndGetOutput(t, source)
		if got != "-999|5|-1" {
			t.Fatalf("got %q, want %q", got, "-999|5|-1")
		}
	})

	t.Run("CrossProcedureOnErrorLabelRejected", func(t *testing.T) {
		source := `<%
		Sub SubA()
			Exit Sub
		TargetInA:
		End Sub
		Sub SubB()
			On Error GoTo TargetInA
		End Sub
		%>`
		compiler := NewASPCompiler(source)
		err := compiler.Compile()
		if err == nil {
			t.Fatal("expected compile error for cross-procedure On Error GoTo label")
		}
		if !strings.Contains(err.Error(), "Label 'targetina' not defined in procedure 'SubB'") {
			t.Fatalf("unexpected error: %v", err)
		}
	})

	t.Run("CrossProcedureResumeLabelRejected", func(t *testing.T) {
		source := `<%
		Sub SubA()
			Exit Sub
		TargetInA:
		End Sub
		Sub SubB()
			On Error GoTo LocalErr
			Exit Sub
		LocalErr:
			Resume TargetInA
		End Sub
		%>`
		compiler := NewASPCompiler(source)
		err := compiler.Compile()
		if err == nil {
			t.Fatal("expected compile error for cross-procedure Resume label")
		}
		if !strings.Contains(err.Error(), "Label 'targetina' not defined in procedure 'SubB'") {
			t.Fatalf("unexpected error: %v", err)
		}
	})
}

func TestVB6OnErrorGoToUnwindAndReentrancy(t *testing.T) {
	t.Run("CalleeErrorUnwindsToCallerHandler", func(t *testing.T) {
		source := `<%
		Function InnerFail(n)
			Dim localVal
			localVal = 42
			InnerFail = n / 0
		End Function

		Function MiddlePass(n)
			MiddlePass = 1 + InnerFail(n)
		End Function

		Function Outer()
			Dim keep
			keep = "ok"
			On Error GoTo OuterHandler
			keep = MiddlePass(10)
			Outer = "unreachable"
			Exit Function
		OuterHandler:
			Outer = keep & ":" & Err.Number
		End Function

		Response.Write Outer()
		%>`
		got := runVBSAndGetOutput(t, source)
		want := "ok:-2146828277"
		if got != want {
			t.Fatalf("got %q, want %q", got, want)
		}
	})

	t.Run("ReentrancyGuardPreventsInfiniteLoop", func(t *testing.T) {
		source := `<%
		Sub InnerThrowsInHandler()
			On Error GoTo LocalHandler
			Err.Raise 4100, "Inner", "first"
			Exit Sub
		LocalHandler:
			Err.Raise 4200, "Inner", "second-in-handler"
		End Sub

		On Error GoTo OuterHandler
		Call InnerThrowsInHandler()
		Response.Write "after"
		GoTo Done
		OuterHandler:
		Response.Write "outer:" & Err.Number & ":" & Err.Description
		Done:
		%>`
		got := runVBSAndGetOutput(t, source)
		want := "outer:4200:second-in-handler"
		if got != want {
			t.Fatalf("got %q, want %q", got, want)
		}
	})

	t.Run("ReentrancyTopLevelPropagatesUncaught", func(t *testing.T) {
		source := `<%
		On Error GoTo Handler
		Err.Raise 4100
		Handler:
		Err.Raise 4200
		%>`
		_, err := compileAndRunASP(t, source, "")
		var vme *VMError
		if !errors.As(err, &vme) || vme.Number != 4200 {
			t.Fatalf("expected uncaught VMError 4200 from handler, got %v", err)
		}
	})
}

func TestVB6OnErrorModesAndResume(t *testing.T) {
	t.Run("DisableWithGoTo0AndClearWithGoToMinus1", func(t *testing.T) {
		source := `<%
		Dim trace, hits
		trace = ""
		hits = 0
		On Error GoTo Handler
		Err.Raise 101
		GoTo Step2
		Handler:
		hits = hits + 1
		trace = trace & "h" & hits & ":" & Err.Number & "|"
		On Error GoTo -1
		trace = trace & "m" & hits & ":" & Err.Number & "|"
		If hits = 1 Then
			Err.Raise 102
		End If
		GoTo Step2
		Step2:
		On Error Resume Next
		Err.Raise 103
		trace = trace & "rn:" & Err.Number & "|"
		On Error GoTo 0
		trace = trace & "g0:" & Err.Number
		Response.Write trace
		%>`
		got := runVBSAndGetOutput(t, source)
		want := "h1:101|m1:0|h2:102|m2:0|rn:103|g0:0"
		if got != want {
			t.Fatalf("got %q, want %q", got, want)
		}
	})

	t.Run("GoTo0DisarmsActiveHandler", func(t *testing.T) {
		source := `<%
		On Error GoTo Handler
		On Error GoTo 0
		Err.Raise 777
		Handler:
		Response.Write "should-not-trap"
		%>`
		_, err := compileAndRunASP(t, source, "")
		var vme *VMError
		if !errors.As(err, &vme) || vme.Number != 777 {
			t.Fatalf("expected uncaught VMError 777 after On Error GoTo 0, got %v", err)
		}
	})

	t.Run("ResumeReexecutesFaultingStatement", func(t *testing.T) {
		source := `<%
		Dim d, res
		d = 0
		On Error GoTo FixZero
		res = 20 / d
		Response.Write "res=" & res
		GoTo Done
		FixZero:
		d = 4
		Resume
		Done:
		%>`
		got := runVBSAndGetOutput(t, source)
		if got != "res=5" {
			t.Fatalf("got %q, want %q", got, "res=5")
		}
	})

	t.Run("ResumeNextContinuesAfterFaultingStatement", func(t *testing.T) {
		source := `<%
		Dim x, out
		x = "keep"
		out = ""
		On Error GoTo ErrH
		x = 1 / 0
		out = out & "after=" & x
		GoTo Done
		ErrH:
		out = out & "err=" & Err.Number & "|"
		Resume Next
		Done:
		Response.Write out
		%>`
		got := runVBSAndGetOutput(t, source)
		want := "err=-2146828277|after=keep"
		if got != want {
			t.Fatalf("got %q, want %q", got, want)
		}
	})

	t.Run("ResumeLabelJumpsToRecovery", func(t *testing.T) {
		source := `<%
		Dim stage
		stage = "start"
		On Error GoTo ErrH
		Err.Raise 9001
		stage = "skipped"
		GoTo Done
		ErrH:
		stage = stage & "|err:" & Err.Number
		Resume Recover
		Recover:
		stage = stage & "|recovered:" & Err.Number
		Done:
		Response.Write stage
		%>`
		got := runVBSAndGetOutput(t, source)
		want := "start|err:9001|recovered:0"
		if got != want {
			t.Fatalf("got %q, want %q", got, want)
		}
	})

	t.Run("ResumeWithoutErrorRaisesCode20", func(t *testing.T) {
		for _, stmt := range []string{"Resume", "Resume Next", "Resume Recover\nRecover:"} {
			source := "<%\n" + stmt + "\n%>"
			_, err := compileAndRunASP(t, source, "")
			assertVMRuntimeCode(t, err, vbscript.ResumeWithoutError)
		}
	})

	t.Run("NumericAndBackwardHandlerLabels", func(t *testing.T) {
		source := `<%
		Dim tries, out
		tries = 0
		out = ""
		GoTo StartWork
		100:
		out = out & "caught:" & Err.Number & "|"
		tries = tries + 1
		Resume 200
		StartWork:
		On Error GoTo 100
		Err.Raise 555
		200:
		out = out & "tries=" & tries
		Response.Write out
		%>`
		got := runVBSAndGetOutput(t, source)
		want := "caught:555|tries=1"
		if got != want {
			t.Fatalf("got %q, want %q", got, want)
		}
	})
}

func TestVB6OnErrorGoToWithDynamicCachePoolAndOptimizer(t *testing.T) {
	t.Run("WithBlockCleanupOnErrorJump", func(t *testing.T) {
		source := `<%
		Class Item
			Public Name
		End Class
		Dim a, b, nm
		Set a = New Item
		a.Name = "outer"
		Set b = New Item
		b.Name = "inner"
		On Error GoTo ErrH
		With a
			With b
				Err.Raise 6001
			End With
		End With
		ErrH:
		' Ensure withStack was unwound back to depth 0 when On Error GoTo was armed.
		With a
			nm = .Name
		End With
		Response.Write nm & "|" & Err.Number
		%>`
		compiler := NewASPCompiler(source)
		if err := compiler.Compile(); err != nil {
			t.Fatalf("compile failed: %v", err)
		}
		vm := NewVMFromCompiler(compiler)
		host := NewMockHost()
		var buf bytes.Buffer
		host.SetOutput(&buf)
		vm.SetHost(host)
		if err := vm.Run(); err != nil {
			t.Fatalf("vm run failed: %v", err)
		}
		host.Response().Flush()
		if got := buf.String(); got != "outer|6001" {
			t.Fatalf("got %q, want %q", got, "outer|6001")
		}
		if len(vm.withStack) != 0 {
			t.Fatalf("expected empty withStack after error unwind and End With, got depth %d", len(vm.withStack))
		}
	})

	t.Run("ExecuteGlobalRemapsTargetsAndPropagatesUncaught", func(t *testing.T) {
		source := `<%
		Dim res
		res = ""
		ExecuteGlobal "Sub DynTrap()" & vbCrLf & _
			"On Error GoTo DynErr" & vbCrLf & _
			"Err.Raise 7001" & vbCrLf & _
			"Exit Sub" & vbCrLf & _
			"DynErr:" & vbCrLf & _
			"res = ""dyn:"" & Err.Number" & vbCrLf & _
			"Resume Next" & vbCrLf & _
			"End Sub"
		DynTrap()
		On Error GoTo ParentErr
		ExecuteGlobal "Err.Raise 7002"
		GoTo Done
		ParentErr:
		res = res & "|parent:" & Err.Number
		Done:
		Response.Write res
		%>`
		got := runVBSAndGetOutput(t, source)
		if got != "dyn:7001|parent:7002" {
			t.Fatalf("got %q, want %q", got, "dyn:7001|parent:7002")
		}
	})

	t.Run("CachedProgramAndPooledVMReset", func(t *testing.T) {
		src1 := `<%
		On Error GoTo H1
		Err.Raise 8001
		H1:
		Response.Write "first:" & Err.Number
		%>`
		comp1 := NewASPCompiler(src1)
		if err := comp1.Compile(); err != nil {
			t.Fatalf("compile 1 failed: %v", err)
		}
		prog1 := cachedProgramFromCompiler(comp1)
		diskProg1 := prog1
		diskProg1.GlobalNames = nil

		got1, err := runCachedProgram(t, diskProg1)
		if err != nil {
			t.Fatalf("disk cached run failed: %v", err)
		}
		if got1 != "first:8001" {
			t.Fatalf("got %q, want %q", got1, "first:8001")
		}

		// Verify Reset clears armed On Error GoTo state before reusing the same VM.
		vm := NewVMFromCompiler(comp1)
		host := NewMockHost()
		var out1 bytes.Buffer
		host.SetOutput(&out1)
		vm.SetHost(host)
		if err := vm.Run(); err != nil {
			t.Fatalf("initial pooled run failed: %v", err)
		}
		vm.resetForReuse()
		if vm.onErrorGotoActive || vm.onErrorInHandler || vm.onErrorGotoTarget != -1 || vm.onErrorResumeIP != -1 || vm.stmtStartIP != -1 {
			t.Fatalf("VM Reset left dirty On Error GoTo state: active=%v inHandler=%v target=%d resumeIP=%d stmtStartIP=%d",
				vm.onErrorGotoActive, vm.onErrorInHandler, vm.onErrorGotoTarget, vm.onErrorResumeIP, vm.stmtStartIP)
		}
	})

	t.Run("OptimizerSafetyAcrossErrorHandlers", func(t *testing.T) {
		source := `<%
		Function RunOpt()
			Dim a, b, c, msg
			a = 10
			b = a
			On Error GoTo OptErr
			If False Then
				a = 99
			End If
			c = a + 2
			Err.Raise 9100
			RunOpt = msg & ":resumed"
			Exit Function
		OptErr:
			msg = b & ":" & c & ":" & Err.Number
			Resume Next
		End Function
		Response.Write RunOpt()
		%>`
		prevVerify := bytecodeVerifyEnabled
		bytecodeVerifyEnabled = true
		defer func() { bytecodeVerifyEnabled = prevVerify }()

		compiler := NewASPCompiler(source)
		if err := compiler.Compile(); err != nil {
			t.Fatalf("compile failed: %v", err)
		}
		if problems := compiler.verifyBytecodeAlignment("test"); len(problems) > 0 {
			t.Fatalf("bytecode alignment problems: %v", problems)
		}
		got := runVBSAndGetOutput(t, source)
		if got != "10:12:9100:resumed" {
			t.Fatalf("got %q, want %q", got, "10:12:9100:resumed")
		}
	})
}
