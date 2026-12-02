# Use VB6 GoTo, Labels, and On Error GoTo Error Handling

## Overview
G3Pix AxonASP modernizes Classic ASP by supporting VB6-style `GoTo` statements, identifier and numeric labels, `On Error GoTo <label>`, `On Error GoTo -1`, and `Resume` statements alongside standard Classic ASP `On Error Resume Next` and `On Error GoTo 0`.

## Syntax
```vbscript
GoTo label
On Error GoTo label
On Error GoTo 0
On Error GoTo -1
Resume
Resume Next
Resume label
```

## Parameters and Arguments
- **label**: Required for `GoTo label`, `On Error GoTo label`, and `Resume label`. Can be an identifier followed by a colon (`MyLabel:`) or a positive decimal line number (`100:`). Labels are case-insensitive and scoped to the current procedure or top-level script block.
- **0**: Disables any active error handler (`On Error GoTo 0` clears `Err` and turns off both `On Error Resume Next` and `On Error GoTo label`).
- **-1**: Clears the active `Err` state and exits the current error-handler state (`On Error GoTo -1`) without disarming the procedure's error handler target.

## Return Values
Control-flow statements do not return values. Calling `Resume`, `Resume Next`, or `Resume label` when no error handler is active raises VBScript runtime error `20` (`Resume without error`). Referencing an undefined label or jumping across procedure boundaries raises a VBScript compile-time syntax error (`800A03EA`).

## Remarks
- **Procedure Scoping**: Labels belong strictly to the `Sub`, `Function`, `Property`, or top-level block in which they are declared. Cross-procedure `GoTo`, `On Error GoTo`, or `Resume` jumps are rejected at compile time.
- **Single-Pass Forward Resolution**: Forward references to labels declared later in the same scope are patched automatically during compilation.
- **Call-Stack Unwinding**: When a runtime error occurs inside a called `Sub`, `Function`, or `Class` method that has no active error handler, G3Pix AxonASP unwinds the call stack to the nearest caller with an active `On Error GoTo label` or `On Error Resume Next` handler and discards mid-statement temporaries and inner `With` blocks.
- **Re-entrancy Guard**: While execution is inside an `On Error GoTo label` handler, an error raised inside the handler itself does not jump back into the same handler, preventing infinite error loops. It propagates to an enclosing caller handler or halts execution unless cleared with `Resume` or `On Error GoTo -1`.
- **Resume Modes**:
  - `Resume` clears `Err` and re-executes the statement that caused the error.
  - `Resume Next` clears `Err` and continues execution at the statement immediately following the faulting statement.
  - `Resume label` clears `Err` and transfers execution to `label` in the same scope.

## Code Example
```asp
<%
Sub ProcessDivision(numerator, denominator)
    Dim result
    On Error GoTo HandleMathError

    result = numerator / denominator
    Response.Write "Result: " & result & "<br>"
    GoTo Done

HandleMathError:
    Response.Write "Trapped error " & Err.Number & ": " & Err.Description & "<br>"
    If denominator = 0 Then
        denominator = 2
        Resume
    End If
    Resume Next

Done:
    On Error GoTo 0
End Sub

Call ProcessDivision(10, 0)
%>
```
