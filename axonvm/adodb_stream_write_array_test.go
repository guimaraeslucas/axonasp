/*
 * AxonASP Server
 * Copyright (C) 2026 G3pix Ltda. All rights reserved.
 *
 * Developed by Yuri Eisman (@yeisman)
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
	"net/http"
	"net/http/httptest"
	"testing"
)

// TestADODBStreamWriteByteArray verifies that Stream.Write accepts a VBScript array
// of byte values (the shape of XMLHTTP.responseBody) and writes the bytes, not the
// array's string form.
func TestADODBStreamWriteByteArray(t *testing.T) {
	out := runVBSAndGetOutput(t, `<%
Dim s
Set s = Server.CreateObject("ADODB.Stream")
s.Type = 1
s.Open
s.Write Array(72, 105, 33)
Response.Write s.Size & "|"
s.Position = 0
s.Type = 2
s.Charset = "us-ascii"
Response.Write s.ReadText
s.Close
%>`)
	if out != "3|Hi!" {
		t.Fatalf("expected %q, got %q", "3|Hi!", out)
	}
}

// TestADODBStreamWriteResponseBody verifies that XMLHTTP.responseBody can be written
// to a binary stream and comes back byte for byte.
func TestADODBStreamWriteResponseBody(t *testing.T) {
	payload := []byte{0x00, 0x7F, 0x80, 0xFF, 'o', 'k'}
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		_, _ = w.Write(payload)
	}))
	defer srv.Close()

	out := runVBSAndGetOutput(t, `<%
Dim x, s, i, b
Set x = Server.CreateObject("MSXML2.ServerXMLHTTP")
x.Open "GET", "`+srv.URL+`", False
x.Send
Set s = Server.CreateObject("ADODB.Stream")
s.Type = 1
s.Open
s.Write x.responseBody
Response.Write s.Size & "|"
s.Position = 0
b = s.Read
For i = 1 To LenB(b)
	Response.Write AscB(MidB(b, i, 1)) & ","
Next
s.Close
%>`)
	if out != "6|0,127,128,255,111,107," {
		t.Fatalf("unexpected output %q", out)
	}
}
