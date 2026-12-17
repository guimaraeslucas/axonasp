//go:build wasm || lib_g3zip_disabled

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

// G3Zip is the disabled stub for the G3Zip library.
type G3Zip struct{}

// G3ZipEntry is the disabled stub for G3Zip archive item entries.
type G3ZipEntry struct{}

func (vm *VM) newG3ZipObject() Value {
	panicLibraryDisabled("g3zip", "G3Zip library")
	return Value{Type: VTEmpty}
}

func (vm *VM) newG3ZipObjectWithProgID(progID string) Value {
	panicLibraryDisabled("g3zip", "G3Zip library")
	return Value{Type: VTEmpty}
}

func (z *G3Zip) DispatchPropertyGet(propertyName string) Value {
	return Value{Type: VTEmpty}
}

func (z *G3Zip) DispatchPropertySet(propertyName string, args []Value) bool {
	return false
}

func (z *G3Zip) DispatchMethod(methodName string, args []Value) Value {
	return Value{Type: VTEmpty}
}

func (z *G3Zip) Close() {}

func (e *G3ZipEntry) DispatchPropertyGet(propertyName string) Value {
	return Value{Type: VTEmpty}
}

func (e *G3ZipEntry) DispatchMethod(methodName string, args []Value) Value {
	return Value{Type: VTEmpty}
}
