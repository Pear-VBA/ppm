# PearVBA Package Convention Specification

Version: `0.1.0`  
Status: Draft  
Repository: `PearVBA/ppm`

---

## Table of Contents

1. [Overview](#1-overview)
2. [Package Identity](#2-package-identity)
3. [Repository Structure](#3-repository-structure)
4. [Manifest - package.bas](#4-manifest--packagebas)
5. [Prefix Convention](#5-prefix-convention)
6. [Versioning](#6-versioning)
7. [Public API Contract](#7-public-api-contract)
8. [Dependencies](#8-dependencies)
9. [Compatibility Declaration](#9-compatibility-declaration)
10. [Publishing Rules](#10-publishing-rules)
11. [Prefix Registry](#11-prefix-registry)
12. [Reserved Prefixes](#12-reserved-prefixes)

---

## 1. Overview

PearVBA is a package ecosystem for VBA (Visual Basic for Applications). This document defines the conventions that all packages in the ecosystem must follow.

The core constraint driving every decision in this specification is that **VBA has a single global namespace per project**. There is no `import`, no `namespace`, no module qualifier at runtime. Two modules named `Utils` from two different packages will collide. The only viable solution is a strict naming convention enforced at publish time.

This specification covers:
- How packages are identified and versioned
- How source files must be structured
- How all public symbols must be named
- How dependencies are declared
- What is validated before a package can be published

---

## 2. Package Identity

A package is identified by its GitHub repository path:

```
{github-username}/{repository-name}
```

Examples:
```
PearVBA/vba-http
PearVBA/vba-json
someuser/vba-datetime
```

There is no separate "package name" distinct from the repository name. The repository name is the package name. This follows the Go modules model and eliminates an entire class of naming conflicts.

### Version Resolution

Versions are resolved through **Git tags** in the format `vMAJOR.MINOR.PATCH`:

```
v1.0.0
v1.2.3
v0.9.0-beta.1
```

- A tag without the `v` prefix is invalid and will not be recognized
- `latest` resolves to the highest valid semver tag in the repository
- GitHub Releases are optional - the Git tag is the source of truth
- Pre-release versions (e.g. `v1.0.0-beta.1`) are valid but are never resolved by `latest`

### Referencing a Package in a Manifest

```json
"dependencies": {
  "PearVBA/vba-http": "^1.2.0",
  "someuser/vba-json": "=2.0.0"
}
```

---

## 3. Repository Structure

The following structure is required for every package repository:

```
repo/
├── package.bas          ← manifest, required
├── src/                 ← source files, required
│   ├── EHC_Request.bas
│   └── EHC_HttpClient.cls
└── tests/               ← optional, never installed
    └── EHC_Tests.bas
```

### Rules

- `package.bas` must exist at the repository root
- `src/` directory must exist and contain at least one source file
- Only `.bas` and `.cls` files are valid inside `src/`
- Files with any other extension inside `src/` are an error at publish time
- Subdirectories inside `src/` are allowed and affect only the `@Folder` annotation on import - they have no effect on installation logic
- Everything outside `src/` is ignored during installation: tests, examples, documentation, scripts
- `.frm` files (UserForms) are not supported - they carry a binary `.frx` companion and cannot be reliably versioned or distributed
- Document modules (`ThisWorkbook`, `Sheet1`, etc.) are not distributable and must not be included in any package

---

## 4. Manifest - package.bas

The manifest is a standard VBA module named `package` with metadata stored in consecutive comment lines at the top of the file, formatted as JSON. This is the only way to embed structured metadata inside a VBA project without breaking the IDE.

### Minimal Valid Manifest

```vba
Attribute VB_Name = "package"
'@Folder("MyProject")
'{
'  "name": "vba-http",
'  "version": "1.0.0",
'  "prefix": "EHC",
'  "author": "PearVBA",
'  "license": "MIT"
'}
```

### Full Manifest with All Fields

```vba
Attribute VB_Name = "package"
'@Folder("MyProject")
'{
'  "name": "vba-http",
'  "version": "1.2.3",
'  "prefix": "EHC",
'  "author": "PearVBA",
'  "license": "MIT",
'  "description": "HTTP client for VBA",
'  "homepage": "https://github.com/PearVBA/vba-http",
'  "minOfficeVersion": "2016",
'  "platform": "windows",
'  "bitness": "any",
'  "dependencies": {
'    "PearVBA/vba-json": "^2.0.0"
'  },
'  "devDependencies": {
'    "PearVBA/vba-test": "^1.0.0"
'  },
'  "references": {
'    "MSXML2": "3.0",
'    "Scripting": "1.0"
'  }
'}
```

### Field Reference

| Field | Required | Description |
|---|---|---|
| `name` | Yes | Repository name, must match GitHub repo name exactly |
| `version` | Yes | Semver string without `v` prefix: `1.0.0` |
| `prefix` | Yes | Registered prefix for this package, e.g. `EHC` |
| `author` | Yes | GitHub username or organization name |
| `license` | Yes | SPDX license identifier, e.g. `MIT`, `Apache-2.0` |
| `description` | No | Short description, max 120 characters |
| `homepage` | No | URL to documentation or repository |
| `minOfficeVersion` | No | Minimum supported Office version, e.g. `"2016"` |
| `platform` | No | `"windows"` or `"any"` - default is `"windows"` |
| `bitness` | No | `"any"`, `"32"`, or `"64"` - required if package uses `Declare` |
| `dependencies` | No | Runtime dependencies |
| `devDependencies` | No | Development-only dependencies, not installed by consumers |
| `references` | No | COM library references required by this package |

### Notes on `devDependencies`

`devDependencies` are installed only when developing the package itself. When another project installs this package as a dependency, `devDependencies` are ignored. This mirrors npm behavior exactly.

### Notes on `references`

> **Note:** ppm is not yet implemented. The behavior described below reflects the intended design.

When ppm is available, it will not install COM references automatically - this requires administrative access and registry modification. When a package declares `references`, ppm will display a warning to the user listing all required references that must be added manually via Tools → References in the VBE.

Until ppm is available, consumers of a package must check the `references` field in `package.bas` manually and add the listed libraries themselves.

---

## 5. Prefix Convention

The prefix is the fundamental mechanism that makes package coexistence possible in VBA's global namespace. It is the author's contract with every user of the package.

### Format Rules

- **Length**: minimum 2 characters, maximum 4 characters
- **Characters**: Latin letters only (`A–Z`), no digits, no underscores, no hyphens
- **Case**: PascalCase recommended (`EHC`, `PStr`, `VHt`), written consistently
- **Uniqueness**: case-insensitive - `EHC` and `ehc` are considered the same prefix and will conflict
- **Scope**: one prefix per package - all source files in a package share the same prefix

### What Must Be Prefixed

The following table is exhaustive. Any public symbol not covered by "No" in the prefix column is a publish-time error.

| Symbol Type | Prefix Required | Example |
|---|---|---|
| Module name (`.bas`) | **Yes** | `EHC_Request.bas`, `Attribute VB_Name = "EHC_Request"` |
| Class name (`.cls`) | **Yes** | `EHC_HttpClient.cls`, `Attribute VB_Name = "EHC_HttpClient"` |
| `Public Function` | **Yes** | `Public Function EHC_Send(...)` |
| `Public Sub` | **Yes** | `Public Sub EHC_SetHeader(...)` |
| `Public Property Get/Let/Set` | **Yes** | `Public Property Get EHC_Timeout() As Long` |
| `Public Const` | **Yes** | `Public Const EHC_DEFAULT_TIMEOUT As Long = 30000` |
| `Public Enum` (type name) | **Yes** | `Public Enum EHC_Method` |
| `Public Enum` (member values) | **Yes** | `EHC_mGET = 1`, `EHC_mPOST = 2` |
| `Public Type` / UDT (type name) | **Yes** | `Public Type EHC_Options` |
| Fields inside `Type` | No | `TimeoutMs As Long` |
| `Private` anything | No | No restriction |
| Function parameters | No | `Function EHC_Send(Url As String, ...)` |
| Local variables | No | No restriction |

### The Enum Values Rule

Enum member values in VBA are injected directly into the global namespace - they behave identically to global constants. This is the most commonly missed point. Both the `Enum` type name and every member value must carry the prefix:

```vba
' Correct
Public Enum EHC_Method
    EHC_mGET = 1
    EHC_mPOST = 2
    EHC_mPUT = 3
    EHC_mDELETE = 4
End Enum

' Wrong - member values pollute global namespace without prefix
Public Enum EHC_Method
    GET = 1
    POST = 2
End Enum
```

The sub-prefix after the package prefix (`m` in `EHC_m`) is recommended for enum members to keep names readable. The sub-prefix is free-form but must be consistent within one enum.

### Internal Symbols - the `p` Prefix

VBA has no `internal` visibility. To mark symbols as internal to the package (accessible across modules within the package but not intended for external use), use `p` prepended to the package prefix:

```vba
' Public API - stable, part of semver contract
Public Function EHC_Send(...) As String
Public Type EHC_Options

' Internal API - unstable, may change in any version
Public Function pEHC_BuildRequestString(...) As String
Public Type pEHC_RequestState_
Attribute VB_Name = "pEHC_Utils"
```

Rules for internal symbols:
- Format: `p` + package prefix + `_` + name
- Module names follow the same pattern: `pEHC_Utils`
- Internal symbols are `Public` at the VBA level (required for cross-module access) but are not part of the package's public API contract
- Breaking changes to internal symbols do not require a MAJOR version bump
- Users who call internal symbols do so at their own risk - no stability guarantee

---

## 6. Versioning

All packages must use [Semantic Versioning 2.0.0](https://semver.org/): `MAJOR.MINOR.PATCH`.

In `package.bas` the version is written without the `v` prefix: `"version": "1.2.3"`. The corresponding Git tag must be `v1.2.3`.

### What Constitutes a Breaking Change (MAJOR bump)

- Renaming any public symbol (function, module, class, const, enum, type)
- Removing any public symbol
- Changing a function parameter: type, order, or count of required parameters
- Changing the return type of a function
- Changing the underlying value of a `Public Enum` member

### What Is Not a Breaking Change (MINOR or PATCH)

- Adding a new public function, module, or class
- Adding an optional parameter to the end of an existing function (`Optional ByVal foo As String = ""`)
- Changing internal (`pPFX_`) implementation
- Bug fixes that do not change public signatures

### Version 0.x.x

Packages with a major version of `0` provide no stability guarantees. Any release may contain breaking changes. This must be clearly communicated in the package README.

### Version Ranges in Dependencies

| Range | Meaning |
|---|---|
| `"^1.2.0"` | `>= 1.2.0` and `< 2.0.0` |
| `"~1.2.0"` | `>= 1.2.0` and `< 1.3.0` |
| `"=1.2.0"` | exactly `1.2.0` |
| `"*"` | latest - strongly discouraged |

---

## 7. Public API Contract

Because VBA has no `export` keyword, the public API of a package is defined by convention:

> **A symbol is part of the public API if and only if it carries the package prefix.**

A `Public Function` without the package prefix is technically accessible but is not considered part of the public API. However, unlike in many languages, in VBA a prefixless `Public Function` still occupies the global namespace and can collide with symbols from other packages.

Therefore: **every `Public` symbol in `src/` must carry either the package prefix or the internal `p`-prefix. A `Public` symbol with no prefix at all is a hard publish error, not a warning.**

There are no exceptions. If a symbol needs to be shared between modules inside the package, make it internal (`pEHC_`) not naked-public.

---

## 8. Dependencies

### Conflict Resolution Strategy

> **Note:** ppm is not yet implemented. The behavior described below reflects the intended design.

When ppm is available, it will use **Minimum Version Selection** (as used by Go modules):

- If package A requires `^1.2.0` and package B requires `^1.3.0`, ppm will install `1.3.0` - the highest of the minimum requested versions
- This is deterministic and requires no lock file in the common case

A conflict that cannot be resolved automatically:
- Package A requires `=1.2.0` and package B requires `=1.5.0` - this will be a hard error and the user must resolve it manually

### COM References

COM library dependencies (Excel object model, Scripting, MSXML2, etc.) are declared in `references` but are never installed automatically. When ppm is available and a package with `references` is installed, it will output:

```
Warning: package EHC requires the following COM references.
Please add them manually via Tools → References in the VBE:
  - MSXML2 3.0
  - Scripting 1.0
```

Until ppm is available, consumers must check the `references` field in `package.bas` and add the listed libraries manually.

---

## 9. Compatibility Declaration

### Office Version

```json
"minOfficeVersion": "2016"
```

Valid values: `"2010"`, `"2013"`, `"2016"`, `"2019"`, `"2021"`, `"365"`.  
If omitted, no minimum version is assumed - use with caution.

### Platform

```json
"platform": "windows"
```

Valid values: `"windows"`, `"any"`.  
Default if omitted: `"windows"`.  
Note: Mac VBA lacks FileSystemObject, Shell32, and many WinAPI functions. A package that only uses pure VBA logic with no external dependencies may declare `"any"`.

### Bitness

```json
"bitness": "any"
```

Valid values: `"any"`, `"32"`, `"64"`.  
**Required** if the package contains any `Declare` statement (WinAPI calls).  
If a package uses `Declare` and `bitness` is not declared, publish is rejected with an error.

A package that uses `LongPtr` and properly conditionally compiles for both platforms may declare `"any"`.

---

## 10. Publishing Rules

### Hard Errors - publish is rejected

- `prefix` field is missing from `package.bas`
- Any `Public` symbol in `src/` has no prefix (neither package prefix nor `p`-prefix)
- The prefix is already registered to a different package in the prefix registry
- The prefix matches any entry in the Reserved Prefixes list (Section 12)
- A source file in `src/` has an extension other than `.bas` or `.cls`
- Executable code exists at module level outside any `Sub` or `Function` (runs on import)
- Any file in `src/` contains `Auto_Open`, `Workbook_Open`, or `Document_Open`
- Package contains a `.frm` file anywhere
- `Declare` statement present in any source file, but `bitness` is not declared in manifest
- Prefix is shorter than 2 or longer than 4 characters
- Prefix contains characters other than Latin letters

### Warnings - publish proceeds, author is notified

- `license` field is missing
- `minOfficeVersion` field is missing
- `description` field is missing
- Version is `0.x.x`
- Package has no `tests/` directory

### Prefix Immutability

Once a prefix is registered to a package, it cannot be changed. If an author wants to use a different prefix, they must publish a new package with a new repository name. This protects all existing users from unexpected namespace shifts.

---

## 11. Prefix Registry

The prefix registry lives at `PearVBA/ppm-registry` as a single file `prefixes.json`:

```json
{
  "EHC": "PearVBA/vba-http",
  "JSN": "PearVBA/vba-json",
  "PStr": "someuser/vba-strings"
}
```

### Registering a Prefix

**Phase 0 (current - manual process):**

1. Fork `PearVBA/ppm-registry`
2. Add one line to `prefixes.json`: `"YOUR_PREFIX": "your-github/your-repo"`
3. Open a Pull Request with title: `Register prefix YOUR_PREFIX for your-github/your-repo`
4. Wait for review and merge - typically within 48 hours

**Rules for PR acceptance:**
- Prefix must not conflict with any existing entry (case-insensitive comparison)
- Prefix must not appear in the Reserved Prefixes list
- Prefix must conform to format rules (2–4 Latin letters)
- The referenced repository must exist and be public
- The referenced repository must contain a `package.bas` with a matching `prefix` field

**Phase 1 (future - automated via ppm CLI):**

`ppm publish` will handle prefix registration automatically using the author's GitHub personal access token to open the PR programmatically.

---

## 12. Reserved Prefixes

The following prefixes are permanently reserved and cannot be registered by any package author. Attempting to register or publish with any of these prefixes will result in a hard error.

### Microsoft Office and VBA Runtime

These prefixes are too close to the Microsoft namespace and would cause confusion or actual collisions with built-in identifiers:

```
VB, VBA, VBE
MSO, MS
XL, XLS, XLSX, XLM
WRD, DOC, DOCX
PPT, PPTX
OFC, OFF
ACC, MDB, ACCDB
OUT, OLK
VST, VSD
PUB
ONE
PRJ
```

### Common VBA Built-in Names

These are generic enough to be claimed by many packages simultaneously, creating ecosystem fragmentation:

```
STR, INT, LNG, DBL, SNG, CUR, DEC, BYT, BOL, OBJ, VAR, DAT
ARR, COL, DCT, LST, SET, MAP, SEQ
ERR, EXC, DBG, LOG
IO, FS, FSO
FN, FNC, SUB, MOD
NEW, CLS, OOP
GET, SET, LET, PUT
ADD, DEL, REM, UPD
RUN, EXE, CMD, CLI
```

### Reserved for PearVBA Core Ecosystem

These prefixes are reserved for official packages published under the `PearVBA` organization:

```
PPM
PAR
PFX
PKG
```

### Ambiguous or Confusing Short Prefixes

Two-character prefixes that are inherently ambiguous and should not be claimable:

```
AB, CD, EF, GH, IJ, KL, MN, OP, QR, ST, UV, WX, YZ
AA, BB, CC, DD, EE, FF, GG, HH, II, JJ, KK, LL, MM
NN, OO, PP, QQ, RR, SS, TT, UU, VV, WW, XX, YY, ZZ
```

### Total Reserved Count

The reserved list contains approximately 100 prefixes. Given that 3-character prefixes alone yield 17,576 possible combinations, the reserved list blocks less than 1% of the available namespace.

---

*This specification is versioned alongside the `PearVBA/ppm` repository. Breaking changes to the spec itself require a MAJOR version bump of the spec version at the top of this document.*
