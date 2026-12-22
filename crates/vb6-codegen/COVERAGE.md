# P-code emission coverage

Goal: emit every p-code sequence VB6 emits for a standard (`CompilationType=-1`) module.

Status legend:
- **emit** - produces bytes; covered by an exact test.
- **GAP** - reachable from VB6 source, not yet emitting (must close).
- **ext** - only reachable via external type libraries / COM objects.
- **unreached** - no current lowering constructs this node.

## Procedure terminator (`0x14`)

Every procedure ends with one implicit-return opcode `0x14`, appended after the body and
line-table backpatching whatever the last statement was, with no de-duplication: `Exit Sub`
emits its own `0x14`, so `Sub Main() : Exit Sub : End Sub` ends in two.

## COM-free single-procedure surface

The full grammar-derived corpus (every literal form, operator × type,
The full corpus of literal forms, operator x type, statements and array/string/Variant
operations for a single COM-free procedure is emitted end to end, each cell with an exact test:
all scalar types load/store/coercion; arithmetic, logical and comparison operators; string
concat/compare/fixed-length/Mid/LSet; fixed and dynamic arrays with ReDim; Const folding; all
control flow (If/While/Do/For/Select Case, GoTo/labels, Exit For/Do, On Error GoTo); the
statement line-number table; per-procedure Static locals.

## Constant table

One table per module, shared by string literals, called procedures and runtime
functions, class descriptors and interfaces, item lists and type descriptors,
and by all procedures. An entry is numbered at the first operand that names it,
in code order. `lower_module` returns the table and, per procedure, each
operand's offset and index.

## Expression / statement node opcodes

| op | what | status |
|----|------|--------|
| 0x0b–0x0e | unary/most expr leaves | emit |
| 0x0f | name-ref classify | unreached (class 1 typed name reference and class 4 node-flag update are unimplemented) |
| 0x10–0x15, 0x18, 0x1a | typed leaves/coercions | emit |
| 0x24 | (group) | emit |
| 0x2c | assignment statement | emit (common scalar: RHS + resolved store); GAP: dispatch-binding LHS, array/special LHS, object stack-arg pass-through, object-typed LHS, ByRef-init store, LHS member sub-expression |
| 0x2d | assignment (0x10-child) | emit (scalar); GAP: object-typed child fallthrough |
| 0x2f–0x3b | arithmetic/logical group | emit |
| 0x3e, 0x3f | compare group | emit |
| 0x41 | argument list | emit; GAP op-class 3 |
| 0x42, 0x43 | dispatch type | emit (common + dispatch-binding sub-path) |
| 0x44–0x50 | builtins / conversions | emit |
| 0x51, 0x52 | operator classify | emit (class 0–5); n/a class 6/7 (degenerate) |
| 0x53–0x59 | group | emit |
| 0x5a | complex binary op | emit |
| 0x5c | group | emit |
| 0x5d | type-library-driven cast | ext |
| 0x5e, 0x5f | group | emit |
| 0x60 | member-reference coercion | emit (common path); GAP dispatch/late-bound sub-path + member sub-expression |
| 0x61 | call | unreached (calls are emitted directly by `lower_call` / `lower_class_method_call`) |
| 0x63, 0x65–0x67 | group | emit |
| 0x68 | object child | emit (trailing word); GAP object-child attribute path |
| 0x69 | binary-operation setup | emit (common); GAP ByRef stack-init variant |
| 0x6a–0x6e | instruction group | emit |
| 0x72 | type-node builder | unreached |
| 0x73 | group | emit |
| 0x14(0x17), 0x5d | external type-library paths | ext |

## Reference / value-emitter sub-dispatch

| path | status |
|------|--------|
| reference kinds 1/2/3/5/6/7 | emit |
| reference kind 0xa | emit (the sub-case the wired descriptor builders reach); GAP: the second sub-case |
| reference kind 4 | GAP: needs a further descriptor field and a finalize-emit mode |
| value-emitter kinds 8/9/0xb + typed store | emit |
| value-emitter finalize / re-entry coercion tail | emit |
| store-with-conversion outside the modelled type-offset range | unreached (the UDT field store never sets flag `0x8000`); GAP once a construct does |
| binding-emit tail: type/expression coercion propagation | emit (standalone routine) |
| binding-emit tail: member-record binding descriptor | emit (common + COM-bypass case); GAP: the live slot-table path |
| binding-emit tail: operator descriptor for a resolved binding | emit (scratch descriptor only); GAP: the result descriptor, which needs a side table that is not modelled |

## Front-half wiring

The binder resolves the common name-reference context and the resolver classifies member
access (category 4) when a construct supplies a resolved binding. Remaining gaps are object/COM
member resolution and front-end wiring of routines that already exist; the binding-emit tail
is not yet reachable end to end.

## Constructs outside the surface above

These were never exercised by the COM-free single-procedure push and their
status is presently **GAP**:

- Procedure calls beyond the by-ref common path (see 0x61 above), multi-
  procedure modules.
- User-defined types (`Type...End Type`): field access/assignment, arrays of
  UDTs, UDTs as parameters.
- Property Get/Let/Set declarations.
- Objects: `With`, `For Each`, late-bound member access (`.`/`!`), `Me`,
  `AddressOf`. (`Is` and `TypeOf...Is` are described under "Object operators".) (`Set`/`New`/`Nothing` for a plain object
  local are covered for the shapes described in "`Set` assignment to a
  plain object local" below.)
- `WithEvents`, `RaiseEvent`, event declarations.
- `Declare` (DLL import) declarations.
- Optional parameters with default values; `ParamArray`.
- File I/O: the forms listed under "File I/O statements" below as not
  implemented.
  (The `Debug` object is covered: it is stripped entirely; see below.)
- `RSet`; `MidB`/`MidB$` spellings; multi-dimensional array element load
  (store is covered); non-`Long` multi-dimensional element store; module-
  level `Const` folding; name-form date literals. (`ReDim Preserve` itself
  is covered, see below
  found while re-verifying it.)
- `GoSub`/`Return`; `On...GoTo`/`On...GoSub` (list form); `Resume`/
  `Resume Next`/`Resume <label>`; `Stop`; `End`; `Error n` as a statement;
  `Exit For`/`Exit Do` (status not rechecked since the
  original push).
- Module directives with no proc-body opcodes (`Option Explicit/Base/Compare`,
  `DefType`, `Attribute`).

## Object operators

- `a Is b`: both references, then `fb d2`; the result is a Boolean.
- `TypeOf x Is T`: the reference, then `fe 8d <idx>`, where `idx` is the
  constant-table entry of `T`'s interface (a class, or `Object`). A Variant
  `x` is passed by address and uses `fc 6f <idx>`.
- A class has one interface entry, shared by the type test, the cast `3d` and
  the second operand of a vtable call.

Operands lowered: `Nothing`; `Object` locals and `ByVal`/`ByRef` parameters
and module variables; class-typed locals (`As New` creates the instance
first); Variant locals (`Is` converts them with `fc 71`).

Rejected, not lowered yet: function, method and property results and `New`
(owned references needing a temporary and its release); array elements and
record or class members; parenthesised operands; `Me` (class modules are not
lowered); Variant parameters, module variables and static locals; class-typed
static locals, parameters and module variables (no frame layout); a
module-qualified type name.

## Class-member vtable dispatch slot numbering

A `Dim o As New Class1` member access (`o.Field`, `o.Prop`, `o.Method`) emits
a `0x0d <slot>` vtable call whose 2-byte slot operand is assigned by
`resolve_class_member_slots` (vb6-sema `binder.rs`): walk the class's members
in strict source-declaration order, base `0x1c` (the 7-method IDispatch/
IUnknown prefix × 4), stride 4 — a scalar field takes a Get and a Let slot, an
object-typed field additionally a Set slot, and a single property accessor or
a `Sub`/`Function` one slot each; a non-exposed `Private` member is not a
dispinterface member and consumes no slot.

- scalar fields of mixed types (`Long`/`Double`/`String`) — every scalar field
  is 2 slots regardless of type;
- 5 fields accessed in an order different from declaration — the slot value
  follows declaration order, not access order;
- `Get`-only, `Let`-only, and combined `Get`+`Let`+`Set` properties — each
  accessor is its own independent slot in source order, no slot sharing;
- an object-typed field interleaved between two scalar fields — 3 slots, and
  the following scalar's slots shift past all three;
- a `Sub` and a `Function` interleaved with fields and a property — 1 slot
  each, positionally;
- a bare `Private` field between two `Public` fields — 0 slots (subsequent
  members are **not** shifted);
- declaration-order permutations of the same members — slots follow source
  order (not alphabetical/type order).

## Class-member access and method calls

- Get: the out-temp and object addresses, object resolve `0x24`, vtable call `0x0d`, then the
  temp is read back: `0x6c` (Long), `0x6f` (Double), `0x3e` (String: take the BSTR and zero the
  temp, consumed by the move store `0x31`), `0x51` (Object, consumed by `Set` with `0x19`).
- Let: the value is staged (`0x59`; Double uses `fd c9`; String is copy-stored with `0x43` and
  released with `0x2f` after the call). A plain field store pushes the value directly.
- Set: the value is staged with `fd 9c` and released with `0x1a` after the call. Only
  Object-typed Set parameters are implemented.
- Method arguments: a same-type plain variable is passed by address (ByRef) or loaded by size
  (ByVal); literals and expressions passed ByRef, and every Object argument, are staged.
  A Function result goes through its own temp. String temps are released with `0x2f`/`0x32`,
  Object temps with `0x1a`/`0x29`; releasing both kinds after one value-position call is a GAP.
- GAP: two or more ByRef Object arguments copied back from typed locals in one call; a
  non-variable Variant argument; UDT arguments; ByVal arrays (not expressible in source).

## `Set` assignment to a plain object local

`Set localVar = v` where `localVar` is a bare `Dim x As ClassName` /
`Dim x As New ClassName` identifier (not `o.Field` — that's the vtable-
dispatch path above) is lowered in `lower_set_plain_object_local`
(`lower/assign.rs`). Three source forms are implemented, all
from one `Sub Main` exercising all three against a single class in sequence:

- `Set o = New ClassName` — `fd f4 <create-idx>` (construct) then `19 <dest>`
  (pop, AddRef, release-old-and-store).
- `Set o = otherObjLocal` where `otherObjLocal` was declared `As New` — `04
  <src>` (LdAddr) then `56 <create-idx>` (lazy-fetch: construct on first null
  access, otherwise a plain owned load) then `fc f8 <dest>` (pop,
  release-old-and-store, no AddRef — steals the reference `56` already owns).
- `Set o = Nothing` — `fc 63` (push literal 0) then `3d <type-idx>` (coerce to
  the target's declared class) then `19 <dest>` (AddRef-store; safe on null).

Each source form's operand (`<create-idx>`/`<type-idx>`) indexes the constant
table in first-use order: a class has one create entry and one interface
entry.

Not implemented (these
return an error rather than guess): `New` of a class other than the target's
declared type; a Set-source local NOT declared `As New` (only the lazy-fetch
opcode is implemented — a plain object local's read-as-Set-source may use a
different opcode); a var-to-var copy across two different
classes.

Fixture: `e2e_set_new_reassign_nothing`.

## Class-method call: Array argument (ByRef)

The array variable's address is stored into a temp of the same region as a Long argument
 (`04 <src>`, `59 <temp>`); nothing further is pushed.

## Class-method call: UDT argument

A `Public` class method cannot take a UDT in a Standard EXE project (classes are Private
there), so only Friend/Private forms could apply; they are not implemented.

## ReDim Preserve: first use

The first `ReDim Preserve` of an array in a procedure with a bare upper bound does not push the
lower bound 0; later ones do.

## Module-level Const

A module-level `Const` is folded at its use sites like a local one.

## Declare (DLL import)

A `Declare` has no p-code of its own. GAP: the call-site sequence for a DLL call.

## Debug object statements

`Debug.Print` / `Debug.Assert` emit nothing.

## File I/O statements

Lowered:

- `Open` with any path (a string variable or literal, a concatenation, or a
  number variable converted to a string), any channel expression, `Len=`, and
  every mode, access and lock clause.
- `Close` with no channel, one or several channels (closed last listed first).
- `Print #` and `Write #`: every separator, empty entries, `Spc`, `Tab`, and
  values of every intrinsic type, including Variant variables and string
  concatenations.
- `Input #` into plain variables, `Line Input #` into a String or Variant
  variable.
- `Get` and `Put`, with or without a record number, on plain variables of an
  intrinsic type or a fixed-length string.
- `Seek`, `Lock` and `Unlock` in every range form, `Name`.

Variables may be locals, `Static` locals, `ByVal` or `ByRef` parameters or
module variables.

Not implemented (lowering panics with the reason):

- `Width #`.
- Array elements, record members, whole arrays and records as operands; a
  temporary copy for an expression written by `Put`.
- String or Variant results of calls, and property reads, as operands.
- Fixed-length strings in `Print #`, `Write #`, `Input #`, `Line Input #` and
  as a path.
- Objects as `Print #`, `Write #` or `Input #` items.
- Compile-time conversion of constants (a non-integer constant used as a
  number, joined constants, a constant used as a path other than a string).

`Reset` is an ordinary library procedure, not a statement.
