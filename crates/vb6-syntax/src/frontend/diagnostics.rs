//! Diagnostic (syntax error) collector for the VB6 parser.
//!
//! On a syntax error the parser records a `Diagnostic` and *continues* parsing,
//! reproducing VB6's "recover and continue" posture: each error pushes a
//! `Diagnostic` and parsing resumes.  No `longjmp`, no global flags.
//!
//! The `code` field matches VB6's 16-bit error codes (e.g. `0x9c6f` =
//! "Expected expression").  Unknown codes are used as-is.

use crate::frontend::token::Span;

/// VB6 compile-error codes (code == the VB6 string-resource id, shown in decimal).
pub const ERR_EXPECTED_END_SUB: u32 = 0x9c8f; // 40079
pub const ERR_EXPECTED_END_FUNCTION: u32 = 0x9c90; // 40080
pub const ERR_AFTER_END_OF_PROCEDURE: u32 = 0x9c91; // 40081
pub const ERR_BLOCK_IF_WITHOUT_END_IF: u32 = 0x9c92; // 40082
pub const ERR_WHILE_WITHOUT_WEND: u32 = 0x9c93; // 40083
pub const ERR_DO_WITHOUT_LOOP: u32 = 0x9c94; // 40084
pub const ERR_FOR_WITHOUT_NEXT: u32 = 0x9c95; // 40085
pub const ERR_ELSE_WITHOUT_IF: u32 = 0x9c96; // 40086
pub const ERR_END_IF_WITHOUT_BLOCK_IF: u32 = 0x9c97; // 40087
pub const ERR_NEXT_WITHOUT_FOR: u32 = 0x9c98; // 40088
pub const ERR_LOOP_WITHOUT_DO: u32 = 0x9c99; // 40089
pub const ERR_WEND_WITHOUT_WHILE: u32 = 0x9c9a; // 40090
pub const ERR_EXIT_FOR_OUTSIDE_FOR: u32 = 0x9c9b; // 40091
pub const ERR_EXIT_DO_OUTSIDE_DO: u32 = 0x9c9c; // 40092
pub const ERR_EXIT_FUNCTION_NOT_ALLOWED: u32 = 0x9ca2; // 40098
pub const ERR_EXIT_SUB_NOT_ALLOWED: u32 = 0x9ca3; // 40099
pub const ERR_CASE_ELSE_OUTSIDE_SELECT: u32 = 0x9ca9; // 40105
pub const ERR_CASE_WITHOUT_SELECT: u32 = 0x9caa; // 40106
pub const ERR_STATEMENT_BEFORE_FIRST_CASE: u32 = 0x9d95; // 40341
pub const ERR_PROPERTY_PROCEDURES_INCONSISTENT: u32 = 0x9c83; // 40067
pub const ERR_EXPECTED_ARRAY: u32 = 0x9c8a; // 40074
pub const ERR_DUPLICATE_DECLARATION: u32 = 0x9c9f; // 40095
pub const ERR_INVALID_ATTRIBUTE_IN_PROCEDURE: u32 = 0x9cd3; // 40147
pub const ERR_INVALID_NEW_KEYWORD: u32 = 0x9d9c; // 40348
pub const ERR_PUBLIC_TYPE_IN_PRIVATE_MODULE: u32 = 0x9da0; // 40352
pub const ERR_PUBLIC_MEMBER_NOT_ALLOWED: u32 = 0x9da8; // 40360
pub const ERR_END_SELECT_WITHOUT_SELECT: u32 = 0x9cab; // 40107
pub const ERR_SELECT_WITHOUT_END_SELECT: u32 = 0x9cac; // 40108
pub const ERR_EXPECTED_END_PROPERTY: u32 = 0x9cbe; // 40126
pub const ERR_EXIT_PROPERTY_NOT_ALLOWED: u32 = 0x9cbf; // 40127
pub const ERR_END_WITH_WITHOUT_WITH: u32 = 0x9cc6; // 40134
pub const ERR_EXPECTED_END_WITH: u32 = 0x9cc7; // 40135
pub const ERR_INVALID_NEXT_VARIABLE: u32 = 0x9ccd; // 40141
pub const ERR_FOR_VARIABLE_IN_USE: u32 = 0x9cce; // 40142
pub const ERR_ARRAY_ALREADY_DIMENSIONED: u32 = 0x9c77; // 40055
pub const ERR_DUPLICATE_OPTION: u32 = 0x9c78; // 40056
pub const ERR_DEFTYPE_AFTER_DECLARATION: u32 = 0x9c79; // 40057
pub const ERR_DUPLICATE_DEFTYPE: u32 = 0x9c7a; // 40058
pub const ERR_OPTION_PRIVATE_IN_OBJECT_MODULE: u32 = 0xdec9; // 57033
pub const ERR_CC_WITHOUT_IF: u32 = 0xdebd; // 57021
pub const ERR_CC_DUPLICATE_ELSE: u32 = 0xdebe; // 57022
pub const ERR_CC_ELSEIF_AFTER_ELSE: u32 = 0xdebf; // 57023
pub const ERR_CC_IF_NOT_TERMINATED: u32 = 0xdec0; // 57024
pub const ERR_CC_DUPLICATE_DEFINITION: u32 = 0xdec7; // 57031
pub const ERR_END_TYPE_OUTSIDE_TYPE: u32 = 0x9c75; // 40053
pub const ERR_STATEMENT_IN_TYPE: u32 = 0x9c76; // 40054
pub const ERR_END_ENUM_OUTSIDE_ENUM: u32 = 0xe356; // 58198
pub const ERR_TYPE_WITHOUT_MEMBERS: u32 = 0x9cfc; // 40188
pub const ERR_ENUM_WITHOUT_MEMBERS: u32 = 0xdf43; // 57155
pub const ERR_IDENTIFIER_TOO_LONG: u32 = 0x9c6d; // 40045
pub const ERR_INVALID_CHARACTER: u32 = 0x9c6c; // 40044
pub const ERR_TYPE_CHARACTER_MISMATCH: u32 = 0x9ca6; // 40102
pub const ERR_TOO_MANY_DIMENSIONS: u32 = 0x9c80; // 40064
pub const ERR_TOO_MANY_ARGUMENTS: u32 = 0x9c81; // 40065
pub const ERR_STATEMENT_TOO_COMPLEX: u32 = 0x9c6e; // 40046
pub const ERR_TOO_MANY_LINE_CONTINUATIONS: u32 = 0x9d00; // 40192
pub const ERR_OUT_OF_MEMORY: u32 = 7;
pub const ERR_INVALID_FIXED_STRING_LENGTH: u32 = 0x9cb0; // 40112
pub const ERR_MUST_BE_FIRST_ON_LINE: u32 = 0x9c71; // 40049
pub const ERR_INVALID_OUTSIDE_PROCEDURE: u32 = 0x9c73; // 40051
pub const ERR_SYNTAX_ERROR: u32 = 0x9c70; // 40048
pub const ERR_NAMED_ARGUMENTS_NOT_SUPPORTED: u32 = 0x1be; // 446
pub const ERR_ARGUMENT_NOT_OPTIONAL: u32 = 0x1c1; // 449
pub const ERR_INVALID_ORDINAL: u32 = 0x1c4; // 452
pub const ERR_OVERFLOW: u32 = 6;
pub const ERR_ARRAY_ARGUMENT_MUST_BE_BYREF: u32 = 0x9ca0; // 40096
pub const ERR_PROPERTY_ARGUMENT_REQUIRED: u32 = 0x9cbd; // 40125
pub const ERR_OPTIONAL_ARRAY: u32 = 0x9ccf; // 40143
pub const ERR_PARAM_ARRAY_NOT_ARRAY: u32 = 0x9cd0; // 40144
pub const ERR_INVALID_EVENT_NAME: u32 = 0xdefb; // 57083
pub const ERR_PARAM_ARRAY_WITH_OPTIONAL: u32 = 0xdf00; // 57088
pub const ERR_LABEL_NOT_DEFINED: u32 = 0x9ca4; // 40100
/// `Not a legal object name: 'x'`: the name is carried by the diagnostic's `subject`.
pub const ERR_NOT_LEGAL_OBJECT_NAME: u32 = 0x5a5c; // 23132
/// `Main can't be module, type, project, or form name`.
pub const ERR_MAIN_NOT_ALLOWED_AS_NAME: u32 = 0x5ab5; // 23221
/// `Name conflicts with existing module, project, or object library`.
pub const ERR_NAME_CONFLICTS: u32 = 0x802d; // 32813
pub const ERR_METHOD_NOT_VALID_WITHOUT_OBJECT: u32 = 0xdec8; // 57032
pub const ERR_INVALID_PROCEDURE_CALL: u32 = 5;
pub const ERR_DIVISION_BY_ZERO: u32 = 11;
pub const ERR_TYPE_MISMATCH: u32 = 13;
pub const ERR_OBJECT_VARIABLE_NOT_SET: u32 = 91;
pub const ERR_INVALID_PATTERN: u32 = 93;
pub const ERR_INVALID_USE_OF_NULL: u32 = 94;
pub const ERR_OBJECT_REQUIRED: u32 = 424;
pub const ERR_AMBIGUOUS_NAME: u32 = 0x802c; // 32812
pub const ERR_EXPECTED_FUNCTION_OR_VARIABLE: u32 = 0x9c8c; // 40076
pub const ERR_RANGE_HAS_NO_VALUES: u32 = 0x9cad; // 40109
pub const ERR_INVALID_DATA_TYPE_FOR_CONSTANT: u32 = 0x9cae; // 40110
pub const ERR_CONSTANT_EXPRESSION_REQUIRED: u32 = 0x9cb2; // 40114
pub const ERR_VARIABLE_REQUIRED: u32 = 0x9cb8; // 40120
pub const ERR_INVALID_USE_OF_OBJECT: u32 = 0x9cb9; // 40121
pub const ERR_METHOD_OR_DATA_MEMBER_NOT_FOUND: u32 = 0x1cd; // 461
pub const ERR_INVALID_QUALIFIER: u32 = 0x9c9e; // 40094
pub const ERR_QUALIFIER_MUST_BE_COLLECTION: u32 = 0x9cb6; // 40118

/// A single recoverable parse diagnostic.
#[derive(Debug, Clone, PartialEq)]
pub struct Diagnostic {
    /// VB6 error code = VB6 string-resource id (e.g. `0x9c6f` = "Expected:
    /// <various>", `0xdee1` = "Only valid in object module"). See
    /// [`message_for_code`]. `0` = synthetic (no VB6 equivalent).
    pub code: u32,
    /// Source span where the error was detected.
    pub span: Span,
    /// For `0x9c6f` ("Expected: X") errors, the name of the expected token
    /// (e.g. `"Then"`, `")"`, `"Identifier"`). `None` for generic errors.
    pub label: Option<&'static str>,
    /// For diagnostics that quote a name (`Not a legal object name: 'x'`), that name.
    pub subject: Option<String>,
}

impl Diagnostic {
    pub fn new(code: u32, span: Span) -> Self {
        Self { code, span, label: None, subject: None }
    }

    pub fn with_label(code: u32, span: Span, label: &'static str) -> Self {
        Self { code, span, label: Some(label), subject: None }
    }

    /// A diagnostic whose message quotes `subject`.
    pub fn with_subject(code: u32, span: Span, subject: String) -> Self {
        Self { code, span, label: None, subject: Some(subject) }
    }

    /// A diagnostic whose message names an identifier.
    pub fn with_name(code: u32, span: Span, name: &str) -> Self {
        Self::with_subject(code, span, name.to_string())
    }

    /// Human-readable text for this diagnostic.
    ///
    /// For `0x9c6f` with a label, returns `"Expected: <label>"`.
    /// For other codes, returns the VB6 message text, or `None` if unknown.
    pub fn message(&self) -> Option<String> {
        if self.code == 0x9c6f {
            return Some(match self.label {
                Some(label) => format!("Expected: {label}"),
                None => "Expected: <token>".to_string(),
            });
        }
        if let (ERR_NOT_LEGAL_OBJECT_NAME, Some(subject)) = (self.code, &self.subject) {
            return Some(format!("Not a legal object name: '{subject}'"));
        }
        if let (ERR_AMBIGUOUS_NAME, Some(subject)) = (self.code, &self.subject) {
            return Some(format!("Ambiguous name detected: {subject}"));
        }
        message_for_code(self.code).map(|s| s.to_string())
    }
}

/// Map a diagnostic code to its VB6 message text (without label substitution).
///
/// Prefer [`Diagnostic::message`] when you have a `Diagnostic`, since it
/// incorporates the `label` field for `0x9c6f` errors.
pub fn message_for_code(code: u32) -> Option<&'static str> {
    Some(match code {
        0x9c6f => "Expected: <token>",                      // 40047
        0xdee1 => "Only valid in object module",            // 57057
        0x9caf => "Variable not defined",                   // 40111
        0x9c9f => "Duplicate declaration in current scope", // 40095
        ERR_INVALID_PROCEDURE_CALL => "Invalid procedure call or argument",
        ERR_OVERFLOW => "Overflow",
        7 => "Out of memory",
        ERR_DIVISION_BY_ZERO => "Division by zero",
        ERR_TYPE_MISMATCH => "Type mismatch",
        ERR_OBJECT_VARIABLE_NOT_SET => "Object variable or With block variable not set",
        ERR_INVALID_PATTERN => "Invalid pattern string",
        ERR_OBJECT_REQUIRED => "Object required",
        ERR_INVALID_USE_OF_NULL => "Invalid use of Null",
        ERR_EXPECTED_FUNCTION_OR_VARIABLE => "Expected Function or variable",
        ERR_RANGE_HAS_NO_VALUES => "Range has no values",
        ERR_INVALID_DATA_TYPE_FOR_CONSTANT => "Invalid data type for constant",
        ERR_CONSTANT_EXPRESSION_REQUIRED => "Constant expression required",
        ERR_INVALID_USE_OF_OBJECT => "Invalid use of object",
        ERR_INVALID_QUALIFIER => "Invalid qualifier",
        ERR_QUALIFIER_MUST_BE_COLLECTION => "Qualifier must be collection",
        0xdec4 => "Too many local, nonstatic variables", // 57028
        0x23 => "Sub or Function not defined",              // 35
        0x1cd => "Method or data member not found",         // 461
        0x9c74 => "Invalid inside procedure",               // 40052
        0xdeff => "Invalid inside Enum",                    // 57087
        0xdefa => "Assignment to constant not permitted",   // 57082
        54 => "Bad file mode",
        448 => "Named argument not found",
        449 => "Argument not optional",
        450 => "Wrong number of arguments or invalid property assignment",
        40067 => "Definitions of property procedures for the same property are inconsistent, or property procedure has an optional parameter, a ParamArray, or an invalid Set final parameter",
        40074 => "Expected array",
        40093 => "Can't assign to array",
        40120 => "Variable required - can't assign to this expression",
        40148 => "Function call on left-hand side of assignment must return Variant or Object",
        40128 => "Named argument already specified",
        40136 => "Invalid or unqualified reference",
        40119 => "For Each control variable must be Variant or Object",
        40137 => "For Each control variable on arrays must be Variant",
        40139 => "For Each may only iterate over a collection object or an array",
        40140 => "User-defined type may not be passed ByVal",
        40149 => "Invalid ReDim",
        57094 => "Can't assign to read-only property",
        57150 => "Event not found",
        ERR_LABEL_NOT_DEFINED => "Label not defined",
        ERR_METHOD_NOT_VALID_WITHOUT_OBJECT => "Method not valid without suitable object",
        ERR_SYNTAX_ERROR => "Syntax error",
        ERR_ARRAY_ARGUMENT_MUST_BE_BYREF => "Array argument must be ByRef",
        ERR_PROPERTY_ARGUMENT_REQUIRED => "Argument required for Property Let or Property Set",
        ERR_OPTIONAL_ARRAY => "Optional argument must be Variant or intrinsic type with a default value",
        ERR_PARAM_ARRAY_NOT_ARRAY => "ParamArray must be declared as an array of Variant",
        ERR_INVALID_EVENT_NAME => "Invalid event name",
        ERR_PARAM_ARRAY_WITH_OPTIONAL => "Can't have paramarrays with optional arguments",
        ERR_INVALID_OUTSIDE_PROCEDURE => "Invalid outside procedure",
        ERR_MUST_BE_FIRST_ON_LINE => "Must be first statement on the line",
        ERR_IDENTIFIER_TOO_LONG => "Identifier too long",
        ERR_INVALID_CHARACTER => "Invalid character",
        ERR_TYPE_CHARACTER_MISMATCH => "Type-declaration character does not match declared data type",
        ERR_TOO_MANY_DIMENSIONS => "Too many dimensions",
        ERR_TOO_MANY_ARGUMENTS => "Too many arguments",
        ERR_STATEMENT_TOO_COMPLEX => "Statement too complex",
        ERR_NAMED_ARGUMENTS_NOT_SUPPORTED => "Object doesn't support named arguments",
        ERR_INVALID_ATTRIBUTE_IN_PROCEDURE => "Invalid attribute in Sub or Function",
        ERR_INVALID_NEW_KEYWORD => "Invalid use of New keyword",
        ERR_PUBLIC_TYPE_IN_PRIVATE_MODULE => {
            "Cannot define a Public user-defined type within a private object module"
        }
        ERR_PUBLIC_MEMBER_NOT_ALLOWED => {
            "Constants, fixed-length strings, arrays, user-defined types and Declare statements \
             not allowed as Public members of object modules"
        }
        ERR_TOO_MANY_LINE_CONTINUATIONS => "Too many line continuations",
        ERR_INVALID_ORDINAL => "Invalid ordinal",
        ERR_INVALID_FIXED_STRING_LENGTH => "Invalid length for fixed-length string",
        ERR_END_TYPE_OUTSIDE_TYPE => "Statement invalid outside Type block",
        ERR_STATEMENT_IN_TYPE => "Statement invalid inside Type block",
        ERR_END_ENUM_OUTSIDE_ENUM => "Invalid outside Enum",
        ERR_TYPE_WITHOUT_MEMBERS => "User-defined type without members not allowed",
        ERR_ENUM_WITHOUT_MEMBERS => "Enum without members not allowed",
        ERR_ARRAY_ALREADY_DIMENSIONED => "Array already dimensioned",
        ERR_DUPLICATE_OPTION => "Duplicate Option statement",
        ERR_DEFTYPE_AFTER_DECLARATION => "Deftype statements must precede declarations",
        ERR_DUPLICATE_DEFTYPE => "Duplicate Deftype statement",
        ERR_OPTION_PRIVATE_IN_OBJECT_MODULE => "Option Private Module not permitted in a object module",
        ERR_CC_WITHOUT_IF => "An # ElseIf, # Else, or # EndIf must be preceded by an # If clause",
        ERR_CC_DUPLICATE_ELSE => "An # Else clause must be preceded by an # If",
        ERR_CC_ELSEIF_AFTER_ELSE => "An # ElseIf must be preceded by an # If or # ElseIf and followed by an # Else or # EndIf",
        ERR_CC_DUPLICATE_DEFINITION => "Duplicate definition",
        ERR_CC_IF_NOT_TERMINATED => "You must terminate the # If block with an # EndIf",
        ERR_EXPECTED_END_SUB => "Expected End Sub",
        ERR_EXPECTED_END_FUNCTION => "Expected End Function",
        ERR_AFTER_END_OF_PROCEDURE => "Only comments may appear after End Sub, End Function, or End Property",
        ERR_BLOCK_IF_WITHOUT_END_IF => "Block If without End If",
        ERR_WHILE_WITHOUT_WEND => "While without Wend",
        ERR_DO_WITHOUT_LOOP => "Do without Loop",
        ERR_FOR_WITHOUT_NEXT => "For without Next",
        ERR_ELSE_WITHOUT_IF => "Else without If",
        ERR_END_IF_WITHOUT_BLOCK_IF => "End If without block If",
        ERR_NEXT_WITHOUT_FOR => "Next without For",
        ERR_LOOP_WITHOUT_DO => "Loop without Do",
        ERR_WEND_WITHOUT_WHILE => "Wend without While",
        ERR_EXIT_FOR_OUTSIDE_FOR => "Exit For not within For...Next",
        ERR_EXIT_DO_OUTSIDE_DO => "Exit Do not within Do...Loop",
        ERR_EXIT_FUNCTION_NOT_ALLOWED => "Exit Function not allowed in Sub or Property",
        ERR_EXIT_SUB_NOT_ALLOWED => "Exit Sub not allowed in Function or Property",
        ERR_CASE_ELSE_OUTSIDE_SELECT => "Case Else outside Select Case",
        ERR_CASE_WITHOUT_SELECT => "Case without Select Case",
        ERR_STATEMENT_BEFORE_FIRST_CASE => "Statements and labels invalid between Select Case and first Case",
        ERR_END_SELECT_WITHOUT_SELECT => "End Select without Select Case",
        ERR_SELECT_WITHOUT_END_SELECT => "Select Case without End Select",
        ERR_EXPECTED_END_PROPERTY => "Expected End Property",
        ERR_EXIT_PROPERTY_NOT_ALLOWED => "Exit Property not allowed in Function or Sub",
        ERR_END_WITH_WITHOUT_WITH => "End With without With",
        ERR_EXPECTED_END_WITH => "Expected End With",
        ERR_INVALID_NEXT_VARIABLE => "Invalid Next control variable reference",
        ERR_FOR_VARIABLE_IN_USE => "For control variable already in use",
        ERR_NOT_LEGAL_OBJECT_NAME => "Not a legal object name",
        ERR_MAIN_NOT_ALLOWED_AS_NAME => "Main can't be module, type, project, or form name",
        ERR_NAME_CONFLICTS => "Name conflicts with existing module, project, or object library",
        _ => return None,
    })
}

/// Accumulated diagnostics for one parse run.
///
/// Implements the "record error + continue" pattern.
/// After parsing, callers check [`Diagnostics::has_errors`].
#[derive(Debug, Default, Clone)]
pub struct Diagnostics {
    items: Vec<Diagnostic>,
    /// What the conditional-compilation lines reported. Those lines are all read before any
    /// statement is, so their errors come first; [`Diagnostics::merge_directive_pass`] puts them
    /// ahead of the others.
    directive_pass: Vec<Diagnostic>,
}

impl Diagnostics {
    pub fn new() -> Self {
        Self::default()
    }

    /// Record a diagnostic at `span` with the given VB6 error `code`.
    pub fn push(&mut self, code: u32, span: Span) {
        self.items.push(Diagnostic::new(code, span));
    }

    /// Record a diagnostic built elsewhere.
    pub fn push_diagnostic(&mut self, diagnostic: Diagnostic) {
        self.items.push(diagnostic);
    }

    /// Record a diagnostic whose message quotes `subject`.
    pub fn push_subject(&mut self, code: u32, span: Span, subject: String) {
        self.items.push(Diagnostic::with_subject(code, span, subject));
    }

    /// Record an `0x9c6f` ("Expected: X") diagnostic with a specific token label.
    pub fn push_labeled(&mut self, code: u32, span: Span, label: &'static str) {
        self.items.push(Diagnostic::with_label(code, span, label));
    }

    /// Record a diagnostic found while reading the conditional-compilation lines.
    pub fn push_directive_pass(&mut self, diagnostic: Diagnostic) {
        self.directive_pass.push(diagnostic);
    }

    /// Record these diagnostics, in order, among the ordinary ones.
    pub fn extend(&mut self, diagnostics: Vec<Diagnostic>) {
        self.items.extend(diagnostics);
    }

    /// Remove and return every diagnostic recorded after the first `len`.
    pub fn split_off(&mut self, len: usize) -> Vec<Diagnostic> {
        self.items.split_off(len.min(self.items.len()))
    }

    /// Put what the conditional-compilation lines reported ahead of everything else.
    pub fn merge_directive_pass(&mut self) {
        if self.directive_pass.is_empty() {
            return;
        }
        let mut merged = std::mem::take(&mut self.directive_pass);
        merged.append(&mut self.items);
        self.items = merged;
    }

    /// Record a diagnostic built elsewhere, ahead of the first one with `code` when there is one.
    pub fn push_diagnostic_before(&mut self, code: u32, diagnostic: Diagnostic) {
        match self.items.iter().position(|d| d.code == code) {
            Some(at) => self.items.insert(at, diagnostic),
            None => self.items.push(diagnostic),
        }
    }

    /// Record a diagnostic built elsewhere, ahead of the first one with `code` that starts after
    /// `position`, when there is one.
    pub fn push_diagnostic_before_position(&mut self, code: u32, position: u32, diagnostic: Diagnostic) {
        match self.items.iter().position(|d| d.code == code && d.span.start > position) {
            Some(at) => self.items.insert(at, diagnostic),
            None => self.items.push(diagnostic),
        }
    }

    /// Number of diagnostics recorded so far.
    pub fn len(&self) -> usize {
        self.items.len()
    }

    pub fn is_empty(&self) -> bool {
        self.items.is_empty() && self.directive_pass.is_empty()
    }

    /// Drop every diagnostic after the first `len`.
    pub fn truncate(&mut self, len: usize) {
        self.items.truncate(len);
    }

    /// Drop every diagnostic from `from` on except the one at `index`.
    pub fn keep_one_from(&mut self, from: usize, index: usize) {
        let kept = self.items[index].clone();
        self.items.truncate(from);
        self.items.push(kept);
    }

    /// The reading of a line stops at its first syntax error: drops the syntax errors that
    /// follow another one in the same logical line. `line_ends` says where the lines end.
    pub fn keep_first_syntax_error_of_lines(&mut self, line_ends: &[u32]) {
        let mut stopped = std::collections::HashSet::new();
        self.items.retain(|d| {
            let line = line_ends.partition_point(|end| *end < d.span.start);
            let syntax = is_syntax_error(d.code);
            if !(syntax || d.code == ERR_OVERFLOW) {
                return true;
            }
            let first = !stopped.contains(&line);
            stopped.insert(line);
            first || !syntax
        });
    }

    pub fn has_errors(&self) -> bool {
        !self.is_empty()
    }

    pub fn items(&self) -> &[Diagnostic] {
        &self.items
    }

    pub fn into_items(mut self) -> Vec<Diagnostic> {
        self.merge_directive_pass();
        self.items
    }
}

#[cfg(test)]
#[path = "tests/diagnostics.rs"]
mod tests;

/// Whether `code` says that a line cannot be read, as opposed to what is wrong with a line that
/// can.
pub fn is_syntax_error(code: u32) -> bool {
    matches!(code, 0x9c6c | 0x9c6d | 0x9c6f | 0x9c70)
}
