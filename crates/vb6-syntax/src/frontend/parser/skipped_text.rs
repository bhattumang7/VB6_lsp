//! The names declared in the branches of `#If` that are not active. The text of those branches
//! is not part of the module, but a name declared there is spelled as it is written there.

use super::Parser;
use crate::frontend::token::{Kw, Lit, Token, TokenKind};

impl Parser<'_> {
    /// Takes the next token of an inactive branch; at the end of a line, declares its names.
    pub(super) fn skip_inactive_token(&mut self, tok: &Token) {
        if !matches!(tok.kind, TokenKind::Eol | TokenKind::Eof) {
            self.skipped_line.push(tok.clone());
            return;
        }
        let line = std::mem::take(&mut self.skipped_line);
        let reserved = |tok: &Token| tok.sym.is_some_and(|sym| self.scanner.is_reserved(sym as u32));
        for index in (Line { tokens: &line, reserved: &reserved }).declared() {
            self.declare_name(&line[index]);
        }
        for pair in line.windows(2) {
            if let (TokenKind::Kw(Kw::Lib), Some(Lit::Str(library))) = (&pair[0].kind, &pair[1].lit) {
                self.scanner.context().declare_name(library);
            }
        }
    }
}

/// One line, of which only the declarations are read.
struct Line<'a> {
    tokens: &'a [Token],
    reserved: &'a dyn Fn(&Token) -> bool,
}

impl Line<'_> {
    fn is(&self, at: usize, kw: Kw) -> bool {
        self.tokens.get(at).is_some_and(|tok| tok.kind == TokenKind::Kw(kw))
    }

    fn is_any(&self, at: usize, words: &[Kw]) -> bool {
        words.iter().any(|&kw| self.is(at, kw))
    }

    fn is_word(&self, at: usize) -> bool {
        self.tokens.get(at).is_some_and(|tok| tok.sym.is_some())
    }

    /// Whether a word that can name a variable or a procedure stands at `at`.
    fn is_name(&self, at: usize) -> bool {
        self.is_word(at) && !self.tokens[at].bracketed && !(self.reserved)(&self.tokens[at])
    }

    /// The indices of the tokens that name what the line declares.
    fn declared(&self) -> Vec<usize> {
        let mut names = Vec::new();
        let mut at = 0;
        if self.is_name(0) && self.is(1, Kw::Colon) {
            names.push(0);
            at = 2;
        } else if self.is_type_member() {
            return vec![0];
        }
        let mut begins_statement = true;
        while at < self.tokens.len() && !self.is_any(at, &[Kw::Apos, Kw::Rem]) {
            if begins_statement {
                self.statement(at, &mut names);
            }
            begins_statement = self.is_any(at, &[Kw::Colon, Kw::Then, Kw::Else]);
            at += 1;
        }
        names
    }

    /// `name As type` or `name(bounds) As type`: a member of a `Type`, which any word can name.
    fn is_type_member(&self) -> bool {
        self.is_word(0)
            && !self.tokens[0].bracketed
            && (self.is(1, Kw::As) || self.is(1, Kw::LParen) && self.is(self.after_brackets(1), Kw::As))
    }

    /// The names the statement that begins at `at` declares.
    fn statement(&self, mut at: usize, names: &mut Vec<usize>) {
        let first = at;
        while self.is_any(at, &[Kw::Public, Kw::Private, Kw::Global, Kw::Friend, Kw::Static, Kw::Dim]) {
            at += 1;
        }
        let has_modifier = at > first;
        if self.is(at, Kw::Const) {
            self.list(at + 1, names);
        } else if self.is_any(at, &[Kw::Sub, Kw::Function, Kw::Event]) {
            self.procedure(at + 1, names);
        } else if self.is(at, Kw::Property) && self.is_any(at + 1, &[Kw::Get, Kw::Let, Kw::Set]) {
            self.procedure(at + 2, names);
        } else if self.is(at, Kw::Declare) && self.is_any(at + 1, &[Kw::Sub, Kw::Function]) {
            self.procedure(at + 2, names);
        } else if self.is_any(at, &[Kw::Type, Kw::Enum]) && self.is_word(at + 1) {
            if self.tokens[at + 1].bracketed || self.is_name(at + 1) {
                names.push(at + 1);
            }
        } else if self.is(at, Kw::Implements) && !has_modifier {
            names.extend(self.is_name(at + 1).then_some(at + 1));
        } else if has_modifier {
            self.list(at, names);
        }
    }

    /// The names of a list of variables or constants, up to the first item that has none.
    fn list(&self, mut at: usize, names: &mut Vec<usize>) {
        loop {
            at += usize::from(self.is(at, Kw::WithEvents) && self.is_name(at + 1));
            if !self.is_name(at) {
                return;
            }
            names.push(at);
            at = self.item_end(at + 1);
            if !self.is(at, Kw::Comma) {
                return;
            }
            at += 1;
        }
    }

    /// The name of a procedure and those of its parameters.
    fn procedure(&self, name: usize, names: &mut Vec<usize>) {
        if !self.is_name(name) {
            return;
        }
        names.push(name);
        let mut at = name + 1;
        while at < self.tokens.len() && !self.is_any(at, &[Kw::LParen, Kw::Colon, Kw::Apos, Kw::Rem]) {
            at += 1;
        }
        if !self.is(at, Kw::LParen) {
            return;
        }
        loop {
            at += 1;
            while self.is_any(at, &[Kw::Optional, Kw::ByVal, Kw::ByRef, Kw::ParamArray]) {
                at += 1;
            }
            if !self.is_name(at) {
                return;
            }
            names.push(at);
            at = self.item_end(at + 1);
            if !self.is(at, Kw::Comma) {
                return;
            }
        }
    }

    /// Where the item of a list ends: at the comma, the closing bracket or the end of the
    /// statement after it.
    fn item_end(&self, mut at: usize) -> usize {
        while at < self.tokens.len() && !self.is_any(at, &[Kw::Comma, Kw::RParen, Kw::Colon, Kw::Apos, Kw::Rem]) {
            at = if self.is(at, Kw::LParen) { self.after_brackets(at) } else { at + 1 };
        }
        at
    }

    /// The place after the bracket that closes the one at `at`.
    fn after_brackets(&self, mut at: usize) -> usize {
        let mut depth = 0;
        while at < self.tokens.len() {
            depth += i32::from(self.is(at, Kw::LParen)) - i32::from(self.is(at, Kw::RParen));
            at += 1;
            if depth == 0 {
                break;
            }
        }
        at
    }
}
