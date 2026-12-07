use super::*;

pub struct Matcher {
    pub needle: String,
    pub case_sensitive: bool,
    pub whole_cell: bool,
    /// Whether the query is a pattern rather than a word.
    pub regex: bool,
    /// Compiled in regex mode; `None` otherwise, and also when the pattern is
    /// one the engine refuses — nothing matches then, rather than everything.
    pub pattern: Option<Regex>,
}

impl Matcher {
    pub fn new(query: &str, case_sensitive: bool, whole_cell: bool, regex: bool) -> Self {
        // A whole-cell pattern is anchored here rather than compared after the
        // fact: a regex match is a match anywhere, which is the other mode.
        let pattern = if regex && !query.is_empty() {
            let source = if whole_cell {
                format!("^(?:{query})$")
            } else {
                query.to_owned()
            };
            RegexBuilder::new(&source)
                .case_insensitive(!case_sensitive)
                .build()
                .ok()
        } else {
            None
        };
        Self {
            needle: if case_sensitive {
                query.to_owned()
            } else {
                query.to_lowercase()
            },
            case_sensitive,
            whole_cell,
            regex,
            pattern,
        }
    }

    pub fn is_match(&self, text: &str) -> bool {
        if self.needle.is_empty() {
            return false;
        }
        if self.regex {
            return self.pattern.as_ref().is_some_and(|pattern| pattern.is_match(text));
        }
        if self.case_sensitive {
            if self.whole_cell {
                text == self.needle
            } else {
                text.contains(&self.needle)
            }
        } else {
            let text = text.to_lowercase();
            if self.whole_cell {
                text == self.needle
            } else {
                text.contains(&self.needle)
            }
        }
    }
}
