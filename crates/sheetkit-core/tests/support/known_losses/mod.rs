//! Content that a save still loses. Temporary: the unit that fixes a part
//! family empties its file, and this module goes away with the last entry.
//!
//! Entries are generated, not written; see `package_fidelity.rs`.

use std::collections::{BTreeMap, BTreeSet};

pub mod comments;
pub mod doc_props;
pub mod drawing;
pub mod pivot;
pub mod shared_strings;
pub mod styles;
pub mod workbook;
pub mod worksheet;

/// Scenarios, open modes, part, and location as in `xml_inventory`. Several
/// scenarios or modes are joined by `|`, and `*` stands for all of them. A
/// location that ends in `/**` stands for an element with all its attributes,
/// text and descendants in the input.
pub type KnownLoss = (&'static str, &'static str, &'static str, &'static str);

/// A single loss: scenario, open mode, part, location.
pub type Loss = (String, String, String, String);

/// Part families: file name, the start of the part names that belong to it,
/// and its entries. The first match counts.
const FAMILIES: &[(&str, &[&str], &[KnownLoss])] = &[
    (
        "worksheet",
        &["xl/worksheets/", "xl/tables/", "xl/slicers/"],
        worksheet::KNOWN_LOSSES,
    ),
    ("styles", &["xl/styles.xml"], styles::KNOWN_LOSSES),
    (
        "shared_strings",
        &["xl/sharedStrings.xml"],
        shared_strings::KNOWN_LOSSES,
    ),
    ("pivot", &["xl/pivot"], pivot::KNOWN_LOSSES),
    ("doc_props", &["docProps/"], doc_props::KNOWN_LOSSES),
    (
        "comments",
        &[
            "xl/comments",
            "xl/threadedComments/",
            "xl/persons/",
            "xl/drawings/vmlDrawing",
            "xl/drawings/_rels/vmlDrawing",
        ],
        comments::KNOWN_LOSSES,
    ),
    (
        "drawing",
        &["xl/drawings/", "xl/charts/", "xl/media/"],
        drawing::KNOWN_LOSSES,
    ),
    ("workbook", &[""], workbook::KNOWN_LOSSES),
];

/// The names that entries may use, and the content of the input.
pub struct Universe<'a> {
    pub scenarios: &'a [&'a str],
    pub modes: &'a [&'a str],
    /// Part and location of everything that can be lost.
    pub locations: &'a BTreeSet<(String, String)>,
}

impl Universe<'_> {
    /// Every entry of every file as single losses. Panics when an entry names
    /// an unknown scenario or mode, repeats another one, matches nothing, or is
    /// in the wrong file.
    pub fn known_losses(&self) -> BTreeSet<Loss> {
        let mut losses = BTreeSet::new();
        for (family, _, entries) in FAMILIES {
            for entry @ (scenarios, modes, part, location) in *entries {
                assert_eq!(*family, family_of(part), "wrong file for {entry:?}");
                let paths = match location.strip_suffix("/**") {
                    Some(element) => self.subtree(part, element),
                    None => vec![location.to_string()],
                };
                assert!(!paths.is_empty(), "nothing matches {entry:?}");
                for scenario in split(scenarios, self.scenarios) {
                    for mode in split(modes, self.modes) {
                        for path in &paths {
                            let loss = (
                                scenario.clone(),
                                mode.clone(),
                                part.to_string(),
                                path.clone(),
                            );
                            assert!(losses.insert(loss), "{path} is repeated in {entry:?}");
                        }
                    }
                }
            }
        }
        losses
    }

    /// The source text of every file for `losses`, by file name.
    pub fn render(&self, losses: &BTreeSet<Loss>) -> BTreeMap<String, String> {
        // Scenarios and modes by part and location.
        let mut runs: BTreeMap<(&str, &str), BTreeSet<(&str, &str)>> = BTreeMap::new();
        for (scenario, mode, part, path) in losses {
            let entry = runs.entry((part, path)).or_default();
            entry.insert((scenario, mode));
        }
        // Part, location and scenarios last, so that sorting keeps each part
        // together.
        let mut entries: BTreeSet<[String; 4]> = BTreeSet::new();
        for ((part, path), lost_in) in &runs {
            let same = |path: &str| runs.get(&(*part, path)) == Some(lost_in);
            let whole = |element: &str| {
                let subtree = self.subtree(part, element);
                subtree.len() > 1 && subtree.iter().all(|path| same(path))
            };
            if ancestors(path).any(whole) {
                continue;
            }
            let location = if whole(path) {
                format!("{path}/**")
            } else {
                path.to_string()
            };
            for (modes, scenarios) in self.group(lost_in) {
                entries.insert([part.to_string(), location.clone(), scenarios, modes]);
            }
        }

        let mut lists: BTreeMap<&str, String> = FAMILIES
            .iter()
            .map(|(family, _, _)| (*family, String::new()))
            .collect();
        for [part, location, scenarios, modes] in entries {
            let list = lists.entry(family_of(&part)).or_default();
            list.push_str(&source_line([scenarios, modes, part, location]));
        }
        lists
            .into_iter()
            .map(|(family, list)| {
                let list = match list.as_str() {
                    "" => "&[]".to_string(),
                    entries => format!("&[\n{entries}]"),
                };
                let source = format!(
                    "use super::KnownLoss;\n\npub const KNOWN_LOSSES: &[KnownLoss] = {list};\n"
                );
                (format!("{family}.rs"), source)
            })
            .collect()
    }

    /// The location `element` with everything below it in `part`.
    fn subtree(&self, part: &str, element: &str) -> Vec<String> {
        let start = (part.to_string(), element.to_string());
        self.locations
            .range(start..)
            .take_while(|(name, path)| name == part && path.starts_with(element))
            .map(|(_, path)| path)
            .filter(|path| {
                let rest = &path[element.len()..];
                rest.is_empty() || rest.starts_with(['/', '@'])
            })
            .cloned()
            .collect()
    }

    /// Joins the scenarios that share the same modes: (modes, scenarios).
    fn group(&self, lost_in: &BTreeSet<(&str, &str)>) -> Vec<(String, String)> {
        let mut by_scenario: BTreeMap<&str, BTreeSet<&str>> = BTreeMap::new();
        for (scenario, mode) in lost_in {
            by_scenario.entry(scenario).or_default().insert(mode);
        }
        let mut by_modes: BTreeMap<BTreeSet<&str>, BTreeSet<&str>> = BTreeMap::new();
        for (scenario, modes) in by_scenario {
            by_modes.entry(modes).or_default().insert(scenario);
        }
        by_modes
            .into_iter()
            .map(|(modes, scenarios)| (join(&modes, self.modes), join(&scenarios, self.scenarios)))
            .collect()
    }
}

/// One entry as rustfmt writes it.
fn source_line(fields: [String; 4]) -> String {
    let fields = fields.map(|field| format!("{field:?}"));
    let line = fields.join(", ");
    if line.len() <= 60 {
        return format!("    ({line}),\n");
    }
    let fields = fields.map(|field| format!("        {field},\n"));
    format!("    (\n{}    ),\n", fields.concat())
}

/// The elements that contain `path`, from the outside in.
fn ancestors(path: &str) -> impl Iterator<Item = &str> {
    // Slashes and at signs inside a key in brackets do not separate names.
    let mut depth = 0usize;
    path.char_indices().filter_map(move |(index, character)| {
        match character {
            '[' | '{' => depth += 1,
            ']' | '}' => depth = depth.saturating_sub(1),
            '/' | '@' if depth == 0 => return Some(&path[..index]),
            _ => {}
        }
        None
    })
}

fn family_of(part: &str) -> &'static str {
    FAMILIES
        .iter()
        .find(|(_, prefixes, _)| prefixes.iter().any(|prefix| part.starts_with(prefix)))
        .map(|(family, _, _)| *family)
        .expect("the last family matches every part")
}

fn split(names: &str, all: &[&str]) -> Vec<String> {
    if names == "*" {
        return all.iter().map(ToString::to_string).collect();
    }
    let names: Vec<String> = names.split('|').map(str::to_string).collect();
    for name in &names {
        assert!(all.contains(&name.as_str()), "unknown name {name:?}");
    }
    names
}

/// Joins `names` in the order of `all`.
fn join(names: &BTreeSet<&str>, all: &[&str]) -> String {
    if names.len() == all.len() {
        return "*".to_string();
    }
    let ordered: Vec<&str> = all
        .iter()
        .copied()
        .filter(|name| names.contains(name))
        .collect();
    ordered.join("|")
}
