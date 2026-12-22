//! Finds the hyperlinks of a sheet and their relationships without a scan.

use std::collections::BTreeSet;

use sheetkit_xml::relationships::{rel_types, Relationship, Relationships};
use sheetkit_xml::worksheet::{Hyperlink, Hyperlinks, WorksheetXml};

use super::{
    describe_link, hyperlink_ref_key, HyperlinkInfo, HyperlinkRefKey, HyperlinkType, ValidHyperlink,
};

/// Where the hyperlinks of one sheet and its relationships are.
///
/// The index belongs to the two lists it was built from and changes them only
/// together with itself. Whoever changes them in another way must drop it;
/// [`Self::is_current`] detects most omissions, and debug builds all of them.
pub(crate) struct HyperlinkIndex {
    links: Slots,
    relationships: Slots,
    /// Coordinates of each link, `None` for a reference that does not parse,
    /// with its slot.
    references: BTreeSet<(Option<HyperlinkRefKey>, u64)>,
    /// Relationship ID that each link names, with the slot of the link.
    link_ids: BTreeSet<(IdKey, u64)>,
    /// ID of each relationship, with its slot.
    relationship_ids: BTreeSet<(IdKey, u64)>,
    /// The numbers from 1 to below `first_unchecked` that no ID has.
    free_numbers: BTreeSet<usize>,
    first_unchecked: usize,
}

/// What the lookup of a relationship ID compares. IDs with equal text have
/// equal keys.
#[derive(Clone, Debug, PartialEq, Eq, PartialOrd, Ord)]
enum IdKey {
    /// `n` of an ID that reads as `rId{n}`, also as `rId007`.
    Number(usize),
    Other(String),
}

impl IdKey {
    fn of(id: &str) -> Self {
        let number = id.strip_prefix("rId").and_then(|n| n.parse().ok());
        number.map_or_else(|| Self::Other(id.to_string()), Self::Number)
    }
}

/// Lasting names for the items of a list from whose middle items are removed.
/// Slots ascend in list order, so a binary search finds the position of one.
#[derive(Default)]
struct Slots {
    order: Vec<u64>,
    next: u64,
}

impl Slots {
    /// The slot of an item that was appended to the list.
    fn push(&mut self) -> u64 {
        let slot = self.next;
        self.order.push(slot);
        self.next += 1;
        slot
    }

    fn position(&self, slot: u64) -> Option<usize> {
        self.order.binary_search(&slot).ok()
    }

    /// Remove the items with `slots`, which ascend, from `list`.
    fn remove<T>(&mut self, list: &mut Vec<T>, slots: &[u64]) -> Vec<T> {
        let positions: Vec<usize> = slots
            .iter()
            .filter_map(|slot| self.position(*slot))
            .collect();
        take_positions(&mut self.order, &positions);
        take_positions(list, &positions)
    }
}

/// Remove the items at `positions`, which ascend, from `list`. Only the items
/// from the first position on move.
fn take_positions<T>(list: &mut Vec<T>, positions: &[usize]) -> Vec<T> {
    let (Some(&first), Some(&last)) = (positions.first(), positions.last()) else {
        return Vec::new();
    };
    let mut wanted = positions.iter().copied().peekable();
    let mut position = first;
    let is_wanted = |_: &mut T| {
        position += 1;
        count_visit();
        wanted.next_if_eq(&(position - 1)).is_some()
    };
    list.extract_if(first..=last, is_wanted).collect()
}

/// The slots listed under `key`, in ascending order.
fn slots_of<'s, K: Clone + Ord>(
    entries: &'s BTreeSet<(K, u64)>,
    key: &K,
) -> impl Iterator<Item = u64> + 's {
    let range = (key.clone(), 0)..=(key.clone(), u64::MAX);
    entries.range(range).map(|(_, slot)| {
        count_visit();
        *slot
    })
}

fn links_of(worksheet: &WorksheetXml) -> &[Hyperlink] {
    let links = worksheet.hyperlinks.as_ref();
    links.map_or(&[], |links| &links.hyperlinks)
}

fn reference_key(reference: &str) -> Option<HyperlinkRefKey> {
    hyperlink_ref_key(reference).ok()
}

impl HyperlinkIndex {
    pub(crate) fn build(worksheet: &WorksheetXml, relationships: &Relationships) -> Self {
        let mut index = Self {
            links: Slots::default(),
            relationships: Slots::default(),
            references: BTreeSet::new(),
            link_ids: BTreeSet::new(),
            relationship_ids: BTreeSet::new(),
            free_numbers: BTreeSet::new(),
            first_unchecked: 1,
        };
        // Collected at once, because that is faster than single insertions.
        let links = links_of(worksheet);
        let slotted = |link| {
            count_visit();
            (index.links.push(), link)
        };
        let slotted: Vec<(u64, &Hyperlink)> = links.iter().map(slotted).collect();
        let references = slotted.iter();
        index.references = references
            .map(|(slot, link)| (reference_key(&link.reference), *slot))
            .collect();
        let ids = slotted.iter();
        index.link_ids = ids
            .filter_map(|(slot, link)| Some((IdKey::of(link.r_id.as_deref()?), *slot)))
            .collect();
        let relationships = relationships.relationships.iter();
        index.relationship_ids = relationships
            .map(|relationship| {
                count_visit();
                (IdKey::of(&relationship.id), index.relationships.push())
            })
            .collect();
        index
    }

    /// Whether the index still fits the two lists, as far as this shows without
    /// reading them: their lengths, and the links listed under `keys`.
    pub(crate) fn is_current(
        &self,
        worksheet: &WorksheetXml,
        relationships: &Relationships,
        mut keys: impl Iterator<Item = Option<HyperlinkRefKey>>,
    ) -> bool {
        let links = links_of(worksheet);
        let is_current = self.links.order.len() == links.len()
            && self.relationships.order.len() == relationships.relationships.len()
            && keys.all(|key| {
                key.is_none()
                    || slots_of(&self.references, &key).all(|slot| {
                        let link = self.links.position(slot).and_then(|at| links.get(at));
                        link.is_some_and(|link| reference_key(&link.reference) == key)
                    })
            });
        debug_assert!(
            !is_current || self.agrees_with(worksheet, relationships),
            "stale hyperlink index"
        );
        is_current
    }

    /// Whether the index says about the two lists what a new one would say.
    pub(crate) fn agrees_with(
        &self,
        worksheet: &WorksheetXml,
        relationships: &Relationships,
    ) -> bool {
        let links = links_of(worksheet);
        let mut ids = 0;
        let links_agree = links.iter().zip(&self.links.order).all(|(link, slot)| {
            let id = link.r_id.as_deref().map(IdKey::of);
            ids += usize::from(id.is_some());
            let key = (reference_key(&link.reference), *slot);
            self.references.contains(&key)
                && id.is_none_or(|id| self.link_ids.contains(&(id, *slot)))
        });
        let relationships = &relationships.relationships;
        let mut slotted = relationships.iter().zip(&self.relationships.order);
        let named = links.iter().filter_map(|link| link.r_id.as_deref());
        let named = named.chain(relationships.iter().map(|r| r.id.as_str()));
        let used: BTreeSet<IdKey> = named.map(IdKey::of).collect();
        let is_used = |number| used.contains(&IdKey::Number(number));
        let mut numbers = 1..self.first_unchecked;
        links_agree
            && self.references.len() == links.len()
            && self.link_ids.len() == ids
            && self.relationship_ids.len() == relationships.len()
            && slotted.all(|(relationship, slot)| {
                let key = (IdKey::of(&relationship.id), *slot);
                self.relationship_ids.contains(&key)
            })
            && numbers.all(|number| is_used(number) != self.free_numbers.contains(&number))
    }

    /// The slots of the links on `cell`: those with its coordinates in any
    /// spelling, or with the same text when it does not parse.
    fn links_on<'s>(
        &'s self,
        links: &'s [Hyperlink],
        cell: &'s str,
    ) -> impl Iterator<Item = u64> + 's {
        let key = reference_key(cell);
        slots_of(&self.references, &key).filter(move |slot| {
            let link = self.links.position(*slot).and_then(|at| links.get(at));
            key.is_some() || link.is_some_and(|link| link.reference == cell)
        })
    }

    /// The slots of the relationships with exactly this ID.
    fn relationships_with<'s, 'i>(
        &'s self,
        relationships: &'s [Relationship],
        id: &'i str,
    ) -> impl Iterator<Item = (u64, &'s Relationship)> + use<'s, 'i> {
        slots_of(&self.relationship_ids, &IdKey::of(id)).filter_map(move |slot| {
            let relationship = relationships.get(self.relationships.position(slot)?)?;
            (relationship.id == id).then_some((slot, relationship))
        })
    }

    /// See [`super::get_cell_hyperlink`].
    pub(crate) fn get(
        &self,
        worksheet: &WorksheetXml,
        relationships: &Relationships,
        cell: &str,
    ) -> Option<HyperlinkInfo> {
        let links = links_of(worksheet);
        let slot = self.links_on(links, cell).next()?;
        let link = links.get(self.links.position(slot)?)?;
        describe_link(link, |id| {
            let mut found = self.relationships_with(&relationships.relationships, id);
            found.next().map(|(_, relationship)| relationship)
        })
    }

    /// See [`super::delete_cell_hyperlink`].
    pub(crate) fn delete(
        &mut self,
        worksheet: &mut WorksheetXml,
        relationships: &mut Relationships,
        cell: &str,
    ) {
        let slots: Vec<u64> = self.links_on(links_of(worksheet), cell).collect();
        self.remove(worksheet, relationships, &slots);
    }

    /// Replace the links on the cells and ranges of `links` with `links`. The
    /// last entry for a reference wins.
    pub(crate) fn write(
        &mut self,
        worksheet: &mut WorksheetXml,
        relationships: &mut Relationships,
        links: Vec<ValidHyperlink<'_>>,
    ) {
        // Sorted by reference, then position, so that the last entry for a
        // reference ends its run.
        let mut keys: Vec<(HyperlinkRefKey, usize)> = links
            .iter()
            .enumerate()
            .map(|(index, link)| (link.key, index))
            .collect();
        keys.sort_unstable();
        let mut last: Vec<(HyperlinkRefKey, usize)> = keys
            .chunk_by(|left, right| left.0 == right.0)
            .filter_map(|run| run.last().copied())
            .collect();
        if last.is_empty() {
            return;
        }
        let mut replaced: Vec<u64> = last
            .iter()
            .flat_map(|(key, _)| slots_of(&self.references, &Some(*key)))
            .collect();
        replaced.sort_unstable();
        last.sort_unstable_by_key(|(_, index)| *index);
        let links: Vec<_> = last.iter().filter_map(|(_, at)| links.get(*at)).collect();

        // The new IDs are taken while those of the replaced links are in use.
        let ids: Vec<Option<String>> = links
            .iter()
            .map(|link| match link.link {
                HyperlinkType::Internal(_) => None,
                _ => Some(format!("rId{}", self.take_number())),
            })
            .collect();
        self.remove(worksheet, relationships, &replaced);

        let stored = worksheet
            .hyperlinks
            .get_or_insert_with(|| Hyperlinks { hyperlinks: vec![] });
        for (link, id) in links.into_iter().zip(ids) {
            let location = match link.link {
                HyperlinkType::External(url) | HyperlinkType::Email(url) => {
                    relationships
                        .relationships
                        .extend(id.clone().map(|id| Relationship {
                            id,
                            rel_type: rel_types::HYPERLINK.to_string(),
                            target: url.clone(),
                            target_mode: Some("External".to_string()),
                        }));
                    None
                }
                HyperlinkType::Internal(location) => Some(location.clone()),
            };
            let slot = self.links.push();
            self.references.insert((Some(link.key), slot));
            if let Some(id) = &id {
                self.link_ids.insert((IdKey::of(id), slot));
                let slot = self.relationships.push();
                self.relationship_ids.insert((IdKey::of(id), slot));
            }
            stored.hyperlinks.push(Hyperlink {
                reference: link.reference.clone(),
                r_id: id,
                location,
                display: link.display.map(str::to_string),
                tooltip: link.tooltip.map(str::to_string),
            });
        }
    }

    /// Remove the links with `slots`, which ascend, and the hyperlink
    /// relationships that only they used.
    fn remove(
        &mut self,
        worksheet: &mut WorksheetXml,
        relationships: &mut Relationships,
        slots: &[u64],
    ) {
        let Some(links) = &mut worksheet.hyperlinks else {
            return;
        };
        let removed = self.links.remove(&mut links.hyperlinks, slots);
        for (link, slot) in removed.iter().zip(slots) {
            self.references
                .remove(&(reference_key(&link.reference), *slot));
            if let Some(id) = &link.r_id {
                self.link_ids.remove(&(IdKey::of(id), *slot));
            }
        }

        let ids: BTreeSet<&str> = removed.iter().filter_map(|h| h.r_id.as_deref()).collect();
        let is_named = |id: &str| {
            slots_of(&self.link_ids, &IdKey::of(id)).any(|slot| {
                let link = self.links.position(slot);
                let link = link.and_then(|at| links.hyperlinks.get(at));
                link.is_some_and(|link| link.r_id.as_deref() == Some(id))
            })
        };
        let mut orphaned: Vec<u64> = ids
            .iter()
            .filter(|id| !is_named(id))
            .flat_map(|id| self.relationships_with(&relationships.relationships, id))
            .filter(|(_, relationship)| relationship.rel_type == rel_types::HYPERLINK)
            .map(|(slot, _)| slot)
            .collect();
        orphaned.sort_unstable();
        let removed = self
            .relationships
            .remove(&mut relationships.relationships, &orphaned);
        for (relationship, slot) in removed.iter().zip(&orphaned) {
            self.relationship_ids
                .remove(&(IdKey::of(&relationship.id), *slot));
        }
        for id in &ids {
            match IdKey::of(id) {
                IdKey::Number(number)
                    if (1..self.first_unchecked).contains(&number) && !self.is_used(number) =>
                {
                    self.free_numbers.insert(number);
                }
                _ => {}
            }
        }

        // If no hyperlinks remain, remove the container.
        if links.hyperlinks.is_empty() {
            worksheet.hyperlinks = None;
        }
    }

    /// Whether a relationship or a link has the ID `rId{number}`.
    fn is_used(&self, number: usize) -> bool {
        let key = IdKey::Number(number);
        slots_of(&self.relationship_ids, &key).next().is_some()
            || slots_of(&self.link_ids, &key).next().is_some()
    }

    /// The lowest number from 1 on that no ID has, for an ID that the caller
    /// adds. IDs of relationships and those that links name, also without a
    /// relationship, are in use.
    fn take_number(&mut self) -> usize {
        if let Some(number) = self.free_numbers.pop_first() {
            return number;
        }
        while self.is_used(self.first_unchecked) {
            self.first_unchecked += 1;
        }
        self.first_unchecked += 1;
        self.first_unchecked - 1
    }
}

#[cfg(test)]
thread_local! {
    /// How many list and index entries this thread has read.
    pub(crate) static VISITED: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// Count one entry for the tests that bound the work.
fn count_visit() {
    #[cfg(test)]
    VISITED.with(|visited| visited.set(visited.get() + 1));
}
