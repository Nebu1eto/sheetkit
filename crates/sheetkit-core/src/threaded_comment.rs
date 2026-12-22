//! Threaded comments management.
//!
//! Provides functions for adding, querying, resolving, and removing
//! threaded comments (Excel 2019+ feature). Threaded comments support
//! replies and resolved state, unlike legacy comments.

use std::collections::{HashMap, HashSet};

use sheetkit_xml::comments::Comments;
use sheetkit_xml::threaded_comment::{Person, PersonList, ThreadedComment, ThreadedComments};

use crate::comment::{canonical_cell, canonical_or_given, names_cell};
use crate::error::{Error, Result};

/// Input configuration for adding a threaded comment.
#[derive(Debug, Clone, PartialEq)]
pub struct ThreadedCommentInput {
    /// Display name of the comment author.
    pub author: String,
    /// The comment text.
    pub text: String,
    /// Optional parent comment ID for replies.
    pub parent_id: Option<String>,
}

/// Input configuration for adding a person.
#[derive(Debug, Clone, PartialEq)]
pub struct PersonInput {
    /// Display name of the person.
    pub display_name: String,
    /// Optional user ID (e.g. email address).
    pub user_id: Option<String>,
    /// Optional provider ID (e.g. "ADAL").
    pub provider_id: Option<String>,
}

/// Output data for a threaded comment.
#[derive(Debug, Clone, PartialEq)]
pub struct ThreadedCommentData {
    /// Unique comment ID (GUID).
    pub id: String,
    /// Cell reference (e.g. "A1").
    pub cell_ref: String,
    /// Comment text.
    pub text: String,
    /// Author display name.
    pub author: String,
    /// Person ID (GUID).
    pub person_id: String,
    /// ISO 8601 timestamp.
    pub date_time: String,
    /// Parent comment ID (for replies).
    pub parent_id: Option<String>,
    /// Whether the comment thread is marked as resolved.
    pub done: bool,
}

/// Output data for a person.
#[derive(Debug, Clone, PartialEq)]
pub struct PersonData {
    /// Person ID (GUID).
    pub id: String,
    /// Display name.
    pub display_name: String,
    /// Optional user ID.
    pub user_id: Option<String>,
    /// Optional provider ID.
    pub provider_id: Option<String>,
}

/// Generate a random UUID v4 wrapped in curly braces.
fn generate_guid() -> String {
    format!("{{{}}}", uuid::Uuid::new_v4().to_string().to_uppercase())
}

/// Get the current UTC timestamp in ISO 8601 format with two-digit
/// fractional seconds, matching the format Excel uses for threaded comments.
fn current_timestamp() -> String {
    // Tests set the clock through `SystemTime::now()` here.
    #[cfg(test)]
    use crate::test_clock::time::SystemTime;
    #[cfg(not(test))]
    use std::time::SystemTime;
    format_timestamp(clamped_timestamp(SystemTime::now()))
}

/// `instant` as a `jiff` timestamp, clamped to the nearer end of its range,
/// -009999-01-02T01:59:59Z through 9999-12-30T22:00:00.999999999Z.
fn clamped_timestamp(instant: std::time::SystemTime) -> jiff::Timestamp {
    jiff::Timestamp::try_from(instant).unwrap_or(if instant < std::time::SystemTime::UNIX_EPOCH {
        jiff::Timestamp::MIN
    } else {
        jiff::Timestamp::MAX
    })
}

/// `timestamp` in UTC as `%Y-%m-%dT%H:%M:%S` followed by a dot and the
/// hundredths of a second, truncated. The year is written as chrono wrote
/// it, with a sign and at least four digits outside 0..=9999.
fn format_timestamp(timestamp: jiff::Timestamp) -> String {
    let utc = jiff::tz::TimeZone::UTC.to_datetime(timestamp);
    let base = crate::date_serial::CivilDateTime::from(utc).format('T');
    // The civil fraction is never negative, unlike the timestamp's.
    let centiseconds = utc.subsec_nanosecond() / 10_000_000;
    format!("{base}.{centiseconds:02}")
}

/// Generate a GUID that does not collide with any existing person or comment ID.
fn generate_unique_guid(
    person_list: &PersonList,
    threaded_comments: Option<&ThreadedComments>,
) -> String {
    loop {
        let id = generate_guid();
        let person_collision = person_list.persons.iter().any(|p| p.id == id);
        let comment_collision = threaded_comments
            .map(|tc| tc.comments.iter().any(|c| c.id == id))
            .unwrap_or(false);
        if !person_collision && !comment_collision {
            return id;
        }
    }
}

/// Find or create a person in the person list, returning their ID.
pub fn find_or_create_person(
    person_list: &mut PersonList,
    display_name: &str,
    user_id: Option<&str>,
    provider_id: Option<&str>,
) -> String {
    find_or_create_person_with_collision_check(
        person_list,
        display_name,
        user_id,
        provider_id,
        None,
    )
}

/// Find or create a person with collision checking against existing IDs.
fn find_or_create_person_with_collision_check(
    person_list: &mut PersonList,
    display_name: &str,
    user_id: Option<&str>,
    provider_id: Option<&str>,
    threaded_comments: Option<&ThreadedComments>,
) -> String {
    if let Some(existing) = person_list
        .persons
        .iter()
        .find(|p| p.display_name == display_name)
    {
        return existing.id.clone();
    }

    let id = generate_unique_guid(person_list, threaded_comments);
    person_list.persons.push(Person {
        display_name: display_name.to_string(),
        id: id.clone(),
        user_id: user_id.map(|s| s.to_string()),
        provider_id: provider_id.map(|s| s.to_string()),
        ..Default::default()
    });
    id
}

/// Add a threaded comment to a sheet's threaded comments collection.
///
/// The cell reference is validated and stored in its canonical form. A cell
/// holds one thread: a comment without a parent is refused with
/// `Error::InvalidArgument` when the cell has one already. A reply must name an
/// existing comment on the same cell and is attached to the root of its thread,
/// because threads have one level of replies. Returns the generated comment ID.
pub fn add_threaded_comment(
    threaded_comments: &mut Option<ThreadedComments>,
    person_list: &mut PersonList,
    cell: &str,
    input: &ThreadedCommentInput,
) -> Result<String> {
    let cell = canonical_cell(cell)?;
    let existing = threaded_comments
        .as_ref()
        .map_or(&[][..], |tc| tc.comments.as_slice());
    let parent_id = match &input.parent_id {
        Some(parent_id) => Some(thread_root_for_reply(existing, parent_id, &cell)?),
        None if existing.iter().any(|c| names_cell(&c.cell_ref, &cell)) => {
            return Err(Error::InvalidArgument(format!(
                "cell {cell} already has a comment thread; reply to it by setting the parent ID"
            )));
        }
        None => None,
    };

    let person_id = find_or_create_person_with_collision_check(
        person_list,
        &input.author,
        None,
        None,
        threaded_comments.as_ref(),
    );
    let comment_id = generate_unique_guid(person_list, threaded_comments.as_ref());

    let tc = threaded_comments.get_or_insert_with(ThreadedComments::default);
    tc.comments.push(ThreadedComment {
        cell_ref: cell,
        date_time: current_timestamp(),
        person_id,
        id: comment_id.clone(),
        parent_id,
        text: input.text.clone(),
        ..Default::default()
    });

    Ok(comment_id)
}

/// ID of the thread root that a reply to `parent_id` on `cell` belongs to.
///
/// Files can hold nested replies. The root is the last ancestor that exists; if
/// the parents form a cycle, it is the named parent itself. Returns
/// `Error::ThreadedCommentNotFound` for an unknown parent and
/// `Error::InvalidArgument` for one on another cell.
fn thread_root_for_reply(
    comments: &[ThreadedComment],
    parent_id: &str,
    cell: &str,
) -> Result<String> {
    let parent = comments.iter().find(|c| c.id == parent_id).ok_or_else(|| {
        Error::ThreadedCommentNotFound {
            id: parent_id.to_string(),
        }
    })?;
    if !names_cell(&parent.cell_ref, cell) {
        return Err(Error::InvalidArgument(format!(
            "comment {parent_id} is on cell {}; a reply must be on the same cell, not on {cell}",
            parent.cell_ref
        )));
    }
    if parent.parent_id.is_none() {
        return Ok(parent.id.clone());
    }
    let by_id: HashMap<&str, &ThreadedComment> =
        comments.iter().map(|c| (c.id.as_str(), c)).collect();
    let mut root = parent;
    for _ in 0..comments.len() {
        let ancestor = root.parent_id.as_deref().and_then(|id| by_id.get(id));
        match ancestor {
            Some(ancestor) => root = ancestor,
            None => return Ok(root.id.clone()),
        }
    }
    Ok(parent.id.clone())
}

/// Get all threaded comments for a sheet.
pub fn get_threaded_comments(
    threaded_comments: &Option<ThreadedComments>,
    person_list: &PersonList,
) -> Vec<ThreadedCommentData> {
    collect_threaded_comments(threaded_comments, person_list, None)
}

/// Get threaded comments for a specific cell.
pub fn get_threaded_comments_by_cell(
    threaded_comments: &Option<ThreadedComments>,
    person_list: &PersonList,
    cell: &str,
) -> Vec<ThreadedCommentData> {
    let cell = canonical_or_given(cell);
    collect_threaded_comments(threaded_comments, person_list, Some(&cell))
}

/// Map each person ID to its position in the person list. The first person
/// with a given ID wins, matching a front-to-back search. O(persons).
fn person_index(person_list: &PersonList) -> HashMap<&str, usize> {
    let mut index = HashMap::with_capacity(person_list.persons.len());
    for (position, person) in person_list.persons.iter().enumerate() {
        index.entry(person.id.as_str()).or_insert(position);
    }
    index
}

/// Build the comment list, optionally limited to one cell, given in canonical
/// form. O(comments +
/// persons): authors are resolved through a per-call index instead of a scan
/// of the person list for every comment.
fn collect_threaded_comments(
    threaded_comments: &Option<ThreadedComments>,
    person_list: &PersonList,
    cell: Option<&str>,
) -> Vec<ThreadedCommentData> {
    let Some(tc) = threaded_comments.as_ref() else {
        return Vec::new();
    };
    let persons = person_index(person_list);

    tc.comments
        .iter()
        .filter(|c| cell.is_none_or(|cell| names_cell(&c.cell_ref, cell)))
        .map(|c| {
            let author = persons
                .get(c.person_id.as_str())
                .and_then(|position| person_list.persons.get(*position))
                .map(|p| p.display_name.clone())
                .unwrap_or_default();
            ThreadedCommentData {
                id: c.id.clone(),
                cell_ref: c.cell_ref.clone(),
                text: c.text.clone(),
                author,
                person_id: c.person_id.clone(),
                date_time: c.date_time.clone(),
                parent_id: c.parent_id.clone(),
                done: matches!(c.done.as_deref(), Some("1" | "true")),
            }
        })
        .collect()
}

/// Checks that [`get_threaded_comments`] (or, with `cell`,
/// [`get_threaded_comments_by_cell`]) stays within the repeated getter output
/// budget `limit`: each returned comment copies its author's display name, so
/// one long name shared by many comments is charged once per extra comment.
/// O(comments + persons).
pub(crate) fn check_threaded_comments_output(
    threaded_comments: &Option<ThreadedComments>,
    person_list: &PersonList,
    cell: Option<&str>,
    limit: u64,
) -> Result<()> {
    let Some(tc) = threaded_comments.as_ref() else {
        return Ok(());
    };
    let persons = person_index(person_list);
    let mut seen = vec![false; person_list.persons.len()];
    let mut budget = crate::comment::RepeatedOutputBudget::new(limit);
    for comment in tc
        .comments
        .iter()
        .filter(|c| cell.is_none_or(|cell| names_cell(&c.cell_ref, cell)))
    {
        let Some(&position) = persons.get(comment.person_id.as_str()) else {
            continue;
        };
        let (Some(person), Some(flag)) =
            (person_list.persons.get(position), seen.get_mut(position))
        else {
            continue;
        };
        budget.charge(!std::mem::replace(flag, true), person.display_name.len())?;
    }
    Ok(())
}

/// Delete a threaded comment by its ID, with all direct and nested replies.
///
/// Returns an error if the comment was not found.
pub fn delete_threaded_comment(
    threaded_comments: &mut Option<ThreadedComments>,
    comment_id: &str,
) -> Result<()> {
    if let Some(ref mut tc) = threaded_comments {
        let before = tc.comments.len();
        // Excel removes a whole thread with its root. A nested reply that
        // stayed would name a parent that no longer exists.
        if tc.comments.iter().any(|c| c.id == comment_id) {
            let deleted = with_descendants(&tc.comments, comment_id);
            tc.comments.retain(|c| !deleted.contains(&c.id));
        }
        if tc.comments.len() == before {
            return Err(Error::ThreadedCommentNotFound {
                id: comment_id.to_string(),
            });
        }

        if tc.comments.is_empty() {
            *threaded_comments = None;
        }

        Ok(())
    } else {
        Err(Error::ThreadedCommentNotFound {
            id: comment_id.to_string(),
        })
    }
}

/// `comment_id` and the IDs of all direct and nested replies to it.
fn with_descendants(comments: &[ThreadedComment], comment_id: &str) -> HashSet<String> {
    let mut replies: HashMap<&str, Vec<&str>> = HashMap::new();
    for comment in comments {
        if let Some(parent_id) = &comment.parent_id {
            replies.entry(parent_id).or_default().push(&comment.id);
        }
    }
    let mut found = HashSet::from([comment_id.to_string()]);
    let mut pending = vec![comment_id];
    while let Some(id) = pending.pop() {
        // Taking the list also ends a cycle of parents.
        for reply in replies.remove(id).unwrap_or_default() {
            found.insert(reply.to_string());
            pending.push(reply);
        }
    }
    found
}

/// Set the resolved (done) state of a threaded comment.
///
/// Returns an error if the comment was not found.
pub fn resolve_threaded_comment(
    threaded_comments: &mut Option<ThreadedComments>,
    comment_id: &str,
    done: bool,
) -> Result<()> {
    if let Some(ref mut tc) = threaded_comments {
        if let Some(comment) = tc.comments.iter_mut().find(|c| c.id == comment_id) {
            comment.done = if done { Some("1".to_string()) } else { None };
            return Ok(());
        }
    }
    Err(Error::ThreadedCommentNotFound {
        id: comment_id.to_string(),
    })
}

/// Text prefix Excel writes into the legacy comment that mirrors a
/// threaded comment.
pub const LEGACY_PLACEHOLDER_PREFIX: &str = "[Threaded comment]";

const LEGACY_PLACEHOLDER_NOTICE: &str = "Your version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924";

/// Returns true when `text` is a legacy comment that mirrors a threaded
/// comment.
pub fn is_legacy_placeholder(text: &str) -> bool {
    text.starts_with(LEGACY_PLACEHOLDER_PREFIX)
}

/// Whether a legacy comment is the placeholder twin Excel writes for a
/// thread: the author carries the thread id (`tc=<guid>`) and the text
/// starts with Excel's placeholder. Ordinary notes never match.
pub fn is_legacy_twin(author: &str, text: &str) -> bool {
    author.starts_with("tc=") && is_legacy_placeholder(text)
}

/// Make the legacy comments in `notes` mirror the threads of a copied sheet:
/// their author names a thread by its ID. `new_ids` holds the new ID of each
/// thread by its old one in ASCII upper case.
pub(crate) fn rename_threads_in_notes(notes: &mut Comments, new_ids: &HashMap<String, String>) {
    for author in &mut notes.authors.authors {
        let id = author.strip_prefix("tc=").map(str::to_ascii_uppercase);
        if let Some(new) = id.and_then(|id| new_ids.get(&id)) {
            *author = format!("tc={new}");
        }
    }
}

/// Build the legacy comment Excel requires for the thread on `cell`.
///
/// Returns `(author, text)` where the author is `tc=` followed by the thread
/// root ID and the text is Excel's placeholder followed by the root comment
/// and each reply. Returns `None` when the cell has no threaded comment.
pub fn legacy_comment_for_cell(
    threaded_comments: &Option<ThreadedComments>,
    cell: &str,
) -> Option<(String, String)> {
    let cell = canonical_or_given(cell);
    let comments: Vec<&ThreadedComment> = threaded_comments
        .as_ref()?
        .comments
        .iter()
        .filter(|c| names_cell(&c.cell_ref, &cell))
        .collect();
    let root = comments
        .iter()
        .find(|c| c.parent_id.is_none())
        .or_else(|| comments.first())?;
    let mut text = format!(
        "{LEGACY_PLACEHOLDER_PREFIX}\n\n{LEGACY_PLACEHOLDER_NOTICE}\n\nComment:\n    {}",
        root.text
    );
    for reply in comments.iter().filter(|c| c.id != root.id) {
        text.push_str("\nReply:\n    ");
        text.push_str(&reply.text);
    }
    Some((format!("tc={}", root.id), text))
}

/// Add a person to the person list. Returns the person ID.
pub fn add_person(person_list: &mut PersonList, input: &PersonInput) -> String {
    find_or_create_person(
        person_list,
        &input.display_name,
        input.user_id.as_deref(),
        input.provider_id.as_deref(),
    )
}

/// Get all persons from the person list.
pub fn get_persons(person_list: &PersonList) -> Vec<PersonData> {
    person_list
        .persons
        .iter()
        .map(|p| PersonData {
            id: p.id.clone(),
            display_name: p.display_name.clone(),
            user_id: p.user_id.clone(),
            provider_id: p.provider_id.clone(),
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_add_threaded_comment() {
        let mut tc = None;
        let mut pl = PersonList::default();
        let input = ThreadedCommentInput {
            author: "Alice".to_string(),
            text: "Hello thread".to_string(),
            parent_id: None,
        };
        let id = add_threaded_comment(&mut tc, &mut pl, "A1", &input).unwrap();
        assert!(!id.is_empty());
        assert!(tc.is_some());

        let comments = get_threaded_comments(&tc, &pl);
        assert_eq!(comments.len(), 1);
        assert_eq!(comments[0].cell_ref, "A1");
        assert_eq!(comments[0].text, "Hello thread");
        assert_eq!(comments[0].author, "Alice");
        assert!(!comments[0].done);
        assert!(comments[0].parent_id.is_none());
    }

    #[test]
    fn test_add_reply() {
        let mut tc = None;
        let mut pl = PersonList::default();

        let parent_id = add_threaded_comment(
            &mut tc,
            &mut pl,
            "A1",
            &ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Initial comment".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        let reply_id = add_threaded_comment(
            &mut tc,
            &mut pl,
            "A1",
            &ThreadedCommentInput {
                author: "Bob".to_string(),
                text: "This is a reply".to_string(),
                parent_id: Some(parent_id.clone()),
            },
        )
        .unwrap();

        let comments = get_threaded_comments(&tc, &pl);
        assert_eq!(comments.len(), 2);
        assert_eq!(comments[1].parent_id, Some(parent_id));
        assert_ne!(reply_id, comments[0].id);
    }

    #[test]
    fn test_reply_to_nonexistent_parent() {
        let mut tc = None;
        let mut pl = PersonList::default();
        let input = ThreadedCommentInput {
            author: "Alice".to_string(),
            text: "Bad reply".to_string(),
            parent_id: Some("{NONEXISTENT}".to_string()),
        };
        let result = add_threaded_comment(&mut tc, &mut pl, "A1", &input);
        assert!(result.is_err());
    }

    #[test]
    fn test_get_by_cell() {
        let mut tc = None;
        let mut pl = PersonList::default();

        add_threaded_comment(
            &mut tc,
            &mut pl,
            "A1",
            &ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "On A1".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        add_threaded_comment(
            &mut tc,
            &mut pl,
            "B2",
            &ThreadedCommentInput {
                author: "Bob".to_string(),
                text: "On B2".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        let a1_comments = get_threaded_comments_by_cell(&tc, &pl, "A1");
        assert_eq!(a1_comments.len(), 1);
        assert_eq!(a1_comments[0].text, "On A1");

        let b2_comments = get_threaded_comments_by_cell(&tc, &pl, "B2");
        assert_eq!(b2_comments.len(), 1);
        assert_eq!(b2_comments[0].text, "On B2");

        let empty = get_threaded_comments_by_cell(&tc, &pl, "C3");
        assert!(empty.is_empty());
    }

    #[test]
    fn test_delete_threaded_comment() {
        let mut tc = None;
        let mut pl = PersonList::default();

        let id = add_threaded_comment(
            &mut tc,
            &mut pl,
            "A1",
            &ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Delete me".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        delete_threaded_comment(&mut tc, &id).unwrap();
        assert!(tc.is_none());
    }

    #[test]
    fn test_delete_nonexistent_comment() {
        let mut tc: Option<ThreadedComments> = None;
        let result = delete_threaded_comment(&mut tc, "{NONEXISTENT}");
        assert!(result.is_err());
    }

    #[test]
    fn test_delete_one_of_multiple() {
        let mut tc = None;
        let mut pl = PersonList::default();

        let id1 = add_threaded_comment(
            &mut tc,
            &mut pl,
            "A1",
            &ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "First".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        add_threaded_comment(
            &mut tc,
            &mut pl,
            "B2",
            &ThreadedCommentInput {
                author: "Bob".to_string(),
                text: "Second".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        delete_threaded_comment(&mut tc, &id1).unwrap();
        assert!(tc.is_some());
        let remaining = get_threaded_comments(&tc, &pl);
        assert_eq!(remaining.len(), 1);
        assert_eq!(remaining[0].text, "Second");
    }

    #[test]
    fn test_resolve_threaded_comment() {
        let mut tc = None;
        let mut pl = PersonList::default();

        let id = add_threaded_comment(
            &mut tc,
            &mut pl,
            "A1",
            &ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Resolve me".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        resolve_threaded_comment(&mut tc, &id, true).unwrap();
        let comments = get_threaded_comments(&tc, &pl);
        assert!(comments[0].done);

        resolve_threaded_comment(&mut tc, &id, false).unwrap();
        let comments = get_threaded_comments(&tc, &pl);
        assert!(!comments[0].done);
    }

    #[test]
    fn test_done_field_accepts_true_string() {
        let mut tc: Option<ThreadedComments> = Some(ThreadedComments::default());
        let mut pl = PersonList::default();
        let id = add_threaded_comment(
            &mut tc,
            &mut pl,
            "A1",
            &ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "check done".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        // Manually set done to "true" (some OOXML producers use this).
        let tc_inner = tc.as_mut().unwrap();
        tc_inner
            .comments
            .iter_mut()
            .find(|c| c.id == id)
            .unwrap()
            .done = Some("true".to_string());

        let comments = get_threaded_comments(&tc, &pl);
        assert!(comments[0].done, "done='true' should be treated as done");
    }

    #[test]
    fn test_resolve_nonexistent() {
        let mut tc: Option<ThreadedComments> = None;
        let result = resolve_threaded_comment(&mut tc, "{NONEXISTENT}", true);
        assert!(result.is_err());
    }

    #[test]
    fn test_add_person() {
        let mut pl = PersonList::default();
        let id = add_person(
            &mut pl,
            &PersonInput {
                display_name: "Alice".to_string(),
                user_id: Some("alice@example.com".to_string()),
                provider_id: Some("ADAL".to_string()),
            },
        );

        assert!(!id.is_empty());
        let persons = get_persons(&pl);
        assert_eq!(persons.len(), 1);
        assert_eq!(persons[0].display_name, "Alice");
        assert_eq!(persons[0].user_id, Some("alice@example.com".to_string()));
    }

    #[test]
    fn test_add_duplicate_person() {
        let mut pl = PersonList::default();
        let id1 = add_person(
            &mut pl,
            &PersonInput {
                display_name: "Alice".to_string(),
                user_id: None,
                provider_id: None,
            },
        );
        let id2 = add_person(
            &mut pl,
            &PersonInput {
                display_name: "Alice".to_string(),
                user_id: None,
                provider_id: None,
            },
        );

        assert_eq!(id1, id2);
        assert_eq!(get_persons(&pl).len(), 1);
    }

    #[test]
    fn test_get_persons_empty() {
        let pl = PersonList::default();
        assert!(get_persons(&pl).is_empty());
    }

    #[test]
    fn test_get_threaded_comments_empty() {
        let tc: Option<ThreadedComments> = None;
        let pl = PersonList::default();
        assert!(get_threaded_comments(&tc, &pl).is_empty());
    }

    #[test]
    fn test_person_auto_created_on_add_comment() {
        let mut tc = None;
        let mut pl = PersonList::default();

        add_threaded_comment(
            &mut tc,
            &mut pl,
            "A1",
            &ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Auto person".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        let persons = get_persons(&pl);
        assert_eq!(persons.len(), 1);
        assert_eq!(persons[0].display_name, "Alice");
    }

    #[test]
    fn test_comment_has_timestamp() {
        let mut tc = None;
        let mut pl = PersonList::default();

        add_threaded_comment(
            &mut tc,
            &mut pl,
            "A1",
            &ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Timestamp check".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        let comments = get_threaded_comments(&tc, &pl);
        assert!(!comments[0].date_time.is_empty());
        assert!(comments[0].date_time.contains('T'));
    }

    #[test]
    fn timestamp_matches_the_chrono_format() {
        use jiff::Timestamp;
        let at = |year, month, day| {
            jiff::tz::TimeZone::UTC
                .to_timestamp(jiff::civil::date(year, month, day).at(0, 0, 0, 0))
                .unwrap()
        };
        for (timestamp, expected) in [
            (
                Timestamp::new(-1, 500_000_000).unwrap(),
                "1969-12-31T23:59:59.50",
            ),
            (
                Timestamp::new(-1, 999_999_999).unwrap(),
                "1969-12-31T23:59:59.99",
            ),
            (
                Timestamp::new(-2, 990_000_000).unwrap(),
                "1969-12-31T23:59:58.99",
            ),
            (Timestamp::UNIX_EPOCH, "1970-01-01T00:00:00.00"),
            (
                Timestamp::new(1_718_452_800, 129_999_999).unwrap(),
                "2024-06-15T12:00:00.12",
            ),
            (at(999, 3, 4), "0999-03-04T00:00:00.00"),
            (at(0, 1, 1), "0000-01-01T00:00:00.00"),
            (at(-1, 1, 1), "-0001-01-01T00:00:00.00"),
            (at(-999, 12, 31), "-0999-12-31T00:00:00.00"),
            (Timestamp::MIN, "-9999-01-02T01:59:59.00"),
            (Timestamp::MAX, "9999-12-30T22:00:00.99"),
        ] {
            assert_eq!(format_timestamp(timestamp), expected);
        }
    }

    #[test]
    fn timestamp_reads_clocks_before_the_unix_epoch_and_clamps_out_of_range_ones() {
        use jiff::Timestamp;
        use std::time::{Duration, SystemTime};
        // Every instant is a multiple of 100 ns, the Windows clock resolution.
        let epoch = SystemTime::UNIX_EPOCH;
        assert_eq!(
            clamped_timestamp(epoch - Duration::from_nanos(100)),
            Timestamp::new(-1, 999_999_900).unwrap()
        );
        assert_eq!(
            clamped_timestamp(epoch + Duration::new(1_718_452_800, 129_999_900)),
            Timestamp::new(1_718_452_800, 129_999_900).unwrap()
        );
        let last = Duration::new(253_402_207_200, 999_999_900);
        assert_eq!(
            clamped_timestamp(epoch + last),
            Timestamp::new(253_402_207_200, 999_999_900).unwrap()
        );
        let late = epoch
            .checked_add(Duration::from_secs(253_402_207_201))
            .expect("every supported platform represents clocks after 9999");
        // jiff 1.0.3's range ends at 9999-12-30T22:00:00.999999999Z, second
        // 253402207200, and starts at -009999-01-02T01:59:59Z, second
        // -377705023201. The literals pin both ends independently of
        // `Timestamp::MAX` and `Timestamp::MIN`.
        let clamped = clamped_timestamp(late);
        assert_eq!(
            clamped,
            Timestamp::new(253_402_207_200, 999_999_999).unwrap()
        );
        assert_eq!(format_timestamp(clamped), "9999-12-30T22:00:00.99");
        match epoch.checked_sub(Duration::from_secs(377_705_023_202)) {
            Some(early) => {
                let clamped = clamped_timestamp(early);
                assert_eq!(clamped, Timestamp::new(-377_705_023_201, 0).unwrap());
                assert_eq!(format_timestamp(clamped), "-9999-01-02T01:59:59.00");
            }
            // Windows clocks start in 1601 and cannot be that early.
            None => assert_eq!(std::env::consts::OS, "windows"),
        }
    }

    #[test]
    fn new_comments_are_stamped_with_the_system_clock_clamped_to_the_jiff_range() {
        use crate::test_clock::with_instant;
        use std::time::{Duration, SystemTime};
        // Every instant is a multiple of 100 ns, the Windows clock resolution.
        let epoch = SystemTime::UNIX_EPOCH;
        let late = epoch
            .checked_add(Duration::from_secs(253_402_207_201))
            .expect("every supported platform represents clocks after 9999");
        let mut cases = vec![
            (
                epoch + Duration::new(1_718_452_800, 129_999_900),
                "2024-06-15T12:00:00.12",
            ),
            (epoch - Duration::from_nanos(100), "1969-12-31T23:59:59.99"),
            (late, "9999-12-30T22:00:00.99"),
        ];
        let first = jiff::Timestamp::MIN.as_second().unsigned_abs();
        match epoch.checked_sub(Duration::from_secs(first + 1)) {
            Some(early) => cases.push((early, "-9999-01-02T01:59:59.00")),
            // Windows clocks start in 1601 and cannot be that early.
            None => assert_eq!(std::env::consts::OS, "windows"),
        }
        for (instant, expected) in cases {
            let mut tc = None;
            let mut pl = PersonList::default();
            let input = ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Clock check".to_string(),
                parent_id: None,
            };
            with_instant(instant, || {
                add_threaded_comment(&mut tc, &mut pl, "A1", &input).unwrap()
            });
            let comments = get_threaded_comments(&tc, &pl);
            assert_eq!(comments[0].date_time, expected, "{instant:?}");
        }
    }

    #[test]
    fn test_multiple_authors_multiple_cells() {
        let mut tc = None;
        let mut pl = PersonList::default();

        add_threaded_comment(
            &mut tc,
            &mut pl,
            "A1",
            &ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Alice on A1".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        add_threaded_comment(
            &mut tc,
            &mut pl,
            "B2",
            &ThreadedCommentInput {
                author: "Bob".to_string(),
                text: "Bob on B2".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        add_threaded_comment(
            &mut tc,
            &mut pl,
            "C3",
            &ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Alice on C3".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        let persons = get_persons(&pl);
        assert_eq!(persons.len(), 2);

        let all = get_threaded_comments(&tc, &pl);
        assert_eq!(all.len(), 3);
    }

    #[test]
    fn test_generated_id_format() {
        let id = generate_guid();
        assert!(id.starts_with('{'));
        assert!(id.ends_with('}'));
        let inner = &id[1..id.len() - 1];
        let parts: Vec<&str> = inner.split('-').collect();
        assert_eq!(parts.len(), 5, "GUID should have 5 hyphen-separated parts");
        assert_eq!(parts[0].len(), 8);
        assert_eq!(parts[1].len(), 4);
        assert_eq!(parts[2].len(), 4);
        assert_eq!(parts[3].len(), 4);
        assert_eq!(parts[4].len(), 12);
    }

    #[test]
    fn test_no_id_collision_with_existing_workbook() {
        let mut pl = PersonList::default();
        pl.persons.push(Person {
            display_name: "Existing".to_string(),
            id: "{EXISTING-PERSON-ID}".to_string(),
            ..Default::default()
        });

        let mut tc = Some(ThreadedComments {
            xmlns: sheetkit_xml::threaded_comment::THREADED_COMMENTS_NS.to_string(),
            comments: vec![ThreadedComment {
                cell_ref: "A1".to_string(),
                date_time: "2024-01-01T00:00:00.00".to_string(),
                person_id: "{EXISTING-PERSON-ID}".to_string(),
                id: "{EXISTING-COMMENT-ID}".to_string(),
                text: "Pre-existing".to_string(),
                ..Default::default()
            }],
            ..Default::default()
        });

        let new_id = add_threaded_comment(
            &mut tc,
            &mut pl,
            "B2",
            &ThreadedCommentInput {
                author: "NewUser".to_string(),
                text: "New comment".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        assert_ne!(new_id, "{EXISTING-COMMENT-ID}");
        assert_ne!(new_id, "{EXISTING-PERSON-ID}");

        let persons = get_persons(&pl);
        let new_person = persons
            .iter()
            .find(|p| p.display_name == "NewUser")
            .unwrap();
        assert_ne!(new_person.id, "{EXISTING-PERSON-ID}");
        assert_ne!(new_person.id, "{EXISTING-COMMENT-ID}");
    }

    #[test]
    fn test_delete_nonexistent_returns_error() {
        let mut tc = None;
        let mut pl = PersonList::default();

        add_threaded_comment(
            &mut tc,
            &mut pl,
            "A1",
            &ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Exists".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        let result = delete_threaded_comment(&mut tc, "{DOES-NOT-EXIST}");
        assert!(result.is_err());
        let err = result.unwrap_err();
        assert!(
            err.to_string().contains("DOES-NOT-EXIST"),
            "error should contain the missing ID"
        );
    }

    #[test]
    fn test_resolve_nonexistent_returns_error() {
        let mut tc = None;
        let mut pl = PersonList::default();

        add_threaded_comment(
            &mut tc,
            &mut pl,
            "A1",
            &ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Exists".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        let result = resolve_threaded_comment(&mut tc, "{DOES-NOT-EXIST}", true);
        assert!(result.is_err());
        let err = result.unwrap_err();
        assert!(
            err.to_string().contains("DOES-NOT-EXIST"),
            "error should contain the missing ID"
        );
    }

    #[test]
    fn test_add_comment_invalid_cell_reference() {
        let mut tc = None;
        let mut pl = PersonList::default();

        let result = add_threaded_comment(
            &mut tc,
            &mut pl,
            "INVALID",
            &ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Bad cell".to_string(),
                parent_id: None,
            },
        );
        assert!(result.is_err());

        let result = add_threaded_comment(
            &mut tc,
            &mut pl,
            "",
            &ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Empty cell".to_string(),
                parent_id: None,
            },
        );
        assert!(result.is_err());
    }
}
