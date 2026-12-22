//! Comment management utilities.
//!
//! Provides functions for adding, querying, and removing cell comments.

use sheetkit_xml::comments::{Authors, Comment, CommentList, CommentRun, CommentText, Comments};
use sheetkit_xml::namespaces;

use crate::error::Result;
use crate::utils::cell_ref::{cell_name_to_coordinates, coordinates_to_cell_name};

/// Configuration for a cell comment.
#[derive(Debug, Clone, PartialEq)]
pub struct CommentConfig {
    /// The cell reference (e.g. "A1").
    pub cell: String,
    /// The author of the comment.
    pub author: String,
    /// The plain text of the comment.
    pub text: String,
}

/// The canonical form of a cell reference: `a1` and `$A$1` become `A1`.
///
/// Returns `Error::InvalidCellReference` for anything but one cell.
pub(crate) fn canonical_cell(cell: &str) -> Result<String> {
    let (col, row) = cell_name_to_coordinates(cell)?;
    coordinates_to_cell_name(col, row)
}

/// `cell` in canonical form, or unchanged when it is not a cell reference.
pub(crate) fn canonical_or_given(cell: &str) -> String {
    canonical_cell(cell).unwrap_or_else(|_| cell.to_string())
}

/// Whether the reference `stored` in a part names the cell `canonical`. Earlier
/// versions stored references as the caller wrote them.
pub(crate) fn names_cell(stored: &str, canonical: &str) -> bool {
    stored == canonical
        || (stored.bytes().any(|b| b == b'$' || b.is_ascii_lowercase())
            && canonical_cell(stored).is_ok_and(|cell| cell == canonical))
}

/// Add a comment to a sheet's comments collection.
///
/// If `comments` is `None`, a new `Comments` structure is created. The cell
/// reference is stored in its canonical form; text that is not a reference is
/// stored as given, because this function cannot report it.
pub fn add_comment(comments: &mut Option<Comments>, config: &CommentConfig) {
    add_comment_with_existing(comments, &canonical_or_given(&config.cell), config, true);
}

/// Add a comment on `cell`, a canonical reference that is used instead of the
/// one in `config`, scanning for an existing comment on the same cell only
/// when `may_exist` is true. Callers that already searched the cell pass the
/// search result to avoid a second full scan.
pub(crate) fn add_comment_with_existing(
    comments: &mut Option<Comments>,
    cell: &str,
    config: &CommentConfig,
    may_exist: bool,
) {
    let c = comments.get_or_insert_with(|| Comments {
        xmlns: namespaces::SPREADSHEET_ML.to_string(),
        authors: Authors {
            ..Default::default()
        },
        comment_list: CommentList {
            ..Default::default()
        },
        ..Default::default()
    });

    // Find or add the author.
    let author_id = match c.authors.authors.iter().position(|a| a == &config.author) {
        Some(idx) => idx as u32,
        None => {
            c.authors.authors.push(config.author.clone());
            (c.authors.authors.len() - 1) as u32
        }
    };

    // Remove existing comment on the same cell if any.
    if may_exist {
        c.comment_list
            .comments
            .retain(|comment| !names_cell(&comment.r#ref, cell));
    }

    // Add the new comment.
    c.comment_list.comments.push(Comment {
        r#ref: cell.to_string(),
        author_id,
        text: CommentText {
            runs: vec![CommentRun {
                t: config.text.clone(),
                ..Default::default()
            }],
            ..Default::default()
        },
        ..Default::default()
    });
}

/// Get the comment for a specific cell.
///
/// Returns `None` if there is no comment on the cell.
pub fn get_comment(comments: &Option<Comments>, cell: &str) -> Option<CommentConfig> {
    let index = find_comment_index(comments, &canonical_or_given(cell))?;
    comment_config_at(comments, index)
}

/// Index of the first comment on `cell`, a canonical reference, if any.
pub(crate) fn find_comment_index(comments: &Option<Comments>, cell: &str) -> Option<usize> {
    comments
        .as_ref()?
        .comment_list
        .comments
        .iter()
        .position(|cm| names_cell(&cm.r#ref, cell))
}

/// Build the configuration of the comment at `index`.
pub(crate) fn comment_config_at(
    comments: &Option<Comments>,
    index: usize,
) -> Option<CommentConfig> {
    let c = comments.as_ref()?;
    let comment = c.comment_list.comments.get(index)?;

    let author = c
        .authors
        .authors
        .get(comment.author_id as usize)
        .cloned()
        .unwrap_or_default();

    let text = comment
        .text
        .runs
        .iter()
        .map(|r| r.t.as_str())
        .collect::<Vec<_>>()
        .join("");

    Some(CommentConfig {
        cell: comment.r#ref.clone(),
        author,
        text,
    })
}

/// Remove a comment from a specific cell.
///
/// Returns `true` if a comment was found and removed.
pub fn remove_comment(comments: &mut Option<Comments>, cell: &str) -> bool {
    let cell = canonical_or_given(cell);
    if let Some(ref mut c) = comments {
        let before = c.comment_list.comments.len();
        c.comment_list
            .comments
            .retain(|comment| !names_cell(&comment.r#ref, &cell));
        let removed = c.comment_list.comments.len() < before;

        // Clean up if no comments remain.
        if c.comment_list.comments.is_empty() {
            *comments = None;
        }

        removed
    } else {
        false
    }
}

/// Get all comments from a sheet's comments collection.
pub fn get_all_comments(comments: &Option<Comments>) -> Vec<CommentConfig> {
    match comments.as_ref() {
        Some(c) => c
            .comment_list
            .comments
            .iter()
            .map(|comment| {
                let author = c
                    .authors
                    .authors
                    .get(comment.author_id as usize)
                    .cloned()
                    .unwrap_or_default();
                let text = comment
                    .text
                    .runs
                    .iter()
                    .map(|r| r.t.as_str())
                    .collect::<Vec<_>>()
                    .join("");
                CommentConfig {
                    cell: comment.r#ref.clone(),
                    author,
                    text,
                }
            })
            .collect(),
        None => Vec::new(),
    }
}

/// Bytes one getter call on an untrusted workbook may copy for payloads that
/// several returned items share, beyond the first copy of each payload.
///
/// A shared payload is a picture's media part, a comment author, a person's
/// display name, or a differential format referenced by many items. The first
/// copy of each is bounded by the package limits and is not charged; every
/// further copy is. Without this budget a few kilobytes of compressed input
/// can expand into gigabytes of getter output. Workbooks read the value from
/// their limit profile; tests check that the profile matches this constant.
#[cfg(test)]
pub(crate) const MAX_REPEATED_GETTER_OUTPUT_BYTES: u64 = 256 * 1024 * 1024;

/// Counts the bytes a getter call copies for repeated shared payloads and
/// fails once they exceed the limit taken from the workbook's profile
/// (256 MiB for untrusted workbooks).
#[derive(Debug)]
pub(crate) struct RepeatedOutputBudget {
    repeated: u64,
    limit: u64,
}

impl RepeatedOutputBudget {
    /// Creates a budget that admits `limit` repeated bytes.
    pub(crate) const fn new(limit: u64) -> Self {
        Self { repeated: 0, limit }
    }

    /// Charges one more copy of a shared payload of `bytes` length.
    ///
    /// Returns `Error::ResourceLimitExceeded` (operation `data_traverse`,
    /// category `output`, dimension `output_bytes`) once the repeated bytes
    /// exceed the budget. Call it before making the copy.
    pub(crate) fn charge_repeat(&mut self, bytes: usize) -> crate::error::Result<()> {
        self.repeated = self
            .repeated
            .saturating_add(u64::try_from(bytes).unwrap_or(u64::MAX));
        match crate::resource::ResourceLimitError::exceeded(
            crate::resource::ResourceOperation::DataTraverse,
            crate::resource::ResourceCategory::Output,
            crate::resource::ResourceDimension::OutputBytes,
            self.limit,
            self.repeated,
            Some(crate::resource::ResourceStage::Read),
        ) {
            Some(metadata) => Err(metadata.into()),
            None => Ok(()),
        }
    }

    /// Charges a copy of a shared payload unless `first_use` is true.
    pub(crate) fn charge(&mut self, first_use: bool, bytes: usize) -> crate::error::Result<()> {
        if first_use {
            Ok(())
        } else {
            self.charge_repeat(bytes)
        }
    }
}

/// Checks that [`get_all_comments`] stays within the repeated getter output
/// budget `limit`: each comment copies its author name, so one long author
/// shared by many comments is charged once per extra comment. O(comments),
/// no allocation beyond one flag per author.
pub(crate) fn check_all_comments_output(
    comments: &Option<Comments>,
    limit: u64,
) -> crate::error::Result<()> {
    let Some(c) = comments.as_ref() else {
        return Ok(());
    };
    let authors = &c.authors.authors;
    let mut seen = vec![false; authors.len()];
    let mut budget = RepeatedOutputBudget::new(limit);
    for comment in &c.comment_list.comments {
        let index = comment.author_id as usize;
        let (Some(author), Some(flag)) = (authors.get(index), seen.get_mut(index)) else {
            continue;
        };
        budget.charge(!std::mem::replace(flag, true), author.len())?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_add_comment() {
        let mut comments = None;
        let config = CommentConfig {
            cell: "A1".to_string(),
            author: "Alice".to_string(),
            text: "Hello comment".to_string(),
        };
        add_comment(&mut comments, &config);

        assert!(comments.is_some());
        let c = comments.as_ref().unwrap();
        assert_eq!(c.authors.authors.len(), 1);
        assert_eq!(c.authors.authors[0], "Alice");
        assert_eq!(c.comment_list.comments.len(), 1);
        assert_eq!(c.comment_list.comments[0].r#ref, "A1");
    }

    #[test]
    fn test_get_comment() {
        let mut comments = None;
        let config = CommentConfig {
            cell: "A1".to_string(),
            author: "Alice".to_string(),
            text: "Test comment".to_string(),
        };
        add_comment(&mut comments, &config);

        let result = get_comment(&comments, "A1");
        assert!(result.is_some());
        let c = result.unwrap();
        assert_eq!(c.cell, "A1");
        assert_eq!(c.author, "Alice");
        assert_eq!(c.text, "Test comment");
    }

    #[test]
    fn test_get_comment_nonexistent() {
        let comments: Option<Comments> = None;
        assert!(get_comment(&comments, "A1").is_none());
    }

    #[test]
    fn test_get_comment_wrong_cell() {
        let mut comments = None;
        let config = CommentConfig {
            cell: "A1".to_string(),
            author: "Alice".to_string(),
            text: "Test".to_string(),
        };
        add_comment(&mut comments, &config);
        assert!(get_comment(&comments, "B1").is_none());
    }

    #[test]
    fn test_remove_comment() {
        let mut comments = None;
        let config = CommentConfig {
            cell: "A1".to_string(),
            author: "Alice".to_string(),
            text: "Test".to_string(),
        };
        add_comment(&mut comments, &config);
        assert!(remove_comment(&mut comments, "A1"));
        assert!(comments.is_none());
    }

    #[test]
    fn test_remove_nonexistent_comment() {
        let mut comments: Option<Comments> = None;
        assert!(!remove_comment(&mut comments, "A1"));
    }

    #[test]
    fn test_multiple_comments_different_cells() {
        let mut comments = None;
        add_comment(
            &mut comments,
            &CommentConfig {
                cell: "A1".to_string(),
                author: "Alice".to_string(),
                text: "Comment 1".to_string(),
            },
        );
        add_comment(
            &mut comments,
            &CommentConfig {
                cell: "B2".to_string(),
                author: "Bob".to_string(),
                text: "Comment 2".to_string(),
            },
        );
        add_comment(
            &mut comments,
            &CommentConfig {
                cell: "C3".to_string(),
                author: "Alice".to_string(),
                text: "Comment 3".to_string(),
            },
        );

        let all = get_all_comments(&comments);
        assert_eq!(all.len(), 3);

        // Verify authors are deduplicated
        let c = comments.as_ref().unwrap();
        assert_eq!(c.authors.authors.len(), 2); // Alice and Bob

        // Verify individual lookups
        let c1 = get_comment(&comments, "A1").unwrap();
        assert_eq!(c1.text, "Comment 1");
        assert_eq!(c1.author, "Alice");

        let c2 = get_comment(&comments, "B2").unwrap();
        assert_eq!(c2.text, "Comment 2");
        assert_eq!(c2.author, "Bob");
    }

    #[test]
    fn test_overwrite_comment_on_same_cell() {
        let mut comments = None;
        add_comment(
            &mut comments,
            &CommentConfig {
                cell: "A1".to_string(),
                author: "Alice".to_string(),
                text: "Original".to_string(),
            },
        );
        add_comment(
            &mut comments,
            &CommentConfig {
                cell: "A1".to_string(),
                author: "Bob".to_string(),
                text: "Updated".to_string(),
            },
        );

        let all = get_all_comments(&comments);
        assert_eq!(all.len(), 1);
        assert_eq!(all[0].text, "Updated");
        assert_eq!(all[0].author, "Bob");
    }

    #[test]
    fn test_remove_one_of_multiple_comments() {
        let mut comments = None;
        add_comment(
            &mut comments,
            &CommentConfig {
                cell: "A1".to_string(),
                author: "Alice".to_string(),
                text: "First".to_string(),
            },
        );
        add_comment(
            &mut comments,
            &CommentConfig {
                cell: "B2".to_string(),
                author: "Bob".to_string(),
                text: "Second".to_string(),
            },
        );

        assert!(remove_comment(&mut comments, "A1"));
        assert!(comments.is_some()); // Still has B2

        let all = get_all_comments(&comments);
        assert_eq!(all.len(), 1);
        assert_eq!(all[0].cell, "B2");
    }

    #[test]
    fn test_get_all_comments_empty() {
        let comments: Option<Comments> = None;
        let all = get_all_comments(&comments);
        assert!(all.is_empty());
    }

    #[test]
    fn adding_and_removing_notes_keeps_the_formatting_of_the_others() {
        let existing = r#"<comment ref="A1" authorId="0" shapeId="0"><text><r><rPr><rFont val="Arial"/><b val="false"/><i/><color rgb="FFFF0000"/></rPr><t xml:space="preserve"> red </t></r></text></comment>"#;
        let xml = format!(
            r#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Ann</author></authors><commentList>{existing}</commentList></comments>"#
        );
        let mut comments = Some(sheetkit_xml::comments::parse_comments_xml(&xml).unwrap());
        add_comment(
            &mut comments,
            &CommentConfig {
                cell: "B2".to_string(),
                author: "Bob".to_string(),
                text: "New".to_string(),
            },
        );
        let written = quick_xml::se::to_string(comments.as_ref().unwrap()).unwrap();
        assert!(written.contains(existing), "{written}");
        assert!(
            written.contains(
                r#"<comment ref="B2" authorId="1"><text><r><t>New</t></r></text></comment>"#
            ),
            "{written}"
        );
        assert!(remove_comment(&mut comments, "B2"));
        let written = quick_xml::se::to_string(comments.as_ref().unwrap()).unwrap();
        assert!(written.contains(existing), "{written}");
    }

    #[test]
    fn test_comments_xml_roundtrip() {
        let mut comments = None;
        add_comment(
            &mut comments,
            &CommentConfig {
                cell: "A1".to_string(),
                author: "Author".to_string(),
                text: "A test comment".to_string(),
            },
        );

        let c = comments.as_ref().unwrap();
        let xml = quick_xml::se::to_string(c).unwrap();
        let parsed: Comments = quick_xml::de::from_str(&xml).unwrap();

        assert_eq!(parsed.authors.authors.len(), 1);
        assert_eq!(parsed.comment_list.comments.len(), 1);
        assert_eq!(parsed.comment_list.comments[0].r#ref, "A1");
        assert_eq!(
            parsed.comment_list.comments[0].text.runs[0].t,
            "A test comment"
        );
    }
}
