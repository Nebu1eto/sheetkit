//! Ownership and consistency checks of table, comment and VML parts.

use super::package::relationship_target_is_internal;
use super::*;

fn resolve_checked_table_target(source_part: &str, target: &str) -> Result<String> {
    if target.is_empty()
        || target.contains('\\')
        || target
            .chars()
            .any(|character| matches!(character, '?' | '#' | '\0'))
        || target.split('/').any(|segment| segment == ".")
    {
        return Err(Error::InvalidArgument(
            "invalid table relationship target".to_string(),
        ));
    }

    let mut segments: Vec<&str> = if target.starts_with('/') {
        Vec::new()
    } else {
        source_part
            .rsplit_once('/')
            .map(|(directory, _)| directory.split('/').collect())
            .unwrap_or_default()
    };

    for segment in target.trim_start_matches('/').split('/') {
        match segment {
            "" => {
                return Err(Error::InvalidArgument(
                    "invalid table relationship target".to_string(),
                ));
            }
            ".." => {
                if segments.pop().is_none() {
                    return Err(Error::InvalidArgument(
                        "table relationship target escapes package root".to_string(),
                    ));
                }
            }
            value if value.contains(':') => {
                return Err(Error::InvalidArgument(
                    "external table relationship target is not allowed".to_string(),
                ));
            }
            value => segments.push(value),
        }
    }

    let resolved = segments.join("/");
    if !resolved.starts_with("xl/tables/") || !resolved.ends_with(".xml") {
        return Err(Error::InvalidArgument(format!(
            "table relationship target is outside xl/tables: {resolved}"
        )));
    }
    Ok(resolved)
}

pub(super) fn validate_table_relationship_ownership(
    worksheet_paths: &[String],
    worksheet_rels: &HashMap<usize, Relationships>,
    content_types: &ContentTypes,
    package_paths: &HashSet<String>,
) -> Result<HashMap<String, usize>> {
    let mut declared_tables = HashSet::new();
    for entry in &content_types.overrides {
        if entry.content_type != mime_types::TABLE {
            continue;
        }
        if !entry.part_name.starts_with('/') {
            return Err(Error::InvalidArgument(
                "table content type path must be package-absolute".to_string(),
            ));
        }
        let path = resolve_checked_table_target("", &entry.part_name)?;
        if !declared_tables.insert(path.clone()) {
            return Err(Error::InvalidArgument(format!(
                "duplicate table content type declaration: {path}"
            )));
        }
        if !package_paths.contains(&path) {
            return Err(Error::InvalidArgument(format!(
                "table relationship target is missing from package: {path}"
            )));
        }
    }

    let mut owners = HashMap::new();
    for (sheet_index, relationships) in worksheet_rels {
        let sheet_path = worksheet_paths.get(*sheet_index).ok_or_else(|| {
            Error::InvalidArgument(format!(
                "table relationship references unknown sheet index {sheet_index}"
            ))
        })?;
        let mut id_counts: HashMap<&str, usize> = HashMap::new();
        for relationship in &relationships.relationships {
            *id_counts.entry(&relationship.id).or_default() += 1;
        }

        for relationship in &relationships.relationships {
            if relationship.rel_type != rel_types::TABLE {
                continue;
            }
            if !relationship_target_is_internal(relationship) {
                return Err(Error::InvalidArgument(format!(
                    "external table relationship is not allowed: {}",
                    relationship.id
                )));
            }
            if relationship.id.is_empty() || id_counts[relationship.id.as_str()] != 1 {
                return Err(Error::InvalidArgument(format!(
                    "duplicate or empty table relationship id: {}",
                    relationship.id
                )));
            }

            let path = resolve_checked_table_target(sheet_path, &relationship.target)?;
            if !declared_tables.contains(&path) || !package_paths.contains(&path) {
                return Err(Error::InvalidArgument(format!(
                    "table relationship target is missing or undeclared: {path}"
                )));
            }
            if let Some(previous_owner) = owners.insert(path.clone(), *sheet_index) {
                return Err(Error::InvalidArgument(format!(
                    "table part has multiple owners ({previous_owner}, {sheet_index}): {path}"
                )));
            }
        }
    }

    for path in declared_tables {
        if !owners.contains_key(&path) {
            return Err(Error::InvalidArgument(format!(
                "table part has no worksheet relationship owner: {path}"
            )));
        }
    }
    Ok(owners)
}

/// Reject comments, VML and threaded-comment parts that are the target of
/// relationships from more than one sheet, or of relationships of different
/// types. Each of these parts belongs to exactly one sheet: an aliased part
/// would be read for a single sheet in lazy mode but for every sheet in eager
/// mode, and save rewrites it from only one owner. Part names compare
/// ASCII case-insensitively, as OPC requires.
pub(super) fn validate_sheet_aux_part_ownership(
    worksheet_paths: &[String],
    worksheet_rels: &HashMap<usize, Relationships>,
) -> Result<()> {
    const OWNED_REL_TYPES: [&str; 3] = [
        rel_types::COMMENTS,
        rel_types::VML_DRAWING,
        sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT,
    ];
    let mut owners: HashMap<String, (usize, &str)> = HashMap::new();
    for (sheet_idx, sheet_path) in worksheet_paths.iter().enumerate() {
        let Some(relationships) = worksheet_rels.get(&sheet_idx) else {
            continue;
        };
        for relationship in &relationships.relationships {
            let Some(rel_type) = OWNED_REL_TYPES
                .into_iter()
                .find(|rel_type| *rel_type == relationship.rel_type)
            else {
                continue;
            };
            if !relationship_target_is_internal(relationship) {
                continue;
            }
            let path = resolve_relationship_target(sheet_path, &relationship.target);
            let owner = *owners
                .entry(path.to_ascii_lowercase())
                .or_insert((sheet_idx, rel_type));
            if owner != (sheet_idx, rel_type) {
                return Err(Error::InvalidArgument(format!(
                    "worksheet part is shared by multiple owners: {path}"
                )));
            }
        }
    }
    Ok(())
}

fn resolved_namespace_is(result: &quick_xml::name::ResolveResult<'_>, expected: &str) -> bool {
    matches!(
        result,
        quick_xml::name::ResolveResult::Bound(namespace)
            if namespace.as_ref() == expected
    )
}

fn table_part_relationship_id(
    namespaces: &sheetkit_xml::namespace_resolver::NamespaceResolver,
    element: &quick_xml::events::BytesStart<'_>,
    sheet_path: &str,
) -> Result<String> {
    let mut relationship_id = None;
    for attribute in element.attributes() {
        let attribute = attribute.map_err(|error| Error::XmlParse(error.to_string()))?;
        let (namespace, local_name) = namespaces.resolve_attribute(attribute.key);
        if local_name.as_ref() == "id"
            && resolved_namespace_is(&namespace, sheetkit_xml::namespaces::RELATIONSHIPS)
        {
            if relationship_id.is_some() {
                return Err(Error::InvalidArgument(format!(
                    "worksheet tablePart has duplicate r:id attributes: {sheet_path}"
                )));
            }
            relationship_id = Some(
                quick_xml::escape::unescape(&attribute.value)
                    .map_err(|error| Error::XmlParse(error.to_string()))?
                    .into_owned(),
            );
        }
    }
    relationship_id.ok_or_else(|| {
        Error::InvalidArgument(format!("worksheet tablePart is missing r:id: {sheet_path}"))
    })
}

pub(super) fn validate_worksheet_table_parts<A: ArchiveAccess>(
    archive: &mut A,
    worksheet_paths: &[String],
    worksheet_rels: &HashMap<usize, Relationships>,
    sheet_checked: &[bool],
) -> Result<()> {
    for (sheet_index, relationships) in worksheet_rels {
        if !sheet_checked.get(*sheet_index).copied().unwrap_or(false) {
            continue;
        }
        let expected_ids = table_relationship_ids(Some(relationships));
        if expected_ids.is_empty() {
            continue;
        }

        let sheet_path = worksheet_paths.get(*sheet_index).ok_or_else(|| {
            Error::InvalidArgument(format!(
                "table relationship references unknown sheet index {sheet_index}"
            ))
        })?;
        let (result, read_error) = {
            let entry = archive.entry(sheet_path, true)?;
            let mut source = PartReader::new(entry, None);
            let result = validate_worksheet_table_part_stream(
                std::io::BufReader::with_capacity(LARGE_BUF_CAPACITY, &mut source),
                &expected_ids,
                sheet_path,
            );
            (result, source.read_error)
        };
        if let Some(error) = archive.pending_error() {
            return Err(error);
        }
        if let Some(message) = read_error {
            return Err(Error::Zip(message));
        }
        result?;
    }
    Ok(())
}

/// Table relationship ids declared by one worksheet relationship part.
pub(super) fn table_relationship_ids(relationships: Option<&Relationships>) -> HashSet<String> {
    relationships
        .into_iter()
        .flat_map(|relationships| &relationships.relationships)
        .filter(|relationship| relationship.rel_type == rel_types::TABLE)
        .map(|relationship| relationship.id.clone())
        .collect()
}

/// Check that a worksheet's `tableParts` list matches its table relationships.
pub(super) fn validate_worksheet_table_part_stream<R: std::io::BufRead>(
    source: R,
    expected_ids: &HashSet<String>,
    sheet_path: &str,
) -> Result<()> {
    let mut reader = quick_xml::Reader::from_reader(source);
    // Text is not decoded here; accept a bare `&` as quick-xml 0.36 did.
    reader.config_mut().allow_dangling_amp = true;
    let mut namespaces = sheetkit_xml::namespace_resolver::NamespaceResolver::new();
    let mut buffer = Vec::with_capacity(4096);
    let mut declared_count = None;
    let mut seen_container = false;
    let mut in_container = false;
    let mut open_table_part = false;
    let mut actual_ids = HashSet::with_capacity(expected_ids.len());

    loop {
        buffer.clear();
        let event = reader
            .read_event_into(&mut buffer)
            .map_err(|error| Error::XmlParse(error.to_string()))?;
        namespaces
            .observe(&event)
            .map_err(|error| Error::XmlParse(error.to_string()))?;
        // Resolve only candidate elements; most events never need a namespace.
        let is_spreadsheet_ml = |name: quick_xml::name::QName<'_>| {
            resolved_namespace_is(
                &namespaces.resolve_element(name).0,
                sheetkit_xml::namespaces::SPREADSHEET_ML,
            )
        };
        if open_table_part {
            match event {
                quick_xml::events::Event::End(element)
                    if element.local_name().as_ref() == "tablePart"
                        && is_spreadsheet_ml(element.name()) =>
                {
                    open_table_part = false;
                    continue;
                }
                quick_xml::events::Event::Text(text)
                    if text.as_bytes().iter().all(u8::is_ascii_whitespace) =>
                {
                    continue;
                }
                quick_xml::events::Event::Comment(_) => continue,
                _ => {
                    return Err(Error::InvalidArgument(format!(
                        "worksheet tablePart must be empty: {sheet_path}"
                    )));
                }
            }
        }
        match event {
            quick_xml::events::Event::Start(element)
                if element.local_name().as_ref() == "tableParts"
                    && is_spreadsheet_ml(element.name()) =>
            {
                if seen_container {
                    return Err(Error::InvalidArgument(format!(
                        "worksheet has duplicate tableParts containers: {sheet_path}"
                    )));
                }
                seen_container = true;
                in_container = true;
                for attribute in element.attributes() {
                    let attribute =
                        attribute.map_err(|error| Error::XmlParse(error.to_string()))?;
                    let (attribute_namespace, local_name) =
                        namespaces.resolve_attribute(attribute.key);
                    if matches!(attribute_namespace, quick_xml::name::ResolveResult::Unbound)
                        && local_name.as_ref() == "count"
                    {
                        if declared_count.is_some() {
                            return Err(Error::InvalidArgument(format!(
                                "worksheet tableParts has duplicate count attributes: {sheet_path}"
                            )));
                        }
                        declared_count = Some(
                            quick_xml::escape::unescape(&attribute.value)
                                .map_err(|error| Error::XmlParse(error.to_string()))?
                                .parse::<u32>()
                                .map_err(|error| Error::XmlParse(error.to_string()))?,
                        );
                    }
                }
            }
            quick_xml::events::Event::End(element)
                if element.local_name().as_ref() == "tableParts"
                    && is_spreadsheet_ml(element.name()) =>
            {
                in_container = false;
            }
            quick_xml::events::Event::Empty(element)
                if in_container
                    && element.local_name().as_ref() == "tablePart"
                    && is_spreadsheet_ml(element.name()) =>
            {
                let relationship_id =
                    table_part_relationship_id(&namespaces, &element, sheet_path)?;
                if !actual_ids.insert(relationship_id) || actual_ids.len() > expected_ids.len() {
                    return Err(Error::InvalidArgument(format!(
                        "worksheet tableParts do not match table relationships: {sheet_path}"
                    )));
                }
            }
            quick_xml::events::Event::Start(element)
                if in_container
                    && element.local_name().as_ref() == "tablePart"
                    && is_spreadsheet_ml(element.name()) =>
            {
                let relationship_id =
                    table_part_relationship_id(&namespaces, &element, sheet_path)?;
                if !actual_ids.insert(relationship_id) || actual_ids.len() > expected_ids.len() {
                    return Err(Error::InvalidArgument(format!(
                        "worksheet tableParts do not match table relationships: {sheet_path}"
                    )));
                }
                open_table_part = true;
            }
            quick_xml::events::Event::Eof => break,
            _ => {}
        }
    }

    if open_table_part || declared_count.is_some_and(|count| count as usize != actual_ids.len()) {
        return Err(Error::InvalidArgument(format!(
            "worksheet tableParts count does not match entries: {sheet_path}"
        )));
    }
    if actual_ids.len() != expected_ids.len()
        || !actual_ids
            .iter()
            .all(|relationship_id| expected_ids.contains(relationship_id.as_str()))
    {
        return Err(Error::InvalidArgument(format!(
            "worksheet tableParts do not match table relationships: {sheet_path}"
        )));
    }
    Ok(())
}

pub(crate) fn validate_materialized_worksheet_table_parts(
    worksheet: &WorksheetXml,
    relationships: Option<&Relationships>,
    sheet_path: &str,
) -> Result<()> {
    let expected_ids: HashSet<&str> = relationships
        .into_iter()
        .flat_map(|relationships| &relationships.relationships)
        .filter(|relationship| relationship.rel_type == rel_types::TABLE)
        .map(|relationship| relationship.id.as_str())
        .collect();
    if expected_ids.is_empty() {
        return Ok(());
    }
    let Some(table_parts) = &worksheet.table_parts else {
        return Err(Error::InvalidArgument(format!(
            "worksheet tableParts do not match table relationships: {sheet_path}"
        )));
    };
    if table_parts
        .count
        .is_some_and(|count| usize::try_from(count).ok() != Some(table_parts.table_parts.len()))
    {
        return Err(Error::InvalidArgument(format!(
            "worksheet tableParts count does not match entries: {sheet_path}"
        )));
    }
    let actual_ids: HashSet<&str> = table_parts
        .table_parts
        .iter()
        .map(|table_part| table_part.r_id.as_str())
        .collect();
    if actual_ids.len() != table_parts.table_parts.len()
        || actual_ids.len() != expected_ids.len()
        || !actual_ids.iter().all(|id| expected_ids.contains(id))
    {
        return Err(Error::InvalidArgument(format!(
            "worksheet tableParts do not match table relationships: {sheet_path}"
        )));
    }
    Ok(())
}
