use super::*;

#[cfg(feature = "encryption")]
pub(super) fn read_bounded_file(
    path: &Path,
    budget: &OpenBudget,
    crypt_limits: crate::crypt::CryptLimits,
    trust: crate::trust::Trust,
) -> Result<Vec<u8>> {
    let file = std::fs::File::open(path)?;
    let declared = file.metadata()?.len();
    budget.check_outer_input(declared)?;
    let crypt_limit = crate::crypt::validate_decrypt_outer_cfb_for(crypt_limits, declared, trust)?;

    let limit = budget.limits().outer_input_bytes.min(crypt_limit);
    let mut reader = file.take(limit.saturating_add(1));
    let initial_capacity =
        usize::try_from(declared.min(LARGE_BUF_CAPACITY as u64)).unwrap_or(LARGE_BUF_CAPACITY);
    let mut data = Vec::new();
    data.try_reserve(initial_capacity).map_err(|_| {
        Error::Io(std::io::Error::new(
            std::io::ErrorKind::OutOfMemory,
            "unable to reserve bounded encrypted workbook buffer",
        ))
    })?;
    reader.read_to_end(&mut data)?;
    let observed = u64::try_from(data.len()).unwrap_or(u64::MAX);
    budget.check_outer_input(observed)?;
    crate::crypt::validate_decrypt_outer_cfb_for(crypt_limits, observed, trust)?;
    Ok(data)
}

/// Replace `path` atomically through a same-directory temporary file. Only
/// durable saves request file and directory syncs.
pub(super) fn atomic_write_file(
    path: &Path,
    options: crate::save::SaveOptions,
    symlinks: crate::save::SaveSymlinkPolicy,
    write: impl FnOnce(&mut std::fs::File) -> Result<()>,
) -> Result<()> {
    atomic_write_file_with_sync(
        path,
        options,
        symlinks,
        write,
        sync_temporary_file,
        sync_parent_directory,
    )
}

pub(super) fn atomic_write_file_with_sync(
    path: &Path,
    options: crate::save::SaveOptions,
    symlinks: crate::save::SaveSymlinkPolicy,
    write: impl FnOnce(&mut std::fs::File) -> Result<()>,
    sync_file: impl FnOnce(&std::fs::File) -> std::io::Result<()>,
    sync_parent: impl FnOnce(&Path) -> std::io::Result<()>,
) -> Result<()> {
    // Replace the file a symlink points to rather than the link itself.
    let (destination, existing_permissions) = resolve_save_destination(path, symlinks)?;
    let parent = destination
        .parent()
        .filter(|parent| !parent.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    let mut builder = tempfile::Builder::new();
    builder.prefix(".sheetkit-");
    #[cfg(unix)]
    if existing_permissions.is_none() {
        // New files get the conventional mode, still narrowed by the umask.
        use std::os::unix::fs::PermissionsExt as _;
        builder.permissions(std::fs::Permissions::from_mode(0o666));
    }
    let mut temporary = builder.tempfile_in(parent)?;
    write(temporary.as_file_mut())?;
    temporary.as_file_mut().flush()?;
    #[cfg(unix)]
    if let Some(permissions) = existing_permissions {
        temporary.as_file().set_permissions(permissions)?;
    }
    #[cfg(not(unix))]
    let _ = existing_permissions;
    if options.durable {
        sync_file(temporary.as_file())?;
    }
    // Dropping the temporary on any earlier error removes it.
    temporary
        .persist(&destination)
        .map_err(|error| Error::Io(error.error))?;

    // The rename is the commit point, so a failed directory sync cannot undo
    // it; the error must say the new file is already in place.
    if options.durable {
        sync_parent(parent).map_err(|error| {
            Error::Io(std::io::Error::new(
                error.kind(),
                format!(
                    "workbook saved to {} but syncing the parent directory failed: {error}; \
                     the new file may not survive a crash",
                    destination.display()
                ),
            ))
        })?;
    }
    Ok(())
}

#[cfg(test)]
thread_local! {
    pub(super) static SYNC_CALLS: std::cell::RefCell<Vec<&'static str>> =
        const { std::cell::RefCell::new(Vec::new()) };
}

impl crate::save::SaveSymlinkPolicy {
    /// Write `bytes` to `path` the way a default workbook save does, treating a
    /// symbolic link according to `self`. The temporary file is flushed to
    /// storage before the rename. Backs
    /// [`write_file_atomic`](crate::save::write_file_atomic).
    pub(crate) fn publish(self, path: &Path, bytes: &[u8]) -> Result<()> {
        atomic_write_file(path, crate::save::SaveOptions::default(), self, |file| {
            file.write_all(bytes)?;
            file.sync_all()?;
            Ok(())
        })
    }
}

fn sync_temporary_file(file: &std::fs::File) -> std::io::Result<()> {
    #[cfg(test)]
    SYNC_CALLS.with(|calls| calls.borrow_mut().push("file"));
    file.sync_all()
}

/// Follow symlinks from `path` to the file a save must replace. Returns the
/// final path and the permissions of an existing destination file.
///
/// Fails with `InvalidInput` when `symlinks` refuses a link at `path`, when a
/// followed link ends at a name whose extension is not of the same workbook
/// format as `path` (for a `path` that is not a workbook name: not the same
/// extension), or when the destination exists but is not a regular file.
pub(crate) fn resolve_save_destination(
    path: &Path,
    symlinks: crate::save::SaveSymlinkPolicy,
) -> std::io::Result<(std::path::PathBuf, Option<std::fs::Permissions>)> {
    const MAX_SYMLINK_HOPS: usize = 40;
    let invalid = |message: String| std::io::Error::new(std::io::ErrorKind::InvalidInput, message);
    let extension_of = |path: &Path| {
        path.extension()
            .and_then(|extension| extension.to_str())
            .map(str::to_ascii_lowercase)
    };
    let format_of =
        |path: &Path| extension_of(path).and_then(|ext| WorkbookFormat::from_extension(&ext));
    // A workbook path accepts a target of the same workbook format. Any other
    // path accepts only its own extension, so it never reaches a workbook.
    let same_kind = |path: &Path, target: &Path| match format_of(path) {
        Some(format) => format_of(target) == Some(format),
        None => extension_of(target) == extension_of(path),
    };
    let mut current = path.to_path_buf();
    for _ in 0..MAX_SYMLINK_HOPS {
        let metadata = match std::fs::symlink_metadata(&current) {
            Ok(metadata) => Some(metadata),
            Err(error) if error.kind() == std::io::ErrorKind::NotFound => None,
            Err(error) => return Err(error),
        };
        match &metadata {
            Some(metadata) if metadata.file_type().is_symlink() => {
                if symlinks == crate::save::SaveSymlinkPolicy::Refuse {
                    return Err(invalid(format!(
                        "save destination {} is a symbolic link, which the save policy refuses",
                        path.display()
                    )));
                }
                let target = std::fs::read_link(&current)?;
                current = if target.is_absolute() {
                    target
                } else {
                    current
                        .parent()
                        .map(|parent| parent.join(&target))
                        .unwrap_or(target)
                };
                continue;
            }
            Some(metadata) if !metadata.is_file() => {
                return Err(invalid(format!(
                    "save destination {} is not a regular file",
                    current.display()
                )));
            }
            _ => {}
        }
        if current != path && !same_kind(path, &current) {
            return Err(invalid(format!(
                "save destination {} is a symbolic link to {}, whose extension is not of the \
                 same workbook format",
                path.display(),
                current.display()
            )));
        }
        return Ok((current, metadata.map(|metadata| metadata.permissions())));
    }
    Err(std::io::Error::new(
        std::io::ErrorKind::InvalidInput,
        "too many levels of symbolic links in save destination",
    ))
}

/// Sync a directory entry on Unix. Windows has no directory sync, so this is
/// a no-op there.
fn sync_parent_directory(parent: &Path) -> std::io::Result<()> {
    #[cfg(unix)]
    {
        #[cfg(test)]
        SYNC_CALLS.with(|calls| calls.borrow_mut().push("dir"));
        std::fs::File::open(parent)?.sync_all()
    }

    #[cfg(not(unix))]
    {
        let _ = parent;
        Ok(())
    }
}
