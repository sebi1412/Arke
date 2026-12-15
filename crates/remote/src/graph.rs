//! Microsoft Graph API client for read-only SharePoint drives
//! (`https://graph.microsoft.com/v1.0/drives/{drive-id}/...`).
//!
//! Authentication uses a session-only Bearer token supplied by the user. Pre-authenticated
//! `@microsoft.graph.downloadUrl` responses are fetched without the Graph `Authorization` header
//! so the bearer token is never sent to SharePoint CDN hosts.

use std::io::Write;
use std::sync::Arc;
use std::time::{Duration, SystemTime};

use arke_core::{Entry, EntryKind};
use percent_encoding::{AsciiSet, NON_ALPHANUMERIC, utf8_percent_encode};
use serde::Deserialize;

use crate::dav::{Body, Progress, Request, Transport};
use crate::error::{RemoteError, RemoteResult};

/// Base URL of the global commercial Microsoft Graph v1.0 endpoint.
const GRAPH_BASE: &str = "https://graph.microsoft.com/v1.0/drives";
/// Fields requested when listing or inspecting drive items.
const SELECT_FIELDS: &str = "id,name,size,lastModifiedDateTime,folder,file,webUrl";
/// Defensive cap on `@odata.nextLink` pages so a misbehaving server cannot loop forever.
const MAX_PAGES: usize = 500;

/// Characters left as they are in a Graph path segment (RFC 3986 unreserved).
const SEGMENT: &AsciiSet = &NON_ALPHANUMERIC
    .remove(b'-')
    .remove(b'.')
    .remove(b'_')
    .remove(b'~');

/// A folder listing paired with any batch-expanded thumbnail URLs and `webUrl`s for files.
pub struct GraphListing {
    /// Directory entries.
    pub entries: Vec<Entry>,
    /// Thumbnail URLs keyed by drive-relative path (files only).
    pub thumbs: Vec<(String, ThumbnailUrls)>,
    /// SharePoint/OneDrive `https://` `webUrl` values keyed by drive-relative path (files only).
    pub web_urls: Vec<(String, String)>,
}

/// A folder listing paired with any batch-expanded thumbnail URLs for files.
pub type ListingWithThumbs = (Vec<Entry>, Vec<(String, ThumbnailUrls)>);

/// Fetched thumbnail bytes paired with an optional refreshed URL when a cached URL expired.
pub type ThumbnailFetch = (Option<Vec<u8>>, Option<(ThumbnailSize, String)>);

/// Desired Microsoft Graph thumbnail size.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ThumbnailSize {
    /// Medium (~176px) for grid/list views.
    Medium,
    /// Large (~800px) for Preview pane / Quick Look.
    Large,
}

impl ThumbnailSize {
    const fn as_str(self) -> &'static str {
        match self {
            Self::Medium => "medium",
            Self::Large => "large",
        }
    }
}

/// Pre-authenticated thumbnail URLs returned by Microsoft Graph (session-only, never logged).
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct ThumbnailUrls {
    /// Medium thumbnail URL (~176px).
    pub medium: Option<String>,
    /// Large thumbnail URL (~800px).
    pub large: Option<String>,
}

impl ThumbnailUrls {
    fn pick(&self, size: ThumbnailSize) -> Option<&str> {
        match size {
            ThumbnailSize::Medium => self.medium.as_deref().or(self.large.as_deref()),
            ThumbnailSize::Large => self.large.as_deref().or(self.medium.as_deref()),
        }
    }

    const fn is_empty(&self) -> bool {
        self.medium.is_none() && self.large.is_none()
    }
}

/// One thumbnail image object from Graph.
#[derive(Debug, Deserialize)]
struct ThumbnailImage {
    url: Option<String>,
}

/// One `thumbnailSet` entry returned by `$expand=thumbnails`.
#[derive(Debug, Deserialize)]
struct ThumbnailSet {
    medium: Option<ThumbnailImage>,
    large: Option<ThumbnailImage>,
}

/// `parentReference` returned on Graph search hits.
#[derive(Debug, Deserialize)]
struct ParentReference {
    path: Option<String>,
}

/// One search hit returned by [`GraphClient::search`].
pub struct GraphSearchHit {
    /// Drive-relative path (no leading slash), e.g. `Docs/Q1/Report.xlsx`.
    pub subpath: String,
    /// Item metadata entry.
    pub entry: Entry,
    /// Validated `https://` `webUrl` for files, if Graph returned one.
    pub web_url: Option<String>,
}

/// One `driveItem` returned by Microsoft Graph.
#[derive(Debug, Deserialize)]
struct DriveItem {
    #[serde(default)]
    name: String,
    #[serde(default)]
    size: u64,
    #[serde(rename = "lastModifiedDateTime")]
    last_modified: Option<String>,
    folder: Option<serde::de::IgnoredAny>,
    #[serde(rename = "@microsoft.graph.downloadUrl")]
    download_url: Option<String>,
    #[serde(rename = "webUrl")]
    web_url: Option<String>,
    #[serde(rename = "parentReference")]
    parent_reference: Option<ParentReference>,
    #[serde(default)]
    thumbnails: Vec<ThumbnailSet>,
}

impl DriveItem {
    fn is_dir(&self) -> bool {
        self.folder.is_some()
    }

    fn https_web_url(&self) -> Option<String> {
        if self.is_dir() {
            return None;
        }
        self.web_url
            .as_deref()
            .filter(|u| is_https_url(u))
            .map(ToOwned::to_owned)
    }

    fn thumbnail_urls(&self) -> Option<ThumbnailUrls> {
        if self.is_dir() {
            return None;
        }
        let set = self.thumbnails.first()?;
        let urls = ThumbnailUrls {
            medium: set.medium.as_ref().and_then(|t| t.url.clone()),
            large: set.large.as_ref().and_then(|t| t.url.clone()),
        };
        (!urls.is_empty()).then_some(urls)
    }

    fn to_entry(&self) -> Entry {
        let modified = self.last_modified.as_deref().and_then(parse_iso8601);
        if self.is_dir() {
            Entry::new(self.name.as_str(), EntryKind::Dir, 0, modified, 0)
        } else {
            Entry::new(self.name.as_str(), EntryKind::File, self.size, modified, 0)
        }
    }
}

/// One page of `.../children`.
#[derive(Debug, Deserialize)]
struct ChildrenPage {
    #[serde(default)]
    value: Vec<DriveItem>,
    #[serde(rename = "@odata.nextLink")]
    next_link: Option<String>,
}

/// Graph JSON error envelope.
#[derive(Debug, Deserialize)]
struct GraphErrorBody {
    error: Option<GraphErrorDetail>,
}

#[derive(Debug, Deserialize)]
struct GraphErrorDetail {
    message: Option<String>,
}

/// Extracts a drive-relative parent path from Graph's `parentReference.path`
/// (e.g. `/drives/b!1/root:/Docs/Q1` → `Docs/Q1`, `/drives/b!1/root:` → `""`).
fn parent_subpath(raw: Option<&str>) -> String {
    let Some(path) = raw else {
        return String::new();
    };
    let after_root = path
        .split_once("root:")
        .map_or("", |(_, rest)| rest)
        .trim_matches('/');
    if after_root.is_empty() {
        return String::new();
    }
    percent_encoding::percent_decode_str(after_root)
        .decode_utf8_lossy()
        .trim_matches('/')
        .to_owned()
}

/// Whether `item_subpath` lies strictly inside `scope` (case-insensitive path segment match).
/// Empty `scope` matches everything on the drive.
fn is_inside_subpath(scope: &str, item_subpath: &str) -> bool {
    let scope = scope.trim_matches('/');
    if scope.is_empty() {
        return true;
    }
    let item = item_subpath.trim_matches('/');
    item.len() > scope.len()
        && item
            .get(..scope.len())
            .is_some_and(|p| p.eq_ignore_ascii_case(scope))
        && item.as_bytes().get(scope.len()) == Some(&b'/')
}

/// Encodes a search query for OData function syntax `search(q='{escaped}')`.
/// Single quotes are doubled per OData rules before percent-encoding.
fn encode_search_query(query: &str) -> String {
    let escaped = query.trim().replace('\'', "''");
    utf8_percent_encode(&escaped, SEGMENT).to_string()
}

/// Only allow `https://` URLs to be opened in the browser.
fn is_https_url(url: &str) -> bool {
    url.get(..8)
        .is_some_and(|p| p.eq_ignore_ascii_case("https://"))
}

/// Parses an ISO-8601 timestamp (e.g. `2026-04-01T12:34:56Z`) into a `SystemTime`.
fn parse_iso8601(text: &str) -> Option<SystemTime> {
    let ts: jiff::Timestamp = text.trim().parse().ok()?;
    let secs = u64::try_from(ts.as_second()).ok()?;
    Some(SystemTime::UNIX_EPOCH + Duration::from_secs(secs))
}

/// Encodes each path segment for Graph's `root:/{path}:` addressing syntax.
fn encode_subpath(subpath: &str) -> String {
    subpath
        .split('/')
        .filter(|s| !s.is_empty())
        .map(|s| utf8_percent_encode(s, SEGMENT).to_string())
        .collect::<Vec<_>>()
        .join("/")
}

/// Builds a Graph endpoint URL for the drive root or a relative subpath.
fn item_url(drive_id: &str, subpath: &str, suffix: &str) -> String {
    let encoded_id = utf8_percent_encode(drive_id, SEGMENT);
    let encoded_path = encode_subpath(subpath);
    if encoded_path.is_empty() {
        format!("{GRAPH_BASE}/{encoded_id}/root{suffix}")
    } else {
        format!("{GRAPH_BASE}/{encoded_id}/root:/{encoded_path}{suffix}")
    }
}

/// Extracts a safe user-facing error message from a Graph error body without echoing headers.
fn parse_error_message(status: u16, body: &[u8]) -> String {
    if let Ok(parsed) = serde_json::from_slice::<GraphErrorBody>(body)
        && let Some(msg) = parsed.error.and_then(|e| e.message)
    {
        let trimmed = msg.trim();
        if !trimmed.is_empty() {
            return format!("HTTP {status}: {trimmed}");
        }
    }
    format!("HTTP {status}")
}

/// Read-only Microsoft Graph client scoped to a single SharePoint drive.
pub struct GraphClient {
    drive_id: String,
    token: String,
    transport: Arc<dyn Transport>,
}

impl GraphClient {
    /// Creates a client for `drive_id` using the session-only Bearer `token`.
    #[must_use]
    pub fn new(
        drive_id: impl Into<String>,
        token: impl Into<String>,
        transport: Arc<dyn Transport>,
    ) -> Self {
        Self {
            drive_id: drive_id.into(),
            token: token.into(),
            transport,
        }
    }

    fn auth_headers(&self) -> Vec<(&'static str, String)> {
        vec![
            ("Authorization", format!("Bearer {}", self.token)),
            ("Accept", "application/json".to_owned()),
        ]
    }

    fn status_err(&self, status: u16, body: &[u8]) -> RemoteResult<()> {
        match status {
            200..=299 => Ok(()),
            401 if !self.token.is_empty() => Err(RemoteError::LoginFailed),
            401 => Err(RemoteError::NeedsLogin),
            403 => Err(RemoteError::Denied),
            404 | 410 => Err(RemoteError::NotFound),
            other => Err(RemoteError::Server(parse_error_message(other, body))),
        }
    }

    fn get_json(&self, url: String) -> RemoteResult<Vec<u8>> {
        let mut body = Vec::new();
        let status = self.transport.send(
            Request {
                method: "GET",
                url,
                headers: self.auth_headers(),
                body: Body::Empty,
                elsewhere: Vec::new(),
            },
            &mut body,
            &mut |_| true,
        )?;
        self.status_err(status, &body)?;
        Ok(body)
    }

    fn fetch_item(&self, subpath: &str) -> RemoteResult<DriveItem> {
        let url = item_url(
            &self.drive_id,
            subpath,
            &format!("?$select={SELECT_FIELDS}"),
        );
        let body = self.get_json(url)?;
        serde_json::from_slice(&body)
            .map_err(|e| RemoteError::Server(format!("invalid Graph item response: {e}")))
    }

    /// Fetches the pre-authenticated `@microsoft.graph.downloadUrl` for a file.
    fn download_url(&self, subpath: &str) -> RemoteResult<String> {
        let encoded_path = encode_subpath(subpath);
        if encoded_path.is_empty() {
            return Err(RemoteError::NotFound);
        }
        // Omit `$select`: `@microsoft.graph.downloadUrl` is an instance annotation that some
        // Graph endpoints (notably personal OneDrive) drop when `$select` is present.
        let url = item_url(&self.drive_id, subpath, "");
        let body = self.get_json(url)?;
        let item: DriveItem = serde_json::from_slice(&body)
            .map_err(|e| RemoteError::Server(format!("invalid Graph item response: {e}")))?;
        item.download_url
            .ok_or_else(|| RemoteError::Server("Graph item has no downloadUrl".to_owned()))
    }

    /// Lists all items in `subpath` (empty string for the drive root), following
    /// `@odata.nextLink` pagination.
    ///
    /// # Errors
    /// Returns a [`RemoteError`] if the request fails, authentication is rejected, or the JSON
    /// payload cannot be decoded.
    pub fn list(&self, subpath: &str) -> RemoteResult<Vec<Entry>> {
        let (entries, _) = self.list_with_thumbnails(subpath)?;
        Ok(entries)
    }

    /// Lists all items in `subpath` and also captures any batch-expanded thumbnail URLs for files.
    ///
    /// # Errors
    /// Returns a [`RemoteError`] if the request fails, authentication is rejected, or the JSON
    /// payload cannot be decoded.
    pub fn list_with_thumbnails(&self, subpath: &str) -> RemoteResult<ListingWithThumbs> {
        let listing = self.list_with_metadata(subpath)?;
        Ok((listing.entries, listing.thumbs))
    }

    /// Lists all items in `subpath`, capturing thumbnail URLs and `https://` `webUrl`s for files.
    ///
    /// For the virtual `"recent"` subpath, tries `/drives/{id}/recent` first and falls back to
    /// `/me/drive/recent` when empty or unsupported (common on personal OneDrive).
    ///
    /// # Errors
    /// Returns a [`RemoteError`] if the request fails, authentication is rejected, or the JSON
    /// payload cannot be decoded.
    pub fn list_with_metadata(&self, subpath: &str) -> RemoteResult<GraphListing> {
        let dir_prefix = subpath.trim_matches('/');
        if dir_prefix.eq_ignore_ascii_case("recent") {
            let encoded_id = utf8_percent_encode(&self.drive_id, SEGMENT);
            let drive_recent = format!("{GRAPH_BASE}/{encoded_id}/recent");
            let listing = match self.list_pages(drive_recent, dir_prefix, true) {
                Ok(l) if !l.entries.is_empty() => return Ok(l),
                Ok(_) | Err(RemoteError::NotFound | RemoteError::Server(_)) => GraphListing {
                    entries: Vec::new(),
                    thumbs: Vec::new(),
                    web_urls: Vec::new(),
                },
                Err(e) => return Err(e),
            };
            let me_recent = "https://graph.microsoft.com/v1.0/me/drive/recent".to_owned();
            return match self.list_pages(me_recent, dir_prefix, true) {
                Ok(l) if !l.entries.is_empty() => {
                    log::info!(
                        "graph recent: /me/drive/recent returned {} items",
                        l.entries.len()
                    );
                    Ok(l)
                }
                Ok(_) => {
                    log::info!(
                        "graph recent: both /drives/{{id}}/recent and /me/drive/recent were empty"
                    );
                    Ok(listing)
                }
                Err(e) => {
                    log::warn!("graph recent: /me/drive/recent failed: {e}");
                    Ok(listing)
                }
            };
        }
        let clean_subpath = encode_subpath(subpath);
        let prefix = if clean_subpath.is_empty() {
            "/children"
        } else {
            ":/children"
        };
        let suffix =
            format!("{prefix}?$select={SELECT_FIELDS}&$expand=thumbnails($select=medium,large)");
        let first_url = item_url(&self.drive_id, subpath, &suffix);
        self.list_pages(first_url, dir_prefix, false)
    }

    fn list_pages(
        &self,
        first_url: String,
        dir_prefix: &str,
        is_recent: bool,
    ) -> RemoteResult<GraphListing> {
        let mut next = Some(first_url);
        let mut entries = Vec::new();
        let mut thumbs = Vec::new();
        let mut web_urls = Vec::new();
        for _ in 0..MAX_PAGES {
            let Some(url) = next.take() else {
                break;
            };
            let body = self.get_json(url)?;
            let page: ChildrenPage = serde_json::from_slice(&body)
                .map_err(|e| RemoteError::Server(format!("invalid Graph listing response: {e}")))?;
            for item in &page.value {
                let virtual_key = if dir_prefix.is_empty() {
                    item.name.clone()
                } else {
                    format!("{dir_prefix}/{}", item.name)
                };
                let real_key = is_recent.then(|| {
                    let parent = parent_subpath(
                        item.parent_reference
                            .as_ref()
                            .and_then(|p| p.path.as_deref()),
                    );
                    if parent.is_empty() {
                        item.name.clone()
                    } else {
                        format!("{parent}/{}", item.name)
                    }
                });
                if let Some(urls) = item.thumbnail_urls() {
                    if let Some(ref real) = real_key
                        && *real != virtual_key
                    {
                        thumbs.push((real.clone(), urls.clone()));
                    }
                    thumbs.push((virtual_key.clone(), urls));
                }
                if let Some(web_url) = item.https_web_url() {
                    if let Some(ref real) = real_key
                        && *real != virtual_key
                    {
                        web_urls.push((real.clone(), web_url.clone()));
                    }
                    web_urls.push((virtual_key, web_url));
                }
                entries.push(item.to_entry());
            }
            next = page.next_link;
        }
        Ok(GraphListing {
            entries,
            thumbs,
            web_urls,
        })
    }

    /// Searches inside `subpath` (empty string for drive root) via Graph's
    /// `/search(q='{query}')` endpoint, streaming hits page-by-page up to `limit` or `cancel`.
    ///
    /// # Errors
    /// Returns a [`RemoteError`] if a Graph request fails or the JSON cannot be decoded.
    pub fn search(
        &self,
        subpath: &str,
        query: &str,
        limit: usize,
        cancel: &std::sync::atomic::AtomicBool,
        on_hit: &mut dyn FnMut(GraphSearchHit),
    ) -> RemoteResult<()> {
        let trimmed = query.trim();
        if trimmed.chars().count() < 2 || limit == 0 {
            return Ok(());
        }
        let clean_subpath = encode_subpath(subpath);
        let prefix = if clean_subpath.is_empty() {
            "/search"
        } else {
            ":/search"
        };
        let encoded_q = encode_search_query(trimmed);
        let suffix = format!("{prefix}(q='{encoded_q}')?$select={SELECT_FIELDS},parentReference");
        let mut next = Some(item_url(&self.drive_id, subpath, &suffix));
        let mut emitted = 0usize;
        for _ in 0..MAX_PAGES {
            if cancel.load(std::sync::atomic::Ordering::Relaxed) || emitted >= limit {
                break;
            }
            let Some(url) = next.take() else {
                break;
            };
            let body = self.get_json(url)?;
            let page: ChildrenPage = serde_json::from_slice(&body)
                .map_err(|e| RemoteError::Server(format!("invalid Graph search response: {e}")))?;
            for item in &page.value {
                if cancel.load(std::sync::atomic::Ordering::Relaxed) || emitted >= limit {
                    break;
                }
                if item.name.is_empty() {
                    continue;
                }
                let parent = parent_subpath(
                    item.parent_reference
                        .as_ref()
                        .and_then(|p| p.path.as_deref()),
                );
                let item_subpath = if parent.is_empty() {
                    item.name.clone()
                } else {
                    format!("{parent}/{}", item.name)
                };
                if !is_inside_subpath(subpath, &item_subpath) {
                    continue;
                }
                on_hit(GraphSearchHit {
                    subpath: item_subpath,
                    entry: item.to_entry(),
                    web_url: item.https_web_url(),
                });
                emitted += 1;
            }
            next = page.next_link;
        }
        Ok(())
    }

    /// Returns a file's `https://` `webUrl`, using `cached` when present or fetching item metadata.
    ///
    /// # Errors
    /// Returns a [`RemoteError`] if the fallback Graph request fails.
    pub fn fetch_web_url(
        &self,
        subpath: &str,
        cached: Option<&str>,
    ) -> RemoteResult<Option<String>> {
        if let Some(url) = cached.filter(|u| is_https_url(u)) {
            return Ok(Some(url.to_owned()));
        }
        if encode_subpath(subpath).is_empty() {
            return Ok(None);
        }
        let item = self.fetch_item(subpath)?;
        Ok(item.https_web_url())
    }

    /// Fetches a single thumbnail URL from `/root:/{subpath}:/thumbnails/0/{size}`.
    fn fetch_thumbnail_url(
        &self,
        subpath: &str,
        size: ThumbnailSize,
    ) -> RemoteResult<Option<String>> {
        if encode_subpath(subpath).is_empty() {
            return Ok(None);
        }
        let url = item_url(
            &self.drive_id,
            subpath,
            &format!(":/thumbnails/0/{}", size.as_str()),
        );
        let mut body = Vec::new();
        let status = self.transport.send(
            Request {
                method: "GET",
                url,
                headers: self.auth_headers(),
                body: Body::Empty,
                elsewhere: Vec::new(),
            },
            &mut body,
            &mut |_| true,
        )?;
        match status {
            200..=299 => {
                let img: ThumbnailImage = serde_json::from_slice(&body).map_err(|e| {
                    RemoteError::Server(format!("invalid Graph thumbnail response: {e}"))
                })?;
                Ok(img.url)
            }
            404 | 410 => Ok(None),
            _ => {
                self.status_err(status, &body)?;
                Ok(None)
            }
        }
    }

    /// Fetches raw thumbnail bytes from a pre-authenticated CDN URL without sending `Authorization`.
    /// Returns `Ok(None)` if the CDN URL has expired (`403`/`404`/`410`).
    fn download_thumbnail_bytes(&self, url: &str) -> RemoteResult<Option<Vec<u8>>> {
        let mut buf = Vec::new();
        let status = self.transport.send(
            Request {
                method: "GET",
                url: url.to_owned(),
                headers: Vec::new(),
                body: Body::Empty,
                elsewhere: Vec::new(),
            },
            &mut buf,
            &mut |_| true,
        )?;
        match status {
            200..=299 => Ok(Some(buf)),
            403 | 404 | 410 => Ok(None),
            other => Err(RemoteError::Server(format!("HTTP {other}"))),
        }
    }

    /// Fetches a file's thumbnail image bytes at `size`.
    ///
    /// Uses `cached` when available. If the cached CDN URL is missing or expired (`403`/`404`/`410`),
    /// retries once via `GET .../thumbnails/0/{size}` and returns the refreshed URL so the caller
    /// can update its session cache.
    ///
    /// # Errors
    /// Returns a [`RemoteError`] if the Graph metadata call fails with an auth or server error.
    pub fn fetch_thumbnail(
        &self,
        subpath: &str,
        cached: Option<&ThumbnailUrls>,
        size: ThumbnailSize,
    ) -> RemoteResult<ThumbnailFetch> {
        if let Some(url) = cached.and_then(|c| c.pick(size))
            && let Some(bytes) = self.download_thumbnail_bytes(url)?
        {
            return Ok((Some(bytes), None));
        }
        let Some(fresh_url) = self.fetch_thumbnail_url(subpath, size)? else {
            return Ok((None, None));
        };
        let bytes = self.download_thumbnail_bytes(&fresh_url)?;
        Ok((bytes, Some((size, fresh_url))))
    }

    /// Returns metadata for one item at `subpath`.
    ///
    /// # Errors
    /// Returns a [`RemoteError`] if the request fails or the item is missing.
    pub fn stat(&self, subpath: &str) -> RemoteResult<Entry> {
        Ok(self.fetch_item(subpath)?.to_entry())
    }

    /// Reads up to `len` bytes from the start of a file (for previews).
    ///
    /// The download URL is fetched without the Graph `Authorization` header.
    ///
    /// # Errors
    /// Returns a [`RemoteError`] if metadata or download requests fail.
    pub fn read_head(&self, subpath: &str, len: u64) -> RemoteResult<Vec<u8>> {
        if len == 0 {
            return Ok(Vec::new());
        }
        let dl_url = self.download_url(subpath)?;
        let mut buf = Vec::new();
        let headers = vec![("Range", format!("bytes=0-{}", len.saturating_sub(1)))];
        let status = self.transport.send(
            Request {
                method: "GET",
                url: dl_url,
                headers,
                body: Body::Empty,
                elsewhere: Vec::new(),
            },
            &mut buf,
            &mut |got| got < len,
        )?;
        match status {
            200..=299 => {
                if buf.len() as u64 > len
                    && let Ok(cap) = usize::try_from(len)
                {
                    buf.truncate(cap);
                }
                Ok(buf)
            }
            other => Err(RemoteError::Server(parse_error_message(other, &buf))),
        }
    }

    /// Streams the full file at `subpath` into `out`.
    ///
    /// The download URL is fetched without the Graph `Authorization` header.
    ///
    /// # Errors
    /// Returns a [`RemoteError`] if metadata or download requests fail or are cancelled.
    pub fn download(
        &self,
        subpath: &str,
        out: &mut dyn Write,
        progress: Progress<'_>,
    ) -> RemoteResult<()> {
        let dl_url = self.download_url(subpath)?;
        let status = self.transport.send(
            Request {
                method: "GET",
                url: dl_url,
                headers: Vec::new(),
                body: Body::Empty,
                elsewhere: Vec::new(),
            },
            out,
            progress,
        )?;
        match status {
            200..=299 => Ok(()),
            403 => Err(RemoteError::Denied),
            404 | 410 => Err(RemoteError::NotFound),
            other => Err(RemoteError::Server(format!("HTTP {other}"))),
        }
    }
}

#[cfg(test)]
mod tests {
    use std::collections::VecDeque;

    use parking_lot::Mutex;

    use super::*;

    struct RecordedRequest {
        method: &'static str,
        url: String,
        headers: Vec<(&'static str, String)>,
    }

    struct FakeTransport {
        responses: Mutex<VecDeque<(u16, Vec<u8>)>>,
        seen: Mutex<Vec<RecordedRequest>>,
    }

    impl FakeTransport {
        fn new(responses: Vec<(u16, impl Into<Vec<u8>>)>) -> Arc<Self> {
            Arc::new(Self {
                responses: Mutex::new(responses.into_iter().map(|(s, b)| (s, b.into())).collect()),
                seen: Mutex::new(Vec::new()),
            })
        }
    }

    impl Transport for FakeTransport {
        fn send(
            &self,
            request: Request<'_>,
            out: &mut dyn Write,
            progress: Progress<'_>,
        ) -> RemoteResult<u16> {
            self.seen.lock().push(RecordedRequest {
                method: request.method,
                url: request.url,
                headers: request.headers,
            });
            let (status, body) = self
                .responses
                .lock()
                .pop_front()
                .ok_or_else(|| RemoteError::Server("no mock response".to_owned()))?;
            out.write_all(&body)?;
            let _ = progress(body.len() as u64);
            Ok(status)
        }
    }

    #[test]
    fn encodes_root_and_nested_graph_urls() {
        assert_eq!(
            item_url("b!123", "", "/children?$select=id"),
            "https://graph.microsoft.com/v1.0/drives/b%21123/root/children?$select=id"
        );
        assert_eq!(
            item_url("b!123", "My Docs/Q1 Report.pdf", ""),
            "https://graph.microsoft.com/v1.0/drives/b%21123/root:/My%20Docs/Q1%20Report.pdf"
        );
    }

    #[test]
    fn lists_multiple_pages_via_next_link() {
        let p1 = r#"{
            "value": [{"name": "Docs", "folder": {}, "lastModifiedDateTime": "2026-01-02T03:04:05Z"}],
            "@odata.nextLink": "https://graph.microsoft.com/v1.0/drives/b!1/root/children?$skiptoken=abc"
        }"#;
        let p2 = r#"{
            "value": [{"name": "notes.txt", "size": 42, "file": {}}]
        }"#;
        let transport = FakeTransport::new(vec![(200, p1), (200, p2)]);
        let client = GraphClient::new("b!1", "secret-tok", Arc::<FakeTransport>::clone(&transport));

        let entries = client.list("").unwrap();
        assert_eq!(entries.len(), 2);
        assert_eq!(&*entries[0].name, "Docs");
        assert_eq!(entries[0].kind, EntryKind::Dir);
        assert!(entries[0].modified.is_some());
        assert_eq!(&*entries[1].name, "notes.txt");
        assert_eq!(entries[1].kind, EntryKind::File);
        assert_eq!(entries[1].size, 42);

        let seen = transport.seen.lock();
        assert_eq!(seen.len(), 2);
        assert!(seen[1].url.contains("$skiptoken=abc"));
        assert!(
            seen[0]
                .headers
                .iter()
                .any(|(k, v)| *k == "Authorization" && v == "Bearer secret-tok")
        );
        drop(seen);
    }

    #[test]
    fn download_strips_graph_auth_header_for_cdn_url() {
        let meta = r#"{
            "id": "1",
            "name": "file.bin",
            "size": 5,
            "file": {},
            "@microsoft.graph.downloadUrl": "https://contoso.sharepoint.com/_layouts/download.aspx?tempauth=xyz"
        }"#;
        let transport = FakeTransport::new(vec![(200, meta), (200, "hello")]);
        let client = GraphClient::new("b!1", "secret-tok", Arc::<FakeTransport>::clone(&transport));

        let mut out = Vec::new();
        client
            .download("Folder/file.bin", &mut out, &mut |_| true)
            .unwrap();
        assert_eq!(out, b"hello");

        let seen = transport.seen.lock();
        assert_eq!(seen.len(), 2);
        assert_eq!(seen[0].method, "GET");
        assert!(
            !seen[0].url.contains("$select"),
            "omit $select so Graph includes @microsoft.graph.downloadUrl"
        );
        assert!(seen[0].headers.iter().any(|(k, _)| *k == "Authorization"));
        assert_eq!(
            seen[1].url,
            "https://contoso.sharepoint.com/_layouts/download.aspx?tempauth=xyz"
        );
        assert!(
            !seen[1]
                .headers
                .iter()
                .any(|(k, _)| k.eq_ignore_ascii_case("Authorization")),
            "Graph bearer token must never be sent to the download CDN host"
        );
        drop(seen);
    }

    #[test]
    fn maps_auth_and_http_errors() {
        let t401_with_tok = FakeTransport::new(vec![(401, r#"{"error":{"message":"Expired"}}"#)]);
        let client = GraphClient::new("b!1", "expired", t401_with_tok);
        assert!(matches!(client.list(""), Err(RemoteError::LoginFailed)));

        let t401_empty = FakeTransport::new(vec![(401, "")]);
        let client = GraphClient::new("b!1", "", t401_empty);
        assert!(matches!(client.list(""), Err(RemoteError::NeedsLogin)));

        let t403 = FakeTransport::new(vec![(403, "")]);
        let client = GraphClient::new("b!1", "tok", t403);
        assert!(matches!(client.stat("a"), Err(RemoteError::Denied)));

        let t404 = FakeTransport::new(vec![(404, "")]);
        let client = GraphClient::new("b!1", "tok", t404);
        assert!(matches!(client.stat("missing"), Err(RemoteError::NotFound)));
    }

    #[test]
    fn expands_thumbnails_on_list_and_skips_folders() {
        let body = r#"{
            "value": [
                {"name": "Folder", "folder": {}, "thumbnails": [{"medium": {"url": "https://cdn/ignored"}}]},
                {
                    "name": "doc.pdf",
                    "size": 100,
                    "file": {},
                    "thumbnails": [{"medium": {"url": "https://cdn/med"}, "large": {"url": "https://cdn/lrg"}}]
                }
            ]
        }"#;
        let transport = FakeTransport::new(vec![(200, body)]);
        let client = GraphClient::new("b!1", "secret-tok", Arc::<FakeTransport>::clone(&transport));

        let (entries, thumbs) = client.list_with_thumbnails("Sub").unwrap();
        assert_eq!(entries.len(), 2);
        assert_eq!(thumbs.len(), 1);
        assert_eq!(thumbs[0].0, "Sub/doc.pdf");
        assert_eq!(thumbs[0].1.medium.as_deref(), Some("https://cdn/med"));
        assert_eq!(thumbs[0].1.large.as_deref(), Some("https://cdn/lrg"));

        let seen = transport.seen.lock();
        assert!(
            seen[0]
                .url
                .contains("$expand=thumbnails($select=medium,large)")
        );
        drop(seen);
    }

    #[test]
    fn thumbnail_uses_cache_strips_auth_and_retries_once_on_403() {
        let cached = ThumbnailUrls {
            medium: Some("https://cdn/stale-med".to_owned()),
            large: Some("https://cdn/good-lrg".to_owned()),
        };

        // Cache hit: fetches large URL directly without Authorization header.
        let hit_transport = FakeTransport::new(vec![(200, "img-large")]);
        let hit_client = GraphClient::new(
            "b!1",
            "secret-tok",
            Arc::<FakeTransport>::clone(&hit_transport),
        );
        let (bytes, refreshed) = hit_client
            .fetch_thumbnail("Sub/doc.pdf", Some(&cached), ThumbnailSize::Large)
            .unwrap();
        assert_eq!(bytes.as_deref(), Some(b"img-large".as_slice()));
        assert!(refreshed.is_none());
        let hit_seen = hit_transport.seen.lock();
        assert_eq!(hit_seen.len(), 1);
        assert_eq!(hit_seen[0].url, "https://cdn/good-lrg");
        assert!(
            !hit_seen[0]
                .headers
                .iter()
                .any(|(k, _)| k.eq_ignore_ascii_case("Authorization"))
        );
        drop(hit_seen);

        // Cache expired (403): retries once via /thumbnails/0/medium, then downloads fresh URL without auth.
        let retry_transport = FakeTransport::new(vec![
            (403, ""),
            (200, r#"{"url": "https://cdn/fresh-med"}"#),
            (200, "img-fresh"),
        ]);
        let retry_client = GraphClient::new(
            "b!1",
            "secret-tok",
            Arc::<FakeTransport>::clone(&retry_transport),
        );
        let (bytes, refreshed) = retry_client
            .fetch_thumbnail("Sub/doc.pdf", Some(&cached), ThumbnailSize::Medium)
            .unwrap();
        assert_eq!(bytes.as_deref(), Some(b"img-fresh".as_slice()));
        assert_eq!(
            refreshed,
            Some((ThumbnailSize::Medium, "https://cdn/fresh-med".to_owned()))
        );
        let retry_seen = retry_transport.seen.lock();
        assert_eq!(retry_seen.len(), 3);
        assert!(retry_seen[1].url.contains(":/thumbnails/0/medium"));
        assert!(
            !retry_seen[2]
                .headers
                .iter()
                .any(|(k, _)| k.eq_ignore_ascii_case("Authorization"))
        );
        drop(retry_seen);
    }

    #[test]
    fn caches_and_validates_https_web_url() {
        let body = r#"{
            "value": [
                {"name": "Folder", "folder": {}, "webUrl": "https://contoso.sharepoint.com/folder"},
                {"name": "book.xlsx", "size": 10, "file": {}, "webUrl": "https://contoso.sharepoint.com/book.xlsx"},
                {"name": "bad.txt", "size": 10, "file": {}, "webUrl": "javascript:alert(1)"}
            ]
        }"#;
        let transport = FakeTransport::new(vec![(200, body)]);
        let client = GraphClient::new("b!1", "tok", Arc::<FakeTransport>::clone(&transport));

        let listing = client.list_with_metadata("Docs").unwrap();
        assert_eq!(listing.entries.len(), 3);
        assert_eq!(listing.web_urls.len(), 1);
        assert_eq!(listing.web_urls[0].0, "Docs/book.xlsx");
        assert_eq!(
            listing.web_urls[0].1,
            "https://contoso.sharepoint.com/book.xlsx"
        );

        let cached = client
            .fetch_web_url("Docs/book.xlsx", Some(&listing.web_urls[0].1))
            .unwrap();
        assert_eq!(
            cached.as_deref(),
            Some("https://contoso.sharepoint.com/book.xlsx")
        );
        assert_eq!(
            transport.seen.lock().len(),
            1,
            "cached webUrl avoids extra GET"
        );
    }

    #[test]
    fn searches_with_escaped_query_parent_paths_and_limit() {
        let p1 = r#"{
            "value": [
                {
                    "name": "Report.xlsx",
                    "size": 12,
                    "file": {},
                    "webUrl": "https://contoso.sharepoint.com/Report.xlsx",
                    "parentReference": {"path": "/drives/b!1/root:/Docs/Q1%202026"}
                }
            ],
            "@odata.nextLink": "https://graph.microsoft.com/v1.0/drives/b!1/root/search?$skiptoken=2"
        }"#;
        let p2 = r#"{
            "value": [
                {
                    "name": "Notes.txt",
                    "size": 5,
                    "file": {},
                    "parentReference": {"path": "/drives/b!1/root:/OtherFolder"}
                },
                {
                    "name": "Inside.txt",
                    "size": 3,
                    "file": {},
                    "parentReference": {"path": "/drives/b!1/root:/docs/Sub"}
                },
                {
                    "name": "Extra.txt",
                    "size": 1,
                    "file": {},
                    "parentReference": {"path": "/drives/b!1/root:/Docs"}
                }
            ]
        }"#;
        let transport = FakeTransport::new(vec![(200, p1), (200, p2)]);
        let client = GraphClient::new("b!1", "tok", Arc::<FakeTransport>::clone(&transport));
        let cancel = std::sync::atomic::AtomicBool::new(false);
        let mut hits = Vec::new();
        client
            .search("Docs", "Bob's report", 2, &cancel, &mut |hit| {
                hits.push(hit);
            })
            .unwrap();
        assert_eq!(hits.len(), 2, "must stop at limit after filtering scope");
        assert_eq!(hits[0].subpath, "Docs/Q1 2026/Report.xlsx");
        assert_eq!(
            hits[0].web_url.as_deref(),
            Some("https://contoso.sharepoint.com/Report.xlsx")
        );
        assert_eq!(hits[1].subpath, "docs/Sub/Inside.txt");

        let seen = transport.seen.lock();
        assert!(
            seen[0].url.contains(":/search(q='Bob%27%27s%20report')?"),
            "unexpected search url: {}",
            seen[0].url
        );
        drop(seen);

        // Fewer than 2 characters skips calling Graph entirely.
        let idle = FakeTransport::new(Vec::<(u16, &str)>::new());
        let idle_client = GraphClient::new("b!1", "tok", Arc::<FakeTransport>::clone(&idle));
        idle_client
            .search("", "a", 10, &cancel, &mut |_| {})
            .unwrap();
        assert!(idle.seen.lock().is_empty());
    }

    #[test]
    fn lists_drive_recent_and_caches_virtual_and_real_paths() {
        let body = r#"{
            "value": [
                {
                    "name": "Budget.xlsx",
                    "size": 99,
                    "file": {},
                    "webUrl": "https://contoso.sharepoint.com/Budget.xlsx",
                    "parentReference": {"path": "/drives/b!1/root:/Finance/2026"},
                    "thumbnails": [{"medium": {"url": "https://cdn/med"}, "large": {"url": "https://cdn/lrg"}}]
                }
            ]
        }"#;
        let transport = FakeTransport::new(vec![(200, body)]);
        let client = GraphClient::new("b!1", "tok", Arc::<FakeTransport>::clone(&transport));

        let listing = client.list_with_metadata("recent").unwrap();
        assert_eq!(listing.entries.len(), 1);
        assert_eq!(&*listing.entries[0].name, "Budget.xlsx");
        assert!(
            listing
                .web_urls
                .iter()
                .any(|(k, v)| k == "recent/Budget.xlsx"
                    && v == "https://contoso.sharepoint.com/Budget.xlsx")
        );
        assert!(
            listing
                .web_urls
                .iter()
                .any(|(k, v)| k == "Finance/2026/Budget.xlsx"
                    && v == "https://contoso.sharepoint.com/Budget.xlsx")
        );
        assert!(
            listing
                .thumbs
                .iter()
                .any(|(k, _)| k == "recent/Budget.xlsx")
        );
        assert!(
            listing
                .thumbs
                .iter()
                .any(|(k, _)| k == "Finance/2026/Budget.xlsx")
        );

        let seen = transport.seen.lock();
        assert_eq!(
            seen[0].url,
            "https://graph.microsoft.com/v1.0/drives/b%211/recent"
        );
        drop(seen);

        // Falls back to /me/drive/recent when /drives/{id}/recent is empty.
        let fallback_transport = FakeTransport::new(vec![(200, r#"{"value":[]}"#), (200, body)]);
        let fallback_client = GraphClient::new(
            "b!1",
            "tok",
            Arc::<FakeTransport>::clone(&fallback_transport),
        );
        let fallback = fallback_client.list_with_metadata("recent").unwrap();
        assert_eq!(fallback.entries.len(), 1);
        let fallback_seen = fallback_transport.seen.lock();
        assert_eq!(fallback_seen.len(), 2);
        assert_eq!(
            fallback_seen[1].url,
            "https://graph.microsoft.com/v1.0/me/drive/recent"
        );
        drop(fallback_seen);
    }
}
