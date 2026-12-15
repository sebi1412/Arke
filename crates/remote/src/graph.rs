//! Microsoft Graph API client for read-only SharePoint drives
//! (`https://graph.microsoft.com/v1.0/drives/{drive-id}/...`).
//!
//! Authentication uses a session-only Bearer token supplied by the user. Pre-authenticated
//! `@microsoft.graph.downloadUrl` responses are fetched without the Graph `Authorization` header
//! so the bearer token is never sent to SharePoint CDN hosts.

use std::io::{Read, Write};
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
/// Maximum file size uploaded in a single Graph `PUT .../content` request (4 MiB).
const SIMPLE_UPLOAD_MAX: u64 = 4 * 1024 * 1024;
/// Chunk size for resumable upload sessions (5 MiB, a multiple of Graph's 320 KiB requirement).
const UPLOAD_CHUNK_SIZE: usize = 5 * 1024 * 1024;

/// Defensive cap on async Graph copy monitor polls (40 × 250 ms = 10 s).
const COPY_POLL_MAX: usize = 40;
/// Delay between async Graph copy monitor polls.
const COPY_POLL_INTERVAL: Duration = Duration::from_millis(250);

/// Response body returned by Graph's async copy monitor URL.
#[derive(Debug, Deserialize)]
struct CopyMonitor {
    #[serde(default)]
    status: String,
    error: Option<GraphErrorDetail>,
}

/// Response from `POST .../createUploadSession`.
#[derive(Debug, Deserialize)]
struct UploadSession {
    #[serde(rename = "uploadUrl")]
    upload_url: String,
}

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

/// Whether `subpath` is the drive root or inside the virtual `recent/...` folder (not writable).
fn is_read_only_subpath(subpath: &str) -> bool {
    let trimmed = subpath.trim_matches('/');
    let first = trimmed.split('/').next().unwrap_or_default();
    trimmed.is_empty() || first.eq_ignore_ascii_case("recent")
}

/// Builds a Graph `parentReference` JSON object (uses `"id": "root"` at the drive root so
/// OneDrive Personal and SharePoint both accept it).
fn parent_reference_json(drive_id: &str, parent: &str) -> serde_json::Value {
    let clean = parent.trim_matches('/');
    if clean.is_empty() {
        serde_json::json!({
            "driveId": drive_id,
            "id": "root",
        })
    } else {
        serde_json::json!({
            "driveId": drive_id,
            "path": format!("/drives/{drive_id}/root:/{clean}"),
        })
    }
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

    /// Uploads `len` bytes from `reader` to `subpath`, returning any `https://` `webUrl`
    /// Graph reports for the created/replaced item.
    ///
    /// Files up to 4 MiB use a single `PUT .../content`. Larger files use a resumable
    /// `createUploadSession` with 5 MiB chunks uploaded without the Graph `Authorization` header.
    /// Rejects the drive root and the virtual `recent/...` folder as read-only.
    ///
    /// # Errors
    /// Returns a [`RemoteError`] if the path is read-only, the upload fails, or it is cancelled.
    pub fn upload(
        &self,
        subpath: &str,
        reader: &mut dyn Read,
        len: u64,
        progress: Progress<'_>,
    ) -> RemoteResult<Option<String>> {
        let trimmed = subpath.trim_matches('/');
        let first_seg = trimmed.split('/').next().unwrap_or_default();
        if trimmed.is_empty() || first_seg.eq_ignore_ascii_case("recent") {
            return Err(RemoteError::ReadOnly);
        }
        if len <= SIMPLE_UPLOAD_MAX {
            self.upload_simple(trimmed, reader, len, progress)
        } else {
            self.upload_chunked(trimmed, reader, len, progress)
        }
    }

    fn upload_simple(
        &self,
        subpath: &str,
        reader: &mut dyn Read,
        len: u64,
        progress: Progress<'_>,
    ) -> RemoteResult<Option<String>> {
        let url = item_url(
            &self.drive_id,
            subpath,
            ":/content?@microsoft.graph.conflictBehavior=replace",
        );
        let mut resp = Vec::new();
        let status = self.transport.send(
            Request {
                method: "PUT",
                url,
                headers: self.auth_headers(),
                body: Body::Stream { reader, len },
                elsewhere: Vec::new(),
            },
            &mut resp,
            progress,
        )?;
        match status {
            200..=299 => {
                let item: Option<DriveItem> = serde_json::from_slice(&resp).ok();
                Ok(item.and_then(|i| i.https_web_url()))
            }
            409 | 412 => Err(RemoteError::Exists),
            _ => {
                self.status_err(status, &resp)?;
                Ok(None)
            }
        }
    }

    fn cancel_upload_session(&self, upload_url: &str) {
        let mut sink = std::io::sink();
        let _ = self.transport.send(
            Request {
                method: "DELETE",
                url: upload_url.to_owned(),
                headers: Vec::new(),
                body: Body::Empty,
                elsewhere: Vec::new(),
            },
            &mut sink,
            &mut |_| true,
        );
    }

    fn upload_chunked(
        &self,
        subpath: &str,
        reader: &mut dyn Read,
        len: u64,
        progress: Progress<'_>,
    ) -> RemoteResult<Option<String>> {
        let url = item_url(&self.drive_id, subpath, ":/createUploadSession");
        let body = br#"{"item":{"@microsoft.graph.conflictBehavior":"replace"}}"#;
        let mut headers = self.auth_headers();
        headers.push(("Content-Type", "application/json".to_owned()));
        let mut resp = Vec::new();
        let status = self.transport.send(
            Request {
                method: "POST",
                url,
                headers,
                body: Body::Bytes(body),
                elsewhere: Vec::new(),
            },
            &mut resp,
            &mut |_| true,
        )?;
        self.status_err(status, &resp)?;
        let session: UploadSession = serde_json::from_slice(&resp)
            .map_err(|e| RemoteError::Server(format!("invalid Graph upload session: {e}")))?;

        let mut buf = vec![0u8; UPLOAD_CHUNK_SIZE];
        let mut offset = 0u64;
        while offset < len {
            let want = usize::try_from((len - offset).min(UPLOAD_CHUNK_SIZE as u64))
                .unwrap_or(UPLOAD_CHUNK_SIZE);
            let mut filled = 0usize;
            while filled < want {
                let n = reader.read(&mut buf[filled..want])?;
                if n == 0 {
                    break;
                }
                filled += n;
            }
            if filled == 0 {
                break;
            }
            let end = offset + filled as u64 - 1;
            let chunk_headers = vec![
                ("Content-Range", format!("bytes {offset}-{end}/{len}")),
                ("Content-Length", filled.to_string()),
            ];
            let mut chunk_resp = Vec::new();
            let base = offset;
            let mut cancelled = false;
            let sent = self.transport.send(
                Request {
                    method: "PUT",
                    url: session.upload_url.clone(),
                    headers: chunk_headers,
                    body: Body::Bytes(&buf[..filled]),
                    elsewhere: Vec::new(),
                },
                &mut chunk_resp,
                &mut |got| {
                    if progress(base + got) {
                        true
                    } else {
                        cancelled = true;
                        false
                    }
                },
            );
            if cancelled {
                self.cancel_upload_session(&session.upload_url);
                return Err(RemoteError::Cancelled);
            }
            let chunk_status = sent?;
            if matches!(chunk_status, 200 | 201) {
                let item: Option<DriveItem> = serde_json::from_slice(&chunk_resp).ok();
                return Ok(item.and_then(|i| i.https_web_url()));
            }
            if !matches!(chunk_status, 200..=299) {
                self.cancel_upload_session(&session.upload_url);
                self.status_err(chunk_status, &chunk_resp)?;
            }
            offset += filled as u64;
            if !progress(offset) {
                self.cancel_upload_session(&session.upload_url);
                return Err(RemoteError::Cancelled);
            }
        }
        Ok(None)
    }

    /// Polls a Graph async copy monitor URL (without sending `Authorization`) until completion,
    /// failure, or timeout.
    fn poll_copy_monitor(&self, monitor_url: &str) -> RemoteResult<()> {
        for _ in 0..COPY_POLL_MAX {
            std::thread::sleep(COPY_POLL_INTERVAL);
            let mut body = Vec::new();
            let status = self.transport.send(
                Request {
                    method: "GET",
                    url: monitor_url.to_owned(),
                    headers: Vec::new(),
                    body: Body::Empty,
                    elsewhere: Vec::new(),
                },
                &mut body,
                &mut |_| true,
            )?;
            if !matches!(status, 200..=299) {
                let msg = parse_error_message(status, &body);
                log::warn!("graph copy monitor failed: {msg}");
                return Err(RemoteError::Server(msg));
            }
            let Ok(monitor) = serde_json::from_slice::<CopyMonitor>(&body) else {
                continue;
            };
            match monitor.status.as_str() {
                "completed" => return Ok(()),
                "failed" | "deleteFailed" => {
                    let msg = monitor
                        .error
                        .and_then(|e| e.message)
                        .unwrap_or_else(|| "Graph copy failed".to_owned());
                    log::warn!("graph copy monitor reported {}: {msg}", monitor.status);
                    return Err(RemoteError::Server(msg));
                }
                _ => {}
            }
        }
        Ok(())
    }

    /// Creates a folder at `subpath` on Microsoft Graph.
    ///
    /// # Errors
    /// Returns a [`RemoteError`] if the path is read-only (`recent/...`), already exists, or Graph rejects it.
    pub fn mkdir(&self, subpath: &str) -> RemoteResult<()> {
        if is_read_only_subpath(subpath) {
            return Err(RemoteError::ReadOnly);
        }
        let trimmed = subpath.trim_matches('/');
        let (parent, name) = match trimmed.rsplit_once('/') {
            Some((p, n)) => (p, n),
            None => ("", trimmed),
        };
        let suffix = if encode_subpath(parent).is_empty() {
            "/children"
        } else {
            ":/children"
        };
        let url = item_url(&self.drive_id, parent, suffix);
        let payload = serde_json::json!({
            "name": name,
            "folder": {},
        });
        let body = serde_json::to_vec(&payload)
            .map_err(|e| RemoteError::Server(format!("failed to encode Graph mkdir body: {e}")))?;
        let mut headers = self.auth_headers();
        headers.push(("Content-Type", "application/json".to_owned()));
        let mut resp = Vec::new();
        let status = self.transport.send(
            Request {
                method: "POST",
                url,
                headers,
                body: Body::Bytes(&body),
                elsewhere: Vec::new(),
            },
            &mut resp,
            &mut |_| true,
        )?;
        match status {
            200..=299 => Ok(()),
            409 | 412 => Err(RemoteError::Exists),
            _ => self.status_err(status, &resp),
        }
    }

    /// Renames or moves a file or folder on Microsoft Graph via `PATCH`.
    ///
    /// # Errors
    /// Returns a [`RemoteError`] if either path is read-only (`recent/...`), already exists, or Graph rejects it.
    pub fn rename_or_move(
        &self,
        src_subpath: &str,
        dest_drive_id: &str,
        dest_subpath: &str,
    ) -> RemoteResult<()> {
        if is_read_only_subpath(src_subpath) || is_read_only_subpath(dest_subpath) {
            return Err(RemoteError::ReadOnly);
        }
        let src = src_subpath.trim_matches('/');
        let dst = dest_subpath.trim_matches('/');
        let (src_parent, src_name) = match src.rsplit_once('/') {
            Some((p, n)) => (p, n),
            None => ("", src),
        };
        let (dst_parent, dst_name) = match dst.rsplit_once('/') {
            Some((p, n)) => (p, n),
            None => ("", dst),
        };
        let mut map = serde_json::Map::new();
        if dst_name != src_name {
            map.insert(
                "name".to_owned(),
                serde_json::Value::String(dst_name.to_owned()),
            );
        }
        if dest_drive_id != self.drive_id || !dst_parent.eq_ignore_ascii_case(src_parent) {
            map.insert(
                "parentReference".to_owned(),
                parent_reference_json(dest_drive_id, dst_parent),
            );
        }
        if map.is_empty() {
            return Ok(());
        }
        let body = serde_json::to_vec(&serde_json::Value::Object(map))
            .map_err(|e| RemoteError::Server(format!("failed to encode Graph patch body: {e}")))?;
        let url = item_url(&self.drive_id, src, "");
        let mut headers = self.auth_headers();
        headers.push(("Content-Type", "application/json".to_owned()));
        let mut resp = Vec::new();
        let status = self.transport.send(
            Request {
                method: "PATCH",
                url,
                headers,
                body: Body::Bytes(&body),
                elsewhere: Vec::new(),
            },
            &mut resp,
            &mut |_| true,
        )?;
        match status {
            200..=299 => Ok(()),
            409 | 412 => Err(RemoteError::Exists),
            _ => self.status_err(status, &resp),
        }
    }

    /// Deletes a file or folder on Microsoft Graph (sends it to the SharePoint/OneDrive Recycle Bin).
    ///
    /// # Errors
    /// Returns a [`RemoteError`] if the path is read-only (`recent/...`) or Graph rejects the delete.
    pub fn delete(&self, subpath: &str) -> RemoteResult<()> {
        if is_read_only_subpath(subpath) {
            return Err(RemoteError::ReadOnly);
        }
        let url = item_url(&self.drive_id, subpath.trim_matches('/'), "");
        let mut resp = Vec::new();
        let status = self.transport.send(
            Request {
                method: "DELETE",
                url,
                headers: self.auth_headers(),
                body: Body::Empty,
                elsewhere: Vec::new(),
            },
            &mut resp,
            &mut |_| true,
        )?;
        match status {
            200..=299 => Ok(()),
            _ => self.status_err(status, &resp),
        }
    }

    /// Copies a file or folder server-side on Microsoft Graph to `(dest_drive_id, dest_subpath)`.
    ///
    /// Uses `@microsoft.graph.conflictBehavior=rename` so same-folder paste succeeds without
    /// collision errors. When Graph returns `202 Accepted` with a `Location` monitor URL, polls
    /// until the copy completes so the destination folder shows the new item immediately.
    ///
    /// # Errors
    /// Returns a [`RemoteError`] if either path is invalid/read-only (`recent/...`) or Graph rejects the copy.
    pub fn copy_item(
        &self,
        src_subpath: &str,
        dest_drive_id: &str,
        dest_subpath: &str,
    ) -> RemoteResult<()> {
        let src = src_subpath.trim_matches('/');
        let dst = dest_subpath.trim_matches('/');
        let src_first = src.split('/').next().unwrap_or_default();
        let dst_first = dst.split('/').next().unwrap_or_default();
        if src.is_empty()
            || dst.is_empty()
            || src_first.eq_ignore_ascii_case("recent")
            || dst_first.eq_ignore_ascii_case("recent")
        {
            return Err(RemoteError::ReadOnly);
        }
        let (dest_parent, dest_name) = match dst.rsplit_once('/') {
            Some((parent, name)) => (parent, name),
            None => ("", dst),
        };
        let parent_ref = parent_reference_json(dest_drive_id, dest_parent);
        let payload = serde_json::json!({
            "parentReference": parent_ref,
            "name": dest_name,
        });
        let body = serde_json::to_vec(&payload)
            .map_err(|e| RemoteError::Server(format!("failed to encode Graph copy body: {e}")))?;
        let url = item_url(&self.drive_id, src, ":/copy");
        let mut headers = self.auth_headers();
        headers.push(("Content-Type", "application/json".to_owned()));
        let mut resp = Vec::new();
        let (status, location) = self.transport.send_with_location(
            Request {
                method: "POST",
                url,
                headers,
                body: Body::Bytes(&body),
                elsewhere: Vec::new(),
            },
            &mut resp,
            &mut |_| true,
        )?;
        match status {
            200 | 201 => Ok(()),
            202 => {
                if let Some(monitor_url) = location.filter(|u| is_https_url(u)) {
                    self.poll_copy_monitor(&monitor_url)?;
                }
                Ok(())
            }
            409 | 412 => Err(RemoteError::Exists),
            _ => {
                log::warn!(
                    "graph copy POST failed: {} (src={src:?}, dst={dst:?})",
                    parse_error_message(status, &resp)
                );
                self.status_err(status, &resp)
            }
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

    type MockResponse = (u16, Option<String>, Vec<u8>);

    struct FakeTransport {
        responses: Mutex<VecDeque<MockResponse>>,
        seen: Mutex<Vec<RecordedRequest>>,
    }

    impl FakeTransport {
        fn new(responses: Vec<(u16, impl Into<Vec<u8>>)>) -> Arc<Self> {
            Arc::new(Self {
                responses: Mutex::new(
                    responses
                        .into_iter()
                        .map(|(s, b)| (s, None, b.into()))
                        .collect(),
                ),
                seen: Mutex::new(Vec::new()),
            })
        }

        fn with_locations(responses: Vec<(u16, Option<&str>, impl Into<Vec<u8>>)>) -> Arc<Self> {
            Arc::new(Self {
                responses: Mutex::new(
                    responses
                        .into_iter()
                        .map(|(s, l, b)| (s, l.map(ToOwned::to_owned), b.into()))
                        .collect(),
                ),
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
            self.send_with_location(request, out, progress)
                .map(|(s, _)| s)
        }

        fn send_with_location(
            &self,
            request: Request<'_>,
            out: &mut dyn Write,
            progress: Progress<'_>,
        ) -> RemoteResult<(u16, Option<String>)> {
            self.seen.lock().push(RecordedRequest {
                method: request.method,
                url: request.url,
                headers: request.headers,
            });
            let (status, location, body) = self
                .responses
                .lock()
                .pop_front()
                .ok_or_else(|| RemoteError::Server("no mock response".to_owned()))?;
            out.write_all(&body)?;
            let _ = progress(body.len() as u64);
            Ok((status, location))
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

    #[test]
    fn uploads_small_file_with_conflict_behavior_and_rejects_recent() {
        let resp = r#"{"id":"1","name":"note.txt","size":5,"file":{},"webUrl":"https://contoso.sharepoint.com/note.txt"}"#;
        let transport = FakeTransport::new(vec![(201, resp)]);
        let client = GraphClient::new("b!1", "tok", Arc::<FakeTransport>::clone(&transport));

        let mut data = std::io::Cursor::new(b"hello");
        let web_url = client
            .upload("Docs/note.txt", &mut data, 5, &mut |_| true)
            .unwrap();
        assert_eq!(
            web_url.as_deref(),
            Some("https://contoso.sharepoint.com/note.txt")
        );
        let seen = transport.seen.lock();
        assert_eq!(seen.len(), 1);
        assert_eq!(seen[0].method, "PUT");
        assert!(
            seen[0]
                .url
                .contains(":/content?@microsoft.graph.conflictBehavior=replace")
        );
        assert!(seen[0].headers.iter().any(|(k, _)| *k == "Authorization"));
        drop(seen);

        let mut empty = std::io::empty();
        assert!(matches!(
            client.upload("recent/note.txt", &mut empty, 0, &mut |_| true),
            Err(RemoteError::ReadOnly)
        ));
    }

    #[test]
    fn uploads_large_file_via_chunked_session_without_auth_header() {
        let total = SIMPLE_UPLOAD_MAX + 1024;
        let payload = vec![b'x'; usize::try_from(total).unwrap()];
        let session = r#"{"uploadUrl":"https://contoso.sharepoint.com/_upload?temp=abc"}"#;
        let final_item = r#"{"id":"2","name":"big.bin","file":{},"webUrl":"https://contoso.sharepoint.com/big.bin"}"#;
        let transport = FakeTransport::new(vec![(200, session), (201, final_item)]);
        let client = GraphClient::new("b!1", "tok", Arc::<FakeTransport>::clone(&transport));

        let mut reader = std::io::Cursor::new(&payload);
        let web_url = client
            .upload("Docs/big.bin", &mut reader, total, &mut |_| true)
            .unwrap();
        assert_eq!(
            web_url.as_deref(),
            Some("https://contoso.sharepoint.com/big.bin")
        );

        let seen = transport.seen.lock();
        assert_eq!(seen.len(), 2);
        assert_eq!(seen[0].method, "POST");
        assert!(seen[0].url.ends_with(":/createUploadSession"));
        assert!(seen[0].headers.iter().any(|(k, _)| *k == "Authorization"));

        assert_eq!(seen[1].method, "PUT");
        assert_eq!(
            seen[1].url,
            "https://contoso.sharepoint.com/_upload?temp=abc"
        );
        assert!(
            !seen[1]
                .headers
                .iter()
                .any(|(k, _)| k.eq_ignore_ascii_case("Authorization")),
            "uploadUrl must not receive Graph Authorization header"
        );
        let expected_range = format!("bytes 0-{}/{total}", total - 1);
        assert!(
            seen[1]
                .headers
                .iter()
                .any(|(k, v)| *k == "Content-Range" && *v == expected_range)
        );
        drop(seen);
    }

    #[test]
    fn copies_item_server_side_and_rejects_recent() {
        let transport = FakeTransport::with_locations(vec![
            (
                202,
                Some("https://contoso.sharepoint.com/_api/copy/status?id=1"),
                "",
            ),
            (200, None, r#"{"status":"inProgress"}"#),
            (200, None, r#"{"status":"completed"}"#),
        ]);
        let client = GraphClient::new("b!src", "tok", Arc::<FakeTransport>::clone(&transport));

        client
            .copy_item("Docs/a.pdf", "b!dst", "Archive/2026/b.pdf")
            .unwrap();
        let seen = transport.seen.lock();
        assert_eq!(seen.len(), 3);
        assert_eq!(seen[0].method, "POST");
        assert_eq!(
            seen[0].url,
            "https://graph.microsoft.com/v1.0/drives/b%21src/root:/Docs/a.pdf:/copy"
        );
        assert!(seen[0].headers.iter().any(|(k, _)| *k == "Authorization"));
        assert_eq!(seen[1].method, "GET");
        assert!(
            !seen[1]
                .headers
                .iter()
                .any(|(k, _)| k.eq_ignore_ascii_case("Authorization")),
            "copy monitor URL must not receive Graph Authorization header"
        );
        drop(seen);

        assert!(matches!(
            client.copy_item("Docs/a.pdf", "b!dst", "recent/a.pdf"),
            Err(RemoteError::ReadOnly)
        ));
    }

    #[test]
    fn supports_mkdir_rename_move_and_delete() {
        let transport = FakeTransport::new(vec![(201, "{}"), (200, "{}"), (200, "{}"), (204, "")]);
        let client = GraphClient::new("b!1", "tok", Arc::<FakeTransport>::clone(&transport));

        client.mkdir("Docs/New Folder").unwrap();
        client
            .rename_or_move("Docs/a.txt", "b!1", "Docs/b.txt")
            .unwrap();
        client
            .rename_or_move("Docs/b.txt", "b!1", "Archive/b.txt")
            .unwrap();
        client.delete("Archive/b.txt").unwrap();

        let seen = transport.seen.lock();
        assert_eq!(seen[0].method, "POST");
        assert_eq!(
            seen[0].url,
            "https://graph.microsoft.com/v1.0/drives/b%211/root:/Docs:/children"
        );
        assert_eq!(seen[1].method, "PATCH");
        assert_eq!(
            seen[1].url,
            "https://graph.microsoft.com/v1.0/drives/b%211/root:/Docs/a.txt"
        );
        assert_eq!(seen[2].method, "PATCH");
        assert_eq!(seen[3].method, "DELETE");
        assert_eq!(
            seen[3].url,
            "https://graph.microsoft.com/v1.0/drives/b%211/root:/Archive/b.txt"
        );
        drop(seen);

        assert!(matches!(
            client.mkdir("recent/x"),
            Err(RemoteError::ReadOnly)
        ));
        assert!(matches!(
            client.delete("recent/x"),
            Err(RemoteError::ReadOnly)
        ));
        assert!(matches!(
            client.rename_or_move("recent/x", "b!1", "Docs/x"),
            Err(RemoteError::ReadOnly)
        ));
    }

    #[test]
    fn supports_mkdir_rename_move_and_delete() {
        let transport = FakeTransport::new(vec![
            (201, "{}"),
            (200, "{}"),
            (200, "{}"),
            (204, ""),
        ]);
        let client = GraphClient::new("b!1", "tok", Arc::<FakeTransport>::clone(&transport));

        client.mkdir("Docs/New Folder").unwrap();
        client
            .rename_or_move("Docs/a.txt", "b!1", "Docs/b.txt")
            .unwrap();
        client
            .rename_or_move("Docs/b.txt", "b!1", "Archive/b.txt")
            .unwrap();
        client.delete("Archive/b.txt").unwrap();

        let seen = transport.seen.lock();
        assert_eq!(seen[0].method, "POST");
        assert_eq!(
            seen[0].url,
            "https://graph.microsoft.com/v1.0/drives/b%211/root:/Docs:/children"
        );
        assert_eq!(seen[1].method, "PATCH");
        assert_eq!(
            seen[1].url,
            "https://graph.microsoft.com/v1.0/drives/b%211/root:/Docs/a.txt"
        );
        assert_eq!(seen[2].method, "PATCH");
        assert_eq!(seen[3].method, "DELETE");
        assert_eq!(
            seen[3].url,
            "https://graph.microsoft.com/v1.0/drives/b%211/root:/Archive/b.txt"
        );
        drop(seen);

        assert!(matches!(
            client.mkdir("recent/x"),
            Err(RemoteError::ReadOnly)
        ));
        assert!(matches!(
            client.delete("recent/x"),
            Err(RemoteError::ReadOnly)
        ));
        assert!(matches!(
            client.rename_or_move("recent/x", "b!1", "Docs/x"),
            Err(RemoteError::ReadOnly)
        ));
    }
}
