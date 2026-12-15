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
const SELECT_FIELDS: &str = "id,name,size,lastModifiedDateTime,folder,file";
/// Defensive cap on `@odata.nextLink` pages so a misbehaving server cannot loop forever.
const MAX_PAGES: usize = 500;

/// Characters left as they are in a Graph path segment (RFC 3986 unreserved).
const SEGMENT: &AsciiSet = &NON_ALPHANUMERIC
    .remove(b'-')
    .remove(b'.')
    .remove(b'_')
    .remove(b'~');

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
}

impl DriveItem {
    fn is_dir(&self) -> bool {
        self.folder.is_some()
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
        let mut next = Some(item_url(
            &self.drive_id,
            subpath,
            &if encode_subpath(subpath).is_empty() {
                format!("/children?$select={SELECT_FIELDS}")
            } else {
                format!(":/children?$select={SELECT_FIELDS}")
            },
        ));
        let mut entries = Vec::new();
        for _ in 0..MAX_PAGES {
            let Some(url) = next.take() else {
                break;
            };
            let body = self.get_json(url)?;
            let page: ChildrenPage = serde_json::from_slice(&body)
                .map_err(|e| RemoteError::Server(format!("invalid Graph listing response: {e}")))?;
            entries.extend(page.value.iter().map(DriveItem::to_entry));
            next = page.next_link;
        }
        Ok(entries)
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
}
