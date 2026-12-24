use outlook_cli::backend::DraftKind;
use outlook_cli::error::AppError;
use outlook_cli::graph::GraphClient;
use serde_json::json;
use wiremock::matchers::{body_bytes, body_json, header, method, path, query_param};
use wiremock::{Mock, MockBuilder, MockServer, ResponseTemplate};

#[tokio::test]
async fn inbox_requests_immutable_ids_and_a_bounded_page() {
    let server = MockServer::start().await;
    Mock::given(method("GET"))
        .and(path("/v1.0/me/mailFolders/inbox/messages"))
        .and(header("authorization", "Bearer secret"))
        .and(header("prefer", "IdType=\"ImmutableId\""))
        .respond_with(
            ResponseTemplate::new(200)
                .set_body_json(json!({"value":[{"id":"one","subject":"Hello"}]})),
        )
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();
    let page = client.messages("inbox", 10, None).await.unwrap();
    assert_eq!(page.items.len(), 1);
    assert!(!page.truncated);
}

#[tokio::test]
async fn reading_a_message_requests_terminal_friendly_text_content() {
    let server = MockServer::start().await;
    Mock::given(method("GET"))
        .and(path("/v1.0/me/messages/message-1"))
        .respond_with(ResponseTemplate::new(200).set_body_json(json!({
            "id":"message-1",
            "subject":"Hello",
            "body":{"contentType":"text","content":"Readable body"}
        })))
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();

    let message = client.message("message-1").await.unwrap();

    assert_eq!(message["body"]["content"], "Readable body");
    let requests = server.received_requests().await.unwrap();
    assert_eq!(
        requests[0].headers.get("prefer").unwrap().to_str().unwrap(),
        "IdType=\"ImmutableId\", outlook.body-content-type=\"text\""
    );
}

#[tokio::test]
async fn send_mail_uses_graphs_expected_shape() {
    let server = MockServer::start().await;
    Mock::given(method("POST"))
        .and(path("/v1.0/me/sendMail"))
        .and(body_json(json!({
            "message":{
                "subject":"Hello",
                "body":{"contentType":"Text","content":"Body"},
            "toRecipients":[{"emailAddress":{"address":"person@example.com"}}],
            "ccRecipients":[],
            "bccRecipients":[{"emailAddress":{"address":"private@example.com"}}]
            },
            "saveToSentItems":true
        })))
        .respond_with(ResponseTemplate::new(202))
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();
    let value = client
        .send_mail(
            &["person@example.com".into()],
            &[],
            &["private@example.com".into()],
            "Hello",
            "Body",
        )
        .await
        .unwrap();
    assert_eq!(value["sent"], true);
}

#[tokio::test]
async fn search_mail_uses_graph_search_and_keeps_results_bounded() {
    let server = MockServer::start().await;
    Mock::given(method("GET"))
        .and(path("/v1.0/me/messages"))
        .and(query_param(
            "$search",
            "\"subject:\\\"quarterly report\\\"\"",
        ))
        .and(query_param("$top", "5"))
        .and(header("authorization", "Bearer secret"))
        .and(header("prefer", "IdType=\"ImmutableId\""))
        .respond_with(
            ResponseTemplate::new(200)
                .set_body_json(json!({"value":[{"id":"one","subject":"Quarterly report"}]})),
        )
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();

    let page = client
        .search_messages("subject:\"quarterly report\"", None, 5, None)
        .await
        .unwrap();

    assert_eq!(page.items.len(), 1);
    assert_eq!(page.items[0]["id"], "one");
    assert!(!page.truncated);
}

#[tokio::test]
async fn marking_a_message_updates_only_its_read_state() {
    let server = MockServer::start().await;
    Mock::given(method("PATCH"))
        .and(path("/v1.0/me/messages/message-1"))
        .and(header("authorization", "Bearer secret"))
        .and(header("prefer", "IdType=\"ImmutableId\""))
        .and(body_json(json!({"isRead":true})))
        .respond_with(
            ResponseTemplate::new(200).set_body_json(json!({"id":"message-1","isRead":true})),
        )
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();

    let message = client.set_message_read("message-1", true).await.unwrap();

    assert_eq!(message["id"], "message-1");
    assert_eq!(message["isRead"], true);
}

#[tokio::test]
async fn deleting_a_message_uses_graphs_delete_endpoint() {
    let server = MockServer::start().await;
    Mock::given(method("DELETE"))
        .and(path("/v1.0/me/messages/message-1"))
        .and(header("authorization", "Bearer secret"))
        .respond_with(ResponseTemplate::new(204))
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();

    let result = client.delete_message("message-1").await.unwrap();

    assert_eq!(result, json!({"deleted":true,"message_id":"message-1"}));
}

#[tokio::test]
async fn creating_a_draft_returns_the_saved_message() {
    let server = MockServer::start().await;
    Mock::given(method("POST"))
        .and(path("/v1.0/me/messages"))
        .and(header("authorization", "Bearer secret"))
        .and(header("prefer", "IdType=\"ImmutableId\""))
        .and(body_json(json!({
            "subject":"Hello",
            "body":{"contentType":"Text","content":"Body"},
            "toRecipients":[{"emailAddress":{"address":"to@example.com"}}],
            "ccRecipients":[],
            "bccRecipients":[{"emailAddress":{"address":"bcc@example.com"}}]
        })))
        .respond_with(
            ResponseTemplate::new(201)
                .set_body_json(json!({"id":"draft-1","subject":"Hello","isDraft":true})),
        )
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();

    let draft = client
        .create_draft(
            &["to@example.com".into()],
            &[],
            &["bcc@example.com".into()],
            "Hello",
            "Body",
        )
        .await
        .unwrap();

    assert_eq!(draft["id"], "draft-1");
    assert_eq!(draft["isDraft"], true);
}

#[tokio::test]
async fn updating_a_draft_changes_only_requested_fields() {
    let server = MockServer::start().await;
    Mock::given(method("PATCH"))
        .and(path("/v1.0/me/messages/draft-1"))
        .and(body_json(json!({
            "subject":"Revised",
            "toRecipients":[],
            "body":{"contentType":"Text","content":"New body"}
        })))
        .respond_with(
            ResponseTemplate::new(200)
                .set_body_json(json!({"id":"draft-1","subject":"Revised","isDraft":true})),
        )
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();
    let empty: Vec<String> = Vec::new();

    let draft = client
        .update_draft(
            "draft-1",
            Some(&empty),
            None,
            None,
            Some("Revised"),
            Some("New body"),
        )
        .await
        .unwrap();

    assert_eq!(draft["subject"], "Revised");
}

#[tokio::test]
async fn updating_a_draft_with_empty_cc_and_bcc_clears_them() {
    let server = MockServer::start().await;
    Mock::given(method("PATCH"))
        .and(path("/v1.0/me/messages/draft-1"))
        .and(body_json(json!({"ccRecipients":[],"bccRecipients":[]})))
        .respond_with(ResponseTemplate::new(200).set_body_json(json!({"id":"draft-1"})))
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();
    let empty: Vec<String> = Vec::new();

    client
        .update_draft("draft-1", None, Some(&empty), Some(&empty), None, None)
        .await
        .unwrap();
}

#[tokio::test]
async fn sending_a_draft_posts_an_empty_body() {
    let server = MockServer::start().await;
    Mock::given(method("POST"))
        .and(path("/v1.0/me/messages/draft-1/send"))
        .and(body_bytes(Vec::<u8>::new()))
        .and(header("content-length", "0"))
        .respond_with(ResponseTemplate::new(202))
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();

    let result = client.send_draft("draft-1").await.unwrap();

    assert_eq!(result, json!({"sent":true,"draft_id":"draft-1"}));
}

#[tokio::test]
async fn adding_a_small_file_attachment_uses_base64_content() {
    let server = MockServer::start().await;
    Mock::given(method("POST"))
        .and(path("/v1.0/me/messages/draft-1/attachments"))
        .and(body_json(json!({
            "@odata.type":"#microsoft.graph.fileAttachment",
            "name":"hello.txt",
            "contentType":"text/plain",
            "contentBytes":"aGVsbG8="
        })))
        .respond_with(
            ResponseTemplate::new(201)
                .set_body_json(json!({"id":"attachment-1","name":"hello.txt","size":5})),
        )
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();

    let attachment = client
        .add_file_attachment("draft-1", "hello.txt", "text/plain", b"hello")
        .await
        .unwrap();

    assert_eq!(attachment["id"], "attachment-1");
}

/// Microsoft Graph's upload chunk size as sent by the client.
const CHUNK: usize = 10 * 320 * 1024;

/// The final `Location` header, in the shape Microsoft documents.
const LOCATION: &str = "https://outlook.office.com/api/v2.0/Users('user')/Messages('draft-1')/Attachments('AAMk-attachment_2=')";

fn varied_bytes(len: usize) -> Vec<u8> {
    (0..len).map(|index| (index % 251) as u8).collect()
}

async fn mount_upload_session(server: &MockServer, size: usize) {
    Mock::given(method("POST"))
        .and(path(
            "/v1.0/me/messages/draft-1/attachments/createUploadSession",
        ))
        .and(body_json(json!({
            "AttachmentItem":{
                "attachmentType":"file",
                "name":"large.bin",
                "size":size,
                "contentType":"application/pdf"
            }
        })))
        .respond_with(ResponseTemplate::new(201).set_body_json(json!({
            "uploadUrl":format!("{}/upload", server.uri()),
            "expirationDateTime":"2026-09-03T12:00:00Z",
            "nextExpectedRanges":["0-"]
        })))
        .expect(1)
        .mount(server)
        .await;
}

fn chunk_mock(bytes: &[u8], index: usize, response: ResponseTemplate) -> Mock {
    let start = index * CHUNK;
    let end = bytes.len().min(start + CHUNK);
    Mock::given(method("PUT"))
        .and(path("/upload"))
        .and(header("content-type", "application/octet-stream"))
        .and(header(
            "content-range",
            format!("bytes {start}-{}/{}", end - 1, bytes.len()),
        ))
        .and(header("content-length", (end - start).to_string()))
        .and(body_bytes(bytes[start..end].to_vec()))
        .respond_with(response)
        .expect(1)
}

fn intermediate(next: usize) -> ResponseTemplate {
    ResponseTemplate::new(200).set_body_json(json!({
        "expirationDateTime":"2026-09-03T12:00:00Z",
        "nextExpectedRanges":[format!("{next}-")]
    }))
}

fn created() -> ResponseTemplate {
    ResponseTemplate::new(201).insert_header("Location", LOCATION)
}

fn attachment_metadata() -> MockBuilder {
    Mock::given(method("GET"))
        .and(path(
            "/v1.0/me/messages/draft-1/attachments/AAMk-attachment_2%3D",
        ))
        .and(query_param(
            "$select",
            "id,name,contentType,size,isInline,lastModifiedDateTime",
        ))
}

async fn add_large(server: &MockServer, bytes: &[u8]) -> Result<serde_json::Value, AppError> {
    GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri()))
        .unwrap()
        .add_file_attachment("draft-1", "large.bin", "application/pdf", bytes)
        .await
}

#[tokio::test]
async fn adding_a_large_file_attachment_uses_an_upload_session() {
    let server = MockServer::start().await;
    let bytes = varied_bytes(3 * 1024 * 1024);
    mount_upload_session(&server, bytes.len()).await;
    chunk_mock(&bytes, 0, created()).mount(&server).await;
    // The service's size includes its own overhead, so it differs from ours.
    let stored = json!({"id":"AAMk-attachment_2=","name":"large.bin","contentType":"application/pdf","size":3300000});
    attachment_metadata()
        .respond_with(ResponseTemplate::new(200).set_body_json(stored.clone()))
        .expect(1)
        .mount(&server)
        .await;

    let attachment = add_large(&server, &bytes).await.unwrap();

    assert_eq!(attachment, stored);
}

#[tokio::test]
async fn a_large_attachment_is_uploaded_in_consecutive_chunks() {
    let server = MockServer::start().await;
    let bytes = varied_bytes(2 * CHUNK + 12_345);
    mount_upload_session(&server, bytes.len()).await;
    chunk_mock(&bytes, 0, intermediate(CHUNK))
        .mount(&server)
        .await;
    chunk_mock(&bytes, 1, intermediate(2 * CHUNK))
        .mount(&server)
        .await;
    chunk_mock(&bytes, 2, created()).mount(&server).await;
    attachment_metadata()
        .respond_with(ResponseTemplate::new(200).set_body_json(json!({"id":"AAMk-attachment_2="})))
        .expect(1)
        .mount(&server)
        .await;

    let attachment = add_large(&server, &bytes).await.unwrap();

    assert_eq!(attachment["id"], "AAMk-attachment_2=");
}

#[tokio::test]
async fn an_upload_succeeds_when_the_stored_attachment_cannot_be_read_back() {
    let server = MockServer::start().await;
    let bytes = varied_bytes(3 * 1024 * 1024);
    mount_upload_session(&server, bytes.len()).await;
    chunk_mock(&bytes, 0, created()).mount(&server).await;
    attachment_metadata()
        .respond_with(ResponseTemplate::new(429).insert_header("retry-after", "5"))
        .expect(1)
        .mount(&server)
        .await;

    let attachment = add_large(&server, &bytes).await.unwrap();

    assert_eq!(
        attachment,
        json!({"id":"AAMk-attachment_2=","name":"large.bin","contentType":"application/pdf","size":null})
    );
}

#[tokio::test]
async fn an_upload_without_a_usable_location_reports_an_unknown_id() {
    let server = MockServer::start().await;
    let bytes = varied_bytes(3 * 1024 * 1024);
    mount_upload_session(&server, bytes.len()).await;
    chunk_mock(&bytes, 0, ResponseTemplate::new(201))
        .mount(&server)
        .await;

    let attachment = add_large(&server, &bytes).await.unwrap();

    assert_eq!(
        attachment,
        json!({"id":null,"name":"large.bin","contentType":"application/pdf","size":null})
    );
}

#[tokio::test]
async fn a_failed_chunk_stops_the_upload() {
    let server = MockServer::start().await;
    let bytes = varied_bytes(2 * CHUNK + 12_345);
    mount_upload_session(&server, bytes.len()).await;
    chunk_mock(&bytes, 0, intermediate(CHUNK))
        .mount(&server)
        .await;
    chunk_mock(
        &bytes,
        1,
        ResponseTemplate::new(500)
            .set_body_json(json!({"error":{"message":"storage unavailable"}})),
    )
    .mount(&server)
    .await;
    chunk_mock(&bytes, 2, created())
        .expect(0)
        .mount(&server)
        .await;

    let error = add_large(&server, &bytes).await.unwrap_err();

    assert!(matches!(error, AppError::Api(_)), "{error:?}");
    assert!(error.to_string().contains("storage unavailable"), "{error}");
}

#[tokio::test]
async fn an_upload_that_is_never_confirmed_is_an_error() {
    let server = MockServer::start().await;
    let bytes = varied_bytes(3 * 1024 * 1024);
    mount_upload_session(&server, bytes.len()).await;
    chunk_mock(&bytes, 0, intermediate(0)).mount(&server).await;

    let error = add_large(&server, &bytes).await.unwrap_err();

    assert!(matches!(error, AppError::Api(_)), "{error:?}");
}

#[tokio::test]
async fn an_unreachable_upload_url_is_not_echoed_in_the_error() {
    let server = MockServer::start().await;
    Mock::given(method("POST"))
        .and(path(
            "/v1.0/me/messages/draft-1/attachments/createUploadSession",
        ))
        .respond_with(ResponseTemplate::new(201).set_body_json(json!({
            "uploadUrl":"https://127.0.0.1:1/upload?authtoken=upload-session-token"
        })))
        .mount(&server)
        .await;

    let error = add_large(&server, &varied_bytes(3 * 1024 * 1024))
        .await
        .unwrap_err();

    let message = error.to_string();
    assert!(message.contains("unreachable"), "{message}");
    assert!(!message.contains("upload-session-token"), "{message}");
}

/// Answer the draft's attachment listings in order, repeating the last.
fn attachment_listings(pages: Vec<ResponseTemplate>) -> Mock {
    let next = std::sync::atomic::AtomicUsize::new(0);
    Mock::given(method("GET"))
        .and(path("/v1.0/me/messages/draft-1/attachments"))
        .respond_with(move |_: &wiremock::Request| {
            let index = next.fetch_add(1, std::sync::atomic::Ordering::SeqCst);
            pages[index.min(pages.len() - 1)].clone()
        })
}

fn listing(attachments: &[(&str, &str)]) -> ResponseTemplate {
    let value: Vec<_> = attachments
        .iter()
        .map(|(id, name)| json!({"id":id,"name":name}))
        .collect();
    ResponseTemplate::new(200).set_body_json(json!({"value":value}))
}

/// Upload two chunks to a server that hangs up instead of answering the last.
async fn upload_with_a_lost_answer(
    listings: Vec<ResponseTemplate>,
) -> Result<serde_json::Value, AppError> {
    let server = MockServer::start().await;
    let bytes = varied_bytes(CHUNK + 12_345);
    mount_upload_session(&server, bytes.len()).await;
    chunk_mock(&bytes, 0, intermediate(CHUNK))
        .mount(&server)
        .await;
    Mock::given(method("PUT"))
        .and(header(
            "content-range",
            format!("bytes {CHUNK}-{}/{}", bytes.len() - 1, bytes.len()),
        ))
        .respond_with_err(|_: &wiremock::Request| {
            std::io::Error::from(std::io::ErrorKind::ConnectionReset)
        })
        .expect(1)
        .mount(&server)
        .await;
    attachment_listings(listings).mount(&server).await;
    add_large(&server, &bytes).await
}

fn assert_says_to_check_first(error: &AppError, outcome: &str) {
    let message = error.to_string();
    assert!(!error.contract().retryable, "{error:?}");
    assert!(message.contains(outcome), "{message}");
    assert!(
        message.contains("`outlook mail attachment list`"),
        "{message}"
    );
}

#[tokio::test]
async fn a_lost_last_answer_succeeds_when_the_attachment_was_stored() {
    // The draft already had one of the same name, and the new one shows up
    // only on the second look.
    let before = [("old", "large.bin"), ("other", "notes.txt")];
    let after = [before[0], before[1], ("new", "large.bin")];

    let attachment =
        upload_with_a_lost_answer(vec![listing(&before), listing(&before), listing(&after)])
            .await
            .unwrap();

    assert_eq!(attachment, json!({"id":"new","name":"large.bin"}));
}

#[tokio::test]
async fn a_lost_last_answer_is_an_error_when_the_attachment_is_not_there() {
    // One of another name, and an older one of this name under a new id, are
    // not the uploaded file.
    let error = upload_with_a_lost_answer(vec![
        listing(&[("old", "large.bin")]),
        listing(&[("renumbered", "large.bin"), ("elsewhere", "notes.txt")]),
    ])
    .await
    .unwrap_err();

    assert!(matches!(error, AppError::Unexpected(_)), "{error:?}");
    assert_says_to_check_first(&error, "was not on the draft");
}

#[tokio::test]
async fn a_lost_last_answer_stays_unclear_when_the_draft_does_not_settle_it() {
    let unreadable = || ResponseTemplate::new(500);
    let two = [("a", "large.bin"), ("b", "large.bin")];
    for listings in [
        // Unknown before, so an attachment found after may be an older one.
        vec![unreadable(), listing(&[("a", "large.bin")])],
        vec![listing(&[]), unreadable()],
        vec![listing(&[]), listing(&two)],
    ] {
        let error = upload_with_a_lost_answer(listings).await.unwrap_err();
        assert_says_to_check_first(&error, "may or may not be attached");
    }
}

#[tokio::test]
async fn a_server_error_on_the_last_chunk_is_settled_across_listing_pages() {
    let server = MockServer::start().await;
    let bytes = varied_bytes(3 * 1024 * 1024);
    mount_upload_session(&server, bytes.len()).await;
    chunk_mock(&bytes, 0, ResponseTemplate::new(504))
        .mount(&server)
        .await;
    let first_page = || {
        ResponseTemplate::new(200).set_body_json(json!({
            "value":[{"id":"other","name":"notes.txt"}],
            "@odata.nextLink":format!(
                "{}/v1.0/me/messages/draft-1/attachments?$skip=1", server.uri()
            )
        }))
    };
    attachment_listings(vec![
        first_page(),
        listing(&[("old", "large.bin")]),
        first_page(),
        listing(&[("old", "large.bin"), ("new", "large.bin")]),
    ])
    .expect(4)
    .mount(&server)
    .await;

    let attachment = add_large(&server, &bytes).await.unwrap();

    assert_eq!(attachment["id"], "new");
}

#[tokio::test]
async fn a_throttled_last_chunk_stays_retryable() {
    let server = MockServer::start().await;
    let bytes = varied_bytes(3 * 1024 * 1024);
    mount_upload_session(&server, bytes.len()).await;
    chunk_mock(&bytes, 0, ResponseTemplate::new(429))
        .mount(&server)
        .await;
    attachment_listings(vec![listing(&[])])
        .expect(1)
        .mount(&server)
        .await;

    let error = add_large(&server, &bytes).await.unwrap_err();

    assert!(matches!(error, AppError::RateLimit(_)), "{error:?}");
}

#[tokio::test]
async fn listing_attachments_returns_metadata_without_file_content() {
    let server = MockServer::start().await;
    Mock::given(method("GET"))
        .and(path("/v1.0/me/messages/message-1/attachments"))
        .and(query_param(
            "$select",
            "id,name,contentType,size,isInline,lastModifiedDateTime",
        ))
        .and(query_param("$top", "10"))
        .respond_with(ResponseTemplate::new(200).set_body_json(json!({
            "value":[{"id":"attachment-1","name":"report.pdf","size":42}]
        })))
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();

    let page = client.attachments("message-1", 10, None).await.unwrap();

    assert_eq!(page.items[0]["name"], "report.pdf");
}

#[tokio::test]
async fn downloading_an_attachment_returns_its_raw_bytes() {
    let server = MockServer::start().await;
    Mock::given(method("GET"))
        .and(path(
            "/v1.0/me/messages/message-1/attachments/attachment-1/$value",
        ))
        .respond_with(ResponseTemplate::new(200).set_body_bytes(b"file bytes"))
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();

    let bytes = client
        .download_attachment("message-1", "attachment-1")
        .await
        .unwrap();

    assert_eq!(bytes, b"file bytes");
}

#[tokio::test]
async fn deleting_an_attachment_uses_its_message_scoped_endpoint() {
    let server = MockServer::start().await;
    Mock::given(method("DELETE"))
        .and(path("/v1.0/me/messages/message-1/attachments/attachment-1"))
        .respond_with(ResponseTemplate::new(204))
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();

    let result = client
        .delete_attachment("message-1", "attachment-1")
        .await
        .unwrap();

    assert_eq!(
        result,
        json!({
            "deleted":true,
            "message_id":"message-1",
            "attachment_id":"attachment-1"
        })
    );
}

#[tokio::test]
async fn folder_listing_supports_root_children_and_continuations() {
    let server = MockServer::start().await;
    let next = format!("{}/v1.0/me/mailFolders?$skiptoken=next", server.uri());
    Mock::given(method("GET"))
        .and(path("/v1.0/me/mailFolders"))
        .and(query_param("$top", "1"))
        .respond_with(ResponseTemplate::new(200).set_body_json(
            json!({"value":[{"id":"inbox","displayName":"Inbox"}],"@odata.nextLink":next}),
        ))
        .expect(1)
        .mount(&server)
        .await;
    Mock::given(method("GET"))
        .and(path("/v1.0/me/mailFolders"))
        .and(query_param("$skiptoken", "next"))
        .respond_with(ResponseTemplate::new(200).set_body_json(json!({"value":[]})))
        .expect(1)
        .mount(&server)
        .await;
    Mock::given(method("GET"))
        .and(path("/v1.0/me/mailFolders/inbox/childFolders"))
        .respond_with(
            ResponseTemplate::new(200)
                .set_body_json(json!({"value":[{"id":"child","displayName":"Child"}]})),
        )
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();
    let page = client.folders(None, 1, None).await.unwrap();
    assert!(page.truncated);
    assert_eq!(page.next_cursor.as_deref(), Some(next.as_str()));
    assert!(
        client
            .folders(None, 1, page.next_cursor.as_deref())
            .await
            .unwrap()
            .items
            .is_empty()
    );
    assert_eq!(
        client.folders(Some("inbox"), 1, None).await.unwrap().items[0]["id"],
        "child"
    );
}

fn reply_draft(cc: serde_json::Value) -> serde_json::Value {
    json!({
        "id":"draft-1",
        "subject":"RE: Hello",
        "isDraft":true,
        "conversationId":"conversation-1",
        "toRecipients":[{"emailAddress":{"address":"sender@example.com"}}],
        "ccRecipients":cc,
        "bccRecipients":[]
    })
}

#[tokio::test]
async fn reply_drafts_use_graphs_create_actions_and_are_never_sent() {
    for (kind, action) in [
        (DraftKind::Reply, "createReply"),
        (DraftKind::ReplyAll, "createReplyAll"),
    ] {
        let server = MockServer::start().await;
        Mock::given(method("POST"))
            .and(path(format!("/v1.0/me/messages/message-1/{action}")))
            .and(header("authorization", "Bearer secret"))
            .and(header("prefer", "IdType=\"ImmutableId\""))
            .and(body_json(json!({"comment":"Looks good"})))
            .respond_with(ResponseTemplate::new(201).set_body_json(reply_draft(json!([]))))
            .expect(1)
            .mount(&server)
            .await;
        let client =
            GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();

        let draft = client
            .create_response_draft("message-1", kind, &[], &[], &[], "Looks good")
            .await
            .unwrap();

        assert_eq!(draft["id"], "draft-1");
        assert_eq!(draft["conversationId"], "conversation-1");
        let requests = server.received_requests().await.unwrap();
        assert_eq!(
            requests.len(),
            1,
            "a draft without extra recipients needs one call"
        );
    }
}

#[tokio::test]
async fn forward_drafts_send_recipients_with_the_create_call() {
    let server = MockServer::start().await;
    Mock::given(method("POST"))
        .and(path("/v1.0/me/messages/message-1/createForward"))
        .and(body_json(json!({
            "comment":"FYI",
            "toRecipients":[{"emailAddress":{"address":"next@example.com"}}]
        })))
        .respond_with(ResponseTemplate::new(201).set_body_json(json!({"id":"draft-2"})))
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();

    let draft = client
        .create_response_draft(
            "message-1",
            DraftKind::Forward,
            &["next@example.com".into()],
            &[],
            &[],
            "FYI",
        )
        .await
        .unwrap();

    assert_eq!(draft["id"], "draft-2");
}

#[tokio::test]
async fn extra_recipients_are_added_to_the_ones_graph_filled_in() {
    let server = MockServer::start().await;
    Mock::given(method("POST"))
        .and(path("/v1.0/me/messages/message-1/createReplyAll"))
        .respond_with(ResponseTemplate::new(201).set_body_json(reply_draft(json!([
            {"emailAddress":{"name":"Copy","address":"copy@example.com"}}
        ]))))
        .expect(1)
        .mount(&server)
        .await;
    Mock::given(method("PATCH"))
        .and(path("/v1.0/me/messages/draft-1"))
        .and(header("prefer", "IdType=\"ImmutableId\""))
        .and(body_json(json!({
            "ccRecipients":[
                {"emailAddress":{"name":"Copy","address":"copy@example.com"}},
                {"emailAddress":{"address":"manager@example.com"}}
            ],
            "bccRecipients":[{"emailAddress":{"address":"archive@example.com"}}]
        })))
        .respond_with(ResponseTemplate::new(200).set_body_json(json!({"id":"draft-1"})))
        .expect(1)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();

    let draft = client
        .create_response_draft(
            "message-1",
            DraftKind::ReplyAll,
            &[],
            &["manager@example.com".into()],
            &["archive@example.com".into()],
            "",
        )
        .await
        .unwrap();

    assert_eq!(draft["id"], "draft-1");
}

#[tokio::test]
async fn a_failed_recipient_update_names_the_saved_draft_and_is_not_retryable() {
    let server = MockServer::start().await;
    Mock::given(method("POST"))
        .and(path("/v1.0/me/messages/message-1/createReply"))
        .respond_with(ResponseTemplate::new(201).set_body_json(reply_draft(json!([]))))
        .mount(&server)
        .await;
    Mock::given(method("PATCH"))
        .and(path("/v1.0/me/messages/draft-1"))
        .respond_with(ResponseTemplate::new(429))
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();

    let error = client
        .create_response_draft(
            "message-1",
            DraftKind::Reply,
            &[],
            &["manager@example.com".into()],
            &[],
            "",
        )
        .await
        .unwrap_err();

    assert!(error.to_string().contains("draft-1"), "{error}");
    assert!(
        !error.contract().retryable,
        "retrying would create a second draft"
    );
}

#[tokio::test]
async fn a_reply_draft_without_recipient_lists_is_not_patched_blindly() {
    let server = MockServer::start().await;
    Mock::given(method("POST"))
        .and(path("/v1.0/me/messages/message-1/createReply"))
        .respond_with(ResponseTemplate::new(201).set_body_json(json!({"id":"draft-1"})))
        .mount(&server)
        .await;
    Mock::given(method("PATCH"))
        .respond_with(ResponseTemplate::new(200).set_body_json(json!({"id":"draft-1"})))
        .expect(0)
        .mount(&server)
        .await;
    let client =
        GraphClient::with_base("secret".into(), &format!("{}/v1.0", server.uri())).unwrap();

    let error = client
        .create_response_draft(
            "message-1",
            DraftKind::Reply,
            &[],
            &["manager@example.com".into()],
            &[],
            "",
        )
        .await
        .unwrap_err();

    assert!(error.to_string().contains("draft-1"), "{error}");
}
