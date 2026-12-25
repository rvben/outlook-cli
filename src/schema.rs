use serde_json::{Value, json};

use crate::{auth, error};

fn field(name: &str, kind: &str) -> Value {
    json!({"name":name,"type":kind})
}
fn array_field(name: &str, item_kind: &str) -> Value {
    json!({"name":name,"type":"array","items":{"type":item_kind}})
}
fn arg(name: &str, kind: &str, description: &str) -> Value {
    json!({"name":name,"type":kind,"description":description})
}
fn required_arg(name: &str, kind: &str, description: &str) -> Value {
    json!({"name":name,"type":kind,"description":description,"required":true})
}

fn single(name: &str, description: &str, effects: &str, fields: Vec<Value>) -> Value {
    json!({"name":name,"description":description,"effects":effects,"cardinality":"single","output_fields":fields})
}

fn paged(name: &str, description: &str, fields: Vec<Value>) -> Value {
    json!({
        "name":name,
        "description":description,
        "effects":"read_only",
        "cardinality":"unbounded",
        "pagination":{"style":"cursor","cursor_field":"next_cursor","cursor_arg":"--cursor","limit_arg":"--limit"},
        "fields_arg":"--fields",
        "args":[
            arg("--limit","integer","Maximum records in this page"),
            arg("--cursor","string","Opaque continuation token from the previous page"),
            arg("--fields","string","Comma-separated output fields")
        ],
        "output_fields":fields
    })
}

pub fn generate(command_filter: Option<&str>) -> Value {
    let message_fields = vec![
        field("id", "string"),
        field("subject", "string"),
        field("from", "object"),
        field("receivedDateTime", "string"),
        field("isRead", "boolean"),
        field("hasAttachments", "boolean"),
        field("importance", "string"),
        json!({"name":"conversationId","type":"string","nullable":true}),
    ];
    let mut commands = vec![
        json!({"name":"tui","description":"Read-only keyboard inbox with search, folders, pagination, and message preview",
            "effects":"read_only","output_kind":"opaque","media_type":"text/plain",
            "args":[arg("--folder","string","Well-known folder name or ID; default inbox"),
                arg("--demo","boolean","Use offline sample mail"),
                arg("--snapshot","boolean","Print a sample screen; requires --demo"),
                arg("--width","integer","Sample screen width, 36–240; requires --snapshot; default 120"),
                arg("--height","integer","Sample screen height, 12–100; requires --snapshot; default 32")],
            "extensions":{"interactive":true,"snapshot_offline":true,"preview_marks_read":false}}),
        {
            let mut value = single(
                "init",
                "Configure a Graph or classic Outlook desktop profile",
                "idempotent",
                vec![
                    field("profile", "string"),
                    field("client_id", "string"),
                    field("backend", "string"),
                    field("config_path", "string"),
                    field("signed_in", "boolean"),
                    field("tenant", "string"),
                    field("read_only", "boolean"),
                ],
            );
            value["args"] = json!([
                {"name":"--backend","type":"string","enum":["graph","desktop"],"default":"graph","description":"Connection method"},
                arg(
                    "--client-id",
                    "string",
                    "Override the bundled Entra public-client application ID"
                ),
                arg(
                    "--tenant",
                    "string",
                    "Tenant ID, domain, common, organizations, or consumers"
                ),
                arg(
                    "--no-login",
                    "boolean",
                    "Save configuration without signing in"
                ),
                arg(
                    "--read-only",
                    "boolean",
                    "Request read scopes and block remote writes"
                )
            ]);
            value
        },
        single(
            "auth login",
            "Sign in with delegated Microsoft device-code OAuth",
            "idempotent",
            vec![
                field("profile", "string"),
                field("expires_at", "integer"),
                field("scope", "string"),
            ],
        ),
        single(
            "auth logout",
            "Remove locally stored delegated credentials",
            "idempotent",
            vec![field("profile", "string"), field("signed_in", "boolean")],
        ),
        {
            let mut value = single(
                "auth status",
                "Verify authentication and inspect credential state",
                "read_only",
                vec![
                    field("profile", "string"),
                    field("configured", "boolean"),
                    json!({"name":"signed_in","type":"boolean","nullable":true}),
                    field("read_only", "boolean"),
                    field("verified", "boolean"),
                    json!({"name":"identity","type":"object","nullable":true}),
                ],
            );
            value["args"] = json!([arg(
                "--offline",
                "boolean",
                "Inspect local state without contacting Graph or launching Outlook"
            )]);
            value
        },
        single(
            "profile list",
            "List configured profiles and identify the active one",
            "read_only",
            vec![array_field("items", "object"), field("total", "integer")],
        ),
        {
            let mut value = single(
                "profile use",
                "Select the default profile for future commands",
                "idempotent",
                vec![field("profile", "string"), field("active", "boolean")],
            );
            value["args"] = json!([required_arg("name", "string", "Profile name")]);
            value
        },
        {
            let mut value = single(
                "profile remove",
                "Remove a profile and its stored credential",
                "idempotent",
                vec![field("profile", "string"), field("removed", "boolean")],
            );
            value["args"] = json!([required_arg("name", "string", "Profile name")]);
            value["confirmation_bypass_arg"] = json!("--yes");
            value
        },
        single(
            "config show",
            "Print the resolved profile without credentials",
            "read_only",
            vec![
                field("profile", "string"),
                field("client_id", "string"),
                field("backend", "string"),
                field("tenant", "string"),
                field("read_only", "boolean"),
                field("config_path", "string"),
            ],
        ),
        {
            let mut value = single(
                "config path",
                "Print the absolute configuration file path",
                "read_only",
                vec![],
            );
            value["example"] = json!({"args":[]});
            value
        },
        single(
            "whoami",
            "Show the signed-in Microsoft identity",
            "read_only",
            vec![
                field("id", "string"),
                field("displayName", "string"),
                field("userPrincipalName", "string"),
                field("mail", "string"),
            ],
        ),
        paged(
            "inbox",
            "List recent inbox messages",
            message_fields.clone(),
        ),
        {
            let mut value = paged(
                "mail list",
                "List messages in a mail folder",
                message_fields.clone(),
            );
            value["args"].as_array_mut().unwrap().insert(
                0,
                arg("--folder", "string", "Well-known folder name or folder ID"),
            );
            value
        },
        {
            let mut value = single(
                "mail read",
                "Read one message",
                "read_only",
                vec![
                    field("id", "string"),
                    field("subject", "string"),
                    field("body", "object"),
                    field("from", "object"),
                ],
            );
            value["args"] = json!([required_arg(
                "id",
                "string",
                "Backend-specific message ID (desktop IDs may change after moves)"
            )]);
            value
        },
        {
            let mut value = paged(
                "mail search",
                "Graph: mailbox/folder search; desktop: literal subject/sender search, inbox by default",
                vec![
                    field("id", "string"),
                    field("subject", "string"),
                    field("from", "object"),
                    field("receivedDateTime", "string"),
                    field("isRead", "boolean"),
                    field("hasAttachments", "boolean"),
                    field("importance", "string"),
                ],
            );
            value["args"].as_array_mut().unwrap().splice(
                0..0,
                [
                    required_arg(
                        "query",
                        "string",
                        "Graph: text or KQL; desktop: literal text",
                    ),
                    arg("--folder", "string", "Well-known folder name or folder ID"),
                ],
            );
            value
        },
        {
            let mut value = single(
                "mail mark-read",
                "Mark one message as read",
                "idempotent",
                vec![field("id", "string"), field("isRead", "boolean")],
            );
            value["args"] = json!([required_arg("id", "string", "Immutable Graph message ID")]);
            value
        },
        {
            let mut value = single(
                "mail mark-unread",
                "Mark one message as unread",
                "idempotent",
                vec![field("id", "string"), field("isRead", "boolean")],
            );
            value["args"] = json!([required_arg("id", "string", "Immutable Graph message ID")]);
            value
        },
        {
            let mut value = single(
                "mail delete",
                "Delete one message after confirmation",
                "idempotent",
                vec![field("deleted", "boolean"), field("message_id", "string")],
            );
            value["args"] = json!([required_arg("id", "string", "Immutable Graph message ID")]);
            value["confirmation_bypass_arg"] = json!("--yes");
            value
        },
        paged("mail draft list", "List saved drafts", message_fields),
        {
            let mut value = single(
                "mail draft create",
                "Create a saved plain-text draft",
                "non_idempotent",
                vec![
                    field("id", "string"),
                    field("subject", "string"),
                    field("isDraft", "boolean"),
                ],
            );
            value["args"] = json!([
                arg("--to", "array", "Recipient address; repeatable"),
                arg("--cc", "array", "CC address; repeatable"),
                arg("--bcc", "array", "BCC address; repeatable"),
                arg("--subject", "string", "Message subject"),
                arg("--body", "string", "Message body, or - for stdin")
            ]);
            value
        },
        {
            let mut value = single(
                "mail draft update",
                "Update selected fields on a saved draft",
                "idempotent",
                vec![
                    field("id", "string"),
                    field("subject", "string"),
                    field("isDraft", "boolean"),
                ],
            );
            value["args"] = json!([
                required_arg("id", "string", "Immutable draft ID"),
                arg("--to", "array", "Replace To recipients; repeatable"),
                arg("--clear-to", "boolean", "Remove all To recipients"),
                arg("--cc", "array", "Replace CC recipients; repeatable"),
                arg("--clear-cc", "boolean", "Remove all CC recipients"),
                arg("--bcc", "array", "Replace BCC recipients; repeatable"),
                arg("--clear-bcc", "boolean", "Remove all BCC recipients"),
                arg("--subject", "string", "Replace the subject"),
                arg(
                    "--body",
                    "string",
                    "Replace the whole body, including any quoted original, or - for stdin"
                )
            ]);
            value
        },
        {
            let mut value = single(
                "mail draft reply",
                "Save a reply draft in the original's conversation without sending it",
                "non_idempotent",
                response_draft_fields(),
            );
            value["args"] = json!([
                required_arg("id", "string", "Message ID to reply to"),
                arg("--all", "boolean", "Reply to all original recipients"),
                arg(
                    "--cc",
                    "array",
                    "CC address added to the filled-in recipients; repeatable"
                ),
                arg("--bcc", "array", "BCC address; repeatable"),
                arg(
                    "--body",
                    "string",
                    "Comment above the quoted original, or - for stdin"
                )
            ]);
            value
        },
        {
            let mut value = single(
                "mail draft forward",
                "Save a forward draft, with the original's attachments, without sending it",
                "non_idempotent",
                response_draft_fields(),
            );
            value["args"] = json!([
                required_arg("id", "string", "Message ID to forward"),
                required_arg("--to", "array", "Recipient address; repeatable"),
                arg("--cc", "array", "CC address; repeatable"),
                arg("--bcc", "array", "BCC address; repeatable"),
                arg(
                    "--body",
                    "string",
                    "Comment above the forwarded original, or - for stdin"
                )
            ]);
            value
        },
        {
            let mut value = single(
                "mail draft send",
                "Send an existing draft",
                "non_idempotent",
                vec![field("sent", "boolean"), field("draft_id", "string")],
            );
            value["args"] = json!([required_arg("id", "string", "Immutable draft ID")]);
            value
        },
        {
            let mut value = single(
                "mail draft delete",
                "Delete an existing draft after confirmation",
                "idempotent",
                vec![field("deleted", "boolean"), field("message_id", "string")],
            );
            value["args"] = json!([required_arg("id", "string", "Immutable draft ID")]);
            value["confirmation_bypass_arg"] = json!("--yes");
            value
        },
        {
            let mut value = paged(
                "mail attachment list",
                "List attachment metadata without downloading content",
                vec![
                    field("id", "string"),
                    field("name", "string"),
                    field("contentType", "string"),
                    field("size", "integer"),
                    field("isInline", "boolean"),
                ],
            );
            value["args"].as_array_mut().unwrap().insert(
                0,
                required_arg("message_id", "string", "Immutable Graph message ID"),
            );
            value
        },
        {
            let mut value = single(
                "mail attachment add",
                "Attach a local file to a draft, up to 150 MiB. When the answer to the last part of a large upload is lost, the draft is checked for the file; an error naming `mail attachment list` means it may be attached already, so check before retrying",
                "non_idempotent",
                vec![
                    json!({"name":"id","type":"string","nullable":true,"description":"Null when Microsoft Graph does not say which attachment it stored"}),
                    field("name", "string"),
                    json!({"name":"size","type":"integer","nullable":true,"description":"Size Microsoft Graph reports; null when the stored attachment cannot be read back"}),
                ],
            );
            value["args"] = json!([
                required_arg("message_id", "string", "Immutable draft ID"),
                required_arg("path", "string", "Local file path"),
                arg(
                    "--content-type",
                    "string",
                    "Override the attachment MIME type"
                )
            ]);
            value
        },
        {
            let mut value = single(
                "mail attachment download",
                "Download one attachment without overwriting by default",
                "idempotent",
                vec![
                    field("message_id", "string"),
                    field("attachment_id", "string"),
                    field("path", "string"),
                    field("size", "integer"),
                ],
            );
            value["args"] = json!([
                required_arg("message_id", "string", "Immutable Graph message ID"),
                required_arg("attachment_id", "string", "Attachment ID"),
                required_arg("path", "string", "Local destination path"),
                arg("--force", "boolean", "Replace an existing destination file")
            ]);
            value
        },
        {
            let mut value = single(
                "mail attachment delete",
                "Delete one attachment after confirmation",
                "idempotent",
                vec![
                    field("deleted", "boolean"),
                    field("message_id", "string"),
                    field("attachment_id", "string"),
                ],
            );
            value["args"] = json!([
                required_arg("message_id", "string", "Immutable Graph message ID"),
                required_arg("attachment_id", "string", "Attachment ID")
            ]);
            value["confirmation_bypass_arg"] = json!("--yes");
            value
        },
        {
            let mut value = single(
                "mail send",
                "Send one plain-text message",
                "non_idempotent",
                vec![
                    field("sent", "boolean"),
                    array_field("to", "string"),
                    array_field("cc", "string"),
                    array_field("bcc", "string"),
                    field("subject", "string"),
                ],
            );
            value["args"] = json!([
                required_arg("--to", "array", "Recipient address; repeatable"),
                arg("--cc", "array", "CC address; repeatable"),
                arg("--bcc", "array", "BCC address; repeatable"),
                required_arg("--subject", "string", "Message subject"),
                required_arg("--body", "string", "Message body, or - for stdin")
            ]);
            value
        },
        {
            let mut value = single(
                "mail reply",
                "Reply to one message",
                "non_idempotent",
                vec![
                    field("sent", "boolean"),
                    field("message_id", "string"),
                    field("reply_all", "boolean"),
                ],
            );
            value["args"] = json!([
                required_arg("id", "string", "Immutable Graph message ID"),
                required_arg("--body", "string", "Reply body, or - for stdin"),
                arg("--all", "boolean", "Reply to all recipients")
            ]);
            value
        },
        {
            let mut value = single(
                "mail move",
                "Move one message",
                "non_idempotent",
                vec![field("id", "string"), field("subject", "string")],
            );
            value["args"] = json!([
                required_arg("id", "string", "Immutable Graph message ID"),
                required_arg(
                    "--destination",
                    "string",
                    "Well-known folder name or folder ID"
                )
            ]);
            value
        },
        {
            let mut value = paged(
                "calendar agenda",
                "List events and occurrences in a time range",
                vec![
                    field("id", "string"),
                    field("subject", "string"),
                    field("start", "object"),
                    field("end", "object"),
                    field("location", "object"),
                ],
            );
            value["args"].as_array_mut().unwrap().splice(
                0..0,
                [
                    required_arg("--start", "string", "Inclusive ISO 8601 start"),
                    required_arg("--end", "string", "Exclusive ISO 8601 end"),
                    arg("--timezone", "string", "Timezone for returned event times"),
                ],
            );
            value
        },
        {
            let mut value = single(
                "calendar create",
                "Create an event in the default calendar",
                "non_idempotent",
                vec![
                    field("id", "string"),
                    field("subject", "string"),
                    field("start", "object"),
                    field("end", "object"),
                ],
            );
            value["args"] = json!([
                required_arg("--subject", "string", "Event subject"),
                required_arg("--start", "string", "Local or ISO 8601 start"),
                required_arg("--end", "string", "Local or ISO 8601 end"),
                arg("--timezone", "string", "Timezone for start and end"),
                arg("--attendee", "array", "Required attendee; repeatable"),
                arg("--body", "string", "Plain-text event description")
            ]);
            value
        },
        {
            let mut value = single(
                "doctor",
                "Check configuration and selected backend access",
                "read_only",
                vec![array_field("checks", "object"), field("healthy", "boolean")],
            );
            value["args"] = json!([arg(
                "--offline",
                "boolean",
                "Check local state without contacting Graph or launching Outlook"
            )]);
            value
        },
        single(
            "capabilities",
            "Describe supported and planned capabilities",
            "read_only",
            vec![
                array_field("supported", "string"),
                array_field("planned", "string"),
                field("api", "string"),
                field("backends", "object"),
            ],
        ),
        json!({"name":"schema","description":"Emit the offline CLI Spec v0.3 contract","effects":"read_only","cardinality":"single","stdout_schema":{},"args":[arg("--command","string","Return only one complete command path")]}),
        json!({"name":"completions","description":"Generate a shell completion script","effects":"read_only","output_kind":"opaque","media_type":"text/plain","args":[required_arg("shell","string","Shell name")]}),
    ];
    let mut folders = paged(
        "mail folders",
        "List mail folders; use --parent for child folders",
        vec![
            field("id", "string"),
            field("displayName", "string"),
            field("childFolderCount", "integer"),
            field("totalItemCount", "integer"),
            field("unreadItemCount", "integer"),
        ],
    );
    folders["args"].as_array_mut().unwrap().push(arg(
        "--parent",
        "string",
        "Parent folder name or ID; default is the default mailbox root",
    ));
    commands.push(folders);
    if let Some(filter) = command_filter {
        commands.retain(|command| command["name"] == filter);
    }
    json!({
        "$schema":"https://clispec.dev/schema/v0.3.json",
        "clispec":"0.3",
        "name":"outlook",
        "version":env!("CARGO_PKG_VERSION"),
        "description":"Microsoft Outlook from your terminal, for humans and agents",
        "output":{"tty":"text","piped":"json"},
        "global_args":[
            {"name":"--no-color","type":"boolean","description":"Disable terminal colors; also respects NO_COLOR"},
            {"name":"--output","short":"-o","type":"string","enum":["auto","text","json"],"default":"auto","description":"Output format"},
            {"name":"--profile","type":"string","description":"Configuration profile"},
            {"name":"--quiet","type":"boolean","description":"Suppress informational stderr output"},
            {"name":"--yes","short":"-y","type":"boolean","description":"Skip confirmation prompts for destructive operations"}
        ],
        "commands":commands,
        "errors":error::ALL.iter().map(|contract| json!({"kind":contract.kind,"exit_code":contract.exit_code,"retryable":contract.retryable,"description":contract.description})).collect::<Vec<_>>(),
        "extensions":{
            "backends":backend_capabilities(),
            "authentication":"delegated_oauth_device_code",
            "default_client_id":crate::config::DEFAULT_CLIENT_ID,
            "api":"Microsoft Graph v1.0",
            "id_type":"ImmutableId",
            "read_only_env":"OUTLOOK_READ_ONLY",
            "read_scopes":auth::READ_SCOPES.split_whitespace().collect::<Vec<_>>(),
            "write_scopes":auth::WRITE_SCOPES.split_whitespace().collect::<Vec<_>>()
        }
    })
}

fn response_draft_fields() -> Vec<Value> {
    vec![
        field("id", "string"),
        field("subject", "string"),
        field("isDraft", "boolean"),
        json!({"name":"conversationId","type":"string","nullable":true}),
    ]
}

pub fn backend_capabilities() -> Value {
    json!({
        "graph":{"authentication":"delegated_oauth_device_code","id_type":"ImmutableId","default":true},
        "desktop":{
            "authentication":"windows_outlook_profile",
            "platforms":["windows","wsl"],
            "requires":"classic Outlook and Windows PowerShell; new Outlook is unsupported",
            "supported_commands":["tui","mail folders","inbox","mail list","mail read","mail search","mail draft list","mail send","mail reply","mail move","mail delete","mail mark-read","mail mark-unread","mail draft create","mail draft update","mail draft reply","mail draft forward","mail draft send","mail draft delete","auth status","doctor"],
            "id_type":"desktop: base64 JSON containing EntryID and StoreID; may change after moves",
            "search":"case-insensitive literal subject/sender text in one folder; default inbox",
            "pagination":"position-based; at most 1000 items scanned per page; mailbox changes can shift results",
            "writes":true
        }
    })
}
