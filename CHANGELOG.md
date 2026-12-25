# Changelog

## [0.2.8](https://github.com/rvben/outlook-cli/compare/v0.2.7...v0.2.8) - 2026-12-25

### Fixed

- settle a large attachment upload whose last answer is lost ([b49af6a](https://github.com/rvben/outlook-cli/commit/b49af6a7b3fd1895c994706b2d77308e059da290))

## [0.2.7](https://github.com/rvben/outlook-cli/compare/v0.2.6...v0.2.7) - 2026-12-24

### Fixed

- **mail**: keep the upload URL out of attachment errors ([73e1ffb](https://github.com/rvben/outlook-cli/commit/73e1ffb90edcbd25ab9d07e6f466c1f6f3234341))
- **mail**: complete large attachment uploads ([621a0d2](https://github.com/rvben/outlook-cli/commit/621a0d26e667830493597b4c9e4f48c72d34b724))
- **ci**: provision Linux credential storage for dependency tests ([528e747](https://github.com/rvben/outlook-cli/commit/528e747c0e07cfb5dfab6740e1f358672f04581a))

## [0.2.6](https://github.com/rvben/outlook-cli/compare/v0.2.5...v0.2.6) - 2026-11-04

### Added

- **mail**: save threaded reply and forward drafts ([056b62e](https://github.com/rvben/outlook-cli/commit/056b62ef69296a8232d172d68449085ac811bde7))

### Fixed

- **desktop**: keep HTML formatting when replying ([de8ae81](https://github.com/rvben/outlook-cli/commit/de8ae8168e065cc57c5aa5c5f72fb37a066a29e1))

## [0.2.5](https://github.com/rvben/outlook-cli/compare/v0.2.4...v0.2.5) - 2026-09-27

### Fixed

- **deps**: update rustls to 0.23.45 for RUSTSEC-2026-0285 ([933ef57](https://github.com/rvben/outlook-cli/commit/933ef573cb7a2a292da3228979de0c05a220681a))

## [0.2.4](https://github.com/rvben/outlook-cli/compare/v0.2.3...v0.2.4) - 2026-09-08

### Added

- **tui**: add read-only keyboard inbox with message previews ([c59ede4](https://github.com/rvben/outlook-cli/commit/c59ede4e3357479da05202e242e8249cb20ca3cc))

## [0.2.3] - 2026-09-08

### Fixed

- Ship prebuilt Python wheels for Windows x64, Intel and Apple Silicon macOS, and x64/ARM64 Linux (glibc and musl), so supported `uv` installations do not need Rust.
- Build and verify the full platform matrix before publishing, including `uv` installation with source builds disabled and standalone executable smoke tests.
- Provide executable archives and SHA-256 checksums for every wheel target.
- Clarify that source installations on other platforms require Rust and native build tools.

## [0.2.2] - 2026-09-08

### Added

- Desktop mail send, reply/reply-all, move, delete, and mark-read/unread actions.
- Desktop draft creation, partial updates, sending, and deletion, including recipient clearing and checks against modifying sent or submitted messages.
- Improved terminal mail views and command help.

### Fixed

- Short output-format flags now control parse-error formatting.

### Compatibility

- Desktop writes respect read-only profiles and deletion confirmation; moves return the new message ID.
- Attachments and calendar commands remain Graph-only.
- Desktop bridge tests pass with mock Outlook objects; live Windows/WSL COM validation remains outstanding.

## [0.2.1] - 2026-09-08

### Added

- Optional classic Outlook desktop backend for Windows and WSL, selected per CLI profile.
- Desktop folder browsing, message listing and reading, literal subject/sender search, and draft listing.
- Folder listing for Microsoft Graph, including child folders and pagination.
- Desktop diagnostics, opaque store/message IDs, bounded pagination, JSON transport, and bridge timeouts.

### Compatibility

- Existing profiles continue to use Microsoft Graph by default.
- Desktop access requires classic Outlook and Windows PowerShell; new Outlook is unsupported.
- Desktop writes, attachments, and calendar operations are not yet supported.
- Desktop integration was tested with mock Outlook objects; live Windows/WSL COM validation remains outstanding.

This release also includes the previously unpublished 0.2.0 work: expanded Graph
mail and attachment workflows, streamlined authentication, and the draft-send
content-length fix.
