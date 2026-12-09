# Changelog

All notable changes to `innoge-laravel-msgraph-mail` will be documented in this file.

## 1.0.2 - 2026-12-09

- Support Laravel Rust 0.2 and 0.3 (`laravel-rust >=0.1.4, <0.4`).

## 1.0.1 - 2026-12-03

- First stable release; same features as 0.1.0.

## 0.1.0 - 2026-12-03

- Port of `innoge/laravel-msgraph-mail` 3.x to Laravel Rust.
- `microsoft-graph` mail transport with client secret and certificate authentication.
- Large mail through drafts and upload sessions, with Sent Items cleanup.
- `SaveToSentItems` message option, `GraphClient` service and `msgraph-mail:send-test` command.
