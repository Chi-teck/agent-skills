---
title: Release notes — Aperture 2.4
date: 2026-08-14
owner: platform team
---

# Aperture 2.4

Shipped 14 August 2026. Upgrade is in place; no migration step.

## What changed

| Area      | Change                                  | Impact |
|:----------|:----------------------------------------|-------:|
| Indexing  | Incremental rebuild, no full pass        |   -62% |
| Auth      | Session cookie is now `SameSite=Lax`     |      0 |
| Exports   | CSV writes a UTF-8 BOM for Excel         |    +1% |
| Scheduler | Retries back off at 2ⁿ seconds, cap 15 m |   -11% |

## Before you upgrade

- [x] Read the deprecation list below
- [x] Take a snapshot of the index directory
- [ ] Rotate the export signing key
- [ ] Tell support the CSV header changed

<details>
<summary>Deprecations (removed in 2.6)</summary>

`GET /v1/index/full` — use `POST /v2/index/rebuild` with `{"mode": "incremental"}`.
The `APERTURE_LEGACY_CSV` environment variable is ignored and warns on start.

</details>

## Known issues

> The scheduler reports the *next* run in UTC while the dashboard shows local time.
> Fixed in 2.4.1.

<p style="border-left: 3px solid #b45309; padding-left: 12px; color: #7c2d12;">
  Raw HTML block: exports over 2 GB still stream to a temporary file first.
</p>

Contact the platform team at <mailto:platform@example.com> for anything not listed here.
