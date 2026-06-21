# Changelog

All notable changes to this project will be documented in this file.

The format is based on Keep a Changelog and this project follows semantic versioning.

## [Unreleased]

### Added

### Changed

### Fixed

### Security

## [1.0.0] - 2026-06-22

### Added
- Initial GitHub-ready release.
- Microsoft Graph-based Entra application, service-principal, optional service-account, permission, consent, and client-secret workflow.
- Explicit reuse controls, `-WhatIf`, `-Confirm`, retry handling, local logging, and non-secret JSON configuration summaries.
- Optional plaintext-secret CSV export, disabled by default.
- Usage guide, example script, `.gitignore`, and Pester tests.

### Security
- Removed hard-coded password, user profile inspection, hard-coded local user path, and default plaintext-secret CSV export.
- Does not log client-secret values or service-account passwords.
