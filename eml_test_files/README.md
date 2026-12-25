# Multilingual `.eml` sample set (anonymized)

54 plain-text `.eml` files across 9 languages (6 per language), useful for testing charset decoding, RFC 2047 header decoding and MIME `Content-Transfer-Encoding` handling.

## Languages

| Language | Folder |
|---|---|
| English | `en/` |
| Spanish | `es/` |
| French | `fr/` |
| German | `german/` |
| Italian | `it/` |
| Japanese | `japan/` |
| Korean | `korean/` |
| Portuguese | `pt/` |
| Russian | `russian/` |

## How they were sanitized

The original text comes from public mailing-list archives and open spam-filter test corpora (SpamAssassin's `easy_ham` corpus, public Debian mailing-list archives and Ubuntu `ubuntu-ko` archives). Before committing, all files were anonymized:

- Replaced `From` / `To` / `Cc` with fictional names and `@example.com` addresses.
- Removed `Received`, `Return-Path`, `DKIM-Signature` and other routing/authentication headers.
- Replaced `Message-ID` with synthetic `<sample-...@example.com>` IDs.
- Replaced all email addresses, IP addresses and phone-number-like strings inside bodies with placeholder values.
- Renamed files to `01.eml` … `06.eml` (removing personal names from original subject-based filenames) and normalized subjects containing personal names.

## Format

- Bodies are UTF-8 plain text, cycled through three `Content-Transfer-Encoding` types: `8bit`, `base64` and `quoted-printable`.
- Original `Subject` lines (non-ASCII text) and `Date` headers are preserved.

## Try them

```bash
MSGViewer.exe eml_test_files
# or from source
python msg_viewer_gui.py eml_test_files
```
