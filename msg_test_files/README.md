# `.msg` sample files

Small Outlook `.msg` samples for trying out MSGViewer without Outlook installed.

| File | What it tests |
| --- | --- |
| `multi-to-to.msg` | Multiple `To` / `Cc` recipients (`@example.com` addresses) |
| `unicode-header.msg` | Non-ASCII / RFC 2047 encoded header edge cases (some malformed headers fall back to `—` by design) |
| `rtfde_quoted_printable_01.msg` | RTF / quoted-printable body encoding |
| `rtfde_multiple-encodings.msg` | Mixed CJK + Hebrew + ASCII body content inside RTF (sender anonymized to `Test Sender! <tester1@example.org>`) |
| `strangeDate.msg` | Non-standard / missing sender date handling |
| `signed.msg` | S/MIME-signed message with a `smime.p7m` attachment (public test certificate) |

## Notes on privacy

Most samples come from the public [`extract_msg`](https://github.com/TeamMsgExtractor/msg-extract) test suite and already use `example.com` test addresses or dedicated throwaway test mailboxes. The sender details in `rtfde_multiple-encodings.msg` were replaced with fictional values.

Two large upstream samples (`unicode.msg` and `test-embedded.msg`) are **not** included here: they contain real Gmail/Me.com addresses and 1080p desktop screenshots showing a personal `C:\Users\...` folder path. They are excluded in `.gitignore`.

## Try them

```bash
MSGViewer.exe msg_test_files
# or from source
python msg_viewer_gui.py msg_test_files
```
