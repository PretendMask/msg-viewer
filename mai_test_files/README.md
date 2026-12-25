# `.mai` sample files

30 synthetic `.mai` samples in the `ANLUOMAI` binary format. All senders, recipients, subjects and bodies are fictional (`@example.com` addresses, made-up names like `Alice Johnson`, `张伟`, `Carlos García`).

## What is covered

- Plain text and HTML-style bodies (`m0001`, `m0004`, `m0005`…)
- Attachments, including multi-attachment forwards (`m0017` has `assessment.txt` and `measurements.log`)
- Messages with flag fields only and **no** attachments (`m0016`, `m0019` — tests that 1-byte flag records aren't mistaken for attachments)
- Multilingual subjects/senders: English, Simplified Chinese, Traditional Chinese, Spanish, Portuguese, French, German, Italian, Japanese, Russian, Korean, Arabic, Dutch, Swedish, Polish, Turkish, plus accented Latin text (`Café, naïve, résumé`)

## Try them

```bash
MSGViewer.exe mai_test_files
# or from source (no third-party packages needed for .mai)
python msg_viewer_gui.py mai_test_files
```
