# PSTMessageUtility 1.0.6

**Classic Outlook for Windows only.**

Duplicate scans now use a single Extended MAPI reader for recipients and ordinary attachments when available. Outlook supplies the candidate metadata, exact message bodies, and review status. Messages with embedded emails and other unsupported cases use the existing Outlook reader.

The matching rules and verification before moving copies remain in effect. A read-only comparison across an archive PST produced the same duplicate groups, content and status fingerprints, keeper choices, and suggested moves as v1.0.5.

Update from **PST Utilities → Help → Check for update**, or extract the ZIP and follow the manual setup guide. [Installation instructions](https://github.com/oznetmaster/PSTMessageUtility#install-the-outlook-add-in)

The bundled help and online user guide explain duplicate scans and cleanup. [User guide](https://oznetmaster.github.io/PSTMessageUtility/)
