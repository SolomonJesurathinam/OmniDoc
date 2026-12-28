# Security

## Reporting a problem
Please report it privately with [this form](https://github.com/SolomonJesurathinam/OmniDoc/security/advisories/new), not as an issue. Say which version, and attach a file that shows it if you can. OmniDoc is looked after in spare time: expect a first answer within about a week.

Fixes go into the newest version only.

## How documents are kept apart
- The library asks for no permissions, not even `INTERNET`.
- Documents are drawn in a WebView, whose drawing process Android keeps apart from the app. If that process stops, the app is told and goes on.
- What a document holds is treated as untrusted. A way for a document to run its own code, reach the network, or read other files is a security problem, and we want to hear of it.

An app that has the `INTERNET` permission for its own needs should keep Android System WebView's updates in mind: the viewer relies on it.
