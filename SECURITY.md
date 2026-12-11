# Security Policy

Please report vulnerabilities privately to hello@atmitli.com or through GitHub's private vulnerability reporting on this repository. Do not open public issues for security problems.

## Fixed

- 0.1.2: create_document, read_document and every other tool accepted any file path, so a caller could write or read .docx files anywhere on the host (CWE-22). All paths are now confined to DOCX_FORGE_ROOT (default: the server's working directory), with ../ traversal, absolute paths outside it, symlinks pointing out of it, and other file types refused. Reported by Tongzhao Liu.
