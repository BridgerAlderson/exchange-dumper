# Security policy

## Supported versions

| Version | Status |
| --- | --- |
| 2.0.x | Supported |

## Reporting a vulnerability

Please report defects in **this project** privately, using GitHub's
["Report a vulnerability"](https://docs.github.com/en/code-security/security-advisories/guidance-on-reporting-and-writing-information-about-vulnerabilities/privately-reporting-a-security-vulnerability)
flow on the repository. Do not open a public issue for security defects.

In scope:

* Remote code execution or file write in the framework itself (for example a
  crafted server response triggering code execution in the client).
* Credentials or recovered secrets written outside the workspace, logged to
  the console, or leaked into evidence files when not explicitly requested.
* Path traversal / arbitrary file overwrite when saving attacker-controlled
  names (attachments, subjects, shell names).

Out of scope:

* The behaviour of the Exchange attacks themselves. The framework is an
  offensive tool: using it against systems without authorization is the
  operator's responsibility.
* Vulnerabilities in Exchange Server or in the dependencies.

## Handling recovered secrets

* Credentials are written to `loot/` only when an action explicitly recovers
  them (for example the ProxyOracle plaintext or spray hits).
* `state.json` can contain recovered secrets (SIDs, CAT tokens, passwords).
  Treat the workspace directory as sensitive data and do not commit it.
* `.gitignore` excludes `results/`, `loot/`, `evidence/`, `state.json` and
  key material; verify with `git status --ignored` before publishing.
