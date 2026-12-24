# Security policy

## Supported versions

Only the latest release on PyPI gets security fixes. Fixes ship as a
new patch release, and older versions don't get backported fixes.

## Report a vulnerability

Report security issues privately through
[GitHub's advisory form](https://github.com/omarirfa/Jetxl/security/advisories/new).
Only the maintainer can read reports sent there. Please don't open a
public issue for a security bug.

Include:

- the Jetxl and Python versions
- a minimal script or input that reproduces the problem
- what an attacker could do with it

I aim to reply within 7 days and to publish a fix within 90 days. Each
fix comes with a GitHub security advisory that credits the reporter,
unless the reporter asks not to be named, and requests a CVE when the
issue warrants one.

## Scope

Reports in scope include:

- crashes or memory errors in the Rust and PyO3 code, triggered from Python
- input data that produces a corrupt .xlsx file or alters its XML structure
- tampering with the wheels or sdist published to PyPI

## Verify a download

The `build_and_publish` workflow builds every file on PyPI and publishes
a build attestation for each one. To check that a file you downloaded
came from that workflow, run:

    gh attestation verify <file> --repo omarirfa/Jetxl \
      --signer-workflow omarirfa/Jetxl/.github/workflows/build_and_publish.yml
