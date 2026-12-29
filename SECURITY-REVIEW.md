# Security review

## Finding

**Severity:** Medium
**Confidence:** 9/10
**Affected files:** `.github/workflows/cleanup.yml` (lines 13–20), `run.html` (lines 19, 69–80)

The cleanup workflow deletes `dataOut.txt` by creating a new commit. This does
not remove the file contents from earlier commits. If the repository or its
GitHub Pages site is public, previously generated output may remain accessible
after the cleanup runs. Repository visibility and the live Pages deployment
were not verified during this review.

**Recommendation:** Do not commit generated download output to the repository
or publish it through Pages. Deliver it through a private, short-lived
authenticated channel instead. Deleting the current file or rewriting history
cannot revoke copies that may already have been fetched.

## Scope and limitations

The review covered the browser token, API, and download flow; Python web/data
handlers; and the Pages, update, and cleanup workflows. It did not verify live
repository visibility, deployed Pages content, or Actions settings.
