Workbooks that must keep their picture. `.github/gate.mjs` draws them, `docs/samples/*.xlsx` and `test/fixture.xlsx` before
and after a change; a pull request in which one of them comes out different is not merged without a review.

A pull request for a new feature adds a small workbook here that uses it, `<feature>.xlsx`, without personal data.
Do not use `TODAY()` or `NOW()`.
