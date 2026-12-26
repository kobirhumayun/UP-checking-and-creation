# Known issues

Defects found but not fixed. Remove an entry in the pull request that fixes it.

## Shifted columns in the raw materials group report

`reportAsUp.GroupedDictionaryFormateAsReportWs` has 43 headers but only 41 value lines: Soaping Agent
and Pigments Dyes were added to the headers only. In the raw materials group report, everything from
`Soaping Agent` onward is under the wrong heading (for example, vat dyes appear under `Pigments Dyes`).
