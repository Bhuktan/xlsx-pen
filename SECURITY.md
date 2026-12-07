# Security policy

## Supported versions

Only the latest published version receives fixes.

## Reporting a vulnerability

Please do not open a public issue for a security problem.

Report it privately with GitHub private vulnerability reporting: open the **Security** tab of
[github.com/Bhuktan/xlsx-pen](https://github.com/Bhuktan/xlsx-pen), choose **Report a vulnerability**
and describe the problem, the affected version and, if you can, a small input that shows it.

You can expect an answer within a few days. A confirmed problem is fixed in a new version and
published as a GitHub security advisory with credit to the reporter, if you wish.

## Scope

The library writes files from data you give it. Reports about these are in scope: output that is not
well-formed XML or zip, text that can escape its cell, a formula written from plain text, a crash or
unbounded memory use caused by an input the documentation says is accepted.
