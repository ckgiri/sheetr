# Security policy

Thank you for helping keep sheetr and the apps that use it safe.

## Supported versions

Security fixes go into the latest release. Please upgrade to the newest version before reporting.

## Report a vulnerability privately

Please **don't open a public issue** for a vulnerability. Report it through [GitHub's private vulnerability reporting](https://github.com/ckgiri/sheetr/security/advisories/new), or email **ckgdev@gmail.com**.

Include the sheetr version, the runtime, the input and the options you used, and what happened. You'll get an acknowledgement, a fix as soon as possible, and credit in the release notes if you'd like.

## What counts as a vulnerability

| Report privately | Open a normal issue |
|---|---|
| A file that makes `readXlsx` hang, crash the process or use memory far beyond its size | A file that reads wrong |
| A written file where text becomes a formula or anything other than data | A file that looks wrong in a spreadsheet app |
| Any way a crafted file makes sheetr touch something outside the file | A new option you'd like |
|  | Docs or examples that could be clearer |
