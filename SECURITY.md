# Security policy

## Supported versions

Only the latest version on the `main` branch gets security fixes.

## Reporting a vulnerability

Please do not open a public issue for a security problem.

Report it privately: open the **Security** tab of this repository and click **Report a vulnerability**. Describe what is affected, how to reproduce it and what an attacker could do. A sample file that triggers the problem helps a lot.

You will get an answer within 7 days. Once the fix is released, the report is published with credit to you, unless you ask to stay anonymous.

## Scope

pm-kit runs locally. Its scripts read the files and links you give them and write new files next to them. Things worth reporting:

- a crafted input file (xlsx, csv, docx, pptx, pdf, MS Project XML, GanttProject) that makes a script read or write files outside the working folder, run code, or hang;
- a cell, text or value that ends up as a live formula or macro in a generated Excel, Word or PowerPoint file;
- a link that makes a script reach an address the user did not give;
- an existing file overwritten or changed without a new `_vN` version.

Problems in Python, openpyxl, python-pptx or other dependencies should go to their own projects.
