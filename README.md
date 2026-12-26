# Document Center

Controlled documents for the uinmgm workplace, served at https://uinmgmapp.github.io/documents/.

- **Library:** every member of staff reads the current version of the documents shared with them (all staff, or chosen units and their sub-units) and confirms reading where the document type asks for it.
- **Register:** named document controllers of each unit create documents and ask for each step: issue, new version, review with no change, retire. Each request goes to the document's checker, then its approver (the document's approver, or the unit's approver or delegate). Approving needs two-step sign-in, and nobody approves their own request.
- **Files:** the PDF copy staff read and the editable source file are kept for every version in the private `dc-files` bucket.
- **eGRC:** every issued document is sent to eGRC's Document control register (event `documents.document.saved`), where it shows read only with its review status.
- **Settings:** document types, number format (`{CODE}-{DEPT}-{SEQ:2}`), first version, review reminder, and controllers, approvers and delegates per unit.

Database: schema `dc` in uinmgm-core, migration `supabase/migrations/20261226040000_document_center.sql` in the portal repository.
Build: `npm ci && npm run build`. Shared code in `src/shared` is copied from the portal repository's `packages/shared`.
