# Ideas

## Banana

No-paste job tracking workflow.

Instead of manually pasting job posting links, use Gmail as the primary source of truth:

- Scan Gmail for application confirmation emails.
- Extract company, role, status, date, and email thread link.
- Create a new tracker row when no matching application exists.
- Update an existing row when a matching company/role is found.
- Mark unclear matches as `Needs Review`.

This would reduce manual entry, but it may not always recover the original posting URL from emails.
