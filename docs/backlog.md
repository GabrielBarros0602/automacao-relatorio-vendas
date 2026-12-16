# Backlog

Ordered by value. Done items are removed, not ticked: the commit history is the record.

## Next

- [ ] **Export the rejected rows** on their own sheet with the reason (duplicate, missing price,
      unreadable date), so the owner can fix the source instead of hunting for them (ADR-0001).
- [ ] **Compare with the previous month** on the Resumo sheet: revenue and ticket deltas.
- [ ] **Accept a dot-only thousands format** such as 1.299 meaning 1299, behind an option
      (ADR-0003 lists the ambiguity).

## Later

- [ ] **Report by region and category**, which the cleaned table already carries.
- [ ] **A small desktop launcher** (drag the file onto a .bat) for clients who never open a terminal.
- [ ] **Render test** that converts the workbook to PDF in CI and checks it fits one page.

## Known limitations

- Editing the Dados limpos sheet does not update the Resumo: the summary is a snapshot (ADR-0004).
- A repeat entered with a different order number is not detected as a duplicate (ADR-0002).
