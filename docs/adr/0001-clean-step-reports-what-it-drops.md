# ADR-0001: Clean in one step and report what it drops

**Status:** Accepted
**Date:** 2026-12-15
**Deciders:** Gabriel Barros

## Context

Sheets typed by hand have duplicated rows and rows with missing quantities or
prices. Totals computed over them are wrong, but deleting rows silently is
worse: the owner cannot tell whether the report covers every sale.

## Decision

Cleaning is one function that returns the cleaned table and a small quality
record: rows read, duplicates removed, incomplete rows removed, rows used. The
Resumo sheet prints those four numbers next to the totals. Missing values are
never filled in.

## Options Considered

### Option A: Drop silently

**Pros:** Least code.

**Cons:** The report looks authoritative while hiding how much was discarded.

### Option B: Impute missing values

**Pros:** Keeps every row.

**Cons:** Invents sales: a guessed price or quantity changes revenue with no basis.

### Option C: Drop and report the counts

**Pros:** Nothing disappears without a trace; no invented numbers.

**Cons:** The dropped rows are counted but not listed, so the owner must go back to the source to fix them.

## Trade-off Analysis

For a financial report, an honest smaller number beats a complete-looking
guess. Counting is cheap and lets the owner reconcile the sheet with the
report.

## Consequences

**Easier:**

- Every figure in the report can be reconciled with the input file.
- Cleaning is a pure function and easy to test.

**Harder:**

- The rejected rows themselves are not exported yet (see the backlog).
