# ADR-0003: Read Brazilian number, date and column formats explicitly

**Status:** Accepted
**Date:** 2026-12-15
**Deciders:** Gabriel Barros

## Context

The input is typed by people in Brazil: prices as 'R$ 1.299,90' or '59,90',
dates as '30/10/2026' mixed with real date cells, column titles with accents,
spaces and capitals. A default parser reads '1.299,90' as text or '03/04/2026'
as March 4th.

## Decision

Prices and quantities go through para_numero, which strips currency symbols
and, when a comma is present, treats the dot as thousands and the comma as
decimals. Dates are parsed with day first and mixed formats, and anything
unreadable becomes missing, which the cleaning step then counts. Column names
are normalised (accents removed, lowercase, underscores) before required
columns are checked.

## Options Considered

### Option A: Rely on pandas defaults

**Pros:** No code.

**Cons:** Misreads Brazilian formats; wrong totals with no error.

### Option B: Require a fixed template

**Pros:** Simple parsing.

**Cons:** Clients will not follow a template; the tool fails on the first real sheet.

### Option C: Explicit tolerant parsing

**Pros:** Accepts what people actually type.

**Cons:** A few rules to maintain and to test.

## Trade-off Analysis

The tool exists to cope with untidy sheets, so tolerance is the product. The
rules are small and are covered by parametrised tests.

## Consequences

**Easier:**

- Prices and dates typed in Brazilian style give correct totals.
- A missing column produces a clear error naming it.

**Harder:**

- '59.90' reads as 59.90 and '1.299' with no comma reads as 1.299, not 1299; a sheet using a dot for thousands without decimals would need another rule.
