# ADR-0002: Treat rows as duplicates only if every column matches, order id included

**Status:** Accepted
**Date:** 2026-12-15
**Deciders:** Gabriel Barros

## Context

The same sale is often typed twice, and the report must not count it twice.
But a shop also really sells the same product, in the same quantity, at the
same price, on the same day, to different customers; those are different
orders and must both count.

## Decision

A row is a duplicate only when it is identical to another in every column,
including the order number. Names are normalised before the comparison, so
'Camiseta ' and 'camiseta' count as the same product.

## Options Considered

### Option A: Ignore the order id when comparing

**Pros:** Catches more repeats.

**Cons:** Merges genuine, identical sales and understates revenue.

### Option B: Compare every column including the order id

**Pros:** Never merges two real orders.

**Cons:** A repeat typed with a new order number is not caught.

### Option C: Key on the order id alone

**Pros:** Simple.

**Cons:** Wrong when one order has several lines.

## Trade-off Analysis

Undercounting real sales is the more damaging error, so the rule is
conservative: only an exact repeat is removed. A test pins the behaviour with
two identical sales and different order numbers.

## Consequences

**Easier:**

- Real sales are never merged.
- The rule fits in one sentence the owner can check.

**Harder:**

- A repeat entered with a different order number stays in the report.
