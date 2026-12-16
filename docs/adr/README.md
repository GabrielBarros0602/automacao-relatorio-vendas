# Architecture Decision Records: automacao-relatorio-vendas

Decisions that shaped the sales report generator. Each record states the
context, the choice, the options that were weighed and what the choice makes
easier or harder.

An ADR is immutable once accepted. If a decision changes, write a new ADR that supersedes
the old one and update the status of the old one; never rewrite history.

| ADR | Title | Status |
|-----|-------|--------|
| [0001](0001-clean-step-reports-what-it-drops.md) | Clean in one step and report what it drops | Accepted |
| [0002](0002-duplicates-include-the-order-id.md) | Treat rows as duplicates only if every column matches, order id included | Accepted |
| [0003](0003-read-brazilian-formats-explicitly.md) | Read Brazilian number, date and column formats explicitly | Accepted |
| [0004](0004-static-workbook-with-native-charts.md) | Deliver a fixed-layout workbook with native Excel charts | Accepted |
