# Legacy Script Inventory

The supported product entrypoints are now:

- `zhbs.services.extract_bid_document`
- `zhbs.audit.audit_bid_document`
- `zhbs-api`
- `zhbs-mcp`
- `zhbs-extract`
- `zhbs-audit`

Older root-level scripts and files under `bs_data/` remain in place as historical experiments and sample-processing utilities. Do not add new business logic there; migrate reusable behavior into `zhbs/` package modules first, then keep scripts as thin wrappers only when a command-line workflow is still needed.
