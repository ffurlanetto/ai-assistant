# ADR Index — ai-assistant

Architecture Decision Records for the project.
Every architectural change must have an ADR **before** implementation.

## Process

```
1. Identify the decision need
   ↓
2. /adr [description] — create the draft
   ↓
3. Status: Proposed → team review
   ↓
4. Status: Accepted → implementation authorized
   ↓
5. Update this index
```

## Index

| No. | Title | Status | Date | Component |
|-----|-------|--------|------|-----------|
| [ADR-001](ADR-001-naa-graph-replaces-ews-callback-tokens.md) | NAA + Graph replaces deprecated EWS/callback-token path; EWS kept as on-prem fallback | Accepted | 2026-07-01 | mailbox-adapter, office-auth, settings, manifest |

## Statuses

| Status | Meaning |
|--------|---------|
| **Proposed** | Under review, not yet implementable |
| **Accepted** | Validated by the team, implementation authorized |
| **Deprecated** | Superseded by a more recent decision |
| **Rejected** | Discarded with documented rationale |
