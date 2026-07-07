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
| [ADR-002](ADR-002-docker-static-packaging.md) | Package the add-in as a multi-stage Docker image (Node build → nginx static serve) | Accepted | 2026-07-07 | Dockerfile, docker/nginx.conf.template |
| [ADR-003](ADR-003-cicd-scaleway-pipeline.md) | GitHub Actions CI/CD to Scaleway (Container Registry + Serverless Containers) | Accepted | 2026-07-07 | .github/workflows/*, docs/deployment-scaleway.md |
| [ADR-004](ADR-004-open-source-publication.md) | Publish this repository as public, MIT-licensed open source | Accepted | 2026-07-07 | LICENSE, CONTRIBUTING.md, SECURITY.md, CODE_OF_CONDUCT.md |
| [ADR-005](ADR-005-ai-egress-sensitivity-classification.md) | Gate AI egress on Microsoft sensitivity labels, with a content-heuristic fallback | Accepted | 2026-07-07 | data-classification, mailbox-adapter, settings, policy, insights, triage, agent-loop |

## Statuses

| Status | Meaning |
|--------|---------|
| **Proposed** | Under review, not yet implementable |
| **Accepted** | Validated by the team, implementation authorized |
| **Deprecated** | Superseded by a more recent decision |
| **Rejected** | Discarded with documented rationale |
