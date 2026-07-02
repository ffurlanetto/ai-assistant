// Build-time configuration constants.
//
// GRAPH_CLIENT_ID: the Entra (Azure AD) application (client) ID for NAA/Graph
// mailbox access. A client ID is a public identifier (not a secret — it appears
// in every auth redirect and token), so hardcoding it here is safe and avoids
// per-user configuration: paste your single multi-tenant registration's client
// ID below and every user gets Graph access with no setup.
//
// Leave empty to disable Graph by default and fall back to EWS (on-premises
// Exchange). The Settings "Graph client ID" field still overrides this value
// when set, for anyone who needs to point at a different registration.
export const GRAPH_CLIENT_ID = "4d32d9e5-7cec-4606-abf0-6bf660e92fef";
