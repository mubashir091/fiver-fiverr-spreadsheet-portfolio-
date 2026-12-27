-- Provider-neutral logical schema reference for the central CRM database.
-- SQLite adapter is a local conformance/test implementation only.
CREATE TABLE IF NOT EXISTS crm_deals (
  workspace_id TEXT NOT NULL,
  deal_id TEXT NOT NULL,
  stage_category TEXT NOT NULL CHECK(stage_category IN ('open','won','lost')),
  actual_close_date TEXT,
  owner_display TEXT,
  version INTEGER NOT NULL DEFAULT 1,
  PRIMARY KEY (workspace_id, deal_id),
  CHECK ((stage_category = 'open' AND actual_close_date IS NULL) OR
         (stage_category IN ('won','lost') AND actual_close_date IS NOT NULL))
);
CREATE TABLE IF NOT EXISTS closure_attribution_history (
  snapshot_id TEXT PRIMARY KEY,
  workspace_id TEXT NOT NULL,
  deal_id TEXT NOT NULL,
  actual_close_date TEXT NOT NULL,
  owner_id_at_close TEXT,
  team_id_at_close TEXT,
  version INTEGER NOT NULL CHECK(version > 0),
  recorded_at TEXT NOT NULL,
  idempotency_key TEXT NOT NULL,
  request_hash TEXT NOT NULL,
  UNIQUE(workspace_id, deal_id, version),
  UNIQUE(workspace_id, deal_id, idempotency_key),
  FOREIGN KEY(workspace_id, deal_id) REFERENCES crm_deals(workspace_id, deal_id)
);
CREATE INDEX IF NOT EXISTS idx_closure_history_latest
  ON closure_attribution_history(workspace_id, deal_id, version DESC);
CREATE TABLE IF NOT EXISTS closure_attribution_audit (
  audit_id TEXT PRIMARY KEY,
  workspace_id TEXT NOT NULL,
  deal_id TEXT NOT NULL,
  effective_close_date TEXT NOT NULL,
  corrected_at TEXT NOT NULL,
  actor_id TEXT NOT NULL,
  reason TEXT NOT NULL,
  previous_snapshot_id TEXT NOT NULL,
  corrected_snapshot_id TEXT NOT NULL,
  idempotency_key TEXT NOT NULL,
  request_hash TEXT NOT NULL,
  UNIQUE(workspace_id, deal_id, idempotency_key),
  FOREIGN KEY(previous_snapshot_id) REFERENCES closure_attribution_history(snapshot_id),
  FOREIGN KEY(corrected_snapshot_id) REFERENCES closure_attribution_history(snapshot_id)
);
CREATE TABLE IF NOT EXISTS persistence_commands (
  workspace_id TEXT NOT NULL,
  idempotency_key TEXT NOT NULL,
  request_hash TEXT NOT NULL,
  result_snapshot_id TEXT NOT NULL,
  command_type TEXT NOT NULL CHECK(command_type IN ('close','correct')),
  PRIMARY KEY(workspace_id, idempotency_key),
  FOREIGN KEY(result_snapshot_id) REFERENCES closure_attribution_history(snapshot_id)
);
