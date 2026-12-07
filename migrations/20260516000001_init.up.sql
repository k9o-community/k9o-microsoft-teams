-- k9o-microsoft-teams: initial schema, seven tables. Event rows keep parsed fields only (no notification body); no table
-- keeps a person's Microsoft id or name.
CREATE TABLE teams_events (
  notification_id       TEXT PRIMARY KEY,
  subscription_id       TEXT NOT NULL,
  change_type           TEXT NOT NULL,
  resource_type         TEXT NOT NULL,
  resource_data_id      TEXT NOT NULL DEFAULT '',
  tenant_id             TEXT NOT NULL DEFAULT '',
  received_at           TIMESTAMPTZ NOT NULL DEFAULT now()
);
CREATE INDEX teams_events_by_subscription ON teams_events (subscription_id, received_at DESC);
CREATE INDEX teams_events_by_type ON teams_events (resource_type, change_type, received_at DESC);

CREATE TABLE teams_subscription_state (
  subscription_id       TEXT PRIMARY KEY,
  resource              TEXT NOT NULL,
  change_types          TEXT[] NOT NULL,
  expiration_date_time  TIMESTAMPTZ NOT NULL,
  tenant_id             TEXT NOT NULL DEFAULT '',
  registered_at         TIMESTAMPTZ NOT NULL DEFAULT now(),
  last_renewed_at       TIMESTAMPTZ,
  status                TEXT NOT NULL DEFAULT 'active'
);
CREATE INDEX teams_subscription_state_by_expiry ON teams_subscription_state (expiration_date_time);

CREATE TABLE teams_workspaces (
  tenant_id             TEXT NOT NULL,
  team_id               TEXT NOT NULL,
  display_name          TEXT NOT NULL DEFAULT '',
  description           TEXT NOT NULL DEFAULT '',
  last_change_type      TEXT NOT NULL DEFAULT '',
  last_event_at         TIMESTAMPTZ NOT NULL DEFAULT now(),
  PRIMARY KEY (tenant_id, team_id)
);

CREATE TABLE teams_channels (
  tenant_id             TEXT NOT NULL,
  team_id               TEXT NOT NULL,
  channel_id            TEXT NOT NULL,
  last_change_type      TEXT NOT NULL DEFAULT '',
  last_event_at         TIMESTAMPTZ NOT NULL DEFAULT now(),
  PRIMARY KEY (tenant_id, team_id, channel_id)
);

CREATE TABLE teams_messages (
  tenant_id             TEXT NOT NULL,
  channel_id            TEXT NOT NULL,
  message_id            TEXT NOT NULL,
  resource_type         TEXT NOT NULL,
  change_type           TEXT NOT NULL,
  last_event_at         TIMESTAMPTZ NOT NULL DEFAULT now(),
  PRIMARY KEY (tenant_id, channel_id, message_id)
);
CREATE INDEX teams_messages_by_type_received ON teams_messages (resource_type, last_event_at DESC);

CREATE TABLE teams_meetings (
  tenant_id             TEXT NOT NULL,
  meeting_id            TEXT NOT NULL,
  start_date_time       TIMESTAMPTZ,
  end_date_time         TIMESTAMPTZ,
  last_change_type      TEXT NOT NULL DEFAULT '',
  last_event_at         TIMESTAMPTZ NOT NULL DEFAULT now(),
  PRIMARY KEY (tenant_id, meeting_id)
);
CREATE INDEX teams_meetings_by_start ON teams_meetings (tenant_id, start_date_time DESC);

CREATE TABLE teams_sync_state (
  tenant_id             TEXT PRIMARY KEY,
  scope                 TEXT NOT NULL,
  last_notification_id  TEXT,
  last_event_received   TIMESTAMPTZ,
  token_expires_at      BIGINT NOT NULL DEFAULT 0,
  installed_at          TIMESTAMPTZ NOT NULL DEFAULT now()
);
