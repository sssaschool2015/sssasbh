import pg from 'pg';
import { EVENT_DEFAULTS, StoredRegistrationRecord } from '../src/shared/registration.js';

const { Pool } = pg;

let pool: pg.Pool | null = null;

function getPool(): pg.Pool {
  if (!pool) {
    const connectionString = process.env.DATABASE_URL;
    if (!connectionString) {
      throw new Error('DATABASE_URL is not configured.');
    }
    pool = new Pool({ connectionString, max: 5 });
  }
  return pool;
}

export interface StoredSettings {
  sheetId: string | null;
  sheetUrl: string | null;
  sheetTitle: string | null;
  eventDateLabel: string;
  venueLabel: string;
  reportingTimeLabel: string;
  logoVersion: string | null;
}

export interface StoredFile {
  mime: string;
  data: Buffer;
}

interface RegistrationRow {
  pass_id: string;
  parent_name: string;
  student_name: string;
  phone_number: string;
  address: string;
  email: string;
  dish_note: string;
  photo_mime: string;
  pass_token_hash: string;
  registered_at: Date;
  checked_in: boolean;
  checked_in_at: Date | null;
  sheet_synced: boolean;
  sheet_synced_at: Date | null;
  organizer_notified: boolean;
  organizer_notified_at: Date | null;
  parent_email_sent: boolean;
  parent_email_sent_at: Date | null;
}

const REGISTRATION_COLUMNS = `pass_id, parent_name, student_name, phone_number, address, email, dish_note,
  photo_mime, pass_token_hash, registered_at, checked_in, checked_in_at, sheet_synced, sheet_synced_at,
  organizer_notified, organizer_notified_at, parent_email_sent, parent_email_sent_at`;

const iso = (d: Date | null): string | null => (d ? new Date(d).toISOString() : null);

function rowToRecord(row: RegistrationRow): StoredRegistrationRecord {
  return {
    passId: row.pass_id,
    parentName: row.parent_name,
    studentName: row.student_name,
    phoneNumber: row.phone_number,
    address: row.address,
    email: row.email,
    dishNote: row.dish_note,
    photoUrl: `/api/passes/${encodeURIComponent(row.pass_id)}/photo`,
    photoFileName: row.pass_id,
    passTokenHash: row.pass_token_hash,
    registeredAt: new Date(row.registered_at).toISOString(),
    checkedIn: row.checked_in,
    checkedInAt: iso(row.checked_in_at),
    sheetSynced: row.sheet_synced,
    sheetSyncedAt: iso(row.sheet_synced_at),
    organizerNotified: row.organizer_notified,
    organizerNotifiedAt: iso(row.organizer_notified_at),
    parentEmailSent: row.parent_email_sent,
    parentEmailSentAt: iso(row.parent_email_sent_at),
  };
}

export async function listRegistrations(): Promise<StoredRegistrationRecord[]> {
  const { rows } = await getPool().query<RegistrationRow>(
    `SELECT ${REGISTRATION_COLUMNS} FROM food_registrations ORDER BY registered_at DESC`,
  );
  return rows.map(rowToRecord);
}

export async function countRegistrations(): Promise<number> {
  const { rows } = await getPool().query<{ count: string }>(
    'SELECT count(*)::text AS count FROM food_registrations',
  );
  return Number(rows[0]?.count ?? 0);
}

export async function findRegistration(passId: string): Promise<StoredRegistrationRecord | null> {
  const { rows } = await getPool().query<RegistrationRow>(
    `SELECT ${REGISTRATION_COLUMNS} FROM food_registrations WHERE upper(pass_id) = upper($1)`,
    [passId],
  );
  return rows[0] ? rowToRecord(rows[0]) : null;
}

export async function findDuplicate(
  phoneNumber: string,
  studentName: string,
): Promise<StoredRegistrationRecord | null> {
  const { rows } = await getPool().query<RegistrationRow>(
    `SELECT ${REGISTRATION_COLUMNS} FROM food_registrations
     WHERE phone_number = $1 AND lower(student_name) = lower($2) LIMIT 1`,
    [phoneNumber, studentName.trim()],
  );
  return rows[0] ? rowToRecord(rows[0]) : null;
}

export async function nextSequence(): Promise<number> {
  const { rows } = await getPool().query<{ seq: string }>(
    "SELECT nextval('food_registration_seq')::text AS seq",
  );
  return Number(rows[0].seq);
}

export interface NewRegistration {
  passId: string;
  seq: number;
  parentName: string;
  studentName: string;
  phoneNumber: string;
  address: string;
  email: string;
  dishNote: string;
  photoMime: string;
  photoData: Buffer;
  passTokenHash: string;
}

export class DuplicateRegistrationError extends Error {}

export async function insertRegistration(input: NewRegistration): Promise<StoredRegistrationRecord> {
  try {
    const { rows } = await getPool().query<RegistrationRow>(
      `INSERT INTO food_registrations
        (pass_id, seq, parent_name, student_name, phone_number, address, email, dish_note,
         photo_mime, photo_data, pass_token_hash)
       VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11)
       RETURNING ${REGISTRATION_COLUMNS}`,
      [
        input.passId,
        input.seq,
        input.parentName,
        input.studentName,
        input.phoneNumber,
        input.address,
        input.email,
        input.dishNote,
        input.photoMime,
        input.photoData,
        input.passTokenHash,
      ],
    );
    return rowToRecord(rows[0]);
  } catch (err) {
    if ((err as { code?: string }).code === '23505') {
      throw new DuplicateRegistrationError('Duplicate registration');
    }
    throw err;
  }
}

export async function getRegistrationPhoto(passId: string): Promise<StoredFile | null> {
  const { rows } = await getPool().query<{ photo_mime: string; photo_data: Buffer }>(
    'SELECT photo_mime, photo_data FROM food_registrations WHERE upper(pass_id) = upper($1)',
    [passId],
  );
  return rows[0] ? { mime: rows[0].photo_mime, data: rows[0].photo_data } : null;
}

export async function setCheckedIn(
  passId: string,
  checkedIn: boolean,
): Promise<StoredRegistrationRecord | null> {
  const { rows } = await getPool().query<RegistrationRow>(
    `UPDATE food_registrations
     SET checked_in = $2, checked_in_at = CASE WHEN $2 THEN now() ELSE NULL END
     WHERE upper(pass_id) = upper($1)
     RETURNING ${REGISTRATION_COLUMNS}`,
    [passId, checkedIn],
  );
  return rows[0] ? rowToRecord(rows[0]) : null;
}

const STATUS_COLUMNS = {
  sheetSynced: ['sheet_synced', 'sheet_synced_at'],
  parentEmailSent: ['parent_email_sent', 'parent_email_sent_at'],
  organizerNotified: ['organizer_notified', 'organizer_notified_at'],
} as const;

export type StatusField = keyof typeof STATUS_COLUMNS;

export function isStatusField(value: string): value is StatusField {
  return Object.prototype.hasOwnProperty.call(STATUS_COLUMNS, value);
}

export async function markStatus(passIds: string[], field: StatusField): Promise<number> {
  if (passIds.length === 0) return 0;
  const [flag, at] = STATUS_COLUMNS[field];
  const result = await getPool().query(
    `UPDATE food_registrations SET ${flag} = true, ${at} = now()
     WHERE upper(pass_id) = ANY($1::text[])`,
    [passIds.map((id) => id.trim().toUpperCase())],
  );
  return result.rowCount ?? 0;
}

export async function deleteRegistration(passId: string): Promise<string | null> {
  const { rows } = await getPool().query<{ pass_id: string }>(
    'DELETE FROM food_registrations WHERE upper(pass_id) = upper($1) RETURNING pass_id',
    [passId],
  );
  return rows[0]?.pass_id ?? null;
}

interface SettingsRow {
  sheet_id: string | null;
  sheet_url: string | null;
  sheet_title: string | null;
  event_date_label: string | null;
  venue_label: string | null;
  reporting_time_label: string | null;
  logo_version: string | null;
}

export async function loadSettings(): Promise<StoredSettings> {
  const { rows } = await getPool().query<SettingsRow>(
    `SELECT sheet_id, sheet_url, sheet_title, event_date_label, venue_label, reporting_time_label, logo_version
     FROM food_settings WHERE id = 1`,
  );
  const row = rows[0];
  return {
    sheetId: row?.sheet_id ?? null,
    sheetUrl: row?.sheet_url ?? null,
    sheetTitle: row?.sheet_title ?? null,
    eventDateLabel: row?.event_date_label || EVENT_DEFAULTS.eventDateLabel,
    venueLabel: row?.venue_label || EVENT_DEFAULTS.venueLabel,
    reportingTimeLabel: row?.reporting_time_label || EVENT_DEFAULTS.reportingTimeLabel,
    logoVersion: row?.logo_version ?? null,
  };
}

export async function saveSettings(settings: StoredSettings): Promise<void> {
  await getPool().query(
    `INSERT INTO food_settings (id, sheet_id, sheet_url, sheet_title, event_date_label, venue_label, reporting_time_label, updated_at)
     VALUES (1, $1, $2, $3, $4, $5, $6, now())
     ON CONFLICT (id) DO UPDATE SET
       sheet_id = EXCLUDED.sheet_id,
       sheet_url = EXCLUDED.sheet_url,
       sheet_title = EXCLUDED.sheet_title,
       event_date_label = EXCLUDED.event_date_label,
       venue_label = EXCLUDED.venue_label,
       reporting_time_label = EXCLUDED.reporting_time_label,
       updated_at = now()`,
    [
      settings.sheetId,
      settings.sheetUrl,
      settings.sheetTitle,
      settings.eventDateLabel,
      settings.venueLabel,
      settings.reportingTimeLabel,
    ],
  );
}

export async function saveLogo(logo: StoredFile | null): Promise<string | null> {
  const version = logo ? `${Date.now()}` : null;
  await getPool().query(
    `INSERT INTO food_settings (id, logo_mime, logo_data, logo_version, updated_at)
     VALUES (1, $1, $2, $3, now())
     ON CONFLICT (id) DO UPDATE SET
       logo_mime = EXCLUDED.logo_mime,
       logo_data = EXCLUDED.logo_data,
       logo_version = EXCLUDED.logo_version,
       updated_at = now()`,
    [logo?.mime ?? null, logo?.data ?? null, version],
  );
  return version;
}

export async function getLogo(): Promise<StoredFile | null> {
  const { rows } = await getPool().query<{ logo_mime: string | null; logo_data: Buffer | null }>(
    'SELECT logo_mime, logo_data FROM food_settings WHERE id = 1',
  );
  const row = rows[0];
  if (!row?.logo_mime || !row.logo_data) return null;
  return { mime: row.logo_mime, data: row.logo_data };
}
