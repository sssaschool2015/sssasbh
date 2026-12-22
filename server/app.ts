import express, { Request, Response, NextFunction } from 'express';
import crypto from 'crypto';
import ExcelJS from 'exceljs';
import nodemailer from 'nodemailer';
import {
  EVENT_DEFAULTS,
  OrganizerRegistrationRecord,
  PublicPassRecord,
  SPREADSHEET_HEADERS,
  StoredRegistrationRecord,
  buildOrganizerNotificationEmailContent,
  buildParentPassEmailContent,
  estimateDataUrlBytes,
  extractSpreadsheetId,
  formatRegistrationDate,
  generatePassId,
  normalizePhoneNumber,
  parseImageDataUrl,
  registrationToSpreadsheetRow,
  validateRegistrationInput,
} from '../src/shared/registration.js';
import {
  DuplicateRegistrationError,
  StoredSettings,
  countRegistrations,
  deleteRegistration,
  findDuplicate,
  findRegistration,
  getLogo,
  getRegistrationPhoto,
  insertRegistration,
  isStatusField,
  listRegistrations,
  loadSettings,
  markStatus,
  nextSequence,
  saveLogo,
  saveSettings,
  setCheckedIn,
} from './db.js';

const ORGANIZER_EMAIL = (process.env.ORGANIZER_EMAIL || EVENT_DEFAULTS.defaultOrganizerEmail)
  .trim()
  .toLowerCase();

// Serverless instances do not share memory, so pass links must be signed with a
// stable secret. A random secret is only acceptable for local development.
const DEV_SIGNING_SECRET = crypto.randomBytes(32).toString('hex');
function getSigningSecret(): string {
  const configured = process.env.PASS_SIGNING_SECRET?.trim();
  if (configured) return configured;
  if (process.env.VERCEL_ENV === 'production' || process.env.VERCEL_ENV === 'preview') {
    throw new Error('PASS_SIGNING_SECRET is not configured.');
  }
  return DEV_SIGNING_SECRET;
}

function sha256Hex(value: string): string {
  return crypto.createHash('sha256').update(value).digest('hex');
}

function constantTimeEqual(a: string, b: string): boolean {
  const bufA = Buffer.from(a);
  const bufB = Buffer.from(b);
  if (bufA.length !== bufB.length) return false;
  return crypto.timingSafeEqual(bufA, bufB);
}

function signEphemeralPassToken(passId: string, ttlSeconds = 60 * 60 * 24 * 14): string {
  const exp = Math.floor(Date.now() / 1000) + ttlSeconds;
  const sig = crypto.createHmac('sha256', getSigningSecret()).update(`${passId}.${exp}`).digest('hex');
  return `v1.${exp}.${sig}`;
}

function verifyPassAccessToken(record: StoredRegistrationRecord, token: string | null): boolean {
  const trimmed = token?.trim();
  if (!trimmed) return false;

  if (trimmed.startsWith('v1.')) {
    const parts = trimmed.split('.');
    if (parts.length !== 3) return false;
    const exp = Number(parts[1]);
    if (!Number.isFinite(exp) || exp < Math.floor(Date.now() / 1000)) return false;
    const expected = crypto
      .createHmac('sha256', getSigningSecret())
      .update(`${record.passId}.${exp}`)
      .digest('hex');
    return constantTimeEqual(parts[2], expected);
  }

  return constantTimeEqual(sha256Hex(trimmed), record.passTokenHash);
}

function toPublicPass(record: StoredRegistrationRecord, accessToken: string): PublicPassRecord {
  return {
    passId: record.passId,
    parentName: record.parentName,
    studentName: record.studentName,
    phoneNumber: record.phoneNumber,
    address: record.address,
    email: record.email,
    dishNote: record.dishNote,
    photoUrl: `/api/passes/${encodeURIComponent(record.passId)}/photo?token=${encodeURIComponent(accessToken)}`,
    registeredAt: record.registeredAt,
    checkedIn: record.checkedIn,
    checkedInAt: record.checkedInAt,
    parentEmailSent: record.parentEmailSent,
  };
}

function toOrganizerRecord(record: StoredRegistrationRecord): OrganizerRegistrationRecord {
  const { passTokenHash: _hash, photoFileName: _file, ...rest } = record;
  return {
    ...rest,
    photoUrl: `/api/admin/registrations/${encodeURIComponent(record.passId)}/photo`,
  };
}

async function buildExcelWorkbook(records: StoredRegistrationRecord[]): Promise<Buffer> {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = EVENT_DEFAULTS.hostelName;
  workbook.created = new Date();
  workbook.modified = new Date();

  const sheet = workbook.addWorksheet('Registrations', {
    views: [{ state: 'frozen', ySplit: 3 }],
  });

  sheet.mergeCells('A1:J1');
  const titleCell = sheet.getCell('A1');
  titleCell.value = 'Sri Satya Sai Anandam Hostel — Parents Food Competition Registrations';
  titleCell.font = { name: 'Calibri', size: 15, bold: true, color: { argb: 'FFFFF8EC' } };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF7A1F2B' } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  sheet.getRow(1).height = 32;

  sheet.mergeCells('A2:J2');
  const metaCell = sheet.getCell('A2');
  metaCell.value = `Total Entries: ${records.length}   |   Updated: ${formatRegistrationDate(new Date().toISOString())}`;
  metaCell.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF665345' } };
  metaCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF7F0E3' } };
  metaCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  sheet.getRow(2).height = 22;

  const headerRow = sheet.getRow(3);
  SPREADSHEET_HEADERS.forEach((label, idx) => {
    const cell = headerRow.getCell(idx + 1);
    cell.value = label;
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF241911' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEDCB9' } };
    cell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFC6963D' } },
      bottom: { style: 'medium', color: { argb: 'FF7A1F2B' } },
      left: { style: 'thin', color: { argb: 'FFE6DAC4' } },
      right: { style: 'thin', color: { argb: 'FFE6DAC4' } },
    };
  });
  headerRow.height = 26;

  records.forEach((rec, index) => {
    const row = sheet.addRow(registrationToSpreadsheetRow(toOrganizerRecord(rec)));
    row.height = 22;
    const isEven = index % 2 === 1;
    row.eachCell((cell) => {
      cell.font = { name: 'Calibri', size: 10.5, color: { argb: 'FF241911' } };
      cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
      if (isEven) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFCF7' } };
      }
      cell.border = { bottom: { style: 'thin', color: { argb: 'FFE6DAC4' } } };
    });
  });

  [18, 24, 24, 18, 28, 36, 22, 22, 18, 18].forEach((width, idx) => {
    sheet.getColumn(idx + 1).width = width;
  });

  sheet.autoFilter = {
    from: { row: 3, column: 1 },
    to: { row: Math.max(3, records.length + 3), column: 10 },
  };

  return Buffer.from(await workbook.xlsx.writeBuffer());
}

function isSmtpConfigured(): boolean {
  return Boolean(
    process.env.SMTP_HOST?.trim() && process.env.SMTP_USER?.trim() && process.env.SMTP_PASS?.trim(),
  );
}

async function sendSmtpEmailsIfConfigured(
  record: StoredRegistrationRecord,
  passToken: string,
  totalCount: number,
  originUrl: string,
): Promise<{ parentSent: boolean; organizerNotified: boolean }> {
  if (!isSmtpConfigured()) return { parentSent: false, organizerNotified: false };

  try {
    const port = Number(process.env.SMTP_PORT || 587);
    const transporter = nodemailer.createTransport({
      host: process.env.SMTP_HOST!.trim(),
      port,
      secure: port === 465,
      auth: { user: process.env.SMTP_USER!.trim(), pass: process.env.SMTP_PASS!.trim() },
    });
    const fromAddress = process.env.SMTP_FROM?.trim() || process.env.SMTP_USER!.trim();
    const passLink = `${originUrl}/?view=pass&passId=${encodeURIComponent(record.passId)}&token=${encodeURIComponent(passToken)}`;
    const orgRecord = toOrganizerRecord(record);

    let parentSent = false;
    let organizerNotified = false;

    try {
      const parentEmail = buildParentPassEmailContent(orgRecord, passLink);
      await transporter.sendMail({
        from: fromAddress,
        to: record.email,
        subject: parentEmail.subject,
        text: parentEmail.textBody,
        html: parentEmail.htmlBody,
      });
      parentSent = true;
    } catch (err) {
      console.error('SMTP parent email error:', err);
    }

    try {
      const notifyEmail = buildOrganizerNotificationEmailContent(orgRecord, totalCount);
      await transporter.sendMail({
        from: fromAddress,
        to: ORGANIZER_EMAIL,
        subject: notifyEmail.subject,
        text: notifyEmail.textBody,
        html: notifyEmail.htmlBody,
      });
      organizerNotified = true;
    } catch (err) {
      console.error('SMTP organizer notification error:', err);
    }

    return { parentSent, organizerNotified };
  } catch (err) {
    console.error('SMTP setup error:', err);
    return { parentSent: false, organizerNotified: false };
  }
}

const tokenCache = new Map<string, { email: string; expiresAt: number }>();

interface AuthedRequest extends Request {
  organizerEmail?: string;
}

async function verifyGoogleBearerToken(token: string): Promise<string | null> {
  const hash = sha256Hex(token);
  const cached = tokenCache.get(hash);
  if (cached && cached.expiresAt > Date.now()) return cached.email;

  try {
    const res = await fetch('https://www.googleapis.com/oauth2/v3/userinfo', {
      headers: { Authorization: `Bearer ${token}` },
    });
    if (!res.ok) return null;
    const data = (await res.json()) as { email?: string; email_verified?: boolean };
    if (!data.email || data.email_verified === false) return null;
    const normalized = data.email.trim().toLowerCase();
    tokenCache.set(hash, { email: normalized, expiresAt: Date.now() + 60_000 });
    return normalized;
  } catch {
    return null;
  }
}

function getBearerToken(req: Request): string | null {
  const header = req.headers.authorization;
  if (!header || !header.startsWith('Bearer ')) return null;
  return header.slice('Bearer '.length).trim() || null;
}

async function requireOrganizerAuth(req: AuthedRequest, res: Response, next: NextFunction) {
  const token = getBearerToken(req);
  if (!token) {
    res.status(401).json({ error: 'Organizer Google sign-in required.' });
    return;
  }
  const email = await verifyGoogleBearerToken(token);
  if (!email) {
    res.status(401).json({ error: 'Your Google session expired. Please sign in again.' });
    return;
  }
  if (email !== ORGANIZER_EMAIL) {
    res.status(403).json({
      error: `Signed in as ${email}. Only the configured organizer account (${ORGANIZER_EMAIL}) can view all registrations.`,
    });
    return;
  }
  req.organizerEmail = email;
  next();
}

const lookupAttempts = new Map<string, number[]>();
function checkLookupRateLimit(ip: string): boolean {
  const now = Date.now();
  const windowMs = 10 * 60 * 1000;
  const existing = (lookupAttempts.get(ip) ?? []).filter((t) => now - t < windowMs);
  if (existing.length >= 25) return false;
  existing.push(now);
  lookupAttempts.set(ip, existing);
  return true;
}

function getRequestOrigin(req: Request): string {
  const appUrl = process.env.APP_URL?.trim();
  if (appUrl && /^https?:\/\//i.test(appUrl) && !appUrl.includes('MY_APP_URL')) {
    return appUrl.replace(/\/+$/, '');
  }
  const proto = (req.headers['x-forwarded-proto'] as string) || req.protocol || 'http';
  const host = (req.headers['x-forwarded-host'] as string) || req.headers.host || 'localhost:3000';
  return `${proto}://${host}`;
}

function getLogoUrl(settings: StoredSettings): string {
  return settings.logoVersion
    ? `/api/logo?v=${encodeURIComponent(settings.logoVersion)}`
    : EVENT_DEFAULTS.defaultLogoPath;
}

function readPassToken(req: Request): string | null {
  return (
    (req.headers['x-pass-token'] as string | undefined) ||
    (req.query.token as string | undefined) ||
    null
  );
}

type AsyncHandler = (req: Request, res: Response, next: NextFunction) => Promise<void>;
const wrap =
  (handler: AsyncHandler) =>
  (req: Request, res: Response, next: NextFunction): void => {
    handler(req, res, next).catch(next);
  };

export function createApiApp() {
  const app = express();
  app.disable('x-powered-by');
  app.set('trust proxy', 1);
  app.use(express.json({ limit: '4mb' }));

  app.get('/api/health', (_req, res) => {
    res.json({ ok: true });
  });

  app.get(
    '/api/meta',
    wrap(async (_req, res) => {
      const [settings, total] = await Promise.all([loadSettings(), countRegistrations()]);
      res.json({
        hostelName: EVENT_DEFAULTS.hostelName,
        schoolName: EVENT_DEFAULTS.schoolName,
        eventTitle: EVENT_DEFAULTS.eventTitle,
        passBannerTitle: EVENT_DEFAULTS.passBannerTitle,
        organizerEmail: ORGANIZER_EMAIL,
        eventDateLabel: settings.eventDateLabel,
        venueLabel: settings.venueLabel,
        reportingTimeLabel: settings.reportingTimeLabel,
        sheetId: null,
        sheetUrl: null,
        sheetTitle: null,
        logoUrl: getLogoUrl(settings),
        smtpConfigured: isSmtpConfigured(),
        totalRegistered: total,
      });
    }),
  );

  app.get(
    '/api/logo',
    wrap(async (_req, res) => {
      const logo = await getLogo();
      if (!logo) {
        res.redirect(EVENT_DEFAULTS.defaultLogoPath);
        return;
      }
      res.setHeader('Content-Type', logo.mime);
      res.setHeader('Cache-Control', 'public, max-age=86400');
      res.send(logo.data);
    }),
  );

  app.post(
    '/api/register',
    wrap(async (req, res) => {
      const body = req.body ?? {};
      const input = {
        parentName: String(body.parentName ?? ''),
        studentName: String(body.studentName ?? ''),
        phoneNumber: String(body.phoneNumber ?? ''),
        address: String(body.address ?? ''),
        email: String(body.email ?? ''),
        photoDataUrl: String(body.photoDataUrl ?? ''),
        dishNote: body.dishNote ? String(body.dishNote) : '',
      };

      const validation = validateRegistrationInput(input);
      if (!validation.ok) {
        res.status(400).json({ error: 'Please fix the highlighted fields.', errors: validation.errors });
        return;
      }

      const parsedPhoto = parseImageDataUrl(input.photoDataUrl);
      if (!parsedPhoto) {
        res.status(400).json({
          error: 'Invalid photo format.',
          errors: { photoDataUrl: 'Please upload a JPG, PNG, or WebP image.' },
        });
        return;
      }

      const normalizedPhone = normalizePhoneNumber(input.phoneNumber);
      const duplicateMessage = (passId: string) =>
        `A registration for ${input.studentName.trim()} with this phone number already exists. Use "My Pass" with Pass ID ${passId} and your phone number to view or download it.`;

      const duplicate = await findDuplicate(normalizedPhone, input.studentName);
      if (duplicate) {
        res.status(409).json({ error: duplicateMessage(duplicate.passId) });
        return;
      }

      const seq = await nextSequence();
      const passId = generatePassId(seq, new Date().getFullYear());
      const passToken = crypto.randomBytes(32).toString('hex');

      let record: StoredRegistrationRecord;
      try {
        record = await insertRegistration({
          passId,
          seq,
          parentName: input.parentName.trim(),
          studentName: input.studentName.trim(),
          phoneNumber: normalizedPhone,
          address: input.address.trim(),
          email: input.email.trim().toLowerCase(),
          dishNote: input.dishNote.trim(),
          photoMime: parsedPhoto.mime,
          photoData: Buffer.from(parsedPhoto.base64, 'base64'),
          passTokenHash: sha256Hex(passToken),
        });
      } catch (err) {
        if (err instanceof DuplicateRegistrationError) {
          const existing = await findDuplicate(normalizedPhone, input.studentName);
          res.status(409).json({ error: duplicateMessage(existing?.passId ?? '') });
          return;
        }
        throw err;
      }

      const total = await countRegistrations();
      const emailResult = await sendSmtpEmailsIfConfigured(record, passToken, total, getRequestOrigin(req));
      if (emailResult.parentSent) {
        await markStatus([record.passId], 'parentEmailSent');
        record.parentEmailSent = true;
      }
      if (emailResult.organizerNotified) {
        await markStatus([record.passId], 'organizerNotified');
      }

      res.status(201).json({
        pass: toPublicPass(record, passToken),
        passToken,
        smtpSent: emailResult.parentSent,
      });
    }),
  );

  app.post(
    '/api/passes/lookup',
    wrap(async (req, res) => {
      if (!checkLookupRateLimit(req.ip || 'unknown')) {
        res.status(429).json({ error: 'Too many attempts. Please wait a few minutes and try again.' });
        return;
      }

      const passIdInput = String(req.body?.passId ?? '').trim().toUpperCase();
      const phoneInput = normalizePhoneNumber(String(req.body?.phoneNumber ?? ''));
      if (!passIdInput || phoneInput.length < 10) {
        res.status(400).json({ error: 'Please enter both your Pass ID and registered 10-digit phone number.' });
        return;
      }

      const found = await findRegistration(passIdInput);
      if (!found || !constantTimeEqual(normalizePhoneNumber(found.phoneNumber), phoneInput)) {
        res.status(404).json({ error: 'No matching pass found. Please check your Pass ID and registered phone number.' });
        return;
      }

      const ephemeralToken = signEphemeralPassToken(found.passId);
      res.json({ pass: toPublicPass(found, ephemeralToken), passToken: ephemeralToken });
    }),
  );

  app.get(
    '/api/passes/:passId',
    wrap(async (req, res) => {
      const token = readPassToken(req);
      const found = await findRegistration(String(req.params.passId ?? '').trim());
      if (!found || !verifyPassAccessToken(found, token)) {
        res.status(403).json({ error: 'Access denied. Valid private pass link required.' });
        return;
      }
      res.json({ pass: toPublicPass(found, token!) });
    }),
  );

  app.get(
    '/api/passes/:passId/photo',
    wrap(async (req, res) => {
      const passId = String(req.params.passId ?? '').trim();
      const found = await findRegistration(passId);
      if (!found || !verifyPassAccessToken(found, readPassToken(req))) {
        res.status(403).json({ error: 'Access denied.' });
        return;
      }
      const photo = await getRegistrationPhoto(passId);
      if (!photo) {
        res.status(404).json({ error: 'Photo not found.' });
        return;
      }
      res.setHeader('Content-Type', photo.mime);
      res.setHeader('Cache-Control', 'private, max-age=300');
      res.send(photo.data);
    }),
  );

  // -------- Organizer Admin Routes (Google Bearer Token verified) --------

  app.get(
    '/api/admin/registrations',
    requireOrganizerAuth,
    wrap(async (req: AuthedRequest, res) => {
      const [records, settings] = await Promise.all([listRegistrations(), loadSettings()]);
      res.json({
        organizerEmail: req.organizerEmail,
        registrations: records.map(toOrganizerRecord),
        settings: {
          sheetId: settings.sheetId,
          sheetUrl: settings.sheetUrl,
          sheetTitle: settings.sheetTitle,
          eventDateLabel: settings.eventDateLabel,
          venueLabel: settings.venueLabel,
          reportingTimeLabel: settings.reportingTimeLabel,
          logoUrl: getLogoUrl(settings),
          smtpConfigured: isSmtpConfigured(),
        },
      });
    }),
  );

  app.get(
    '/api/admin/registrations/:passId/photo',
    requireOrganizerAuth,
    wrap(async (req, res) => {
      const photo = await getRegistrationPhoto(String(req.params.passId ?? '').trim());
      if (!photo) {
        res.status(404).json({ error: 'Photo not found.' });
        return;
      }
      res.setHeader('Content-Type', photo.mime);
      res.setHeader('Cache-Control', 'private, max-age=300');
      res.send(photo.data);
    }),
  );

  app.get(
    '/api/admin/pass-link/:passId',
    requireOrganizerAuth,
    wrap(async (req, res) => {
      const found = await findRegistration(String(req.params.passId ?? '').trim());
      if (!found) {
        res.status(404).json({ error: 'Registration not found.' });
        return;
      }
      const token = signEphemeralPassToken(found.passId, 60 * 60 * 24 * 60);
      const link = `${getRequestOrigin(req)}/?view=pass&passId=${encodeURIComponent(found.passId)}&token=${encodeURIComponent(token)}`;
      res.json({ passLink: link });
    }),
  );

  app.get(
    '/api/admin/excel',
    requireOrganizerAuth,
    wrap(async (_req, res) => {
      const buffer = await buildExcelWorkbook(await listRegistrations());
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.setHeader(
        'Content-Disposition',
        'attachment; filename="Sri-Satya-Sai-Anandam-Food-Competition-Registrations.xlsx"',
      );
      res.send(buffer);
    }),
  );

  app.patch(
    '/api/admin/registrations/:passId/checkin',
    requireOrganizerAuth,
    wrap(async (req, res) => {
      const updated = await setCheckedIn(String(req.params.passId ?? '').trim(), Boolean(req.body?.checkedIn));
      if (!updated) {
        res.status(404).json({ error: 'Registration not found.' });
        return;
      }
      res.json({ registration: toOrganizerRecord(updated) });
    }),
  );

  app.post(
    '/api/admin/registrations/mark-status',
    requireOrganizerAuth,
    wrap(async (req, res) => {
      const passIds = Array.isArray(req.body?.passIds)
        ? (req.body.passIds as unknown[]).map((id) => String(id)).slice(0, 1000)
        : [];
      const field = String(req.body?.field ?? '');
      if (!isStatusField(field)) {
        res.status(400).json({ error: 'Invalid status field.' });
        return;
      }
      const updated = await markStatus(passIds, field);
      const records = await listRegistrations();
      res.json({ updated, registrations: records.map(toOrganizerRecord) });
    }),
  );

  app.post(
    '/api/admin/settings',
    requireOrganizerAuth,
    wrap(async (req, res) => {
      const current = await loadSettings();
      if (typeof req.body?.sheetIdInput === 'string') {
        const trimmed = req.body.sheetIdInput.trim();
        if (!trimmed) {
          current.sheetId = null;
          current.sheetUrl = null;
          current.sheetTitle = null;
        } else {
          const extracted = extractSpreadsheetId(trimmed);
          if (!extracted) {
            res.status(400).json({ error: 'Please paste a valid Google Sheet URL or spreadsheet ID.' });
            return;
          }
          current.sheetId = extracted;
          current.sheetUrl = `https://docs.google.com/spreadsheets/d/${extracted}/edit`;
          if (typeof req.body?.sheetTitle === 'string' && req.body.sheetTitle.trim()) {
            current.sheetTitle = req.body.sheetTitle.trim().slice(0, 120);
          }
        }
      }
      if (typeof req.body?.eventDateLabel === 'string' && req.body.eventDateLabel.trim()) {
        current.eventDateLabel = req.body.eventDateLabel.trim().slice(0, 80);
      }
      if (typeof req.body?.venueLabel === 'string' && req.body.venueLabel.trim()) {
        current.venueLabel = req.body.venueLabel.trim().slice(0, 100);
      }
      if (typeof req.body?.reportingTimeLabel === 'string' && req.body.reportingTimeLabel.trim()) {
        current.reportingTimeLabel = req.body.reportingTimeLabel.trim().slice(0, 80);
      }
      await saveSettings(current);
      res.json({
        settings: { ...current, logoUrl: getLogoUrl(current), smtpConfigured: isSmtpConfigured() },
      });
    }),
  );

  app.post(
    '/api/admin/logo',
    requireOrganizerAuth,
    wrap(async (req, res) => {
      const dataUrl = String(req.body?.logoDataUrl ?? '');
      if (!dataUrl) {
        await saveLogo(null);
        res.json({ logoUrl: EVENT_DEFAULTS.defaultLogoPath });
        return;
      }
      const parsed = parseImageDataUrl(dataUrl);
      if (!parsed || estimateDataUrlBytes(dataUrl) > 1024 * 1024) {
        res.status(400).json({ error: 'School logo must be a JPG, PNG, or WebP image under 1 MB.' });
        return;
      }
      const version = await saveLogo({ mime: parsed.mime, data: Buffer.from(parsed.base64, 'base64') });
      res.json({ logoUrl: `/api/logo?v=${encodeURIComponent(version ?? '')}` });
    }),
  );

  app.delete(
    '/api/admin/registrations/:passId',
    requireOrganizerAuth,
    wrap(async (req, res) => {
      const deletedPassId = await deleteRegistration(String(req.params.passId ?? '').trim());
      if (!deletedPassId) {
        res.status(404).json({ error: 'Registration not found.' });
        return;
      }
      res.json({ deletedPassId, total: await countRegistrations() });
    }),
  );

  app.use('/api', (_req, res) => {
    res.status(404).json({ error: 'Not found.' });
  });

  app.use((err: unknown, _req: Request, res: Response, _next: NextFunction) => {
    console.error('API error:', err);
    if (res.headersSent) return;
    res.status(500).json({ error: 'Something went wrong on the server. Please try again.' });
  });

  return app;
}
