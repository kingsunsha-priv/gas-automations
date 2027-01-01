// =========================================================
// 1. GLOBAL ENTRY POINTS (For Menus & Time-Driven Triggers)
// =========================================================

/**
 * Main entry point: Fetches the latest Badminton Sweden entry confirmation
 * and doubles pair status update emails from Gmail and syncs to Google Sheets.
 */
function syncTournamentEntriesFromGmail() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('A tournament entry sync is already running.');
  }

  try {
    TournamentEntrySync.run();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Runs signup-versus-confirmation verification without fetching Gmail.
 * This can be used as a manual menu action or as a time-driven trigger.
 */
function verifyTournamentRegistrations() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('A tournament registration sync is already running.');
  }

  try {
    TournamentEntrySync.verifyRegistrationEntries();
    CacheService.getScriptCache().remove(PUBLIC_ENTRIES_CACHE_KEY);
  } finally {
    lock.releaseLock();
  }
}

function verifyAndGetPublicRegistrationResults() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('A tournament registration sync is already running.');
  }

  try {
    TournamentEntrySync.verifyRegistrationEntries();
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove(PUBLIC_ENTRIES_CACHE_KEY);
    return {
      verification: TournamentEntrySync.getPublicRegistrationVerificationResults(),
      tournamentEntries: getPublicTournamentEntries(true),
    };
  } finally {
    lock.releaseLock();
  }
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Tournament Registration')
    .addItem('Sync confirmation emails', 'syncTournamentEntriesFromGmail')
    .addItem('Verify signup entries', 'verifyTournamentRegistrations')
    .addToUi();
}

// =========================================================
// 2. NAMESPACED APPLICATION LOGIC
// =========================================================

const TournamentEntrySync = {
  // Configuration
  DEFAULT_LOOKBACK_DAYS: 60,       // Fallback if registration.lookback_days is missing in central config
  INCLUDE_PAST_TOURNAMENTS: false, // Set to true if you also want ended tournaments
  MAX_THREADS: 80,
  GMAIL_BATCH_SIZE: 10,
  SHEET_NAME: 'Tournament Entries',
  SYNC_STATE_SHEET_NAME: 'Email Sync State',
  LEGACY_LAST_EMAIL_SYNC_PROPERTY_KEY: 'ts_last_email_sync_ms_v1',
  VERIFICATION_SHEET_NAME: 'Registration Verification',
  SIGNUP_SPREADSHEET_ID: '1BeMO_yA7hFl6Zoj20DkLPFwFu564JqPYqHWZbq5lhj4',
  SIGNUP_SHEET_NAMES: ['Junior', 'ABCD', 'Elit', 'Veteran'],
  SKIPPED_VERIFICATION_TOURNAMENTS: ['victor swedish open'],
  MSG_META_CACHE_KEY: 'ts_msg_meta_v3',

  get lookbackDays() {
    const raw = App.forModule('registration').get('lookback_days', true);
    const parsed = parseInt(raw, 10);
    return !isNaN(parsed) && parsed > 0 ? parsed : this.DEFAULT_LOOKBACK_DAYS;
  },

  // Lazy-loaded spreadsheet reference
  _spreadsheet: null,
  get spreadsheet() {
    if (!this._spreadsheet) {
      this._spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    }
    return this._spreadsheet;
  },

  isGuid(val) {
    return /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(
      String(val || '').trim()
    );
  },

  getMessageBody(message, bodyCache) {
    if (!bodyCache) return message.getBody();
    if (!bodyCache.has(message)) {
      bodyCache.set(message, message.getBody());
    }
    return bodyCache.get(message);
  },

  createGmailMessage(apiMessage) {
    const payload = apiMessage.payload || {};
    const subjectHeader = (payload.headers || []).find(
      (header) => String(header.name || '').toLowerCase() === 'subject'
    );
    const subject = subjectHeader ? subjectHeader.value : '';
    const date = new Date(Number(apiMessage.internalDate));
    let htmlBody;

    return {
      getId: () => apiMessage.id,
      getDate: () => date,
      getSubject: () => subject,
      getBody: () => {
        if (htmlBody === undefined) {
          htmlBody = this.getHtmlBody(payload);
          if (!htmlBody) {
            throw new Error(`No HTML body found for Gmail message ${apiMessage.id}`);
          }
        }
        return htmlBody;
      },
    };
  },

  getHtmlBody(payload) {
    if (!payload) return '';
    if (payload.mimeType === 'text/html' && payload.body && payload.body.data) {
      return Utilities.newBlob(Utilities.base64DecodeWebSafe(payload.body.data)).getDataAsString('UTF-8');
    }

    const parts = payload.parts || [];
    for (let i = 0; i < parts.length; i++) {
      const html = this.getHtmlBody(parts[i]);
      if (html) return html;
    }
    return '';
  },

  fetchGmailThreadsInBatch(threads) {
    const requestBoundary = `batch_${Utilities.getUuid().replace(/-/g, '')}`;
    const requestParts = threads.map((thread, index) => [
      `--${requestBoundary}`,
      'Content-Type: application/http',
      `Content-ID: <thread-${index}>`,
      '',
      `GET /gmail/v1/users/me/threads/${encodeURIComponent(thread.getId())}?format=full HTTP/1.1`,
      '',
    ].join('\r\n'));
    requestParts.push(`--${requestBoundary}--`);

    const response = UrlFetchApp.fetch('https://www.googleapis.com/batch/gmail/v1', {
      method: 'post',
      contentType: `multipart/mixed; boundary=${requestBoundary}`,
      headers: {
        Authorization: `Bearer ${ScriptApp.getOAuthToken()}`,
      },
      payload: requestParts.join('\r\n'),
      muteHttpExceptions: true,
    });

    const responseCode = response.getResponseCode();
    const responseText = response.getContentText();
    if (responseCode < 200 || responseCode >= 300) {
      throw new Error(`Gmail API batch failed (HTTP ${responseCode}): ${responseText.slice(0, 500)}`);
    }

    const responseHeaders = response.getHeaders();
    const contentTypeKey = Object.keys(responseHeaders).find((key) => key.toLowerCase() === 'content-type');
    const contentType = contentTypeKey ? responseHeaders[contentTypeKey] : '';
    const boundaryMatch = String(contentType).match(/boundary=(?:"([^"]+)"|([^;\s]+))/i);
    if (!boundaryMatch) {
      throw new Error('Gmail API batch response did not include a multipart boundary.');
    }

    const responseBoundary = boundaryMatch[1] || boundaryMatch[2];
    const threadsByIndex = new Array(threads.length);
    const responseParts = responseText.split(`--${responseBoundary}`);
    for (let i = 0; i < responseParts.length; i++) {
      const part = responseParts[i];
      const contentIdMatch = part.match(/Content-ID:\s*<([^>]+)>/i);
      if (!contentIdMatch) continue;

      const indexMatch = contentIdMatch[1].match(/(?:response-)?thread-(\d+)$/i);
      if (!indexMatch) {
        throw new Error(`Unexpected Gmail API batch response ID: ${contentIdMatch[1]}`);
      }

      const index = Number(indexMatch[1]);
      const statusMatch = part.match(/HTTP\/1\.[01]\s+(\d{3})/i);
      const statusCode = statusMatch ? Number(statusMatch[1]) : 0;
      const statusIndex = statusMatch ? statusMatch.index : -1;
      const crlfBodyStart = statusIndex >= 0 ? part.indexOf('\r\n\r\n', statusIndex) : -1;
      const lfBodyStart = statusIndex >= 0 ? part.indexOf('\n\n', statusIndex) : -1;
      const bodyStart = crlfBodyStart >= 0 ? crlfBodyStart + 4 : lfBodyStart + 2;
      const body = bodyStart >= 2 ? part.substring(bodyStart).trim() : '';

      if (statusCode < 200 || statusCode >= 300) {
        throw new Error(`Gmail API thread fetch failed (HTTP ${statusCode}): ${body.slice(0, 500)}`);
      }
      if (index >= threadsByIndex.length || !body) {
        throw new Error(`Invalid Gmail API batch response for thread index ${index}.`);
      }

      try {
        threadsByIndex[index] = JSON.parse(body);
      } catch (ex) {
        throw new Error(`Could not parse Gmail API response for thread index ${index}: ${ex.message}`);
      }
    }

    return threadsByIndex.map((threadData, index) => {
      if (!threadData || !Array.isArray(threadData.messages)) {
        throw new Error(`Gmail API batch response is missing thread index ${index}.`);
      }
      return threadData.messages.map((message) => this.createGmailMessage(message));
    });
  },

  fetchGmailThreadsInBatches(threads) {
    const messagesByThread = [];
    for (let start = 0; start < threads.length; start += this.GMAIL_BATCH_SIZE) {
      const batch = threads.slice(start, start + this.GMAIL_BATCH_SIZE);
      messagesByThread.push.apply(messagesByThread, this.fetchGmailThreadsInBatch(batch));
    }
    return messagesByThread;
  },

  /**
   * Orchestrates Gmail fetching, full snapshot parsing, doubles status patching,
   * and Google Sheet updates.
   */
  run() {
     const runStartedAt = Date.now();
     const gmailStartedAt = Date.now();
    const messageBodyCache = new WeakMap();
    const fetchResult = this.fetchMessagesByTournament(messageBodyCache);
    const groupedMessages = fetchResult.groupedMessages;
     Logger.log(`[perf] Gmail search/grouping: ${Date.now() - gmailStartedAt} ms`);

    if (groupedMessages.size === 0) {
      Logger.log('No matching Badminton Sweden confirmation or doubles status emails found.');
      if (!this.spreadsheet.getSheetByName(this.SHEET_NAME)) {
        this.verifyRegistrationEntries();
        CacheService.getScriptCache().remove(PUBLIC_ENTRIES_CACHE_KEY);
        this.saveEmailSyncCursor(fetchResult);
        Logger.log(`[perf] Total sync: ${Date.now() - runStartedAt} ms`);
        return;
      }
    }

    const headers = [
      'Tournament ID',
      'Tournament Name',
      'Tournament Date',
      'Withdrawn',
      'Class',
      'Player 1',
      'License 1',
      'Country 1',
      'Gender 1',
      'Player 2',
      'License 2',
      'Country 2',
      'Gender 2',
      'Request Status',
      'Removed On',
      'Withdrawal Reason',
      'Total Tournament Cost',
      'Email Timestamp',
    ];

    const sheetReadStartedAt = Date.now();
    const sheet = this.getOrCreateSheet(this.SHEET_NAME, headers);
    const existingData = sheet.getDataRange().getValues();
    const existingTimestamps = this.getExistingTimestampMap(existingData, 0, headers.length - 1);
    Logger.log(`[perf] Sheet read/setup: ${Date.now() - sheetReadStartedAt} ms`);

    const planningStartedAt = Date.now();
    // Force a clean rewrite if any legacy non-GUID rows exist
    const hasInvalidIdRows = existingData
      .slice(1)
      .some((row) => row[0] && !this.isGuid(row[0]));
    const hasPastTournamentRows = existingData
      .slice(1)
      .some((row) => this.isPastTournamentDate(row[2]));

    const tournamentsToProcess = [];

    groupedMessages.forEach((group, tournamentId) => {
      const savedTime = existingTimestamps.get(tournamentId) || 0;
      const latestSnapshot = group.latestSnapshot;

      // Only consider doubles updates that are newer than the latest full snapshot
      const relevantDoublesUpdates = group.doublesUpdates
        .filter((u) => !latestSnapshot || u.date.getTime() > latestSnapshot.date.getTime())
        .sort((a, b) => a.date.getTime() - b.date.getTime());

      // Determine the newest timestamp across snapshot and doubles updates for this tournament
      let newestEmailTime = latestSnapshot ? latestSnapshot.date.getTime() : 0;
      relevantDoublesUpdates.forEach((u) => {
        if (u.date.getTime() > newestEmailTime) {
          newestEmailTime = u.date.getTime();
        }
      });

      // Skip if nothing newer than what is already stored in the sheet
      if (!hasInvalidIdRows && newestEmailTime <= savedTime + 1000) {
        return;
      }

      tournamentsToProcess.push({
        tournamentId,
        latestSnapshot,
        relevantDoublesUpdates,
        newestEmailDate: new Date(newestEmailTime),
      });
    });

    if (tournamentsToProcess.length === 0 && !hasPastTournamentRows) {
      Logger.log('Tournament Entries sheet is already up to date.');
      this.verifyRegistrationEntries();
      CacheService.getScriptCache().remove(PUBLIC_ENTRIES_CACHE_KEY);
      this.saveEmailSyncCursor(fetchResult);
      Logger.log(`[perf] Change detection: ${Date.now() - planningStartedAt} ms`);
      Logger.log(`[perf] Total sync: ${Date.now() - runStartedAt} ms`);
      return;
    }

    Logger.log(`[perf] Change detection: ${Date.now() - planningStartedAt} ms`);
    const sheetSyncStartedAt = Date.now();
    this.syncEntriesSheet(sheet, headers, existingData, tournamentsToProcess, messageBodyCache);
    this.verifyRegistrationEntries();
    this.saveEmailSyncCursor(fetchResult);
    CacheService.getScriptCache().remove(PUBLIC_ENTRIES_CACHE_KEY);
    Logger.log(`[perf] Parse/sheet sync: ${Date.now() - sheetSyncStartedAt} ms`);
    Logger.log(`[perf] Total sync: ${Date.now() - runStartedAt} ms`);
  },

  /**
   * Searches recent Gmail for both:
   *  1) Full group entry confirmations ("bekräftelse av anmälan till")
   *  2) Doubles pair status updates ("Status update for one of your doubles pairs")
   * Uses a sheet-backed email timestamp after the initial lookback, then groups new messages by Tournament GUID.
   */
  fetchMessagesByTournament(messageBodyCache) {
    const cursorMs = this.getEmailSyncCursorMs();
    const afterSeconds = cursorMs ? Math.max(0, Math.floor(cursorMs / 1000) - 2) : 0;
    const dateQuery = cursorMs ? `after:${afterSeconds}` : `newer_than:${this.lookbackDays}d`;
    const query = `from:notifications@tournamentsoftware.com (subject:"bekräftelse av anmälan till" OR subject:"Status update for one of your doubles pairs") ${dateQuery}`;
    const searchStartedAt = Date.now();
    const threads = GmailApp.search(query, 0, this.MAX_THREADS);
    Logger.log(`[perf] Gmail search: ${Date.now() - searchStartedAt} ms (${threads.length} threads)`);

    const threadsToFetch = cursorMs
      ? threads.filter((thread) => thread.getLastMessageDate().getTime() > cursorMs)
      : threads;
    if (threadsToFetch.length === 0) {
      Logger.log('No new confirmation emails since the previous sync.');
      return {
        groupedMessages: new Map(),
        cursorMs,
        newestEmailTimestampMs: cursorMs || searchStartedAt,
        canAdvanceCursor: threads.length < this.MAX_THREADS,
      };
    }

    const cache = CacheService.getScriptCache();
    const retrievalStartedAt = Date.now();
    let retrievalMethod = 'Gmail API batches';
    let messagesByThread = [];
    if (threadsToFetch.length) {
      try {
        messagesByThread = this.fetchGmailThreadsInBatches(threadsToFetch);
      } catch (ex) {
        retrievalMethod = 'GmailApp fallback';
        Logger.log(`[warn] Gmail API batch failed; using GmailApp retrieval: ${ex.message}`);
        messagesByThread = GmailApp.getMessagesForThreads(threadsToFetch);
      }
    }
    const messageCount = messagesByThread.reduce((count, messages) => count + messages.length, 0);
    Logger.log(`[perf] Gmail retrieval (${retrievalMethod}): ${Date.now() - retrievalStartedAt} ms (${messageCount} messages)`);
    const byTournament = new Map();

    let msgMeta = {};
    try {
      const rawMeta = cache.get(this.MSG_META_CACHE_KEY);
      if (rawMeta) msgMeta = JSON.parse(rawMeta);
    } catch (e) {
      msgMeta = {};
    }
    let metaChanged = false;
    let newestEmailTimestampMs = cursorMs;

    const todayStart = new Date();
    todayStart.setHours(0, 0, 0, 0);
    const todayMs = todayStart.getTime();

    const processingStartedAt = Date.now();
    messagesByThread.forEach((messages) => {
      messages.forEach((msg) => {
        const msgId = msg.getId();
        const msgDate = msg.getDate();
        const msgTimestampMs = msgDate.getTime();
        if (cursorMs && msgTimestampMs <= cursorMs) return;
        newestEmailTimestampMs = Math.max(newestEmailTimestampMs, msgTimestampMs);

        const subject = msg.getSubject() || '';
        const isDoublesUpdate = /status update for one of your doubles pairs/i.test(subject);
        const isConfirmation = /bekräftelse av anmälan till/i.test(subject);
        if (!isDoublesUpdate && !isConfirmation) return;

        let info = msgMeta[msgId];
        if (!info || !this.isGuid(info.tournamentId)) {
          const cleanHtml = this.getMessageBody(msg, messageBodyCache)
            .replace(/data:image\/[^;]+;base64,[A-Za-z0-9+/=]+/gi, '');
          const tournamentId = this.extractTournamentId(cleanHtml, subject);

          const $ = Cheerio.load(cleanHtml);
          const tournamentDate = ($('span.text-label--sub').first().text() || '')
            .replace(/\u00a0/g, ' ')
            .trim();
          const endDate = this.parseEndDate(tournamentDate);

          info = {
            tournamentId,
            endDateMs: endDate ? endDate.getTime() : null,
            type: isDoublesUpdate ? 'doubles_update' : 'snapshot',
          };
          msgMeta[msgId] = info;
          metaChanged = true;
        }

        if (!this.INCLUDE_PAST_TOURNAMENTS && info.endDateMs && info.endDateMs < todayMs) {
          return;
        }

        if (!byTournament.has(info.tournamentId)) {
          byTournament.set(info.tournamentId, {
            latestSnapshot: null,
            doublesUpdates: [],
          });
        }

        const bucket = byTournament.get(info.tournamentId);
        if (info.type === 'doubles_update') {
          bucket.doublesUpdates.push({ date: msgDate, message: msg });
        } else {
          if (!bucket.latestSnapshot || msgDate.getTime() > bucket.latestSnapshot.date.getTime()) {
            bucket.latestSnapshot = { date: msgDate, message: msg };
          }
        }
      });
    });
    Logger.log(`[perf] Gmail message processing/grouping: ${Date.now() - processingStartedAt} ms`);

    if (metaChanged) {
      try {
        cache.put(this.MSG_META_CACHE_KEY, JSON.stringify(msgMeta), 21600);
      } catch (e) {
        // Ignore cache write errors if payload exceeds 100 KB
      }
    }

    return {
      groupedMessages: byTournament,
      cursorMs,
      newestEmailTimestampMs,
      canAdvanceCursor: threads.length < this.MAX_THREADS,
    };
  },

  saveEmailSyncCursor(fetchResult) {
    if (!fetchResult.canAdvanceCursor || fetchResult.newestEmailTimestampMs <= fetchResult.cursorMs) {
      if (!fetchResult.canAdvanceCursor) {
        Logger.log(`Gmail search reached the ${this.MAX_THREADS}-thread limit; keeping the previous email sync cursor.`);
      }
      return;
    }
    const sheet = this.getOrCreateSheet(this.SYNC_STATE_SHEET_NAME, ['State', 'Value']);
    sheet.getRange(2, 1, 1, 2).setValues([
      ['Last successfully processed email', new Date(fetchResult.newestEmailTimestampMs)],
    ]);
    sheet.getRange(2, 2).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    PropertiesService.getScriptProperties().deleteProperty(this.LEGACY_LAST_EMAIL_SYNC_PROPERTY_KEY);
  },

  getEmailSyncCursorMs() {
    const stateSheet = this.spreadsheet.getSheetByName(this.SYNC_STATE_SHEET_NAME);
    if (stateSheet && stateSheet.getLastRow() >= 2) {
      const savedValue = stateSheet.getRange(2, 2).getValue();
      const savedTime = savedValue instanceof Date
        ? savedValue.getTime()
        : new Date(savedValue).getTime();
      if (Number.isFinite(savedTime) && savedTime > 0) return savedTime;
    }

    const legacyValue = Number(
      PropertiesService.getScriptProperties().getProperty(this.LEGACY_LAST_EMAIL_SYNC_PROPERTY_KEY)
    );
    return Number.isFinite(legacyValue) && legacyValue > 0 ? legacyValue : 0;
  },

  /**
   * Extracts the 36-character TournamentSoftware GUID from URL-decoded links across the email.
   */
  extractTournamentId(cleanHtml, subjectFallback) {
    const hrefRegex = /href\s*=\s*["']([^"']+)["']/gi;
    let match;

    while ((match = hrefRegex.exec(cleanHtml)) !== null) {
      let href = match[1];
      try {
        href = decodeURIComponent(href);
      } catch (e) {
        // Keep raw href if URI decoding fails
      }

      if (href.toLowerCase().includes('tournamentsoftware.com')) {
        const guidMatch = href.match(/[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/i);
        if (guidMatch) {
          return guidMatch[0].toUpperCase();
        }
      }
    }

    const $ = Cheerio.load(cleanHtml);
    const cleanName = $('a.mail-media__link')
      .first()
      .text()
      .replace(/\u00a0/g, ' ')
      .replace(/,+\s*$/, '')
      .trim();

    if (cleanName) return cleanName;

    return (subjectFallback || '')
      .replace(/^.*bekräftelse av anmälan till\s*/i, '')
      .replace(/,+\s*$/, '')
      .trim();
  },

  /**
   * Parses a "Status update for one of your doubles pairs" email.
   */
  parseDoublesStatusEmail(message, tournamentId, messageBodyCache) {
    const html = this.getMessageBody(message, messageBodyCache);
    const emailDate = message.getDate();
    const $ = Cheerio.load(html);

    const clean = (str) => (str || '').replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();

    const tournamentName = clean($('a.mail-media__link').first().text());
    const tournamentDate = clean($('span.text-label--sub').first().text());

    // Convert <br> tags to newlines inside the message body paragraph so each line is isolated
    let bodyLines = [];
    $('p').each((i, p) => {
      const pHtml = $(p).html() || '';
      if (/Tournament:/i.test(pHtml) && /Event:/i.test(pHtml) && /Status:/i.test(pHtml)) {
        bodyLines = pHtml
          .split(/<br\s*\/?>/i)
          .map((frag) => clean(Cheerio.load(frag).text()))
          .filter(Boolean);
        return false;
      }
    });

    let parsedTournamentName = tournamentName;
    let klass = '';
    let status = '';
    const pairPlayers = [];
    let inPairSection = false;

    bodyLines.forEach((line) => {
      if (/^Tournament:\s*/i.test(line)) {
        const t = line.replace(/^Tournament:\s*/i, '').trim();
        if (t) parsedTournamentName = t;
      } else if (/^Event:\s*/i.test(line)) {
        klass = line.replace(/^Event:\s*/i, '').trim();
      } else if (/^Status:\s*/i.test(line)) {
        status = line.replace(/^Status:\s*/i, '').trim();
      } else if (/^Pair:\s*$/i.test(line)) {
        inPairSection = true;
      } else if (inPairSection) {
        // Format: "IID02053844 Frans Tegenmark"
        const playerMatch = line.match(/^(IID\d+)\s+(.+)$/i);
        if (playerMatch) {
          pairPlayers.push({
            license: playerMatch[1].toUpperCase(),
            name: this.toLastFirstName(playerMatch[2]),
          });
        }
      }
    });

    return {
      tournamentId,
      tournamentName: parsedTournamentName,
      tournamentDate,
      emailDate,
      klass,
      status,
      player1: pairPlayers[0] || { license: '', name: '' },
      player2: pairPlayers[1] || { license: '', name: '' },
    };
  },

  /**
   * Normalizes "Frans Tegenmark" to "Tegenmark, Frans" to match full snapshot format.
   */
  toLastFirstName(fullName) {
    const cleanName = String(fullName || '').trim();
    if (!cleanName || cleanName.includes(',')) return cleanName;
    const parts = cleanName.split(/\s+/);
    if (parts.length < 2) return cleanName;
    const last = parts.pop();
    return `${last}, ${parts.join(' ')}`;
  },

  /**
   * Parses both confirmed and withdrawn ("Inaktivera") entries from a full confirmation email.
   */
  parseConfirmationEmail(message, tournamentId, messageBodyCache) {
    const html = this.getMessageBody(message, messageBodyCache);
    const emailDate = message.getDate();
    const $ = Cheerio.load(html);

    const clean = (str) => (str || '').replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();

    const splitCellLines = (tdEl) => {
      const rawHtml = $(tdEl).html() || '';
      return rawHtml
        .split(/<br\s*\/?>/i)
        .map((fragment) => clean(Cheerio.load(fragment).text()))
        .filter((text) => text.length > 0);
    };

    const tournamentName = clean($('a.mail-media__link').first().text());
    const tournamentDate = clean($('span.text-label--sub').first().text());
    const endDate = this.parseEndDate(tournamentDate);

    const leafTables = $('table').filter((i, el) => $(el).find('table').length === 0);

    const entries = [];
    const seenEntryKeys = new Set();
    let totalCost = '';

    leafTables.each((tIdx, tableEl) => {
      $(tableEl)
        .find('tr')
        .each((rIdx, tr) => {
          if ($(tr).children('th').length > 0) return;

          const tds = $(tr).children('td');

          if (tds.length === 1) {
            const rowText = clean($(tds[0]).text());
            if (rowText.startsWith('Total entry costs:')) {
              totalCost = rowText.replace('Total entry costs:', '').trim();
            }
            return;
          }

          if (tds.length < 6) return;

          const klass = clean($(tds[0]).text());
          const klassLower = klass.toLowerCase();

          if (!klass || klassLower === 'klass' || klassLower === 'class' || klass.length > 60) {
            return;
          }

          const licenses = splitCellLines(tds[1]);
          const countries = splitCellLines(tds[2]);
          const players = splitCellLines(tds[3]);
          const genders = splitCellLines(tds[4]);
          const col5Text = clean($(tds[5]).text());

          if (!players[0]) return;

          const isWithdrawnRow = tds.length >= 7 && /\d{4}-\d{2}-\d{2}/.test(col5Text);

          const entryObj = isWithdrawnRow
            ? {
                withdrawn: true,
                klass,
                player1: players[0] || '',
                license1: licenses[0] || '',
                country1: countries[0] || '',
                gender1: genders[0] || '',
                player2: players[1] || '',
                license2: licenses[1] || '',
                country2: countries[1] || '',
                gender2: genders[1] || '',
                requestStatus: '',
                removedOn: col5Text,
                reason: clean($(tds[6]).text()),
              }
            : {
                withdrawn: false,
                klass,
                player1: players[0] || '',
                license1: licenses[0] || '',
                country1: countries[0] || '',
                gender1: genders[0] || '',
                player2: players[1] || '',
                license2: licenses[1] || '',
                country2: countries[1] || '',
                gender2: genders[1] || '',
                requestStatus: col5Text,
                removedOn: '',
                reason: '',
              };

          const dedupeKey = [
            entryObj.withdrawn,
            entryObj.klass,
            entryObj.license1,
            entryObj.player1,
            entryObj.license2,
            entryObj.player2,
            entryObj.removedOn,
          ].join('|');

          if (!seenEntryKeys.has(dedupeKey)) {
            seenEntryKeys.add(dedupeKey);
            entries.push(entryObj);
          }
        });
    });

    return {
      tournamentId,
      tournamentName,
      tournamentDate,
      endDate,
      emailDate,
      totalCost,
      entries,
    };
  },

  /**
   * Parses the end Date object from strings like "2026-11-07" or "2026-01-24 till 2026-01-25".
   */
  parseEndDate(dateStr) {
    const matches = (dateStr || '').match(/\d{4}-\d{2}-\d{2}/g);
    if (!matches || matches.length === 0) return null;

    const lastDateStr = matches[matches.length - 1];
    const parts = lastDateStr.split('-').map(Number);
    return new Date(parts[0], parts[1] - 1, parts[2]);
  },

  isPastTournamentDate(dateStr, now) {
    if (this.INCLUDE_PAST_TOURNAMENTS) return false;

    const endDate = this.parseEndDate(dateStr);
    if (!endDate) return false;

    const today = now ? new Date(now) : new Date();
    today.setHours(0, 0, 0, 0);
    return endDate.getTime() < today.getTime();
  },

  /**
   * Applies a parsed doubles status update onto a tournament's rows in memory.
   * Updates Request Status (col 13) and Email Timestamp (col 17) on matching active doubles rows,
   * or appends a new row if no snapshot row exists yet.
   */
  applyDoublesUpdateToRows(tournamentRows, update) {
    const targetClass = String(update.klass || '').trim().toLowerCase();
    const licA = String(update.player1.license || '').trim().toUpperCase();
    const licB = String(update.player2.license || '').trim().toUpperCase();

    let matched = false;

    for (let i = 0; i < tournamentRows.length; i++) {
      const row = tournamentRows[i];
      const isWithdrawn = String(row[3]).toUpperCase() === 'TRUE';
      if (isWithdrawn) continue;

      const rowClass = String(row[4] || '').trim().toLowerCase();
      if (rowClass !== targetClass) continue;

      const rowLic1 = String(row[6] || '').trim().toUpperCase();
      const rowLic2 = String(row[10] || '').trim().toUpperCase();

      const samePair =
        (rowLic1 === licA && rowLic2 === licB) ||
        (rowLic1 === licB && rowLic2 === licA);

      if (samePair) {
        row[13] = update.status;
        if (update.emailDate > row[17]) {
          row[17] = update.emailDate;
        }
        matched = true;
      }
    }

    // Fallback: if no full snapshot email exists for this tournament yet, create the row
    if (!matched && update.klass && (licA || licB)) {
      tournamentRows.push([
        update.tournamentId,
        update.tournamentName,
        update.tournamentDate,
        false,
        update.klass,
        update.player1.name,
        update.player1.license,
        '',
        '',
        update.player2.name,
        update.player2.license,
        '',
        '',
        update.status,
        '',
        '',
        '',
        update.emailDate,
      ]);
    }
  },

  getSheetSortKeys(row) {
    const dateMatch = String(row[2] || '').match(/\d{4}-\d{2}-\d{2}/);
    const dateParts = dateMatch ? dateMatch[0].split('-').map(Number) : null;
    const dateKey = dateParts
      ? new Date(dateParts[0], dateParts[1] - 1, dateParts[2])
      : new Date(0);

    const klass = String(row[4] || '').trim();
    const classMatch = klass.match(/\b(HS|DS|HD|DD|MD)\b/i);
    const classOrder = { HS: 0, DS: 1, HD: 2, DD: 3, MD: 4 };
    const classKey = classMatch ? classOrder[classMatch[1].toUpperCase()] : 5;
    const ageMatch = klass.match(/\bU(\d+)\b/i);
    const ageKey = ageMatch
      ? Number(ageMatch[1])
      : (/\b(senior|adult)\b/i.test(klass) ? 1000 : 1001);

    return [dateKey, classKey, ageKey];
  },

  /**
   * Syncs confirmed, withdrawn, and doubles-status-patched entries into one sheet.
   */
  syncEntriesSheet(sheet, headers, existingData, tournamentsToProcess, messageBodyCache) {
    const tournamentsBeingUpdated = new Set(tournamentsToProcess.map((t) => t.tournamentId));
    const rebuiltRows = [];

    tournamentsToProcess.forEach((item) => {
      let tournamentRows = [];

      if (item.latestSnapshot) {
        // Start from the latest full confirmation email snapshot
        const parsed = this.parseConfirmationEmail(
          item.latestSnapshot.message,
          item.tournamentId,
          messageBodyCache
        );
        tournamentRows = parsed.entries.map((e) => [
          parsed.tournamentId,
          parsed.tournamentName,
          parsed.tournamentDate,
          e.withdrawn,
          e.klass,
          e.player1,
          e.license1,
          e.country1,
          e.gender1,
          e.player2,
          e.license2,
          e.country2,
          e.gender2,
          e.requestStatus,
          e.removedOn,
          e.reason,
          parsed.totalCost,
          parsed.emailDate,
        ]);

        Logger.log(
          `Parsed snapshot "${parsed.tournamentName}" (${parsed.tournamentDate}) -> ${tournamentRows.length} rows`
        );
      } else {
        // No full snapshot in lookback window; preserve existing valid rows for this tournament and patch them
        tournamentRows = existingData
          .slice(1)
          .filter((row) => String(row[0] || '').trim() === item.tournamentId)
          .map((row) => row.slice());
      }

      // Apply any newer doubles pair status updates chronologically
      item.relevantDoublesUpdates.forEach((u) => {
        const parsedUpdate = this.parseDoublesStatusEmail(u.message, item.tournamentId, messageBodyCache);
        this.applyDoublesUpdateToRows(tournamentRows, parsedUpdate);
        Logger.log(
          `Applied doubles update "${parsedUpdate.tournamentName}" [${parsedUpdate.klass}] ${parsedUpdate.player1.name} / ${parsedUpdate.player2.name} -> ${parsedUpdate.status}`
        );
      });

      tournamentRows.forEach((r) => rebuiltRows.push(r));
    });

    // Keep rows for untouched tournaments (dropping any legacy non-GUID fallback rows)
    const retainedRows = existingData.slice(1).filter((row) => {
      const rowId = String(row[0] || '').trim();
      return (
        rowId &&
        this.isGuid(rowId) &&
        !tournamentsBeingUpdated.has(rowId) &&
        !this.isPastTournamentDate(row[2])
      );
    });

    const finalRows = retainedRows.concat(rebuiltRows);

    this.writeBatchToSheet(sheet, headers, finalRows);
    CacheService.getScriptCache().remove(PUBLIC_ENTRIES_CACHE_KEY);
    Logger.log(
      `Synced ${this.SHEET_NAME}: updated ${tournamentsBeingUpdated.size} tournament(s), total ${finalRows.length} rows.`
    );
  },

  normalizeVerificationText(value) {
    return String(value || '')
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[^a-z0-9]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  },

  nameVerificationKeys(value) {
    const fullName = String(value || '')
      .replace(/\([^)]*\)|\[[^\]]*\]/g, ' ')
      .replace(/[,;]\s*[^,;]*\b(?:h?bk)\b[^,;]*$/i, '')
      .replace(/[,;]\s*[^,;]*(?:badminton|förening|forening|klubb|club)[^,;]*$/i, '');
    const commaIndex = fullName.indexOf(',');
    const alternatives = [fullName];
    if (commaIndex >= 0) {
      alternatives.push(fullName.substring(0, commaIndex));
      alternatives.push(`${fullName.substring(commaIndex + 1)} ${fullName.substring(0, commaIndex)}`);
    }

    return Array.from(new Set(alternatives.map((alternative) =>
      this.normalizeVerificationText(alternative)
        .replace(/\b(mbk|hbk|bk|lugi|bhk|hmk|vsk|kfk|h28|tk|aura)\b/g, '')
        .replace(/\s+/g, ' ')
        .trim()
    ).filter(Boolean)));
  },

  nameVerificationKey(value) {
    return this.nameVerificationKeys(value)[0] || '';
  },

  sameVerificationName(left, right) {
    const leftKeys = this.nameVerificationKeys(left);
    const rightKeys = this.nameVerificationKeys(right);
    if (!leftKeys.length || !rightKeys.length) return false;

    return leftKeys.some((leftKey) => rightKeys.some((rightKey) => {
      if (leftKey === rightKey) return true;

      const leftParts = leftKey.split(' ');
      const rightParts = rightKey.split(' ');
      return leftParts.length > 1 &&
        rightParts.length > 1 &&
        leftParts[0] === rightParts[0] &&
        leftParts[leftParts.length - 1] === rightParts[rightParts.length - 1];
    }));
  },

  isOpenPartner(value) {
    const partner = this.normalizeVerificationText(value);
    return /^(open|open partner|oppen|oppen partner|partner onskas|partner sokes|partner wanted|partner required)$/.test(partner);
  },

  isSkippedVerificationTournament(value) {
    const tournamentKey = this.tournamentVerificationKey(value);
    return this.SKIPPED_VERIFICATION_TOURNAMENTS.some((tournament) =>
      tournamentKey.includes(this.tournamentVerificationKey(tournament))
    );
  },

  tournamentVerificationKey(value) {
    const tournamentName = String(value || '').replace(
      /^\s*\d{4}-\d{1,2}-\d{1,2}(?:(?:-{1,2}\d{1,2})|(?:[_\s]*FROM-?\d{1,2}(?:[_\s]*TO(?:-?\d{1,2})?)?))?[_\s-]*/i,
      ''
    );
    return this.normalizeVerificationText(tournamentName)
      .split(' ')
      .filter((token) =>
        token &&
        !/^\d{4}$/.test(token) &&
        !/^u\d+$/.test(token) &&
        !/^n\d+$/.test(token) &&
        token !== 'uttagning'
      )
      .join(' ');
  },

  getSignupTournamentDates(value) {
    const match = String(value || '').match(
      /^\s*(\d{4})-(\d{1,2})-(\d{1,2})(?:[_\s]*FROM-?(\d{1,2}))?(?:[_\s]*TO(?:-?(\d{1,2}))?)?/i
    );
    if (!match) return null;

    const year = Number(match[1]);
    const month = Number(match[2]);
    const startDay = Number(match[3]);
    const startDate = new Date(year, month - 1, startDay);
    if (
      startDate.getFullYear() !== year ||
      startDate.getMonth() !== month - 1 ||
      startDate.getDate() !== startDay
    ) {
      return null;
    }

    const endDay = Number(match[5] || match[4] || startDay);
    if (endDay < 1 || endDay > 31) return null;
    let endDate = new Date(year, month - 1, endDay);
    if (endDate.getTime() < startDate.getTime()) {
      endDate = new Date(year, month, endDay);
    }

    return { startDate, endDate };
  },

  parseSignupTimestamp(value) {
    const match = String(value || '').trim().match(
      /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T]+(\d{1,2})[.:](\d{1,2})[.:](\d{1,2}))?/
    );
    if (!match) return null;

    return new Date(
      Number(match[1]),
      Number(match[2]) - 1,
      Number(match[3]),
      Number(match[4] || 0),
      Number(match[5] || 0),
      Number(match[6] || 0)
    ).getTime();
  },

  isFutureSignupTournament(value, now) {
    const dates = this.getSignupTournamentDates(value);
    if (!dates) return false;

    const today = now ? new Date(now) : new Date();
    today.setHours(0, 0, 0, 0);
    return dates.startDate.getTime() > today.getTime();
  },

  tournamentsMatch(signupTournament, confirmationTournament) {
    const a = this.tournamentVerificationKey(signupTournament).split(' ').filter(Boolean);
    const b = this.tournamentVerificationKey(confirmationTournament).split(' ').filter(Boolean);
    if (!a.length || !b.length) return false;
    if (Math.min(a.length, b.length) < 2) {
      if (a.join(' ') === b.join(' ')) return true;
      const singleToken = a.length === 1 ? a[0] : b[0];
      const otherTokens = a.length === 1 ? b : a;
      return otherTokens.includes(singleToken) &&
        singleToken.length >= 8 &&
        !/^(badminton|tournament|championship|international)$/.test(singleToken);
    }

    const aTokens = new Set(a);
    const bTokens = new Set(b);
    return a.every((token) => bTokens.has(token)) ||
      b.every((token) => aTokens.has(token));
  },

  getVerificationHeaders(sheet) {
    const lastColumn = sheet.getLastColumn();
    const lastRow = sheet.getLastRow();
    if (lastColumn < 1 || lastRow < 1) return null;

    let fallback = null;
    for (let row = 1; row <= Math.min(lastRow, 2); row++) {
      const values = sheet.getRange(row, 1, 1, lastColumn).getDisplayValues()[0];
      const headers = {};
      values.forEach((value, index) => {
        headers[this.normalizeVerificationText(value)] = index;
      });

      if (Object.keys(headers).some((header) => header)) {
        fallback = { row, headers };
      }

      const hasTournament = headers.tavling !== undefined || headers.tournament !== undefined;
      const hasName = headers.namn !== undefined || headers.name !== undefined;
      if (hasTournament && hasName) {
        return { row, headers };
      }
    }

    return fallback;
  },

  columnLetter(index) {
    let number = index + 1;
    let letters = '';
    while (number > 0) {
      const remainder = (number - 1) % 26;
      letters = String.fromCharCode(65 + remainder) + letters;
      number = Math.floor((number - 1) / 26);
    }
    return letters;
  },

  /**
   * Returns Map<sheetName, Map<A1, commentText>> for threaded cell comments in the signup spreadsheet.
   * The Drive Comments API does not expose which Sheets cell a comment belongs to, so the spreadsheet
   * is exported as XLSX and the comment XML (which contains A1 refs) is parsed instead.
   */
  getSignupCellComments() {
    const commentsBySheet = new Map();
    try {
      // DriveApp.getFileById() - referenced so Apps Script requests the Drive scope needed by the export URL.
      const response = UrlFetchApp.fetch(
        `https://docs.google.com/spreadsheets/d/${this.SIGNUP_SPREADSHEET_ID}/export?format=xlsx`,
        {
          headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
          muteHttpExceptions: true,
        }
      );
      if (response.getResponseCode() !== 200) {
        throw new Error(`XLSX export returned HTTP ${response.getResponseCode()}`);
      }

      const files = new Map();
      Utilities.unzip(response.getBlob().setContentType('application/zip'))
        .forEach((blob) => files.set(blob.getName(), blob));

      const readXml = (path) => {
        const blob = files.get(path);
        return blob ? XmlService.parse(blob.getDataAsString('UTF-8')).getRootElement() : null;
      };
      const resolvePath = (baseDir, target) => {
        if (target.startsWith('/')) return target.slice(1);
        const parts = baseDir.split('/').filter(Boolean);
        target.split('/').forEach((part) => {
          if (part === '..') parts.pop();
          else if (part && part !== '.') parts.push(part);
        });
        return parts.join('/');
      };
      const readRelationships = (partPath) => {
        const slash = partPath.lastIndexOf('/');
        const dir = slash >= 0 ? partPath.slice(0, slash) : '';
        const root = readXml(`${dir ? `${dir}/` : ''}_rels/${partPath.slice(slash + 1)}.rels`);
        if (!root) return [];
        return root.getChildren().map((rel) => ({
          id: rel.getAttribute('Id').getValue(),
          type: rel.getAttribute('Type').getValue(),
          target: resolvePath(dir, rel.getAttribute('Target').getValue()),
        }));
      };
      const collectRefElements = (element, result) => {
        if (element.getAttribute('ref')) result.push(element);
        element.getChildren().forEach((child) => collectRefElements(child, result));
        return result;
      };

      const workbook = readXml('xl/workbook.xml');
      if (!workbook) throw new Error('xl/workbook.xml missing from XLSX export');
      const workbookRels = new Map(readRelationships('xl/workbook.xml').map((rel) => [rel.id, rel]));
      const relNs = XmlService.getNamespace(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
      );
      const sheetsElement = workbook.getChild('sheets', workbook.getNamespace());
      if (!sheetsElement) return commentsBySheet;

      sheetsElement.getChildren().forEach((sheetElement) => {
        const relIdAttribute = sheetElement.getAttribute('id', relNs);
        const sheetRel = relIdAttribute && workbookRels.get(relIdAttribute.getValue());
        if (!sheetRel) return;

        const sheetRels = readRelationships(sheetRel.target);
        const threaded = sheetRels.filter((rel) => /threadedcomment/i.test(rel.type));
        const legacy = sheetRels.filter((rel) => /\/comments$/i.test(rel.type));
        const commentParts = threaded.length > 0 ? threaded : legacy;
        if (commentParts.length === 0) return;

        const cellComments = new Map();
        commentParts.forEach((part) => {
          const root = readXml(part.target);
          if (!root) return;
          collectRefElements(root, []).forEach((element) => {
            const ref = element.getAttribute('ref').getValue().replace(/\$/g, '').toUpperCase();
            const text = element.getValue().replace(/\s+/g, ' ').trim();
            if (!text) return;
            const existing = cellComments.get(ref);
            cellComments.set(ref, existing ? `${existing} | ${text}` : text);
          });
        });
        commentsBySheet.set(sheetElement.getAttribute('name').getValue(), cellComments);
      });
    } catch (error) {
      Logger.log(`Could not read signup cell comments; continuing without them. ${error.message}`);
    }
    return commentsBySheet;
  },

  getSignupVerificationRows() {
    const rows = [];
    const tournamentHeader = 'tavling';
    const nameHeader = 'namn';
    const withdrawalHeader = 'avanmalan';
    const signupSpreadsheet = SpreadsheetApp.openById(this.SIGNUP_SPREADSHEET_ID);
    const signupCellComments = this.getSignupCellComments();
    const availableSheets = signupSpreadsheet.getSheets();
    const sheetNames = availableSheets.map((sheet) => sheet.getName());
    const foundSheetNames = [];
    const matchedSheetNames = [];
    let skippedPastTournaments = 0;
    let skippedUnparseableTournaments = 0;
    let skippedUnlistedTournaments = 0;
    let skippedUnsupportedTournaments = 0;

    this.SIGNUP_SHEET_NAMES.forEach((sheetName) => {
      const normalizedSheetName = this.normalizeVerificationText(sheetName);
      const sheet = availableSheets.find((candidate) =>
        this.normalizeVerificationText(candidate.getName()) === normalizedSheetName
      );
      if (!sheet) {
        Logger.log(
          `Signup tab "${sheetName}" was not found. Available tabs: ${sheetNames.join(', ') || '(none)'}.`
        );
        return;
      }

      foundSheetNames.push(sheet.getName());
      const lastRow = sheet.getLastRow();
      if (lastRow < 1) return;

      const headerInfo = this.getVerificationHeaders(sheet);
      if (!headerInfo) return;
      const headers = headerInfo.headers;

      const findHeaderIndex = (headerNames) => {
        for (let i = 0; i < headerNames.length; i++) {
          const index = headers[this.normalizeVerificationText(headerNames[i])];
          if (index !== undefined) return index;
        }
        return undefined;
      };
      const tournamentIndex = findHeaderIndex([tournamentHeader, 'tournament']);
      const nameIndex = findHeaderIndex([nameHeader, 'name']);
      if (tournamentIndex === undefined || nameIndex === undefined) {
        Logger.log(
          `Signup tab "${sheet.getName()}" is missing a recognized tournament/name header. ` +
          `Headers found: ${Object.keys(headers).filter(Boolean).join(', ') || '(none)'}.`
        );
        return;
      }
      matchedSheetNames.push(sheet.getName());
      if (lastRow <= headerInfo.row) return;

      const lastColumn = Math.max(sheet.getLastColumn(), nameIndex + 1);
      const firstDataRow = headerInfo.row + 1;
      const values = sheet
        .getRange(firstDataRow, 1, lastRow - headerInfo.row, lastColumn)
        .getDisplayValues();
      const singlesIndex = findHeaderIndex(['valj singelklass']);
      const doublesIndex = findHeaderIndex([
        'valj dubbelklass hd eller dd',
        'valj dubbelklass',
      ]);
      const mixedIndex = findHeaderIndex([
        'valj mixedklass md',
        'valj mixedklass mx',
        'valj mixedklass',
      ]);
      const partnerIndex = findHeaderIndex(['dubbelpartner']);
      const mixedPartnerIndex = findHeaderIndex(['mixedpartner']);
      const timestampIndex = findHeaderIndex(['tidstampel', 'timestamp']);
      const cellValue = (row, index) => index === undefined ? '' : String(row[index] || '').trim();
      const sheetComments = signupCellComments.get(sheet.getName()) || new Map();
      const cellComment = (sheetRow, index) => index === undefined
        ? ''
        : sheetComments.get(`${this.columnLetter(index)}${sheetRow}`) || '';

      values.forEach((row, rowOffset) => {
        const sheetRow = firstDataRow + rowOffset;
        const tournament = String(row[tournamentIndex] || '').trim();
        const name = String(row[nameIndex] || '').trim();
        if (!tournament || !name) return;

        if (this.normalizeVerificationText(tournament).includes('finns ej med i listan')) {
          skippedUnlistedTournaments++;
          return;
        }
        if (this.isSkippedVerificationTournament(tournament)) {
          skippedUnsupportedTournaments++;
          return;
        }
        if (!this.getSignupTournamentDates(tournament)) {
          skippedUnparseableTournaments++;
          return;
        }
        if (!this.isFutureSignupTournament(tournament)) {
          skippedPastTournaments++;
          return;
        }

        const withdrawalIndex = findHeaderIndex([withdrawalHeader]);
        const withdrawn = withdrawalIndex !== undefined &&
          /^(ja|yes|true|1|avanmald|avanmalen)$/i.test(String(row[withdrawalIndex] || '').trim());

        rows.push({
          sheetName: sheet.getName(),
          tournament,
          name,
          withdrawn,
          singlesClass: cellValue(row, singlesIndex),
          singlesComment: cellComment(sheetRow, singlesIndex),
          doublesClass: cellValue(row, doublesIndex),
          doublesComment: cellComment(sheetRow, doublesIndex),
          doublesPartner: cellValue(row, partnerIndex),
          mixedClass: cellValue(row, mixedIndex),
          mixedComment: cellComment(sheetRow, mixedIndex),
          mixedPartner: cellValue(row, mixedPartnerIndex),
          signupTimestampMs: this.parseSignupTimestamp(cellValue(row, timestampIndex)),
        });
      });
    });

    if (matchedSheetNames.length === 0) {
      throw new Error(
        `No signup tabs with "Tävling" and "Namn" headers found in spreadsheet ${this.SIGNUP_SPREADSHEET_ID}. ` +
        `Scanned tabs: ${sheetNames.join(', ') || '(none)'}.`
      );
    }

    Logger.log(
      `Found ${foundSheetNames.length}/${this.SIGNUP_SHEET_NAMES.length} requested signup tab(s): ` +
      `${foundSheetNames.join(', ') || '(none)'}. Read signup data from ${matchedSheetNames.length} tab(s): ` +
      `${matchedSheetNames.join(', ')}; ` +
      `${rows.length} future form row(s), skipped ${skippedPastTournaments} past/ongoing row(s) ` +
      `${skippedUnlistedTournaments} unlisted-tournament row(s), ${skippedUnsupportedTournaments} ` +
      `unsupported-tournament row(s), and ${skippedUnparseableTournaments} ` +
      `row(s) with unrecognized tournament dates.`
    );
    return rows;
  },

  keepLatestSignupRows(signupRows) {
    const latestByPlayerAndTournament = new Map();

    signupRows.forEach((signup, index) => {
      const dates = this.getSignupTournamentDates(signup.tournament);
      const dateKey = dates
        ? `${dates.startDate.getFullYear()}-${dates.startDate.getMonth() + 1}-${dates.startDate.getDate()}`
        : '';
      const tournamentKey = this.tournamentVerificationKey(signup.tournament);
      const playerKey = this.nameVerificationKeys(signup.name).sort().join('|');
      const key = `${dateKey}|${tournamentKey}|${playerKey}`;
      const timestamp = signup.signupTimestampMs;
      const previous = latestByPlayerAndTournament.get(key);

      if (
        !previous ||
        (timestamp !== null && timestamp !== undefined &&
          (previous.timestamp === null || previous.timestamp === undefined || timestamp >= previous.timestamp)) ||
        ((timestamp === null || timestamp === undefined) &&
          (previous.timestamp === null || previous.timestamp === undefined) &&
          index > previous.index)
      ) {
        latestByPlayerAndTournament.set(key, { signup, timestamp, index });
      }
    });

    return Array.from(latestByPlayerAndTournament.values()).map((entry) => entry.signup);
  },

  getConfirmationVerificationRows() {
    const sheet = this.spreadsheet.getSheetByName(this.SHEET_NAME);
    if (!sheet || sheet.getLastRow() < 2) return [];

    return sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 18)
      .getDisplayValues()
      .filter((row) => row[1])
      .map((row) => ({
        tournament: row[1],
        withdrawn: String(row[3]).toUpperCase() === 'TRUE',
        klass: row[4],
        player1: row[5],
        license1: row[6],
        player2: row[9],
        license2: row[10],
        requestStatus: row[13],
        removedOn: row[14],
      }));
  },

  classGradeMatches(requestedClass, confirmedClass) {
    const requested = this.normalizeVerificationText(requestedClass);
    const confirmed = this.normalizeVerificationText(confirmedClass);
    if (!requested) return true;

    const juniorClassMatch = requested.match(/\bu(\d{1,2})\s*n\s*(\d+)\b/i) ||
      requested.match(/\bu(\d{1,2})n(\d+)\b/i);
    if (juniorClassMatch) {
      const age = juniorClassMatch[1];
      const requestedLevel = Number(juniorClassMatch[2]);
      if (!new RegExp(`\\bu${age}\\b`, 'i').test(confirmed)) return false;

      const confirmedLevelMatch = confirmed.match(/\b(?:niva|level)\s*(\d+)\b|\bn(\d+)\b/i);
      if (!confirmedLevelMatch) return true;

      const confirmedLevel = Number(confirmedLevelMatch[1] || confirmedLevelMatch[2]);
      return requestedLevel === confirmedLevel;
    }

    const requestedMatch = requested.match(/\b([abcde])\b/i);
    if (!requestedMatch) return confirmed.includes(requested);

    return confirmed.match(new RegExp(`\\b${requestedMatch[1]}\\b`, 'i')) !== null;
  },

  findConfirmationEntry(signup, confirmationRows, type) {
    const tournamentRows = confirmationRows.filter((row) =>
      this.tournamentsMatch(signup.tournament, row.tournament)
    );

    let candidates = tournamentRows;
    if (type === 'singles') {
      candidates = tournamentRows.filter((row) => {
        const confirmedClass = this.normalizeVerificationText(row.klass);
        return !/\b(hd|dd|md)\b/.test(confirmedClass);
      });
    } else if (type === 'doubles') {
      candidates = tournamentRows.filter((row) =>
        /\b(hd|dd)\b/.test(this.normalizeVerificationText(row.klass))
      );
    } else if (type === 'mixed') {
      candidates = tournamentRows.filter((row) =>
        /\b(md)\b/.test(this.normalizeVerificationText(row.klass))
      );
    }

    if (type === 'singles') {
      return candidates.find((row) => {
        return this.sameVerificationName(row.player1, signup.name) &&
          this.classGradeMatches(signup.singlesClass, row.klass);
      }) || candidates.find((row) => this.sameVerificationName(row.player1, signup.name));
    }

    const partner = type === 'doubles' ? signup.doublesPartner : signup.mixedPartner;
    if (!partner) return null;

    if (this.isOpenPartner(partner)) {
      const isRequestedOpenPair = (row) => {
        const playerOneMatches = this.sameVerificationName(row.player1, signup.name);
        const playerTwoMatches = this.sameVerificationName(row.player2, signup.name);
        const placeholderPartner =
          (playerOneMatches && this.isOpenPartner(row.player2)) ||
          (playerTwoMatches && this.isOpenPartner(row.player1)) ||
          ((playerOneMatches || playerTwoMatches) && this.isOpenPartner(row.requestStatus));
        return placeholderPartner;
      };
      const requestedClass = type === 'doubles' ? signup.doublesClass : signup.mixedClass;
      return candidates.find((row) =>
        isRequestedOpenPair(row) && this.classGradeMatches(requestedClass, row.klass)
      ) || candidates.find(isRequestedOpenPair) || null;
    }

    return candidates.find((row) => {
      const pairMatches =
        (this.sameVerificationName(row.player1, signup.name) &&
          this.sameVerificationName(row.player2, partner)) ||
        (this.sameVerificationName(row.player1, partner) &&
          this.sameVerificationName(row.player2, signup.name));
      const requestedClass = type === 'doubles' ? signup.doublesClass : signup.mixedClass;
      return pairMatches && this.classGradeMatches(requestedClass, row.klass);
    }) || candidates.find((row) => {
      return (this.sameVerificationName(row.player1, signup.name) &&
        this.sameVerificationName(row.player2, partner)) ||
        (this.sameVerificationName(row.player1, partner) &&
          this.sameVerificationName(row.player2, signup.name));
    }) || null;
  },

  verifyRegistrationEntries() {
    const headers = [
      'Tournament',
      'Signup Sheet',
      'Request Type',
      'Requested Class',
      'Player',
      'Partner',
      'Signup Withdrawn',
      'Confirmation Status',
      'Confirmed Class',
      'Confirmed Entry',
      'Verification Notes',
      'Verified On',
      'Registration Timestamp',
    ];

    const sheet = this.getOrCreateSheet(this.VERIFICATION_SHEET_NAME, headers);
    const allSignupRows = this.getSignupVerificationRows();
    const signupRows = this.keepLatestSignupRows(allSignupRows);
    const confirmationRows = this.getConfirmationVerificationRows();
    const verificationRows = [];
    const seen = new Set();
    Logger.log(
      `Using latest signup per player/tournament; superseded ${allSignupRows.length - signupRows.length} older response(s).`
    );

    signupRows.forEach((signup) => {
      const requests = [];
      if (signup.singlesClass) {
        requests.push({
          type: 'Singles',
          key: 'singles',
          klass: signup.singlesClass,
          partner: '',
          comment: signup.singlesComment,
        });
      }
      if (signup.doublesClass && signup.doublesPartner) {
        requests.push({
          type: 'Doubles',
          key: 'doubles',
          klass: signup.doublesClass,
          partner: signup.doublesPartner,
          comment: signup.doublesComment,
        });
      }
      if (signup.mixedClass && signup.mixedPartner) {
        requests.push({
          type: 'Mixed',
          key: 'mixed',
          klass: signup.mixedClass,
          partner: signup.mixedPartner,
          comment: signup.mixedComment,
        });
      }

      requests.forEach((request) => {
        const key = [
          signup.tournament,
          signup.sheetName,
          signup.name,
          request.type,
          request.partner,
        ].join('|');
        if (seen.has(key)) return;
        seen.add(key);

        const match = this.findConfirmationEntry(signup, confirmationRows, request.key);
        let status = 'Missing';
        let confirmedClass = '';
        let confirmedEntry = '';
        let notes = 'No matching entry found in Badminton Sweden confirmation.';

        if (match) {
          confirmedClass = match.klass;
          confirmedEntry = [match.player1, match.player2].filter(Boolean).join(' / ');
          if (signup.withdrawn || match.withdrawn) {
            status = 'Withdrawn';
            notes = 'The entry is marked withdrawn.';
          } else {
            status = 'Confirmed';
            notes = 'Entry found in the latest confirmation snapshot.';
            if (!this.classGradeMatches(request.klass, match.klass)) {
              status = 'Class mismatch';
              notes = `Requested ${request.klass}, confirmed ${match.klass}.`;
            }
          }
        } else if (request.comment) {
          notes = `${notes} Comment: ${request.comment}`;
        }

        verificationRows.push([
          signup.tournament,
          signup.sheetName,
          request.type,
          request.klass,
          signup.name,
          request.partner,
          signup.withdrawn ? 'TRUE' : 'FALSE',
          status,
          confirmedClass,
          confirmedEntry,
          notes,
          new Date(),
          signup.signupTimestampMs === null || signup.signupTimestampMs === undefined
            ? ''
            : new Date(signup.signupTimestampMs),
        ]);
      });
    });

    verificationRows.sort((a, b) => (
      String(a[0]).localeCompare(String(b[0])) ||
      String(a[4]).localeCompare(String(b[4])) ||
      String(a[2]).localeCompare(String(b[2]))
    ));

    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, Math.max(sheet.getLastColumn(), headers.length)).clearContent();
    }
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);

    if (verificationRows.length > 0) {
      sheet.getRange(2, 1, verificationRows.length, headers.length).setValues(verificationRows);
      sheet.getRange(2, 13, verificationRows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    }

    Logger.log(
      `Verified ${verificationRows.length} signup entry/partner request(s) against ${confirmationRows.length} confirmation row(s).`
    );
  },

  getPublicRegistrationVerificationResults() {
    const sheet = this.spreadsheet.getSheetByName(this.VERIFICATION_SHEET_NAME);
    if (!sheet || sheet.getLastRow() < 2) return { entries: [] };

    const values = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 13)
      .getDisplayValues()
      .filter((row) => row[0]);

    return {
      entries: values.map((row) => ({
        tournament: row[0],
        requestType: row[2],
        requestedClass: row[3],
        player: row[4],
        partner: row[5],
        status: row[7],
        confirmedClass: row[8],
        confirmedEntry: row[9],
        notes: row[10],
        verifiedOn: row[11],
        registrationTimestamp: row[12],
      })),
    };
  },

  getPublicRegistrationTimestamp(confirmationEntry, verificationEntries) {
    const confirmedClass = this.normalizeVerificationText(confirmationEntry.klass);
    const requestType = /\b(md)\b/.test(confirmedClass)
      ? 'Mixed'
      : (/\b(hd|dd)\b/.test(confirmedClass) ? 'Doubles' : 'Singles');
    const typeKey = requestType.toLowerCase();

    const match = verificationEntries.find((verification) => {
      if (verification.requestType !== requestType) return false;

      const signup = {
        tournament: verification.tournament,
        name: verification.player,
        singlesClass: requestType === 'Singles' ? verification.requestedClass : '',
        doublesClass: requestType === 'Doubles' ? verification.requestedClass : '',
        doublesPartner: requestType === 'Doubles' ? verification.partner : '',
        mixedClass: requestType === 'Mixed' ? verification.requestedClass : '',
        mixedPartner: requestType === 'Mixed' ? verification.partner : '',
      };
      return this.findConfirmationEntry(signup, [confirmationEntry], typeKey) !== null;
    });

    return match ? match.registrationTimestamp : '';
  },

  getExistingTimestampMap(sheetValues, idColIndex, timestampColIndex) {
    const map = new Map();
    for (let i = 1; i < sheetValues.length; i++) {
      const id = String(sheetValues[i][idColIndex] || '').trim();
      const rawDate = sheetValues[i][timestampColIndex];
      if (!id || !rawDate) continue;

      const time = rawDate instanceof Date ? rawDate.getTime() : new Date(rawDate).getTime();
      if (!isNaN(time) && (!map.has(id) || time > map.get(id))) {
        map.set(id, time);
      }
    }
    return map;
  },

  getOrCreateSheet(sheetName, headers) {
    let sheet = this.spreadsheet.getSheetByName(sheetName);
    if (!sheet) {
      sheet = this.spreadsheet.insertSheet(sheetName);
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
    return sheet;
  },

  writeBatchToSheet(sheet, headers, rows) {
    const lastRow = sheet.getLastRow();
    const sortKeyCount = 3;
    const outputWidth = headers.length + sortKeyCount;
    const clearCols = Math.max(sheet.getLastColumn(), outputWidth);
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, clearCols).clearContent();
    }

    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');

    if (rows.length > 0) {
      const rowsWithSortKeys = rows.map((row) =>
        row.slice(0, headers.length).concat(this.getSheetSortKeys(row))
      );
      const outputRange = sheet.getRange(2, 1, rows.length, outputWidth);
      outputRange.setValues(rowsWithSortKeys);
      outputRange.sort([
        { column: headers.length + 1, ascending: true },
        { column: 2, ascending: true },
        { column: headers.length + 2, ascending: true },
        { column: headers.length + 3, ascending: true },
        { column: 5, ascending: true },
        { column: 6, ascending: true },
      ]);
      sheet.getRange(2, headers.length + 1, rows.length, sortKeyCount).clearContent();
    }
  },
};

// =========================================================
// 3. WEB APP ENDPOINTS (Cached + Single-Trip Injection)
// =========================================================

const PUBLIC_ENTRIES_CACHE_KEY = 'public_tournament_entries_v3';
const PUBLIC_ENTRIES_CACHE_TTL = 21600; // 6 hours

/**
 * Serves the public registration page with data pre-injected into the HTML template,
 * eliminating the second google.script.run round-trip on page load.
 */
function doGet() {
  const template = HtmlService.createTemplateFromFile('Index');
  const initialPayload = getPublicTournamentEntries(false);
  const initialVerification = TournamentEntrySync.getPublicRegistrationVerificationResults();
  template.initialDataJson = JSON.stringify(initialPayload).replace(/</g, '\\u003c');
  template.initialVerificationJson = JSON.stringify(initialVerification).replace(/</g, '\\u003c');

  return template
    .evaluate()
    .setTitle('Lugi Badminton - Tävlingsanmälningar')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Returns sanitized entry rows from CacheService (fast path) or "Tournament Entries" sheet.
 * @param {boolean=} forceRefresh Bypass cache and reload directly from the sheet.
 */
function getPublicTournamentEntries(forceRefresh) {
  const cache = CacheService.getScriptCache();

  if (!forceRefresh) {
    const cachedJson = cache.get(PUBLIC_ENTRIES_CACHE_KEY);
    if (cachedJson) {
      return JSON.parse(cachedJson);
    }
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(TournamentEntrySync.SHEET_NAME);
  const lastRow = sheet ? sheet.getLastRow() : 0;

  if (!sheet || lastRow <= 1) {
    return { entries: [], lastUpdated: '' };
  }

  const values = sheet.getRange(2, 1, lastRow - 1, 18).getDisplayValues();
  const entries = [];
  const verificationEntries = TournamentEntrySync
    .getPublicRegistrationVerificationResults()
    .entries;
  let latestSync = '';

  // Column indices (0-based):
  // 1: Tournament Name, 2: Tournament Date, 3: Withdrawn, 4: Class,
  // 5: Player 1, 9: Player 2, 13: Request Status, 14: Removed On, 17: Email Timestamp
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (!row[1]) continue;
    if (TournamentEntrySync.isPastTournamentDate(row[2])) continue;

    const emailTs = row[17] || '';
    if (emailTs > latestSync) {
      latestSync = emailTs;
    }

    const publicEntry = {
      tournament: row[1],
      klass: row[4],
      player1: row[5],
      player2: row[9],
      requestStatus: row[13],
      withdrawn: String(row[3]).toUpperCase() === 'TRUE',
    };

    entries.push({
      tournamentName: row[1],
      tournamentDate: row[2],
      withdrawn: publicEntry.withdrawn,
      klass: row[4],
      player1: row[5],
      player2: row[9],
      status: row[13],
      removedOn: row[14],
      registrationTimestamp: TournamentEntrySync
        .getPublicRegistrationTimestamp(publicEntry, verificationEntries),
    });
  }

  const payload = {
    entries,
    lastUpdated: latestSync,
  };

  try {
    cache.put(PUBLIC_ENTRIES_CACHE_KEY, JSON.stringify(payload), PUBLIC_ENTRIES_CACHE_TTL);
  } catch (e) {
    // Ignore cache write errors if payload exceeds 100 KB
  }

  return payload;
}

/**
 * Triggered by the Web App "Synka & verifiera" button.
 * Runs Gmail confirmation sync and signup verification, then returns both results.
 */
function syncAndGetTournamentEntries() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('En synkronisering pågår redan. Vänta några sekunder och försök igen.');
  }

  try {
    TournamentEntrySync.run();
    SpreadsheetApp.flush();
    return {
      verification: TournamentEntrySync.getPublicRegistrationVerificationResults(),
      tournamentEntries: getPublicTournamentEntries(true),
    };
  } finally {
    lock.releaseLock();
  }
}