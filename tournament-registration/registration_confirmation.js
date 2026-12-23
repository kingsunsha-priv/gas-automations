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
    const groupedMessages = this.fetchMessagesByTournament(messageBodyCache);
     Logger.log(`[perf] Gmail search/grouping: ${Date.now() - gmailStartedAt} ms`);

    if (groupedMessages.size === 0) {
      Logger.log('No matching Badminton Sweden confirmation or doubles status emails found.');
      if (!this.spreadsheet.getSheetByName(this.SHEET_NAME)) {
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
      this.writeBatchToSheet(
        sheet,
        headers,
        existingData.slice(1).map((row) => row.slice(0, headers.length))
      );
      CacheService.getScriptCache().remove(PUBLIC_ENTRIES_CACHE_KEY);
      Logger.log(`[perf] Change detection: ${Date.now() - planningStartedAt} ms`);
      Logger.log(`[perf] Total sync: ${Date.now() - runStartedAt} ms`);
      return;
    }

    Logger.log(`[perf] Change detection: ${Date.now() - planningStartedAt} ms`);
    const sheetSyncStartedAt = Date.now();
    this.syncEntriesSheet(sheet, headers, existingData, tournamentsToProcess, messageBodyCache);
    Logger.log(`[perf] Parse/sheet sync: ${Date.now() - sheetSyncStartedAt} ms`);
    Logger.log(`[perf] Total sync: ${Date.now() - runStartedAt} ms`);
  },

  /**
   * Searches recent Gmail for both:
   *  1) Full group entry confirmations ("bekräftelse av anmälan till")
   *  2) Doubles pair status updates ("Status update for one of your doubles pairs")
   * Groups them by Tournament GUID.
   */
  fetchMessagesByTournament(messageBodyCache) {
    const query = `from:notifications@tournamentsoftware.com (subject:"bekräftelse av anmälan till" OR subject:"Status update for one of your doubles pairs") newer_than:${this.lookbackDays}d`;
    const searchStartedAt = Date.now();
    const threads = GmailApp.search(query, 0, this.MAX_THREADS);
    Logger.log(`[perf] Gmail search: ${Date.now() - searchStartedAt} ms (${threads.length} threads)`);

    const cache = CacheService.getScriptCache();
    const retrievalStartedAt = Date.now();
    let retrievalMethod = 'Gmail API batches';
    let messagesByThread = [];
    if (threads.length) {
      try {
        messagesByThread = this.fetchGmailThreadsInBatches(threads);
      } catch (ex) {
        retrievalMethod = 'GmailApp fallback';
        Logger.log(`[warn] Gmail API batch failed; using GmailApp retrieval: ${ex.message}`);
        messagesByThread = GmailApp.getMessagesForThreads(threads);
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

    const todayStart = new Date();
    todayStart.setHours(0, 0, 0, 0);
    const todayMs = todayStart.getTime();

    const processingStartedAt = Date.now();
    messagesByThread.forEach((messages) => {
      messages.forEach((msg) => {
        const msgId = msg.getId();
        const msgDate = msg.getDate();
        const subject = msg.getSubject() || '';
        const isDoublesUpdate = /status update for one of your doubles pairs/i.test(subject);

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

    return byTournament;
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

const PUBLIC_ENTRIES_CACHE_KEY = 'public_tournament_entries_v2';
const PUBLIC_ENTRIES_CACHE_TTL = 21600; // 6 hours

/**
 * Serves the public registration page with data pre-injected into the HTML template,
 * eliminating the second google.script.run round-trip on page load.
 */
function doGet() {
  const template = HtmlService.createTemplateFromFile('Index');
  const initialPayload = getPublicTournamentEntries(false);
  template.initialDataJson = JSON.stringify(initialPayload).replace(/</g, '\\u003c');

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

    entries.push({
      tournamentName: row[1],
      tournamentDate: row[2],
      withdrawn: String(row[3]).toUpperCase() === 'TRUE',
      klass: row[4],
      player1: row[5],
      player2: row[9],
      status: row[13],
      removedOn: row[14],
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
 * Triggered by the Web App "Synka & uppdatera" button.
 * Runs Gmail confirmation sync, rebuilds the cache, and returns fresh rows.
 */
function syncAndGetTournamentEntries() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('En synkronisering pågår redan. Vänta några sekunder och försök igen.');
  }

  try {
    TournamentEntrySync.run();
    SpreadsheetApp.flush();
    return getPublicTournamentEntries(true);
  } finally {
    lock.releaseLock();
  }
}