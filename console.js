(function installTeamsMeetingCaptureAndReplay() {
  // ============================================================================
  // Step 1: Paste into DevTools Console (inside "embedded-page-container" frame
  //         or https://outlook.office.com/calendar/).
  // Step 2: Either open New Event / type an attendee (captures OWA token) OR
  //         Save 1 meeting (captures Create POST if not sent by a worker).
  // Step 3: Test 1 meeting:   await window.sendTeamsBatch({ dryRun: true })
  //         Create 1 real:    await window.sendTeamsBatch({ days: 1 })
  //         Create all days:  await window.sendTeamsBatch()
  // ============================================================================

  if (
    location.hostname.includes('teams.') &&
    document.querySelector('[data-tid="hwc-iframe"], iframe[name="embedded-page-container"]')
  ) {
    console.error(
      '[Teams Capture] Wrong DevTools frame! Switch Console dropdown from "top" to ' +
      '"embedded-page-container (outlook.office.com)" or open https://outlook.office.com/calendar/ directly.'
    );
    return;
  }

  const BATCH_CONFIG = {
    startDate: '2026-12-01<CHANGE>',
    days: 5,
    weekdaysOnly: false,
    dailyScheduleMode: 'interval',
    startTime: '07:00',
    dailyEndTime: '15:00',
    intervalMinutes: 4,
    durationMinutes: 4,
    endTime: '07:04',
    timeZone: "America/Phoenix",
    subject: "Daily 7:00 AM Sync",
    subjectMode: 'numberOnly',
    startNumber: 1,
    resetNumberDaily: true,
    bodyContent: "",
    attendees: ["","",""],
    concurrency: 6,
    delayMs: 0,
  };

  if (!window.__ORIG_FETCH__) {
    window.__ORIG_FETCH__ = window.fetch.bind(window);
  }
  if (!window.__ORIG_XHR_OPEN__) {
    window.__ORIG_XHR_OPEN__ = XMLHttpRequest.prototype.open;
    window.__ORIG_XHR_SEND__ = XMLHttpRequest.prototype.send;
    window.__ORIG_XHR_SET_HEADER__ = XMLHttpRequest.prototype.setRequestHeader;
  }

  window.__POST_HISTORY__ = window.__POST_HISTORY__ || [];
  window.__OWA_AUTH_HEADERS__ = window.__OWA_AUTH_HEADERS__ || {};
  if (
    window.__CAPTURED_MEETING_REQ__ &&
    /findmeetinglocations|findmeetingtimes|getschedule|findrooms/i.test(String(window.__CAPTURED_MEETING_REQ__.url || ''))
  ) {
    delete window.__CAPTURED_MEETING_REQ__;
  }

  function headersToObject(headersInit) {
    const out = {};
    if (!headersInit) return out;
    if (headersInit instanceof Headers) {
      headersInit.forEach((v, k) => {
        out[k.toLowerCase()] = v;
      });
    } else if (Array.isArray(headersInit)) {
      for (const [k, v] of headersInit) {
        out[String(k).toLowerCase()] = String(v);
      }
    } else if (typeof headersInit === 'object') {
      for (const [k, v] of Object.entries(headersInit)) {
        out[String(k).toLowerCase()] = String(v);
      }
    }
    return out;
  }

  function tryParseJson(text) {
    if (typeof text !== 'string') return null;
    const trimmed = text.trim();
    if (!trimmed.startsWith('{') && !trimmed.startsWith('[')) return null;
    try {
      return JSON.parse(trimmed);
    } catch {
      return null;
    }
  }

  function findMsalOwaTokenFromStorage() {
    const storages = [window.sessionStorage, window.localStorage];
    for (const store of storages) {
      try {
        for (let i = 0; i < store.length; i++) {
          const key = store.key(i) || '';
          if (!/accesstoken/i.test(key)) continue;
          const raw = store.getItem(key);
          if (!raw) continue;
          const obj = tryParseJson(raw);
          if (
            obj &&
            obj.secret &&
            /outlook\.office\.com|outlook\.office365\.com/i.test(String(obj.target || key))
          ) {
            return obj.secret;
          }
        }
      } catch {
        // Ignore storage restrictions
      }
    }
    return null;
  }

  function captureAuthFromHeaders(urlStr, headers) {
    if (!headers) return;
    const isOwaApi = /outlook\.office\.com|outlook\.office365\.com|^\//i.test(urlStr);
    if (!isOwaApi) return;

    if (headers.authorization && /^bearer\s+/i.test(headers.authorization)) {
      const hadToken = Boolean(window.__OWA_AUTH_HEADERS__.authorization);
      window.__OWA_AUTH_HEADERS__ = {
        authorization: headers.authorization,
        owaappid: headers.owaappid || window.__OWA_AUTH_HEADERS__.owaappid || '00000002-0000-0ff1-ce00-000000000000',
        prefer: 'IdType="ImmutableId", exchange.behavior="IncludeThirdPartyOnlineMeetingProviders"',
      };
      if (!hadToken) {
        console.log(
          '%c[Teams Capture] OWA Bearer token captured! You can now test: await window.sendTeamsBatch({ days: 1 })',
          'color: #059669; font-weight: bold;'
        );
      }
    }
  }

  const IGNORE_URL_REGEX = /findmeetinglocations|findmeetingtimes|getschedule|findrooms|OneCollector|telemetry|GetPersona|FindPeople|GetSharingMetadata|metrics/i;

  function inspectAndCapture(url, method, headers, bodyText) {
    const urlStr = String(url || '');
    captureAuthFromHeaders(urlStr, headers);

    if (!method || method.toUpperCase() !== 'POST') return;
    if (IGNORE_URL_REGEX.test(urlStr)) return;

    let payloadSource = 'body';
    let parsed = tryParseJson(bodyText);

    if (!parsed && headers['x-owa-urlpostdata']) {
      try {
        const decoded = decodeURIComponent(headers['x-owa-urlpostdata']);
        parsed = tryParseJson(decoded);
        if (parsed) payloadSource = 'x-owa-urlpostdata';
      } catch {
        // Ignore malformed urlpostdata
      }
    }

    const actionHeader = String(headers['action'] || '');
    const isOfficeDomain = urlStr.startsWith('/') || /office\.com|microsoft\.com|outlook\./i.test(urlStr);
    if (isOfficeDomain) {
      const entry = {
        url: urlStr,
        method: method.toUpperCase(),
        actionHeader,
        headers,
        bodyText: typeof bodyText === 'string' ? bodyText : '',
        payloadSource,
        parsedPayload: parsed,
        capturedAt: new Date().toISOString(),
      };
      window.__POST_HISTORY__.push(entry);
      if (window.__POST_HISTORY__.length > 25) window.__POST_HISTORY__.shift();
      console.log('[Teams Capture] POST seen ->', urlStr, actionHeader ? '(action: ' + actionHeader + ')' : '');
    }

    const rawText = parsed ? JSON.stringify(parsed) : String(bodyText || '');
    const isCreateUrl =
      /CreateItem|CreateCalendarItem|CreateCalendarEvent|\/events(\?|$)/i.test(urlStr) ||
      /CreateItem|CreateCalendarItem|CreateCalendarEvent/i.test(actionHeader);
    const hasMeetingFields =
      /"(Subject|Start|StartTime|Attendees|RequiredAttendees|IsOnlineMeeting|OnlineMeetingProvider|CalendarItem)"/i.test(rawText);

    if (isCreateUrl && (parsed || hasMeetingFields)) {
      window.__CAPTURED_MEETING_REQ__ = {
        url: urlStr,
        method: method.toUpperCase(),
        headers,
        bodyText: typeof bodyText === 'string' ? bodyText : '',
        payloadSource,
        parsedPayload: parsed,
        capturedAt: new Date().toISOString(),
      };

      console.log('%c[Teams Capture] Meeting CREATE POST captured!', 'color: #059669; font-weight: bold;');
      console.log('[Teams Capture] URL:', urlStr);
      console.log(
        '%c[Teams Capture] Run  await window.sendTeamsBatch({ dryRun: true })  or  await window.sendTeamsBatch()',
        'color: #4f46e5; font-weight: bold;'
      );
    }
  }

  window.fetch = async function patchedFetch(input, init = {}) {
    try {
      const reqUrl = typeof input === 'string' ? input : input?.url;
      const reqMethod = init.method || (input instanceof Request ? input.method : 'GET');
      const headers = {
        ...(input instanceof Request ? headersToObject(input.headers) : {}),
        ...headersToObject(init.headers),
      };
      let bodyText = typeof init.body === 'string' ? init.body : '';
      if (!bodyText && input instanceof Request && reqMethod.toUpperCase() === 'POST') {
        try {
          bodyText = await input.clone().text();
        } catch {
          bodyText = '';
        }
      }
      inspectAndCapture(reqUrl, reqMethod, headers, bodyText);
    } catch (err) {
      console.warn('[Teams Capture] fetch inspect warning:', err);
    }
    return window.__ORIG_FETCH__(input, init);
  };

  XMLHttpRequest.prototype.open = function patchedOpen(method, url, ...rest) {
    this.__captureMeta = { method, url, headers: {} };
    return window.__ORIG_XHR_OPEN__.call(this, method, url, ...rest);
  };

  XMLHttpRequest.prototype.setRequestHeader = function patchedSetHeader(name, value) {
    if (this.__captureMeta) {
      this.__captureMeta.headers[String(name).toLowerCase()] = String(value);
    }
    return window.__ORIG_XHR_SET_HEADER__.call(this, name, value);
  };

  XMLHttpRequest.prototype.send = function patchedSend(body) {
    try {
      if (this.__captureMeta) {
        const bodyText = typeof body === 'string' ? body : '';
        inspectAndCapture(
          this.__captureMeta.url,
          this.__captureMeta.method,
          this.__captureMeta.headers,
          bodyText
        );
      }
    } catch (err) {
      console.warn('[Teams Capture] XHR inspect warning:', err);
    }
    return window.__ORIG_XHR_SEND__.call(this, body);
  };

  window.showRecentRequests = function showRecentRequests() {
    const urls = performance
      .getEntriesByType('resource')
      .slice(-30)
      .map((e) => e.name)
      .filter((u) => /office\.com|outlook\./i.test(u));
    console.log('[Teams Capture] Recent resource URLs:', urls);
    return urls;
  };

  function toMinutes(hhmm) {
    const [hStr, mStr] = String(hhmm || '07:00').split(':');
    return (Number(hStr) || 0) * 60 + (Number(mStr) || 0);
  }

  function minutesTo24(totalMins) {
    const norm = ((totalMins % 1440) + 1440) % 1440;
    return String(Math.floor(norm / 60)).padStart(2, '0') + ':' + String(norm % 60).padStart(2, '0');
  }

  function addDaysIso(isoDate, deltaDays) {
    if (!deltaDays) return isoDate;
    const [y, m, d] = isoDate.split('-').map(Number);
    return new Date(Date.UTC(y, m - 1, d + deltaDays)).toISOString().slice(0, 10);
  }

  function buildTargetDates(startDate, days, weekdaysOnly) {
    const dates = [];
    const [y, m, d] = startDate.split('-').map(Number);
    let offset = 0;
    while (dates.length < days && offset < 365) {
      const dt = new Date(Date.UTC(y, m - 1, d + offset));
      offset += 1;
      const dow = dt.getUTCDay();
      if (weekdaysOnly && (dow === 0 || dow === 6)) continue;
      dates.push(dt.toISOString().slice(0, 10));
    }
    return dates;
  }

  function buildScheduledSlots(opts) {
    const dates = buildTargetDates(opts.startDate, opts.days, opts.weekdaysOnly);
    const startTimes = [];
    if (opts.dailyScheduleMode === 'interval') {
      const s = toMinutes(opts.startTime);
      const e = toMinutes(opts.dailyEndTime || opts.startTime);
      const step = Math.max(1, Math.min(480, Math.floor(opts.intervalMinutes || 4)));
      if (e >= s) {
        for (let m = s; m <= e && startTimes.length < 500; m += step) {
          startTimes.push(minutesTo24(m));
        }
      }
    }
    if (startTimes.length === 0) startTimes.push(opts.startTime);

    const slots = [];
    for (const date of dates) {
      for (let slotIdx = 0; slotIdx < startTimes.length; slotIdx++) {
        const slotStart = startTimes[slotIdx];
        const totalEnd = toMinutes(slotStart) + opts.durationMinutes;
        const dayOverflow = Math.floor(totalEnd / 1440);
        const endDate = addDaysIso(date, dayOverflow);
        const endTime = minutesTo24(totalEnd);
        const meetingNumber = opts.resetNumberDaily
          ? opts.startNumber + slotIdx
          : opts.startNumber + slots.length;
        slots.push({
          date,
          startTime: slotStart,
          endDate,
          endTime,
          meetingNumber,
        });
      }
    }
    return slots;
  }

  function findBaseIsoDate(obj) {
    const dateKeyRegex = /^(start|end|starttime|endtime|datetime|originalstart|startdatetime|enddatetime)$/i;
    const isoRegex = /^(\d{4}-\d{2}-\d{2})T/;
    let found = null;

    function walk(node, parentKey) {
      if (found || node == null) return;
      if (typeof node === 'string') {
        const match = node.match(isoRegex);
        if (match && (!parentKey || dateKeyRegex.test(parentKey))) {
          found = match[1];
        }
        return;
      }
      if (Array.isArray(node)) {
        for (const item of node) walk(item, parentKey);
      } else if (typeof node === 'object') {
        for (const [k, v] of Object.entries(node)) {
          walk(v, k);
          if (found) return;
        }
      }
    }

    walk(obj, '');
    if (!found) {
      const fallback = JSON.stringify(obj).match(/(\d{4}-\d{2}-\d{2})T\d{2}:\d{2}/);
      if (fallback) found = fallback[1];
    }
    return found;
  }

  function shiftIsoStringByDays(str, dayDelta) {
    const m = str.match(/^(\d{4}-\d{2}-\d{2})(T\d{2}:\d{2}(?::\d{2})?(?:\.\d+)?)(Z|[+-]\d{2}:\d{2})?$/);
    if (!m) return str;

    const [, datePart, timePart, zonePart] = m;
    const [y, mo, d] = datePart.split('-').map(Number);

    if (zonePart === 'Z') {
      const orig = new Date(str);
      if (!Number.isNaN(orig.getTime())) {
        const shifted = new Date(orig.getTime() + dayDelta * 86400000);
        const dstDiffMs = (shifted.getTimezoneOffset() - orig.getTimezoneOffset()) * 60000;
        const adjusted = new Date(shifted.getTime() + dstDiffMs);
        return adjusted.toISOString();
      }
    }

    const shiftedUtc = new Date(Date.UTC(y, mo - 1, d + dayDelta));
    const nextDate = shiftedUtc.toISOString().slice(0, 10);
    return nextDate + timePart + (zonePart || '');
  }

  function cloneAndShiftDates(obj, dayDelta) {
    const clone = JSON.parse(JSON.stringify(obj));
    const isoFullRegex = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2})?(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})?$/;

    function walk(node) {
      if (Array.isArray(node)) {
        for (let i = 0; i < node.length; i++) {
          if (typeof node[i] === 'string' && isoFullRegex.test(node[i])) {
            node[i] = shiftIsoStringByDays(node[i], dayDelta);
          } else if (node[i] && typeof node[i] === 'object') {
            walk(node[i]);
          }
        }
      } else if (node && typeof node === 'object') {
        for (const [k, v] of Object.entries(node)) {
          if (typeof v === 'string' && isoFullRegex.test(v)) {
            node[k] = shiftIsoStringByDays(v, dayDelta);
          } else if (v && typeof v === 'object') {
            walk(v);
          }
        }
      }
    }

    walk(clone);
    return clone;
  }

  function getSubjectForNumber(meetingNumber, subjectMode, baseSubject) {
    if (subjectMode === 'numberOnly') return String(meetingNumber);
    if (subjectMode === 'appendNumber') return (baseSubject || 'Daily 7:00 AM Sync') + ' ' + meetingNumber;
    return baseSubject || 'Daily 7:00 AM Sync';
  }

  function buildOwaRestEventPayload(slot, subjectText) {
    return {
      Subject: subjectText,
      Body: {
        ContentType: 'Text',
        Content: BATCH_CONFIG.bodyContent,
      },
      Start: {
        DateTime: slot.date + 'T' + slot.startTime + ':00',
        TimeZone: BATCH_CONFIG.timeZone,
      },
      End: {
        DateTime: slot.endDate + 'T' + slot.endTime + ':00',
        TimeZone: BATCH_CONFIG.timeZone,
      },
      IsOnlineMeeting: true,
      OnlineMeetingProvider: 'TeamsForBusiness',
      Attendees: BATCH_CONFIG.attendees.map((address) => ({
        EmailAddress: { Address: address },
        Type: 'Required',
      })),
    };
  }

  async function fetchWithRetry(url, init, maxRetries = 5) {
    let attempt = 0;
    while (true) {
      const res = await window.__ORIG_FETCH__(url, init);
      if ((res.status === 429 || res.status >= 500) && attempt < maxRetries) {
        const retryAfter = Number(res.headers.get('Retry-After'));
        const jitter = Math.floor(Math.random() * 400);
        const waitMs = (Number.isFinite(retryAfter) && retryAfter > 0
          ? retryAfter * 1000
          : Math.min(20000, 1000 * Math.pow(2, attempt))) + jitter;
        attempt += 1;
        console.warn('[Teams Capture] HTTP ' + res.status + ' throttled/transient — waiting ' + (waitMs / 1000).toFixed(1) + 's before retry #' + attempt + '...');
        await new Promise((r) => setTimeout(r, waitMs));
        continue;
      }
      return res;
    }
  }

  async function runConcurrentPool(items, startIndex, concurrency, delayMs, workerFn) {
    let nextIdx = startIndex;
    let doneCount = 0;
    let okCount = 0;
    const failed = [];
    const totalToRun = Math.max(0, items.length - startIndex);
    const workerTotal = Math.max(1, Math.min(12, concurrency || 6, totalToRun || 1));

    async function worker() {
      while (true) {
        if (window.__STOP_TEAMS_BATCH__) return;
        const idx = nextIdx++;
        if (idx >= items.length) return;
        const ok = await workerFn(items[idx], idx, totalToRun, () => ++doneCount);
        if (ok) {
          okCount += 1;
        } else {
          failed.push({ index: idx, slot: items[idx] });
        }
        if (delayMs > 0 && nextIdx < items.length) {
          await new Promise((r) => setTimeout(r, delayMs));
        }
      }
    }

    await Promise.all(Array.from({ length: workerTotal }, () => worker()));
    return { okCount, failed, totalToRun };
  }

  window.__STOP_TEAMS_BATCH__ = false;
  window.__FAILED_TEAMS_SLOTS__ = [];

  window.sendTeamsBatch = async function sendTeamsBatch(options = {}) {
    window.__STOP_TEAMS_BATCH__ = false;
    const startedAt = Date.now();
    const resolvedOpts = {
      startDate: options.startDate || BATCH_CONFIG.startDate,
      days: options.days || BATCH_CONFIG.days,
      weekdaysOnly: options.weekdaysOnly ?? BATCH_CONFIG.weekdaysOnly,
      dailyScheduleMode: options.dailyScheduleMode || BATCH_CONFIG.dailyScheduleMode,
      startTime: options.startTime || BATCH_CONFIG.startTime,
      dailyEndTime: options.dailyEndTime || BATCH_CONFIG.dailyEndTime,
      intervalMinutes: options.intervalMinutes ?? BATCH_CONFIG.intervalMinutes,
      durationMinutes: options.durationMinutes ?? BATCH_CONFIG.durationMinutes,
      subjectMode: options.subjectMode || BATCH_CONFIG.subjectMode,
      startNumber: options.startNumber ?? BATCH_CONFIG.startNumber,
      resetNumberDaily: options.resetNumberDaily ?? BATCH_CONFIG.resetNumberDaily,
      baseSubject: options.subject ?? BATCH_CONFIG.subject,
      concurrency: Math.max(1, Math.min(12, options.concurrency ?? BATCH_CONFIG.concurrency)),
      delayMs: options.delayMs ?? BATCH_CONFIG.delayMs,
      startAtIndex: Math.max(0, options.startAtIndex || 0),
      dryRun: Boolean(options.dryRun),
      includeCapturedDate: Boolean(options.includeCapturedDate),
    };

    const slots = options._customSlots || buildScheduledSlots(resolvedOpts);
    const req = window.__CAPTURED_MEETING_REQ__;

    // Mode 1: Replay exact captured CREATE POST if available (ignore lookup URLs)
    if (req && req.parsedPayload && !IGNORE_URL_REGEX.test(String(req.url || ''))) {
      const baseIsoDate = findBaseIsoDate(req.parsedPayload);
      if (!baseIsoDate) {
        console.error('[Teams Capture] Could not detect base date in captured payload:', req.parsedPayload);
        return;
      }

      const [by, bm, bd] = baseIsoDate.split('-').map(Number);
      const baseUtcMs = Date.UTC(by, bm - 1, bd);
      const filteredSlots = resolvedOpts.includeCapturedDate || options._customSlots
        ? slots
        : slots.filter((s) => !(s.date === baseIsoDate && s.startTime === resolvedOpts.startTime));

      console.log('[Teams Capture] Mode 1 (Replay Captured POST, x' + resolvedOpts.concurrency + ' parallel) ->', filteredSlots.length, 'meetings');

      const forbiddenHeaders = new Set([
        'content-length', 'host', 'origin', 'referer', 'cookie', 'connection', 'user-agent'
      ]);

      if (resolvedOpts.dryRun) {
        filteredSlots.slice(0, 5).forEach((slot, idx) => {
          const subj = getSubjectForNumber(slot.meetingNumber, resolvedOpts.subjectMode, resolvedOpts.baseSubject);
          console.log(`[DRY RUN] (${idx + 1}/${filteredSlots.length}) "${subj}" (${slot.date} ${slot.startTime}-${slot.endTime})`);
        });
        console.log(`[DRY RUN] Total planned: ${filteredSlots.length} meetings.`);
        return;
      }

      const summary = await runConcurrentPool(
        filteredSlots,
        resolvedOpts.startAtIndex,
        resolvedOpts.concurrency,
        resolvedOpts.delayMs,
        async (slot, idx, total, incDone) => {
          const [ty, tm, td] = slot.date.split('-').map(Number);
          const dayDelta = Math.round((Date.UTC(ty, tm - 1, td) - baseUtcMs) / 86400000);
          const shiftedPayload = cloneAndShiftDates(req.parsedPayload, dayDelta);
          const subjectText = getSubjectForNumber(slot.meetingNumber, resolvedOpts.subjectMode, resolvedOpts.baseSubject);
          if (typeof shiftedPayload.Subject === 'string') shiftedPayload.Subject = subjectText;
          if (typeof shiftedPayload.subject === 'string') shiftedPayload.subject = subjectText;
          if (shiftedPayload.Start?.DateTime) shiftedPayload.Start.DateTime = slot.date + 'T' + slot.startTime + ':00';
          if (shiftedPayload.End?.DateTime) shiftedPayload.End.DateTime = slot.endDate + 'T' + slot.endTime + ':00';
          if (shiftedPayload.start?.dateTime) shiftedPayload.start.dateTime = slot.date + 'T' + slot.startTime + ':00';
          if (shiftedPayload.end?.dateTime) shiftedPayload.end.dateTime = slot.endDate + 'T' + slot.endTime + ':00';

          const headers = {};
          for (const [k, v] of Object.entries(req.headers || {})) {
            if (!forbiddenHeaders.has(k.toLowerCase())) headers[k] = v;
          }
          if (headers['client-request-id'] && crypto?.randomUUID) headers['client-request-id'] = crypto.randomUUID();
          if (headers['x-client-request-id'] && crypto?.randomUUID) headers['x-client-request-id'] = crypto.randomUUID();
          if (headers['x-owa-correlationid'] && crypto?.randomUUID) headers['x-owa-correlationid'] = crypto.randomUUID();

          let bodyToSend = req.bodyText;
          if (req.payloadSource === 'x-owa-urlpostdata') {
            headers['x-owa-urlpostdata'] = encodeURIComponent(JSON.stringify(shiftedPayload));
          } else {
            bodyToSend = JSON.stringify(shiftedPayload);
          }

          const res = await fetchWithRetry(req.url, {
            method: req.method,
            headers,
            body: bodyToSend || undefined,
            credentials: 'include',
          });
          const respText = await res.text();
          const done = incDone();
          if (res.ok) {
            console.log(`[Teams Capture] (${done}/${total}) Created "${subjectText}" (${slot.date} ${slot.startTime}) -> HTTP ${res.status}`);
            return true;
          }
          console.error(`[Teams Capture] Failed index ${idx} (${slot.date} ${slot.startTime}) -> HTTP ${res.status}:`, respText.slice(0, 400));
          return false;
        }
      );

      window.__FAILED_TEAMS_SLOTS__ = summary.failed.map((f) => f.slot);
      const elapsedSec = ((Date.now() - startedAt) / 1000).toFixed(1);
      console.log(`%c[Teams Capture] Finished ${summary.okCount}/${summary.totalToRun} meetings in ${elapsedSec}s!`, 'color: #059669; font-weight: bold;');
      if (summary.failed.length > 0) {
        console.warn(`[Teams Capture] ${summary.failed.length} failed — run await window.retryFailedTeams() to retry them.`);
      }
      return;
    }

    // Mode 2: Direct Outlook Web REST API using captured OWA Bearer token
    let authHeader = window.__OWA_AUTH_HEADERS__?.authorization;
    if (!authHeader) {
      const storedToken = findMsalOwaTokenFromStorage();
      if (storedToken) authHeader = 'Bearer ' + storedToken;
    }

    if (!authHeader) {
      console.error(
        '[Teams Capture] No OWA Bearer token captured yet. Open "New event" and type 1 attendee (so findmeetingtimes fires), then re-run window.sendTeamsBatch().'
      );
      return;
    }

    const endpoint = 'https://outlook.office.com/api/v2.0/me/events';
    console.log(
      `[Teams Capture] Mode 2 (Outlook REST v2.0, x${resolvedOpts.concurrency} parallel) -> ${slots.length} meeting(s) (${resolvedOpts.startTime}–${resolvedOpts.dailyEndTime} every ${resolvedOpts.intervalMinutes}m across ${resolvedOpts.days} day(s)). Stop early: window.__STOP_TEAMS_BATCH__ = true;`
    );

    if (resolvedOpts.dryRun) {
      slots.slice(0, 5).forEach((slot, idx) => {
        const subjectText = getSubjectForNumber(slot.meetingNumber, resolvedOpts.subjectMode, resolvedOpts.baseSubject);
        console.log(`[DRY RUN] (${idx + 1}/${slots.length}) "${subjectText}" (${slot.date} ${slot.startTime}-${slot.endTime}):`, buildOwaRestEventPayload(slot, subjectText));
      });
      if (slots.length > 5) {
        const last = slots[slots.length - 1];
        const lastSubj = getSubjectForNumber(last.meetingNumber, resolvedOpts.subjectMode, resolvedOpts.baseSubject);
        console.log(`[DRY RUN] ... (${slots.length}/${slots.length}) "${lastSubj}" (${last.date} ${last.startTime}-${last.endTime})`);
      }
      return;
    }

    const summary = await runConcurrentPool(
      slots,
      resolvedOpts.startAtIndex,
      resolvedOpts.concurrency,
      resolvedOpts.delayMs,
      async (slot, idx, total, incDone) => {
        const subjectText = getSubjectForNumber(slot.meetingNumber, resolvedOpts.subjectMode, resolvedOpts.baseSubject);
        const payload = buildOwaRestEventPayload(slot, subjectText);

        const res = await fetchWithRetry(endpoint, {
          method: 'POST',
          headers: {
            authorization: authHeader,
            'content-type': 'application/json',
            owaappid: window.__OWA_AUTH_HEADERS__?.owaappid || '00000002-0000-0ff1-ce00-000000000000',
            prefer: 'IdType="ImmutableId", exchange.behavior="IncludeThirdPartyOnlineMeetingProviders"',
          },
          body: JSON.stringify(payload),
          credentials: 'include',
        });

        const respText = await res.text();
        const done = incDone();
        if (res.ok) {
          console.log(
            `[Teams Capture] (${done}/${total}) Created "${subjectText}" (${slot.date} ${slot.startTime}) -> HTTP ${res.status}`
          );
          return true;
        }
        console.error(`[Teams Capture] Failed index ${idx} (${slot.date} ${slot.startTime}) -> HTTP ${res.status}:`, respText.slice(0, 500));
        return false;
      }
    );

    window.__FAILED_TEAMS_SLOTS__ = summary.failed.map((f) => f.slot);
    const elapsedSec = ((Date.now() - startedAt) / 1000).toFixed(1);
    console.log(
      `%c[Teams Capture] Finished ${summary.okCount}/${summary.totalToRun} meetings in ${elapsedSec}s!`,
      'color: #059669; font-weight: bold;'
    );
    if (summary.failed.length > 0) {
      console.warn(`[Teams Capture] ${summary.failed.length} failed — run: await window.retryFailedTeams()`);
    }
  };

  window.retryFailedTeams = async function retryFailedTeams(options = {}) {
    const failed = window.__FAILED_TEAMS_SLOTS__ || [];
    if (failed.length === 0) {
      console.log('[Teams Capture] No failed meetings to retry.');
      return;
    }
    console.log('[Teams Capture] Retrying', failed.length, 'failed meeting(s)...');
    return window.sendTeamsBatch({ ...options, _customSlots: failed, startAtIndex: 0 });
  };

  const immediateToken = findMsalOwaTokenFromStorage();
  if (immediateToken && !window.__OWA_AUTH_HEADERS__.authorization) {
    window.__OWA_AUTH_HEADERS__ = {
      authorization: 'Bearer ' + immediateToken,
      owaappid: '00000002-0000-0ff1-ce00-000000000000',
      prefer: 'IdType="ImmutableId", exchange.behavior="IncludeThirdPartyOnlineMeetingProviders"',
    };
    console.log(
      '%c[Teams Capture] Found OWA token immediately! Preview with: await window.sendTeamsBatch({ dryRun: true })  |  Test 1 day: await window.sendTeamsBatch({ days: 1 })',
      'color: #059669; font-weight: bold;'
    );
  } else {
    console.log(
      '%c[Teams Capture] Listener active! Type an attendee in New Event (to grab the OWA token) OR click Save, then run: await window.sendTeamsBatch({ days: 1 })',
      'color: #4f46e5; font-weight: bold;'
    );
  }
})();
