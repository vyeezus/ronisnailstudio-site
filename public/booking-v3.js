// --- Roni's Nail Studio — Custom Booking Calendar (reschedule + new booking) ---

function bootBookingPage() {
    const params = new URLSearchParams(window.location.search);
    let serviceNames = params.get('names');
    let serviceIds = params.get('services');
    const priceStr = params.get('price');
    let timeStr = params.get('time');
    const isReschedule = params.get('reschedule') === '1';
    const rescheduleEventId = params.get('eventId');
    const rescheduleToken = params.get('token');

    const SCRIPT_PROXY = `${window.location.origin}/api/booking`;
    const SCRIPT_DIRECT =
        'https://script.google.com/macros/s/AKfycbzdT_rV3dR7Th4VHeLE3uJcyTPr4bI-6uy-_Im6xz-nZ0rGPToj85zy7Is7LmpNVS0Wwg/exec';

    /** Google Apps Script cold starts + mobile networks often exceed 8s; keep under ~30s browser limits. */
    const JSONP_TIMEOUT_MS = 26000;

    function safeDecodeURIComponent(str) {
        if (str == null || str === '') return '';
        const s = String(str);
        try {
            return decodeURIComponent(s.replace(/\+/g, ' '));
        } catch (e) {
            return s;
        }
    }

    const DEFAULT_WORK_HOURS = {
        1: { start: 11, end: 18 },
        2: { start: 11, end: 18 },
        3: { start: 9, end: 16 },
        5: { start: 9, end: 16 },
    };
    let weeklyHours = { ...DEFAULT_WORK_HOURS };
    /** @type {Record<string, { start: number, end: number }>} */
    let dateOverridesMap = {};
    /** @type {Record<string, boolean>} */
    let dateClosedMap = {};

    /** yyyy-mm-dd local — one-off hours override recurring weekly for that day. */
    function hoursForDate(dateStr) {
        if (dateClosedMap[dateStr]) return null;
        if (dateOverridesMap[dateStr]) return dateOverridesMap[dateStr];
        const p = dateStr.split('-').map(Number);
        if (p.length !== 3 || p.some((n) => !Number.isFinite(n))) return null;
        const dow = new Date(p[0], p[1] - 1, p[2]).getDay();
        return weeklyHours[dow] || weeklyHours[String(dow)] || null;
    }

    /** True when this day was explicitly opened/overridden in admin one-off dates. */
    function isOneOffDateOverride_(dateStr) {
        return !!dateOverridesMap[dateStr];
    }

    /** True when this calendar date is blocked (closed) even if the weekday is normally open. */
    function isDateExplicitlyClosed_(dateStr) {
        return !!dateClosedMap[dateStr];
    }

    function mergeWorkHoursFromPayload(data) {
        if (!data || typeof data !== 'object' || Array.isArray(data)) return;
        let weeklySource = null;
        let rawOverrides = null;
        if (data.weekly != null && typeof data.weekly === 'object' && !Array.isArray(data.weekly)) {
            weeklySource = data.weekly;
            if (data.dateOverrides != null && typeof data.dateOverrides === 'object' && !Array.isArray(data.dateOverrides)) {
                rawOverrides = data.dateOverrides;
            }
        } else {
            weeklySource = data;
        }
        const nextWeekly = {};
        for (const k of Object.keys(weeklySource)) {
            const d = parseInt(k, 10);
            if (isNaN(d) || d < 0 || d > 6) continue;
            const h = weeklySource[k];
            const st = typeof h.start === 'number' ? h.start : parseFloat(h.start);
            const en = typeof h.end === 'number' ? h.end : parseFloat(h.end);
            if (!isFinite(st) || !isFinite(en)) continue;
            const start = Math.round(st * 4) / 4;
            const end = Math.round(en * 4) / 4;
            if (start < 0 || end > 24 || start >= end) continue;
            nextWeekly[d] = { start, end };
        }
        weeklyHours = nextWeekly;
        const nextOv = {};
        const nextClosed = {};
        if (rawOverrides) {
            for (const dk of Object.keys(rawOverrides)) {
                if (!/^\d{4}-\d{2}-\d{2}$/.test(dk)) continue;
                const h = rawOverrides[dk];
                if (h && h.open === false) {
                    nextClosed[dk] = true;
                    continue;
                }
                const st = typeof h.start === 'number' ? h.start : parseFloat(h.start);
                const en = typeof h.end === 'number' ? h.end : parseFloat(h.end);
                if (!isFinite(st) || !isFinite(en)) continue;
                const start = Math.round(st * 4) / 4;
                const end = Math.round(en * 4) / 4;
                if (start < 0 || end > 24 || start >= end) continue;
                nextOv[dk] = { start, end };
            }
        }
        dateOverridesMap = nextOv;
        dateClosedMap = nextClosed;
    }

    function loadWorkHoursJsonp(baseUrl) {
        return new Promise((resolve, reject) => {
            const callbackName = 'workHours_' + Date.now();
            const timeoutId = setTimeout(() => {
                cleanup();
                reject(new Error('work hours jsonp timeout'));
            }, JSONP_TIMEOUT_MS);

            function cleanup() {
                clearTimeout(timeoutId);
                try {
                    delete window[callbackName];
                } catch (e) { /* ignore */ }
                const tag = document.getElementById('jsonp-work-hours');
                if (tag) tag.remove();
            }

            window[callbackName] = function (payload) {
                mergeWorkHoursFromPayload(payload);
                cleanup();
                resolve();
            };

            const qs = new URLSearchParams({
                callback: callbackName,
                action: 'work_hours',
            });
            const script = document.createElement('script');
            script.id = 'jsonp-work-hours';
            script.src = `${baseUrl}?${qs.toString()}`;
            script.onerror = () => {
                cleanup();
                reject(new Error('work hours jsonp load error'));
            };
            document.body.appendChild(script);
        });
    }

    async function loadJsonpTwice_(loader) {
        let lastErr;
        for (let attempt = 0; attempt < 2; attempt++) {
            try {
                return await loader();
            } catch (e) {
                lastErr = e;
            }
        }
        throw lastErr;
    }

    async function loadWorkHours() {
        try {
            await loadJsonpTwice_(() => loadWorkHoursJsonp(SCRIPT_PROXY));
        } catch (e) {
            console.warn('Proxy /api/booking failed; loading work hours from Google directly.', e);
            try {
                await loadJsonpTwice_(() => loadWorkHoursJsonp(SCRIPT_DIRECT));
            } catch (e2) {
                console.error('Work hours JSONP failed entirely.', e2);
            }
        }
    }

    let serviceMinutes = 60;
    if (timeStr) {
        const decodedTime = decodeURIComponent(timeStr).toLowerCase();
        const hMatch = decodedTime.match(/(\d+)\s*h/);
        const mMatch = decodedTime.match(/(\d+)\s*m/);
        let total = 0;
        if (hMatch) total += parseInt(hMatch[1], 10) * 60;
        if (mMatch) total += parseInt(mMatch[1], 10);
        if (total > 0) serviceMinutes = total;
    }

    const bookingFlow = document.getElementById('booking-flow');
    const selectionsHeading = document.querySelector('.booking-page .form-section h2');
    const backLink = document.querySelector('.booking-page .back-link');
    const tagsContainer = document.getElementById('selected-services');
    const successBlock = document.getElementById('booking-success');
    const successTitle = successBlock ? successBlock.querySelector('h3') : null;
    const successMessage = document.getElementById('success-message');

    let currentYear;
    let currentMonth;
    let selectedDate = null;
    let selectedSlot = null;
    let busyTimes = [];
    let busyLoadFailed = false;

    const today = new Date();
    const todayStart = new Date(today.getFullYear(), today.getMonth(), today.getDate());
    const minBookableStart = new Date(todayStart);
    minBookableStart.setDate(minBookableStart.getDate() + 2);
    /** Last bookable calendar day: same date one month out (e.g. Apr 3 → May 3). */
    const maxBookableEnd = new Date(todayStart);
    maxBookableEnd.setMonth(maxBookableEnd.getMonth() + 1);
    const maxBookableYmd = `${maxBookableEnd.getFullYear()}-${String(maxBookableEnd.getMonth() + 1).padStart(2, '0')}-${String(maxBookableEnd.getDate()).padStart(2, '0')}`;
    currentYear = today.getFullYear();
    currentMonth = today.getMonth();

    /** Calendar month index for comparisons (year * 12 + month 0–11). */
    function monthKey(year, month0) {
        return year * 12 + month0;
    }

    /** Earliest month in the picker; latest month is the one that contains maxBookableYmd. */
    const bookingWindowMinKey = monthKey(today.getFullYear(), today.getMonth());
    const bookingWindowMaxKey = monthKey(maxBookableEnd.getFullYear(), maxBookableEnd.getMonth());

    function addCalendarMonths(year, month0, delta) {
        const d = new Date(year, month0 + delta, 1);
        return { year: d.getFullYear(), month: d.getMonth() };
    }

    function updateCalNavState() {
        if (!prevBtn || !nextBtn) return;
        const vk = monthKey(currentYear, currentMonth);
        const atMin = vk <= bookingWindowMinKey;
        const atMax = vk >= bookingWindowMaxKey;
        prevBtn.disabled = atMin;
        nextBtn.disabled = atMax;
        prevBtn.setAttribute('aria-disabled', atMin ? 'true' : 'false');
        nextBtn.setAttribute('aria-disabled', atMax ? 'true' : 'false');
    }

    const calGrid = document.getElementById('cal-grid');
    const monthLabel = document.getElementById('cal-month-label');
    const prevBtn = document.getElementById('cal-prev');
    const nextBtn = document.getElementById('cal-next');
    const slotsSection = document.getElementById('slots-section');
    const slotsDateLabel = document.getElementById('slots-date-label');
    const slotsContainer = document.getElementById('slots-container');
    const customerSection = document.getElementById('customer-section');
    const confirmBtn = document.getElementById('confirm-btn');
    const bookError = document.getElementById('book-error');
    const nameInput = document.getElementById('cust-name');
    const phoneInput = document.getElementById('cust-phone');
    const emailInput = document.getElementById('cust-email');
    const nameHint = document.getElementById('name-hint');
    const welcomeBack = document.getElementById('welcome-back');
    const notesInput = document.getElementById('cust-notes');
    const satDeposit = document.getElementById('saturday-deposit');
    const satDepositCheckbox = document.getElementById('saturday-deposit-checkbox');

    const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June',
        'July', 'August', 'September', 'October', 'November', 'December'];
    const DAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

    function loadCalendarJsonp(baseUrl, ignoreEventId) {
        return new Promise((resolve, reject) => {
            const callbackName = 'processCalendarData_' + Date.now();
            const timeoutId = setTimeout(() => {
                cleanup();
                reject(new Error('jsonp timeout'));
            }, JSONP_TIMEOUT_MS);

            function cleanup() {
                clearTimeout(timeoutId);
                try {
                    delete window[callbackName];
                } catch (e) { /* ignore */ }
                const tag = document.getElementById('jsonp-script');
                if (tag) tag.remove();
            }

            window[callbackName] = function (data) {
                cleanup();
                busyTimes = Array.isArray(data) ? data : [];
                resolve();
            };

            const qs = new URLSearchParams();
            qs.set('callback', callbackName);
            if (ignoreEventId) qs.set('ignoreEventId', ignoreEventId);

            const script = document.createElement('script');
            script.id = 'jsonp-script';
            script.src = `${baseUrl}?${qs.toString()}`;
            script.onerror = () => {
                cleanup();
                reject(new Error('jsonp load error'));
            };
            document.body.appendChild(script);
        });
    }

    function loadRescheduleMetaJsonp(baseUrl, eventId, token) {
        return new Promise((resolve, reject) => {
            const callbackName = 'rescheduleMeta_' + Date.now();
            const timeoutId = setTimeout(() => {
                cleanup();
                reject(new Error('reschedule meta timeout'));
            }, JSONP_TIMEOUT_MS);

            function cleanup() {
                clearTimeout(timeoutId);
                try {
                    delete window[callbackName];
                } catch (e) { /* ignore */ }
                const tag = document.getElementById('jsonp-reschedule-meta');
                if (tag) tag.remove();
            }

            window[callbackName] = function (payload) {
                cleanup();
                resolve(payload);
            };

            const qs = new URLSearchParams({
                callback: callbackName,
                action: 'reschedule_meta',
                eventId: eventId,
                token: token,
            });
            const script = document.createElement('script');
            script.id = 'jsonp-reschedule-meta';
            script.src = `${baseUrl}?${qs.toString()}`;
            script.onerror = () => {
                cleanup();
                reject(new Error('reschedule meta load error'));
            };
            document.body.appendChild(script);
        });
    }

    /**
     * Returns false when the busy feed couldn't be loaded at all. It must NOT
     * fall back to an empty list: that paints every booked slot as open, and the
     * client then gets "someone just took that time" on nearly everything she
     * picks (what happened on a flaky phone connection, 2026-10).
     */
    async function fetchBusyTimes(ignoreEventId) {
        try {
            await loadJsonpTwice_(() => loadCalendarJsonp(SCRIPT_PROXY, ignoreEventId));
            return true;
        } catch (e) {
            console.warn('Proxy /api/booking failed; loading calendar from Google directly.', e);
            try {
                await loadJsonpTwice_(() => loadCalendarJsonp(SCRIPT_DIRECT, ignoreEventId));
                return true;
            } catch (e2) {
                console.error('Calendar JSONP failed entirely.', e2);
                return false;
            }
        }
    }

    function showAvailabilityLoadError() {
        bookingFlow.innerHTML =
            '<p style="text-align:center;padding:2rem;color:var(--text-muted);">We couldn’t load the available times just now. ' +
            '<a href="#" onclick="location.reload();return false;">Tap here to try again</a>.</p>';
    }

    /** Max empty time (ms) allowed before a new booking (after open / previous appt) or after it (before next appt). */
    const MAX_EMPTY_GAP_MS = 60 * 60 * 1000;
    /** Start times offered on the hour grid (15-minute steps: :00, :15, :30, :45). */
    const SLOT_START_MINUTES = [0, 15, 30, 45];

    /** Local wall time — avoids new Date('yyyy-mm-ddTHH:mm:ss') UTC vs local bugs (Safari / email vs calendar skew). */
    function localWallDateTime(dateStr, hour, minute) {
        const p = dateStr.split('-').map(Number);
        if (p.length !== 3 || p.some((n) => !Number.isFinite(n))) return new Date(NaN);
        // `hour` may be a quarter-hour decimal (9.5 = 9:30 open); Date() would
        // truncate it, so fold it into minutes.
        return new Date(p[0], p[1] - 1, p[2], 0, Math.round(hour * 60) + minute, 0);
    }

    /** Slot start times ({h, m}) on the 15-min grid from opening up to closing. */
    function slotStartsForHours(hours) {
        const out = [];
        const openMin = Math.round(hours.start * 60);
        const closeMin = Math.round(hours.end * 60);
        for (let t = Math.ceil(openMin / 15) * 15; t < closeMin; t += 15) {
            const m = t % 60;
            if (SLOT_START_MINUTES.indexOf(m) === -1) continue;
            out.push({ h: Math.floor(t / 60), m });
        }
        return out;
    }

    // Saturday hours are limited and held by a $50 deposit, so a Saturday request
    // isn't accepted until the client has acknowledged that. Reschedules see the
    // same note as a reminder only — an existing deposit transfers, and gating
    // them would read as if we were asking for a second one.
    function isSaturday(dateStr) {
        const d = localWallDateTime(dateStr, 12, 0);
        return !isNaN(d.getTime()) && d.getDay() === 6;
    }

    function needsSaturdayDepositAck() {
        return !isReschedule && !!selectedDate && isSaturday(selectedDate);
    }

    /** Called on every date pick, so the ack is re-taken for each chosen Saturday. */
    function syncSaturdayDeposit() {
        if (!satDeposit) return;
        if (satDepositCheckbox) satDepositCheckbox.checked = false;
        const isSat = !!selectedDate && isSaturday(selectedDate);
        satDeposit.style.display = isSat ? 'block' : 'none';
        satDeposit.classList.toggle('reminder-only', isReschedule);
    }

    /** Busy intervals on this local day clipped to work hours, sorted and merged. */
    function getMergedBusyIntervalsForDay(dateStr) {
        const hours = hoursForDate(dateStr);
        if (!hours) return [];
        const ws = localWallDateTime(dateStr, hours.start, 0);
        const we = localWallDateTime(dateStr, hours.end, 0);
        const raw = [];
        busyTimes.forEach((b) => {
            const bs = new Date(b.start);
            const be = new Date(b.end);
            if (!(bs < we && be > ws)) return;
            raw.push({
                start: new Date(Math.max(bs.getTime(), ws.getTime())),
                end: new Date(Math.min(be.getTime(), we.getTime())),
            });
        });
        raw.sort((a, b) => a.start - b.start);
        const merged = [];
        for (const iv of raw) {
            if (!merged.length || iv.start.getTime() > merged[merged.length - 1].end.getTime()) {
                merged.push({ start: iv.start, end: iv.end });
            } else {
                const last = merged[merged.length - 1];
                last.end = new Date(Math.max(last.end.getTime(), iv.end.getTime()));
            }
        }
        return merged;
    }

    /**
     * Reject only a genuinely ISOLATED slot — one that would leave more than 1h
     * empty on BOTH sides at once (a lonely booking that forces her in for a
     * single appointment with dead time around it). A slot that packs tight
     * (within 1h) against the previous appointment OR the next one is allowed,
     * since it only shrinks a gap that already exists rather than creating one.
     * The open/close boundary counts as a satisfied side: with no neighbour on
     * that side (before the first appt, or after the last), the slot is fine.
     */
    function slotPassesMaxGapRule(slotStart, slotEnd, dateStr) {
        const hours = hoursForDate(dateStr);
        if (!hours) return false;
        const merged = getMergedBusyIntervalsForDay(dateStr);
        const tSlot = slotStart.getTime();
        const tEnd = slotEnd.getTime();

        let prevBusyEnd = null;
        for (let i = 0; i < merged.length; i++) {
            if (merged[i].end.getTime() <= tSlot) {
                prevBusyEnd = merged[i].end;
            } else {
                break;
            }
        }
        let nextStart = null;
        for (let i = 0; i < merged.length; i++) {
            if (merged[i].start.getTime() >= tEnd) {
                nextStart = merged[i].start;
                break;
            }
        }

        // A side is "far" only when a real neighbour on that side is >1h away.
        // A missing neighbour (open/close boundary) is never "far".
        const prevFar = prevBusyEnd != null && tSlot - prevBusyEnd.getTime() > MAX_EMPTY_GAP_MS;
        const nextFar = nextStart != null && nextStart.getTime() - tEnd > MAX_EMPTY_GAP_MS;
        return !(prevFar && nextFar);
    }

    function hasAnyAvailableSlot(dateStr) {
        const p = dateStr.split('-').map(Number);
        const slotDayStart = new Date(p[0], p[1] - 1, p[2]);
        if (slotDayStart < minBookableStart) return false;
        if (dateStr > maxBookableYmd) return false;
        const hours = hoursForDate(dateStr);
        if (!hours) return false;
        for (const { h, m } of slotStartsForHours(hours)) {
            {
                const slotStart = localWallDateTime(dateStr, h, m);
                const slotEnd = new Date(slotStart.getTime() + serviceMinutes * 60000);

                const isConflict = busyTimes.some(busy => {
                    const bStart = new Date(busy.start);
                    const bEnd = new Date(busy.end);
                    return (slotStart < bEnd && slotEnd > bStart);
                });

                const closingDateTime = localWallDateTime(dateStr, hours.end, 0);
                const isOverClosing = slotEnd > closingDateTime;

                if (
                    !isConflict &&
                    !isOverClosing &&
                    !isSlotStartInPastForToday(dateStr, slotStart) &&
                    (isOneOffDateOverride_(dateStr) || slotPassesMaxGapRule(slotStart, slotEnd, dateStr))
                ) {
                    return true;
                }
            }
        }
        return false;
    }

    function renderCalendar() {
        calGrid.innerHTML = '';
        monthLabel.textContent = `${MONTHS[currentMonth]} ${currentYear}`;
        DAYS.forEach(d => {
            const lbl = document.createElement('div');
            lbl.className = 'cal-day-label';
            lbl.textContent = d;
            calGrid.appendChild(lbl);
        });

        const firstDay = new Date(currentYear, currentMonth, 1).getDay();
        const daysInMonth = new Date(currentYear, currentMonth + 1, 0).getDate();

        for (let i = 0; i < firstDay; i++) {
            const empty = document.createElement('div');
            empty.className = 'cal-day empty';
            calGrid.appendChild(empty);
        }

        for (let day = 1; day <= daysInMonth; day++) {
            const btn = document.createElement('button');
            const dateObj = new Date(currentYear, currentMonth, day);
            const dayOfWeek = dateObj.getDay();
            const dateStr = formatDate(dateObj);

            btn.className = 'cal-day';
            btn.textContent = day;

            if (dateObj < todayStart) {
                btn.classList.add('past');
            } else if (dateObj < minBookableStart) {
                btn.classList.add('unavailable');
                if (dateStr === formatDate(today)) btn.classList.add('today');
            } else if (dateStr > maxBookableYmd) {
                btn.classList.add('unavailable');
            } else if (!hoursForDate(dateStr)) {
                btn.classList.add('unavailable');
            } else {
                if (!hasAnyAvailableSlot(dateStr)) {
                    btn.classList.add('unavailable');
                } else {
                    btn.classList.add('available');
                    if (selectedDate === dateStr) btn.classList.add('selected');
                    btn.addEventListener('click', () => selectDate(dateStr, btn));
                }
            }
            calGrid.appendChild(btn);
        }
        updateCalNavState();
    }

    /** Open on the first month that has a free day, not on a finished one. */
    function goToFirstOpenMonth() {
        for (const d = new Date(minBookableStart); d <= maxBookableEnd; d.setDate(d.getDate() + 1)) {
            const ds = formatDate(d);
            if (!hoursForDate(ds) || !hasAnyAvailableSlot(ds)) continue;
            currentYear = d.getFullYear();
            currentMonth = d.getMonth();
            return;
        }
    }

    /** Open times the service page already fetched, if under 5 minutes old. */
    function takePrefetchedAvailability() {
        try {
            const p = JSON.parse(sessionStorage.getItem('booking_availability_v1') || 'null');
            if (!p || !Array.isArray(p.busy) || !p.hours || !(Date.now() - p.at < 5 * 60000)) return false;
            mergeWorkHoursFromPayload(p.hours);
            busyTimes = p.busy;
            return true;
        } catch (e) {
            return false;
        }
    }

    function formatDate(d) {
        return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
    }

    function isDateStrToday(dateStr) {
        return dateStr === formatDate(new Date());
    }

    /** Today only: start time is already at or before now (local) — not bookable. */
    function isSlotStartInPastForToday(dateStr, slotStart) {
        if (!isDateStrToday(dateStr)) return false;
        return slotStart.getTime() <= Date.now();
    }

    let browsedMonths = false;
    function goToFirstOpenMonthUnlessBrowsing() {
        if (!browsedMonths) goToFirstOpenMonth();
    }

    prevBtn.addEventListener('click', () => {
        browsedMonths = true;
        const prev = addCalendarMonths(currentYear, currentMonth, -1);
        if (monthKey(prev.year, prev.month) < bookingWindowMinKey) return;
        currentYear = prev.year;
        currentMonth = prev.month;
        renderCalendar();
    });

    nextBtn.addEventListener('click', () => {
        browsedMonths = true;
        const nxt = addCalendarMonths(currentYear, currentMonth, 1);
        if (monthKey(nxt.year, nxt.month) > bookingWindowMaxKey) return;
        currentYear = nxt.year;
        currentMonth = nxt.month;
        renderCalendar();
    });

    /** After a "taken" answer, pull the real calendar so she isn't picking blind again. */
    async function refreshAfterTakenSlot() {
        if (!(await fetchBusyTimes(''))) return;
        renderCalendar(); // re-marks selectedDate if it still has openings
        if (selectedDate) {
            selectedSlot = null;
            renderTimeSlots(selectedDate);
            updateConfirmBtn();
        }
    }

    function selectDate(dateStr, btnEl) {
        const ae = document.activeElement;
        if (ae && typeof ae.blur === 'function') ae.blur();

        selectedDate = dateStr;
        selectedSlot = null;
        syncSaturdayDeposit();
        customerSection.style.display = 'none';
        confirmBtn.disabled = true;
        document.querySelectorAll('.cal-day.selected').forEach(d => d.classList.remove('selected'));
        if (btnEl) btnEl.classList.add('selected');

        slotsSection.style.display = 'block';
        const dateObj = localWallDateTime(dateStr, 12, 0);
        slotsDateLabel.textContent = dateObj.toLocaleDateString('en-US', { weekday: 'long', month: 'long', day: 'numeric' });

        requestAnimationFrame(() => {
            renderTimeSlots(dateStr);
            setTimeout(() => {
                slotsSection.scrollIntoView({ behavior: 'auto', block: 'start' });
            }, 50);
        });
    }

    function renderTimeSlots(dateStr) {
        slotsContainer.innerHTML = '';
        const grid = document.createElement('div');
        grid.className = 'slots-grid';

        if (dateStr > maxBookableYmd) {
            slotsContainer.innerHTML = '';
            return;
        }

        const hours = hoursForDate(dateStr);
        if (!hours) {
            slotsContainer.innerHTML = '';
            return;
        }
        for (const { h, m } of slotStartsForHours(hours)) {
            {
                const timeStr12 = format12h(h, m);
                const slotStart = localWallDateTime(dateStr, h, m);
                const slotEnd = new Date(slotStart.getTime() + serviceMinutes * 60000);

                const isConflict = busyTimes.some(busy => {
                    const bStart = new Date(busy.start);
                    const bEnd = new Date(busy.end);
                    return (slotStart < bEnd && slotEnd > bStart);
                });

                const closingDateTime = localWallDateTime(dateStr, hours.end, 0);
                const isOverClosing = slotEnd > closingDateTime;
                const isPastToday = isSlotStartInPastForToday(dateStr, slotStart);
                const passesGap = isOneOffDateOverride_(dateStr) || slotPassesMaxGapRule(slotStart, slotEnd, dateStr);

                const pill = document.createElement('button');
                pill.className = 'slot-pill';
                pill.textContent = timeStr12;

                if (isConflict || isOverClosing || isPastToday || !passesGap) {
                    pill.classList.add('busy');
                    pill.style.textDecoration = 'line-through';
                    pill.style.opacity = '0.35';
                    pill.disabled = true;
                } else {
                    pill.addEventListener('click', () => {
                        selectedSlot = timeStr12;
                        document.querySelectorAll('.slot-pill.selected').forEach(p => p.classList.remove('selected'));
                        pill.classList.add('selected');
                        showCustomerSection();
                    });
                }
                grid.appendChild(pill);
            }
        }
        slotsContainer.appendChild(grid);
    }

    function format12h(h, m) {
        const ampm = h >= 12 ? 'PM' : 'AM';
        let h12 = h % 12;
        if (h12 === 0) h12 = 12;
        return `${h12}:${String(m).padStart(2, '0')} ${ampm}`;
    }

    function showCustomerSection() {
        document.getElementById('slot-preview').innerHTML = `Selected: <strong>${slotsDateLabel.textContent} @ ${selectedSlot}</strong>`;
        customerSection.style.display = 'block';
        updateConfirmBtn();
    }

    // A real booking needs a first AND last name, with the last name at least 2
    // letters (so "Jane" or "Jane D" aren't accepted, but "Jane Doe" is).
    function hasFirstAndLastName(full) {
        const parts = String(full).trim().split(/\s+/).filter(Boolean);
        return parts.length >= 2 && parts[parts.length - 1].length >= 2;
    }

    // Format any US phone input into XXX-XXX-XXXX (max 10 digits) as the client
    // types, pastes, or uses browser autofill (stripping a leading US "1" if
    // 11+ digits were pasted/autofilled).
    const DASHED_PHONE_RE = /^\d{3}-\d{3}-\d{4}$/;
    const phoneHint = document.getElementById('phone-hint');

    function formatDashedPhone(raw) {
        let digits = String(raw || '').replace(/\D/g, '');
        if (digits.length >= 11 && digits.charAt(0) === '1') {
            digits = digits.slice(1);
        }
        digits = digits.slice(0, 10);
        if (digits.length > 6) return digits.slice(0, 3) + '-' + digits.slice(3, 6) + '-' + digits.slice(6);
        if (digits.length > 3) return digits.slice(0, 3) + '-' + digits.slice(3);
        return digits;
    }

    function applyDashedPhoneInput() {
        const raw = phoneInput.value;
        const formatted = formatDashedPhone(raw);
        if (raw === formatted) return;
        const start = typeof phoneInput.selectionStart === 'number' ? phoneInput.selectionStart : raw.length;
        const digitsBefore = raw.slice(0, start).replace(/\D/g, '').length;
        phoneInput.value = formatted;
        // Restore caret right after the same digit count so mid-string edits feel natural.
        if (document.activeElement === phoneInput && typeof phoneInput.setSelectionRange === 'function') {
            let pos = formatted.length;
            if (digitsBefore === 0) {
                pos = 0;
            } else {
                let seen = 0;
                for (let i = 0; i < formatted.length; i++) {
                    if (/\d/.test(formatted.charAt(i))) {
                        seen++;
                        if (seen >= digitsBefore) { pos = i + 1; break; }
                    }
                }
            }
            try { phoneInput.setSelectionRange(pos, pos); } catch (_) { /* ignore */ }
        }
    }

    function updateConfirmBtn() {
        if (confirmBtn.classList.contains('is-submitting')) return;
        const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

        // Reschedule keeps the original behavior (no name re-entry); only the
        // public booking flow enforces the first + last name requirement.
        const nameVal = nameInput.value.trim();
        const isNameValid = isReschedule ? nameVal.length > 0 : hasFirstAndLastName(nameVal);
        if (nameHint) nameHint.style.display = (!isReschedule && nameVal.length > 0 && !isNameValid) ? 'block' : 'none';
        const isEmailValid = emailRegex.test(emailInput.value.trim());
        const phoneVal = phoneInput.value.trim();
        const isPhoneValid = isReschedule
            ? phoneVal.replace(/\D/g, '').length >= 10
            : DASHED_PHONE_RE.test(phoneVal);
        if (phoneHint) phoneHint.style.display = (!isReschedule && phoneVal.length > 0 && !isPhoneValid) ? 'block' : 'none';

        const satAckOk = !needsSaturdayDepositAck() || !!(satDepositCheckbox && satDepositCheckbox.checked);
        confirmBtn.disabled = !isNameValid || !isEmailValid || !isPhoneValid || !selectedSlot || !satAckOk;
    }

    nameInput.addEventListener('input', updateConfirmBtn);
    phoneInput.addEventListener('input', function () { applyDashedPhoneInput(); updateConfirmBtn(); });
    phoneInput.addEventListener('change', function () { applyDashedPhoneInput(); updateConfirmBtn(); });
    phoneInput.addEventListener('blur', function () { applyDashedPhoneInput(); updateConfirmBtn(); });
    emailInput.addEventListener('input', updateConfirmBtn);
    if (satDepositCheckbox) satDepositCheckbox.addEventListener('change', updateConfirmBtn);

    // "Welcome back" recognition: once a valid phone or email is entered, quietly
    // ask the backend whether we've seen this client before (matched by phone OR
    // email). Privacy-safe — the backend returns only a yes/no + last visit, no
    // personal info — and we never auto-fill their name. Just a friendly nod that
    // keeps their booking tied to their existing history instead of a new record.
    let recognizeTimer = null;
    let lastRecognizeKey = '';
    function maybeRecognizeClient() {
        if (isReschedule || !welcomeBack) return;
        const phone = phoneInput.value.trim();
        const email = emailInput.value.trim();
        const phoneDigits = phone.replace(/\D/g, '');
        const emailOk = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
        if (phoneDigits.length < 10 && !emailOk) { welcomeBack.style.display = 'none'; lastRecognizeKey = ''; return; }
        const key = phoneDigits + '|' + (emailOk ? email.toLowerCase() : '');
        if (key === lastRecognizeKey) return; // already looked this exact pair up
        clearTimeout(recognizeTimer);
        recognizeTimer = setTimeout(function () {
            lastRecognizeKey = key;
            fetch(SCRIPT_PROXY, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ lookupClient: true, phone: phone, email: email }),
            })
                .then(function (r) { return r.json(); })
                .then(function (data) {
                    if (data && data.recognized) {
                        welcomeBack.textContent = data.lastBooked
                            ? 'Welcome back! We recognize you — last visit ' + data.lastBooked + '.'
                            : 'Welcome back! We recognize you.';
                        welcomeBack.style.display = 'block';
                    } else {
                        welcomeBack.style.display = 'none';
                    }
                })
                .catch(function () { lastRecognizeKey = ''; /* recognition is a nicety — fail silently */ });
        }, 600);
    }
    phoneInput.addEventListener('input', maybeRecognizeClient);
    emailInput.addEventListener('input', maybeRecognizeClient);

    // ---- Inspo pics ----
    // Each pic is shrunk on the phone and uploaded as soon as it's picked, so
    // Submit only has to send the ids. A pic that won't upload never blocks the
    // booking: the success screen asks them to DM it instead.
    const INSPO_MAX = 3;
    const INSPO_MAX_CHARS = 600000;
    const inspoThumbs = document.getElementById('inspo-thumbs');
    const inspoAdd = document.getElementById('inspo-add');
    const inspoAddLabel = document.getElementById('inspo-add-label');
    const inspoFile = document.getElementById('inspo-file');
    const inspoMsg = document.getElementById('inspo-msg');
    let inspoPics = [];

    function renderInspo() {
        inspoThumbs.innerHTML = '';
        inspoPics.forEach((pic, i) => {
            const el = document.createElement('div');
            el.className = 'inspo-thumb is-' + pic.state;
            const img = document.createElement('img');
            img.src = pic.dataUrl;
            img.alt = 'Inspo pic ' + (i + 1);
            el.appendChild(img);
            if (pic.state === 'uploading') {
                const sp = document.createElement('span');
                sp.className = 'spinner';
                el.appendChild(sp);
            }
            const rm = document.createElement('button');
            rm.type = 'button';
            rm.className = 'inspo-remove';
            rm.textContent = '×';
            rm.setAttribute('aria-label', 'Remove inspo pic ' + (i + 1));
            rm.addEventListener('click', () => {
                if (bookingSubmitInFlight) return;
                inspoPics = inspoPics.filter((p) => p !== pic);
                inspoMsg.textContent = '';
                renderInspo();
            });
            el.appendChild(rm);
            inspoThumbs.appendChild(el);
        });
        inspoAdd.hidden = inspoPics.length >= INSPO_MAX;
        inspoAddLabel.textContent = inspoPics.length ? 'Add another' : 'Add inspo pics';
    }

    async function shrinkInspo(file) {
        const url = URL.createObjectURL(file);
        try {
            const img = new Image();
            await new Promise((resolve, reject) => {
                img.onload = resolve;
                img.onerror = () => reject(new Error('unreadable'));
                img.src = url;
            });
            let side = 1400;
            for (let i = 0; i < 6; i++) {
                const scale = Math.min(1, side / Math.max(img.naturalWidth, img.naturalHeight));
                const canvas = document.createElement('canvas');
                canvas.width = Math.max(1, Math.round(img.naturalWidth * scale));
                canvas.height = Math.max(1, Math.round(img.naturalHeight * scale));
                const ctx = canvas.getContext('2d');
                ctx.fillStyle = '#fff'; // transparent PNGs would turn black as JPEG
                ctx.fillRect(0, 0, canvas.width, canvas.height);
                ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
                const out = canvas.toDataURL('image/jpeg', 0.8);
                if (out.length <= INSPO_MAX_CHARS) return out;
                side = Math.round(side * 0.75);
            }
            throw new Error('too_big');
        } finally {
            URL.revokeObjectURL(url);
        }
    }

    function uploadInspo(pic) {
        pic.state = 'uploading';
        renderInspo();
        pic.promise = (async () => {
            for (let attempt = 1; attempt <= 2 && !pic.id; attempt++) {
                try {
                    const res = await fetch(SCRIPT_PROXY, {
                        method: 'POST',
                        headers: { 'Content-Type': 'application/json' },
                        body: JSON.stringify({ uploadInspo: true, imageBase64: pic.dataUrl.split(',')[1] }),
                    });
                    const data = await res.json();
                    if (data && data.status === 'success' && data.photoId) pic.id = data.photoId;
                } catch (e) { /* retried, then marked failed below */ }
            }
            pic.state = pic.id ? 'done' : 'failed';
            if (!pic.id && inspoPics.indexOf(pic) >= 0) {
                inspoMsg.textContent = 'A pic didn’t upload. We’ll try again when you submit.';
            }
            renderInspo();
        })();
        return pic.promise;
    }

    if (inspoAdd && inspoFile) {
        inspoAdd.addEventListener('click', () => { if (!bookingSubmitInFlight) inspoFile.click(); });
        inspoFile.addEventListener('change', async () => {
            const files = Array.from(inspoFile.files || []);
            inspoFile.value = ''; // so picking the same photo again still fires
            inspoMsg.textContent = '';
            for (const file of files) {
                if (inspoPics.length >= INSPO_MAX) {
                    inspoMsg.textContent = 'You can add up to ' + INSPO_MAX + ' pics.';
                    break;
                }
                try {
                    const dataUrl = await shrinkInspo(file);
                    if (inspoPics.length >= INSPO_MAX || bookingSubmitInFlight) break;
                    const pic = { dataUrl: dataUrl, state: 'uploading', id: '' };
                    inspoPics.push(pic);
                    uploadInspo(pic);
                } catch (e) {
                    inspoMsg.textContent = 'That photo couldn’t be opened. Try a screenshot of it instead.';
                }
            }
        });
    }

    /** Finish (or retry) uploads, but never hold the booking up for more than 20s. */
    async function settleInspoUploads() {
        if (!inspoPics.length) return;
        const all = Promise.all(inspoPics.map((p) => (p.state === 'failed' ? uploadInspo(p) : p.promise)));
        await Promise.race([all, new Promise((r) => setTimeout(r, 20000))]);
    }

    let bookingSubmitInFlight = false;

    confirmBtn.addEventListener('click', async () => {
        if (bookingSubmitInFlight) return;
        if (!selectedSlot || !nameInput.value.trim()) return;
        if (!isReschedule && !hasFirstAndLastName(nameInput.value)) { if (nameHint) nameHint.style.display = 'block'; return; }
        if (needsSaturdayDepositAck() && !(satDepositCheckbox && satDepositCheckbox.checked)) return;

        bookingSubmitInFlight = true;
        const originalBtnText = confirmBtn.innerHTML;
        confirmBtn.classList.add('is-submitting');
        confirmBtn.setAttribute('aria-busy', 'true');
        confirmBtn.innerHTML = '<span class="spinner" aria-hidden="true"></span>';
        bookError.innerHTML = '';

        if (!isReschedule) await settleInspoUploads();
        const inspoPhotoIds = inspoPics.map((p) => p.id).filter(Boolean);
        const inspoMissed = inspoPics.length - inspoPhotoIds.length;

        const bookingData = isReschedule
            ? {
                reschedule: true,
                eventId: rescheduleEventId,
                token: rescheduleToken,
                date: selectedDate,
                time: selectedSlot,
            }
            : {
                clientName: nameInput.value.trim(),
                phone: phoneInput.value.trim(),
                email: emailInput.value.trim(),
                service: serviceNames,
                date: selectedDate,
                time: selectedSlot,
                durationMinutes: serviceMinutes,
                clientNotes: notesInput && notesInput.value ? notesInput.value.trim() : '',
                inspoPhotoIds: inspoPhotoIds,
                saturdayDepositAck: needsSaturdayDepositAck(),
            };

        // These are real, final answers from the server — never retry them.
        const DEFINITIVE_BOOKING_ERRORS = [
            'date_outside_booking_window', 'date_too_soon', 'invalid_day_or_time',
            'slot_unavailable', 'saturday_deposit_ack_required', 'blocked',
            'bad_date', 'bad_time', 'bad_datetime', 'bad_phone',
        ];
        const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
        // A booking can succeed on Google while the proxy times out (its function
        // is killed near 10s, before Google finishes) — the client then sees a 502
        // for a booking that actually went through. Retrying the SAME slot is safe:
        // the server recognises the client's own hold and returns success
        // (idempotent), so we retry quietly on transport failures / server_busy
        // before surfacing anything. Reschedule keeps a single attempt.
        const maxAttempts = isReschedule ? 1 : 3;

        try {
            let succeeded = false;
            let lastErr = null;
            let lastKind = 'transport'; // 'transport' = maybe went through; 'busy' = definitely not
            for (let attempt = 1; attempt <= maxAttempts && !succeeded; attempt++) {
                let res, data;
                try {
                    res = await fetch(SCRIPT_PROXY, {
                        method: 'POST',
                        headers: { 'Content-Type': 'application/json' },
                        body: JSON.stringify(bookingData),
                    });
                    data = await res.json().catch(() => ({}));
                } catch (netErr) {
                    lastErr = netErr; lastKind = 'transport'; // network/abort — may have landed
                    if (attempt < maxAttempts) { await sleep(1500 * attempt); }
                    continue;
                }
                if (res.ok && data && data.status === 'success') { succeeded = true; break; }
                const apiMsg = data && data.message;
                if (apiMsg && DEFINITIVE_BOOKING_ERRORS.indexOf(apiMsg) >= 0) {
                    const e = new Error(apiMsg); e.apiMessage = apiMsg; throw e; // stop, show it
                }
                // server_busy means the lock wasn't taken — nothing was created, safe
                // to retry fresh. Anything else (502/timeout/empty) may have landed.
                lastKind = apiMsg === 'server_busy' ? 'busy' : 'transport';
                lastErr = new Error(apiMsg || (data && data.reason) || ('http_' + (res && res.status)));
                if (attempt < maxAttempts) { await sleep(1500 * attempt); }
            }

            if (!succeeded) {
                const e = lastErr || new Error('failed');
                e.transportKind = lastKind;
                throw e;
            }

            document.getElementById('booking-flow').style.display = 'none';
            document.querySelector('.booking-page .form-section:first-of-type').style.display = 'none';
            if (successBlock) successBlock.style.display = 'block';
            if (isReschedule && successTitle) {
                successTitle.textContent = 'Appointment rescheduled';
                if (successMessage) {
                    successMessage.textContent = 'Check your email for the updated date and time.';
                    successMessage.style.display = 'block';
                }
            }
            const successInspo = document.getElementById('success-inspo');
            if (successInspo && inspoMissed) {
                successInspo.textContent = 'Next steps: ' + (inspoPhotoIds.length ? 'some of your inspo pics' : 'your inspo pics') + ' didn’t upload, so please DM them to me on instagram @ronisnailstudio';
            } else if (successInspo && inspoPhotoIds.length) {
                successInspo.textContent = 'I got your inspo! If you have any more pics, DM them to me on instagram @ronisnailstudio';
            }
            const ae = document.activeElement;
            if (ae && typeof ae.blur === 'function') ae.blur();
            requestAnimationFrame(() => {
                if (successBlock) {
                    successBlock.scrollIntoView({ block: 'start', behavior: 'instant' });
                }
            });
        } catch (err) {
            const apiMsg = err && err.apiMessage;
            const msg =
                apiMsg === 'date_outside_booking_window'
                    ? 'That date is outside the booking window. You can book from two days ahead through one month from today—refresh and choose an open date.'
                    : apiMsg === 'date_too_soon'
                      ? 'Appointments must be booked at least two days in advance (not today or tomorrow). Please pick a later date.'
                      : apiMsg === 'invalid_day_or_time'
                        ? 'That day or time isn’t available. Refresh the page and choose an open slot from the calendar.'
                        : apiMsg === 'slot_unavailable'
                          ? 'Someone just took that time. The times above are now up to date — please pick another.'
                          : apiMsg === 'server_busy'
                            ? 'We’re handling a lot of requests right now. Please wait a moment and try again.'
                            : apiMsg === 'saturday_deposit_ack_required'
                              ? 'Saturday appointments require a $50 deposit. Please check the deposit box above before submitting.'
                              : apiMsg === 'bad_phone'
                                ? 'Please enter a valid 10-digit phone number (e.g. 555-123-4567).'
                                : apiMsg === 'blocked'
                                ? 'Booking isn’t available for these details. We’re not able to take this appointment — thank you for understanding.'
                                : (err && err.transportKind === 'busy')
                                  ? 'We’re handling a lot of requests right now. Please wait a moment and try again.'
                                  : 'We couldn’t confirm your booking just now, but it may already have gone through. Please check your email for a confirmation before booking again — if nothing arrives in a few minutes, contact Roni and we’ll sort it out.';
            bookError.innerHTML = `<div class="booking-error">${msg}</div>`;
            if (apiMsg === 'slot_unavailable') refreshAfterTakenSlot();
            confirmBtn.classList.remove('is-submitting');
            confirmBtn.removeAttribute('aria-busy');
            confirmBtn.innerHTML = originalBtnText;
            bookingSubmitInFlight = false;
            updateConfirmBtn();
        }
    });

    function populateServiceTags(namesBlob) {
        tagsContainer.innerHTML = '';
        if (!namesBlob) return;
        String(namesBlob).split(',').forEach(name => {
            const t = name.trim();
            if (!t) return;
            const tag = document.createElement('span');
            tag.className = 'service-tag';
            tag.textContent = safeDecodeURIComponent(t);
            tagsContainer.appendChild(tag);
        });
    }

    async function initBooking() {
        let ignoreEventId = '';
        busyLoadFailed = false;

        if (isReschedule) {
            if (!rescheduleEventId || !rescheduleToken) {
                bookingFlow.innerHTML =
                    '<p style="font-style:italic;color:var(--text-muted);text-align:center;padding:2rem;">This reschedule link is invalid or incomplete. Use the link from your reminder email, or <a href="index.html">book from the site</a>.</p>';
                return;
            }
            if (selectionsHeading) selectionsHeading.textContent = 'Reschedule — your services';
            if (backLink) {
                backLink.textContent = 'Back to home';
                backLink.href = 'index.html';
            }
            let meta;
            try {
                meta = await loadJsonpTwice_(() => loadRescheduleMetaJsonp(SCRIPT_PROXY, rescheduleEventId, rescheduleToken));
            } catch (e1) {
                try {
                    meta = await loadJsonpTwice_(() => loadRescheduleMetaJsonp(SCRIPT_DIRECT, rescheduleEventId, rescheduleToken));
                } catch (e2) {
                    meta = null;
                }
            }
            if (!meta || !meta.ok) {
                bookingFlow.innerHTML =
                    '<p style="font-style:italic;color:var(--text-muted);text-align:center;padding:2rem;">We could not load this appointment. It may already be cancelled or the link expired. <a href="index.html">Return home</a>.</p>';
                return;
            }
            serviceIds = 'reschedule';
            serviceNames = meta.service;
            serviceMinutes = Math.max(30, Number(meta.durationMinutes) || 60);
            nameInput.value = meta.clientName || '';
            phoneInput.value = meta.phone || '';
            emailInput.value = meta.email || '';
            nameInput.readOnly = true;
            phoneInput.readOnly = true;
            emailInput.readOnly = true;
            nameInput.style.opacity = '0.85';
            phoneInput.style.opacity = '0.85';
            emailInput.style.opacity = '0.85';
            confirmBtn.textContent = 'Confirm new time';
            const notesFieldEl = document.getElementById('client-notes-field');
            if (notesFieldEl) notesFieldEl.style.display = 'none';
            // Do not strip this event from busy times: until they confirm, it still occupies the calendar.
            // Ignoring it made overlapping slots (e.g. 3:00 for a 75m appt after 2:30) look falsely open.
        } else if (!serviceIds) {
            bookingFlow.innerHTML =
                '<p style="font-style:italic;color:var(--text-muted); text-align:center; padding: 2rem;">No services selected. <a href="index.html">Go back</a> and choose your services first.</p>';
            return;
        }

        const loadingEl = document.getElementById('calendar-loading');

        try {
            populateServiceTags(serviceNames);
            monthLabel.textContent = `${MONTHS[currentMonth]} ${currentYear}`;

            if (priceStr && timeStr && !isReschedule) {
                const summaryInfo = document.createElement('div');
                summaryInfo.className = 'summary-info-lite';
                const p = safeDecodeURIComponent(priceStr);
                const t = safeDecodeURIComponent(timeStr);
                summaryInfo.innerHTML = `
            <p>Estimated Total: <strong>${p.replace(/</g, '&lt;')}</strong></p>
            <p>Estimated Time: <strong>${t.replace(/</g, '&lt;')}</strong></p>
        `;
                tagsContainer.after(summaryInfo);
            }

            const live = Promise.all([loadWorkHours(), fetchBusyTimes(ignoreEventId)]);
            if (!isReschedule && takePrefetchedAvailability()) {
                // Paint now, then quietly swap in the live copy. A time already
                // picked is left alone: the server checks it again on submit.
                live.then(([, ok]) => {
                    if (!ok) return;
                    if (!selectedDate) goToFirstOpenMonthUnlessBrowsing();
                    renderCalendar();
                    if (selectedDate && !selectedSlot) renderTimeSlots(selectedDate);
                }).catch(() => {});
            } else {
                const [, busyOk] = await live;
                busyLoadFailed = !busyOk;
            }
        } finally {
            if (busyLoadFailed) showAvailabilityLoadError();
            else {
                goToFirstOpenMonth();
                renderCalendar();
            }
            if (loadingEl) {
                loadingEl.hidden = true;
                loadingEl.style.display = 'none';
                loadingEl.setAttribute('aria-hidden', 'true');
            }
        }
    }

    initBooking().catch(() => {
        bookingFlow.innerHTML =
            '<p style="text-align:center;padding:2rem;color:var(--text-muted);">Something went wrong loading the calendar. Please refresh or try again later.</p>';
    });
}

if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', bootBookingPage);
} else {
    bootBookingPage();
}
