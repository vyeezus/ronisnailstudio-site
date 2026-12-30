// --- SQUARE BOOKING INTEGRATION SETTINGS ---
const SQUARE_BASE_URL = 'https://book.squareup.com/appointments/j6m5t42kcalyv4/location/LZHF8SWPV4XF9/services';

// Square Service Map — 1:1 with live Square menu
const SQUARE_SERVICE_MAP = {
    // Gel Overlay (Structure Gel)
    'sg-new': 'ET7ZTD5JVABTPXX5MGNKEYY3',       // Overlay (New Set) - $80
    'sg-refill': 'FQQ37Z4R2XSSXW5Y2JIPGWVH',     // Refill - $75
    'sg-removal-new': 'KZ7ALKL2DCYEAWL3BD6DFAKO', // Removal + New Set - $90

    // Gel Extensions (Gel X)
    'gx-short': 'ACY3LO4YLNVHCZJERWGG4R5E',           // Gel X Short - $75
    'gx-medium': 'NPHFBTB3UAZEEMACAX5KKKEU',          // Gel X Medium - $80
    'gx-long': 'VP7ZSRXCRGQGCX7QXRPTLHOW',            // Gel X Long - $90
    'gx-removal-short': 'Q3J63Y3FKJP5RPZ55TSURO6M',   // Removal + Gel X Short - $85
    'gx-removal-medium': 'B2GELF7B25XZVBXG5IZE6F2L',  // Removal + Gel X Medium - $90
    'gx-removal-long': 'C3LDH3JNIKUUAQN3IOIQK5YH',    // Removal + Gel X Long - $100

    // Add-on with Gel X Short/Medium/Long only — replace value with Square catalog ID when the item exists
    'gel-x-removal-addon': 'gel-x-removal-addon',

    // Removals — replace with your Square catalog ID when available
    'foreign-soakoff': 'foreign-soakoff',

    // Design Tiers (ADD-ON)
    'tier1': 'QVWJPPNRPTT2BWKDUHXUYBEG',  // Tier 1: Simple Art - $10-20
    'tier2': 'DWYX3BHATZ6WDHKUNQC23PPP',   // Tier 2: Moderate Art - $20-40
    'tier3': 'BJM3MWA2GQCZS6HPQFU63XJX',  // Tier 3: Advanced Art - $40-60
    'tier4': 'NLBDWZQDGENWRCFVHZGPU3HD'    // Tier 4: Extreme Art - $60-80+
};
// ------------------------------------------

/** Base services that include removal work — Tier 4 art adds 10m (not 60m) on top of these. */
const REMOVAL_BASE_FOR_TIER4_TIME = {
    'sg-removal-new': true,
    'gx-removal-short': true,
    'gx-removal-medium': true,
    'gx-removal-long': true,
};

/** Gel X extension bases that may pair with the optional Gel X removal add-on */
const GEL_X_EXTENSION_BASES = {
    'gx-short': true,
    'gx-medium': true,
    'gx-long': true,
};

/** Warm HTTP cache for the booking flow once the user can tap Book (helps mobile a lot). */
const BOOKING_JS_HREF = 'booking-v3.js?v=fast_cal_v1';
let bookingPrefetchStarted = false;
/**
 * Fetch open times while the client is still choosing, so the calendar can paint
 * at once. booking-v3.js always re-checks with a live copy.
 */
const AVAILABILITY_KEY = 'booking_availability_v1';
let availabilityFetchedAt = 0;
async function prefetchAvailability() {
    if (Date.now() - availabilityFetchedAt < 60000) return;
    availabilityFetchedAt = Date.now();
    try {
        const get = (qs) => fetch('/api/booking' + qs).then((r) => (r.ok ? r.json() : Promise.reject(r.status)));
        const [busy, hours] = await Promise.all([get(''), get('?action=work_hours')]);
        if (!Array.isArray(busy) || !hours || typeof hours !== 'object') return;
        sessionStorage.setItem(AVAILABILITY_KEY, JSON.stringify({ at: Date.now(), busy, hours }));
    } catch (e) {
        availabilityFetchedAt = 0; // the booking page loads its own copy anyway
    }
}

function prefetchBookingAssets() {
    if (bookingPrefetchStarted) return;
    bookingPrefetchStarted = true;
    [['prefetch', 'booking.html'], ['prefetch', BOOKING_JS_HREF]].forEach(([rel, href]) => {
        const link = document.createElement('link');
        link.rel = rel;
        link.href = href;
        document.head.appendChild(link);
    });
}

/**
 * 2027 menu: switches itself on at midnight Eastern, Jan 1 2027. Until then the
 * page shows the 2026 menu that is written in index.html.
 */
const MENU_2027_AT_MS = Date.parse('2027-01-01T00:00:00-05:00');
function applyMenu2027() {
    const manicure = document.querySelector('input[name="base-service"][value="sg-new"]');
    if (!manicure || manicure.dataset.price === '85') return;
    const row = manicure.closest('label');
    manicure.dataset.price = '85';
    row.querySelector('h3').textContent = 'Structured Gel Manicure';
    row.querySelector('.price').textContent = '$85';

    // Removal is part of the manicure now, so it is no longer its own service.
    ['sg-refill', 'sg-removal-new'].forEach((value) => {
        const old = document.querySelector(`input[name="base-service"][value="${value}"]`);
        if (!old) return;
        if (old.checked) manicure.checked = true;
        old.closest('label').remove();
    });
    const tier4 = document.querySelector('input[name="design-tier"][value="tier4"]');
    const tier4Desc = tier4 && tier4.closest('label').querySelector('.desc');
    if (tier4Desc) tier4Desc.textContent = tier4Desc.textContent.replace('With removal + new set or Gel-X removal', 'With Gel-X removal');
    document.querySelectorAll('.guide-item li').forEach((li) => {
        if (li.textContent.includes('$5 discount')) {
            li.querySelector('strong').textContent = '$10 discount';
        } else if (li.textContent.startsWith('Refills are recommended')) {
            li.textContent = 'Refills are recommended every 3 weeks.';
        }
    });
}

document.addEventListener('DOMContentLoaded', () => {
    const untilMenu2027 = MENU_2027_AT_MS - Date.now();
    if (untilMenu2027 <= 0) applyMenu2027();
    // A page left open across midnight switches too (setTimeout caps near 24 days).
    else if (untilMenu2027 < 20 * 86400000) setTimeout(() => { applyMenu2027(); calculateTotal(); }, untilMenu2027);

    // Booking Form Selectors
    const baseServices = document.querySelectorAll('input[name="base-service"]');
    const designTiers = document.querySelectorAll('input[name="design-tier"]');
    const foreignSoakoffCb = document.querySelector('input[name="addon-foreign-soakoff"]');
    const gelXRemovalCb = document.querySelector('input[name="addon-gel-x-removal"]');
    
    // Summary Selectors
    const summaryItems = document.getElementById('summary-items');
    const totalPriceEl = document.getElementById('total-price');
    const totalTimeEl = document.getElementById('total-time');

    // Policy Selectors
    const policyModal = document.getElementById('policy-modal');
    const openPolicyLink = document.getElementById('open-policy-link');
    const closeModalBtn = document.getElementById('close-modal');
    const modalAgreeBtn = document.getElementById('modal-agree-btn');
    const policyCheckbox = document.getElementById('policy-agree-checkbox');
    const bookBtn = document.getElementById('book-btn');

    /* --- CALCULATOR LOGIC --- */
    function formatTime(minutes) {
        const h = Math.floor(minutes / 60);
        const m = minutes % 60;
        if (h > 0 && m > 0) return `${h}h ${m}m`;
        if (h > 0) return `${h}h`;
        return `${m}m`;
    }

    function syncGelXRemovalAvailability() {
        const cb = document.querySelector('input[name="addon-gel-x-removal"]');
        if (!cb) return;
        const base = document.querySelector('input[name="base-service"]:checked');
        const ok = !!(base && GEL_X_EXTENSION_BASES[base.value]);
        const label = cb.closest('.addon-gel-x-removal-label');
        if (!ok) {
            cb.checked = false;
            cb.disabled = true;
            cb.setAttribute('aria-disabled', 'true');
            if (label) label.classList.add('addon-disabled');
        } else {
            cb.disabled = false;
            cb.removeAttribute('aria-disabled');
            if (label) label.classList.remove('addon-disabled');
        }
    }

    function calculateTotal() {
        syncGelXRemovalAvailability();
        summaryItems.innerHTML = '';
        let minPrice = 0;
        let maxPrice = 0;
        let totalTime = 0;

        // 1. Base Service
        const selectedBase = document.querySelector('input[name="base-service"]:checked');
        if (selectedBase) {
            const price = parseInt(selectedBase.dataset.price);
            const time = parseInt(selectedBase.dataset.time);
            minPrice += price;
            maxPrice += price;
            totalTime += time;

            const name = selectedBase.nextElementSibling.querySelector('h3').innerText;
            addSummaryItem(name, `$${price}`);
        }

        // 2. Design Tier
        const selectedTier = document.querySelector('input[name="design-tier"]:checked');
        const gelXRemovalOn =
            document.querySelector('input[name="addon-gel-x-removal"]') &&
            document.querySelector('input[name="addon-gel-x-removal"]').checked;
        if (selectedTier && selectedTier.value !== 'none') {
            const pMin = parseInt(selectedTier.dataset.priceMin);
            const pMax = parseInt(selectedTier.dataset.priceMax);
            let time = parseInt(selectedTier.dataset.time);
            const tier4RemovalContext =
                selectedBase &&
                (REMOVAL_BASE_FOR_TIER4_TIME[selectedBase.value] ||
                    (gelXRemovalOn && GEL_X_EXTENSION_BASES[selectedBase.value]));
            if (selectedTier.value === 'tier4' && tier4RemovalContext) {
                time = 10;
            }

            minPrice += pMin;
            maxPrice += pMax;
            totalTime += time;

            const name = selectedTier.nextElementSibling.querySelector('h3').innerText.trim();
            const tierPrice =
                selectedTier.value === 'tier4' ? `+$${pMin} - $${pMax}+` : `+$${pMin} - $${pMax}`;
            addSummaryItem(name, tierPrice);
        }

        const gelXRem = document.querySelector('input[name="addon-gel-x-removal"]');
        if (gelXRem && gelXRem.checked && selectedBase && GEL_X_EXTENSION_BASES[selectedBase.value]) {
            const gxp = parseInt(gelXRem.dataset.price, 10) || 10;
            const gxt = parseInt(gelXRem.dataset.time, 10) || 15;
            minPrice += gxp;
            maxPrice += gxp;
            totalTime += gxt;
            addSummaryItem('Gel X removal', `+$${gxp}`);
        }

        // 3. Foreign removal add-on (+$20, no extra appointment time when combined with a base service)
        const foreignCb = document.querySelector('input[name="addon-foreign-soakoff"]');
        if (foreignCb && foreignCb.checked) {
            minPrice += 20;
            maxPrice += 20;
            addSummaryItem('Foreign removal', '+$20');
            if (!selectedBase) {
                totalTime = 15;
            }
        }

        // 4. Nail repair: free, so Roni knows to expect it. 2+ nails adds 5 minutes.
        const repair = document.querySelector('input[name="addon-nail-repair"]:checked');
        if (repair && selectedBase) {
            totalTime += parseInt(repair.dataset.time, 10) || 0;
            addSummaryItem(repair.dataset.label, '$0');
        }

        // Update DOM
        if (minPrice === maxPrice) {
            totalPriceEl.innerText = `$${minPrice}`;
        } else {
            totalPriceEl.innerText = `$${minPrice} - $${maxPrice}`;
        }
        
        totalTimeEl.innerText = totalTime > 0 ? formatTime(totalTime) : '—';
        updateBookButton();
    }

    function addSummaryItem(name, priceStr) {
        const li = document.createElement('li');
        li.className = 'summary-item';
        li.innerHTML = `
            <span class="item-name">${name}</span>
            <span class="item-price">${priceStr}</span>
        `;
        summaryItems.appendChild(li);
    }

    function hasBookableSelection_() {
        const base = document.querySelector('input[name="base-service"]:checked');
        const fo = document.querySelector('input[name="addon-foreign-soakoff"]');
        return !!(base || (fo && fo.checked));
    }

    /* --- POLICY LOGIC --- */
    function updateBookButton() {
        bookBtn.disabled = !policyCheckbox.checked || !hasBookableSelection_();
        if (policyCheckbox.checked) {
            prefetchBookingAssets();
            prefetchAvailability();
        }
    }

    policyCheckbox.addEventListener('change', updateBookButton);

    bookBtn.addEventListener('click', () => {
        if (!hasBookableSelection_()) return;

        let squareServices = [];
        let serviceNames = [];

        // Grab Base Service Square ID + Name
        const selectedBase = document.querySelector('input[name="base-service"]:checked');
        if (selectedBase && SQUARE_SERVICE_MAP[selectedBase.value]) {
            squareServices.push(SQUARE_SERVICE_MAP[selectedBase.value]);
            serviceNames.push(selectedBase.nextElementSibling.querySelector('h3').innerText);
        }

        // Grab Design Tier Square ID + Name
        const selectedTier = document.querySelector('input[name="design-tier"]:checked');
        if (selectedTier && selectedTier.value !== 'none' && SQUARE_SERVICE_MAP[selectedTier.value]) {
            squareServices.push(SQUARE_SERVICE_MAP[selectedTier.value]);
            serviceNames.push(selectedTier.nextElementSibling.querySelector('h3').innerText.trim());
        }

        const gelXRemGo = document.querySelector('input[name="addon-gel-x-removal"]');
        if (
            gelXRemGo &&
            gelXRemGo.checked &&
            selectedBase &&
            GEL_X_EXTENSION_BASES[selectedBase.value] &&
            SQUARE_SERVICE_MAP['gel-x-removal-addon']
        ) {
            squareServices.push(SQUARE_SERVICE_MAP['gel-x-removal-addon']);
            serviceNames.push('Gel X removal');
        }

        const foreignCbGo = document.querySelector('input[name="addon-foreign-soakoff"]');
        if (foreignCbGo && foreignCbGo.checked && SQUARE_SERVICE_MAP['foreign-soakoff']) {
            squareServices.push(SQUARE_SERVICE_MAP['foreign-soakoff']);
            serviceNames.push('Foreign removal');
        }

        const repairGo = document.querySelector('input[name="addon-nail-repair"]:checked');
        if (repairGo && selectedBase) serviceNames.push(repairGo.dataset.label);

        // Grab Price/Time for the next page
        const totalPrice = totalPriceEl.innerText;
        const totalTime = totalTimeEl.innerText;

        const bookingUrl = `booking.html?services=${encodeURIComponent(squareServices.join(','))}&names=${encodeURIComponent(serviceNames.join(','))}&price=${encodeURIComponent(totalPrice)}&time=${encodeURIComponent(totalTime)}`;

        bookBtn.classList.add('is-navigating');
        bookBtn.setAttribute('aria-busy', 'true');
        bookBtn.innerHTML = '<span class="spinner" aria-hidden="true"></span>';

        const go = () => {
            window.location.href = bookingUrl;
        };
        // One frame so the spinner paints; double rAF added ~32ms before navigation on mobile.
        requestAnimationFrame(go);
    });

    function openModal(e) {
        if (e) e.preventDefault();
        policyModal.classList.add('active');
    }

    function closeModal() {
        policyModal.classList.remove('active');
    }

    openPolicyLink.addEventListener('click', openModal);
    closeModalBtn.addEventListener('click', closeModal);
    
    // Agreeing from the modal
    modalAgreeBtn.addEventListener('click', () => {
        policyCheckbox.checked = true;
        updateBookButton();
        closeModal();
    });

    // Close modal if clicked outside content
    policyModal.addEventListener('click', (e) => {
        if (e.target === policyModal) {
            closeModal();
        }
    });

    // Form Event listeners
    baseServices.forEach(el => el.addEventListener('change', calculateTotal));
    designTiers.forEach(el => el.addEventListener('change', calculateTotal));
    if (gelXRemovalCb) gelXRemovalCb.addEventListener('change', calculateTotal);
    if (foreignSoakoffCb) foreignSoakoffCb.addEventListener('change', calculateTotal);
    // Checkboxes so a tap can undo the choice, but only one of the two at a time.
    const repairCbs = document.querySelectorAll('input[name="addon-nail-repair"]');
    repairCbs.forEach((cb) => cb.addEventListener('change', () => {
        if (cb.checked) repairCbs.forEach((other) => { if (other !== cb) other.checked = false; });
        calculateTotal();
    }));

    setTimeout(prefetchAvailability, 1200);

    // Initial calculation setup
    calculateTotal();
    updateBookButton();
});
