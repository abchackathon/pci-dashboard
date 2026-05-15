(() => {
    const STORAGE_KEY = 'pciDashboardChatSettings';

    const els = {
        messages: null,
        form: null,
        input: null,
        send: null,
        endpoint: null,
        includeContext: null,
        save: null,
        clear: null
    };

    const state = {
        messages: []
    };

    const defaultSettings = {
        endpoint: '',
        includeContext: 'yes'
    };

    const settings = loadSettings();

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', init);
    }
    else {
        init();
    }

    function init() {
        cacheElements();
        if (!els.messages || !els.form) {
            return;
        }

        hydrateSettings();
        bindEvents();
        renderSystemIntro();
    }

    function cacheElements() {
        els.messages = document.getElementById('chatMessages');
        els.form = document.getElementById('chatForm');
        els.input = document.getElementById('chatInput');
        els.send = document.getElementById('chatSend');
        els.endpoint = document.getElementById('chatEndpoint');
        els.includeContext = document.getElementById('chatIncludeContext');
        els.save = document.getElementById('chatSave');
        els.clear = document.getElementById('chatClear');
    }

    function bindEvents() {
        els.form.addEventListener('submit', async (event) => {
            event.preventDefault();
            const text = (els.input.value || '').trim();
            if (!text) {
                return;
            }
            els.input.value = '';
            await sendMessage(text);
        });

        els.save.addEventListener('click', () => {
            settings.endpoint = (els.endpoint.value || '').trim();
            settings.includeContext = els.includeContext.value === 'no' ? 'no' : 'yes';
            persistSettings(settings);
            pushSystem(`Saved settings. ${settings.endpoint ? 'Proxy endpoint set.' : 'No proxy endpoint set.'}`);
        });

        els.clear.addEventListener('click', () => {
            state.messages = [];
            els.messages.innerHTML = '';
            renderSystemIntro();
        });
    }

    function hydrateSettings() {
        els.endpoint.value = settings.endpoint || '';
        els.includeContext.value = settings.includeContext === 'no' ? 'no' : 'yes';
    }

    function renderSystemIntro() {
        pushSystem('Hi! If no proxy endpoint is configured, I can still answer basic questions using the dashboard data (demo mode). For full ChatGPT answers, set a server-side proxy endpoint in Chat settings.');
    }

    async function sendMessage(text) {
        pushUser(text);

        if (!settings.endpoint) {
            const reply = localReply(text);
            pushAssistant(reply);
            return;
        }

        setBusy(true);
        try {
            const payload = {
                message: text,
                context: settings.includeContext === 'yes' ? buildDashboardContext() : null
            };

            const response = await fetch(settings.endpoint, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(payload)
            });

            if (!response.ok) {
                const body = await safeReadText(response);
                throw new Error(`Proxy returned ${response.status}. ${body ? `Body: ${body}` : ''}`.trim());
            }

            const data = await response.json();
            const reply = typeof data?.reply === 'string' ? data.reply : '';
            if (!reply) {
                throw new Error('Proxy response missing "reply" string.');
            }

            pushAssistant(reply);
        }
        catch (error) {
            pushSystem(`Chat failed: ${error?.message || 'Unknown error'}`);
        }
        finally {
            setBusy(false);
        }
    }

    function buildDashboardContext() {
        const raw = window.COMPLIANCE_DATA || null;
        const safeSource = raw?.source
            ? {
                fileCount: raw.source.fileCount,
                firstDate: raw.source.firstDate,
                lastDate: raw.source.lastDate,
                latestFile: raw.source.latestFile
            }
            : null;

        const mids = Array.isArray(raw?.latestMids) ? raw.latestMids : [];
        const sample = mids.slice(0, 60).map((mid) => ({
            delegate: mid.delegate,
            mid: mid.mid,
            programStatus: mid.programStatus,
            overallCompliance: mid.overallCompliance,
            validationStatus: mid.validationStatus,
            saqComplianceStatus: mid.saqComplianceStatus,
            scanRequired: mid.scanRequired,
            scanComplianceStatus: mid.scanComplianceStatus
        }));

        return {
            source: safeSource,
            sampleMids: sample,
            notes: 'This context is a small, redacted sample. Contact names/emails are excluded.'
        };
    }

    function localReply(text) {
        const raw = window.COMPLIANCE_DATA || null;
        const mids = Array.isArray(raw?.latestMids) ? raw.latestMids : [];
        if (!mids.length) {
            return 'I do not see any dashboard data loaded yet. If this is GitHub Pages, it should load sample data; otherwise generate `dashboard-data.js` and reload.';
        }

        const query = String(text || '').trim().toLowerCase();
        const groups = summarizeGroups(mids);

        if (/(help|what can you do|commands)/i.test(query)) {
            return [
                'Demo mode examples:',
                '- "summary" (overall counts)',
                '- "least compliant groups" (lowest compliance first)',
                '- "top blockers" (most common reasons for non-compliance)',
                '- "delegate DELEGATE-ALPHA" (delegate details)',
                '',
                'For full natural-language answers, set a proxy endpoint.'
            ].join('\n');
        }

        if (/(summary|overview|totals|kpi)/i.test(query)) {
            const totals = groups.reduce((acc, g) => {
                acc.groups += 1;
                acc.mids += g.total;
                acc.compliant += g.compliant;
                return acc;
            }, { groups: 0, mids: 0, compliant: 0 });
            const nonCompliant = totals.mids - totals.compliant;
            const rate = totals.mids ? (totals.compliant / totals.mids) * 100 : 0;
            return [
                `Groups: ${formatNumber(totals.groups)}`,
                `MIDs: ${formatNumber(totals.mids)}`,
                `Compliant MIDs: ${formatNumber(totals.compliant)}`,
                `Non-compliant MIDs: ${formatNumber(nonCompliant)}`,
                `MID compliance rate: ${rate.toFixed(1)}%`
            ].join('\n');
        }

        if (/(least compliant|lowest compliance|worst groups|riskiest)/i.test(query)) {
            const worst = [...groups]
                .sort((a, b) => a.rate - b.rate || b.nonCompliant - a.nonCompliant || b.total - a.total || a.delegate.localeCompare(b.delegate))
                .slice(0, 8);
            return [
                'Lowest compliance groups:',
                ...worst.map((g) => `- ${g.delegate}: ${g.compliant}/${g.total} compliant (${g.rate.toFixed(1)}%), top blockers: ${formatTopReasons(g)}`)
            ].join('\n');
        }

        if (/(top blockers|blockers|reasons)/i.test(query)) {
            const counts = new Map();
            for (const g of groups) {
                for (const [reason, count] of g.reasonCounts.entries()) {
                    counts.set(reason, (counts.get(reason) || 0) + count);
                }
            }
            const top = Array.from(counts.entries())
                .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))
                .slice(0, 8);
            return [
                'Top non-compliance blockers (count of affected MIDs):',
                ...top.map(([reason, count]) => `- ${reason}: ${formatNumber(count)}`)
            ].join('\n');
        }

        const delegateMatch = query.match(/\bdelegate\b\s+([a-z0-9._-]+)/i) || query.match(/\b([a-z0-9._-]+)\b/i);
        if (delegateMatch) {
            const needle = delegateMatch[1].toUpperCase();
            const hit = groups.find((g) => String(g.delegate || '').toUpperCase() === needle);
            if (hit) {
                return [
                    `Delegate: ${hit.delegate}`,
                    `MIDs: ${formatNumber(hit.total)} | Compliant: ${formatNumber(hit.compliant)} | Non-compliant: ${formatNumber(hit.nonCompliant)} | Rate: ${hit.rate.toFixed(1)}%`,
                    hit.topReasons.length ? `Top blockers: ${formatTopReasons(hit)}` : 'Top blockers: none'
                ].join('\n');
            }
        }

        return 'Demo mode: try "summary", "least compliant groups", or "top blockers". For full ChatGPT answers, set a proxy endpoint in Chat settings.';
    }

    function summarizeGroups(mids) {
        const map = new Map();
        for (const mid of mids) {
            const delegate = mid.delegate || 'Unknown';
            if (!map.has(delegate)) {
                map.set(delegate, {
                    delegate,
                    total: 0,
                    compliant: 0,
                    nonCompliant: 0,
                    rate: 0,
                    reasonCounts: new Map(),
                    topReasons: []
                });
            }
            const group = map.get(delegate);
            group.total += 1;
            const ok = isMidCompliant(mid);
            if (ok) {
                group.compliant += 1;
            }
            else {
                for (const reason of getMidReasons(mid)) {
                    group.reasonCounts.set(reason, (group.reasonCounts.get(reason) || 0) + 1);
                }
            }
        }
        const output = Array.from(map.values());
        for (const group of output) {
            group.nonCompliant = group.total - group.compliant;
            group.rate = group.total ? (group.compliant / group.total) * 100 : 0;
            group.topReasons = Array.from(group.reasonCounts.entries())
                .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))
                .slice(0, 3)
                .map(([reason, count]) => ({ reason, count }));
        }
        return output;
    }

    function isMidCompliant(mid) {
        return Boolean(mid?.overallCompliance) &&
            mid?.validationStatus === 'VALIDATED' &&
            mid?.saqComplianceStatus === 'COMPLIANT' &&
            (!mid?.scanRequired || mid?.scanComplianceStatus === 'COMPLIANT');
    }

    function getMidReasons(mid) {
        if (isMidCompliant(mid)) {
            return [];
        }
        const reasons = [];
        if (mid?.validationStatus === 'VALIDATIONEXPIRED') {
            reasons.push('Validation Expired');
        }
        else if (mid?.validationStatus === 'NEVERVALIDATED') {
            reasons.push('Never Validated');
        }
        if (mid?.saqComplianceStatus === 'NOTCOMPLIANT') {
            reasons.push('SAQ Not Compliant');
        }
        else if (mid?.saqComplianceStatus === 'PARTIALLY_COMPLIANT') {
            reasons.push('SAQ Partially Compliant');
        }
        if (mid?.scanRequired && mid?.scanComplianceStatus !== 'COMPLIANT') {
            reasons.push('Scan Not Compliant');
        }
        return Array.from(new Set(reasons));
    }

    function formatTopReasons(group) {
        if (!group?.topReasons?.length) {
            return 'none';
        }
        return group.topReasons.map((r) => `${r.reason} (${formatNumber(r.count)})`).join(', ');
    }

    function formatNumber(value) {
        return new Intl.NumberFormat('en-US').format(value || 0);
    }

    function setBusy(isBusy) {
        els.send.disabled = isBusy;
        els.input.disabled = isBusy;
        els.send.textContent = isBusy ? 'Sending…' : 'Send';
    }

    function pushSystem(text) {
        push({ role: 'system', text });
    }

    function pushUser(text) {
        push({ role: 'user', text });
    }

    function pushAssistant(text) {
        push({ role: 'assistant', text });
    }

    function push(message) {
        state.messages.push(message);
        const node = document.createElement('div');
        node.className = `chat-message ${message.role}`;
        node.innerHTML = `
            <div class="chat-bubble">
                <div class="chat-role">${escapeHtml(labelFor(message.role))}</div>
                <div class="chat-text">${escapeHtml(message.text)}</div>
            </div>
        `;
        els.messages.appendChild(node);
        els.messages.scrollTop = els.messages.scrollHeight;
    }

    function labelFor(role) {
        if (role === 'user') return 'You';
        if (role === 'assistant') return 'Assistant';
        return 'Info';
    }

    function loadSettings() {
        try {
            const raw = window.localStorage.getItem(STORAGE_KEY);
            if (!raw) return { ...defaultSettings };
            const parsed = JSON.parse(raw);
            return {
                endpoint: typeof parsed?.endpoint === 'string' ? parsed.endpoint : '',
                includeContext: parsed?.includeContext === 'no' ? 'no' : 'yes'
            };
        }
        catch {
            return { ...defaultSettings };
        }
    }

    function persistSettings(next) {
        window.localStorage.setItem(STORAGE_KEY, JSON.stringify(next));
    }

    async function safeReadText(response) {
        try {
            return await response.text();
        }
        catch {
            return '';
        }
    }

    function escapeHtml(value) {
        return String(value ?? '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&#039;');
    }
})();

