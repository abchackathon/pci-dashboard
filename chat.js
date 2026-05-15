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
        pushSystem('Hi! To enable embedded chat, set a server-side proxy endpoint in Chat settings. If you don’t have one, use “Open ChatGPT”.');
    }

    async function sendMessage(text) {
        pushUser(text);

        if (!settings.endpoint) {
            pushSystem('No proxy endpoint configured. Open ChatGPT or set a proxy endpoint in Chat settings.');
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

