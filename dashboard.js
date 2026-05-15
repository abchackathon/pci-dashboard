(() => {
    const data = window.COMPLIANCE_DATA;

    if (!data) {
        document.body.innerHTML = '<main class="empty-state">Dashboard data was not found. Run scripts/Build-ComplianceData.ps1 to generate dashboard-data.js.</main>';
        return;
    }

    const state = {
        scope: 'current',
        status: 'all',
        sort: 'risk',
        query: '',
        selectedDelegate: '',
        page: 1,
        pageSize: 80
    };

    const scopeLabels = {
        current: 'Open MIDs',
        all: 'All MIDs in export'
    };

    const statusLabels = {
        full: 'Fully compliant',
        partial: 'Partially compliant',
        none: 'Not compliant'
    };

    const blockerClassNames = {
        'SAQ Not Compliant': 'saq-not',
        'SAQ Partially Compliant': 'saq-partial',
        'Scan Not Compliant': 'scan-not',
        'Validation Expired': 'validation-expired',
        'Never Validated': 'never-validated'
    };

    const els = {};
    let allGroups = [];
    let filteredGroups = [];

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', init);
    }
    else {
        init();
    }

    function init() {
        cacheElements();
        hydrateHeader();
        bindEvents();
        render();
    }

    function cacheElements() {
        [
            'sourceMeta',
            'latestSnapshot',
            'searchInput',
            'scopeSelect',
            'statusSelect',
            'sortSelect',
            'metricMids',
            'metricCompliantMids',
            'metricNonCompliantMids',
            'metricGroups',
            'metricFull',
            'metricNone',
            'metricRate',
            'resultCount',
            'pager',
            'groupsTableBody',
            'detailStatus',
            'detailTitle',
            'detailSubtitle',
            'detailMetrics',
            'detailReason',
            'delegateTrend',
            'blockerList',
            'midList'
        ].forEach((id) => {
            els[id] = document.getElementById(id);
        });
    }

    function hydrateHeader() {
        els.latestSnapshot.textContent = formatDate(data.source.lastDate);
        els.sourceMeta.textContent = `${formatNumber(data.source.fileCount)} snapshots from ${formatDate(data.source.firstDate)} to ${formatDate(data.source.lastDate)}. Latest file: ${data.source.latestFile}`;
    }

    function bindEvents() {
        els.scopeSelect.addEventListener('change', () => {
            state.scope = els.scopeSelect.value;
            state.page = 1;
            state.selectedDelegate = '';
            render();
        });

        els.statusSelect.addEventListener('change', () => {
            state.status = els.statusSelect.value;
            state.page = 1;
            render();
        });

        els.sortSelect.addEventListener('change', () => {
            state.sort = els.sortSelect.value;
            state.page = 1;
            render();
        });

        els.searchInput.addEventListener('input', debounce(() => {
            state.query = els.searchInput.value.trim().toLowerCase();
            state.page = 1;
            render();
        }, 120));
    }

    function render() {
        allGroups = buildGroups(state.scope);
        filteredGroups = filterAndSortGroups(allGroups);

        if (!state.selectedDelegate || !filteredGroups.some((group) => group.delegate === state.selectedDelegate)) {
            state.selectedDelegate = filteredGroups[0]?.delegate || '';
        }

        renderMetrics(allGroups);
        renderGroupTable();
        renderDetail();
    }

    function buildGroups(scope) {
        const map = new Map();

        for (const mid of data.latestMids) {
            if (!isInScope(mid, scope)) {
                continue;
            }

            if (!map.has(mid.delegate)) {
                map.set(mid.delegate, {
                    delegate: mid.delegate,
                    accountName: '',
                    total: 0,
                    compliant: 0,
                    seenMids: new Set(),
                    contacts: new Set(),
                    mids: [],
                    reasonCounts: new Map()
                });
            }

            const group = map.get(mid.delegate);
            if (mid.contact) {
                group.contacts.add(mid.contact);
            }

            if (group.seenMids.has(mid.mid)) {
                continue;
            }

            group.seenMids.add(mid.mid);
            group.total += 1;
            const midCompliant = getMidCompliance(mid);

            if (midCompliant) {
                group.compliant += 1;
            }

            if (!group.accountName && (mid.mid === mid.delegate || group.total === 1)) {
                group.accountName = mid.accountName || mid.tradingAsName || '';
            }

            if (!midCompliant) {
                for (const reason of getMidReasons(mid)) {
                    group.reasonCounts.set(reason, (group.reasonCounts.get(reason) || 0) + 1);
                }
            }

            group.mids.push(mid);
        }

        return Array.from(map.values()).map((group) => finalizeGroup(group));
    }

    function finalizeGroup(group) {
        group.nonCompliant = group.total - group.compliant;
        group.rate = group.total ? (group.compliant / group.total) * 100 : 0;
        group.status = getGroupStatus(group);
        group.contact = formatContacts(group.contacts);
        group.topReasons = Array.from(group.reasonCounts.entries())
            .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))
            .slice(0, 5)
            .map(([reason, count]) => ({ reason, count }));
        group.reason = getGroupReason(group);
        group.mids.sort((a, b) => Number(getMidCompliance(a)) - Number(getMidCompliance(b)) || a.mid.localeCompare(b.mid));
        return group;
    }

    function isInScope(mid, scope) {
        if (scope === 'all') {
            return true;
        }

        return mid.programStatus === 'OPEN';
    }

    function getGroupStatus(group) {
        if (group.total > 0 && group.compliant === group.total) {
            return 'full';
        }

        if (group.compliant > 0) {
            return 'partial';
        }

        return 'none';
    }

    function getMidReasons(mid) {
        if (getMidCompliance(mid)) {
            return [];
        }

        const reasons = [];

        if (mid.validationStatus === 'VALIDATIONEXPIRED') {
            reasons.push('Validation Expired');
        }
        else if (mid.validationStatus === 'NEVERVALIDATED') {
            reasons.push('Never Validated');
        }

        if (mid.saqComplianceStatus === 'NOTCOMPLIANT') {
            reasons.push('SAQ Not Compliant');
        }
        else if (mid.saqComplianceStatus === 'PARTIALLY_COMPLIANT') {
            reasons.push('SAQ Partially Compliant');
        }

        if (mid.scanRequired && mid.scanComplianceStatus !== 'COMPLIANT') {
            reasons.push('Scan Not Compliant');
        }

        return Array.from(new Set(reasons));
    }

    function getMidCompliance(mid) {
        return Boolean(mid.overallCompliance) &&
            mid.validationStatus === 'VALIDATED' &&
            mid.saqComplianceStatus === 'COMPLIANT' &&
            (!mid.scanRequired || mid.scanComplianceStatus === 'COMPLIANT');
    }

    function getGroupReason(group) {
        if (group.status === 'full') {
            return `All ${formatNumber(group.total)} MIDs in scope are compliant.`;
        }

        const top = group.topReasons.map((item) => `${item.reason} (${formatNumber(item.count)})`).join(', ');
        const prefix = group.status === 'partial'
            ? `${formatNumber(group.compliant)} of ${formatNumber(group.total)} MIDs are compliant.`
            : `No MIDs in this group are compliant.`;

        return top ? `${prefix} Primary blockers: ${top}.` : `${prefix} No listed blocker found.`;
    }

    function formatContacts(contacts) {
        const list = Array.from(contacts).filter(Boolean).sort((a, b) => a.localeCompare(b));

        if (!list.length) {
            return 'No contact listed';
        }

        if (list.length <= 2) {
            return list.join(', ');
        }

        return `${list.slice(0, 2).join(', ')} + ${list.length - 2} more`;
    }

    function filterAndSortGroups(groups) {
        let output = groups;

        if (state.status !== 'all') {
            output = output.filter((group) => group.status === state.status);
        }

        if (state.query) {
            output = output.filter((group) => groupMatchesQuery(group, state.query));
        }

        output = [...output];

        output.sort((a, b) => {
            if (state.sort === 'largest') {
                return b.total - a.total || a.delegate.localeCompare(b.delegate);
            }

            if (state.sort === 'name') {
                return a.delegate.localeCompare(b.delegate);
            }

            if (state.sort === 'contact') {
                return a.contact.localeCompare(b.contact) || a.delegate.localeCompare(b.delegate);
            }

            return a.rate - b.rate || b.nonCompliant - a.nonCompliant || b.total - a.total || a.delegate.localeCompare(b.delegate);
        });

        return output;
    }

    function groupMatchesQuery(group, query) {
        const groupText = [
            group.delegate,
            group.accountName,
            group.contact,
            group.reason
        ].join(' ').toLowerCase();

        if (groupText.includes(query)) {
            return true;
        }

        return group.mids.some((mid) => [
            mid.mid,
            mid.accountName,
            mid.tradingAsName,
            mid.emailAddress,
            mid.pciContactName
        ].join(' ').toLowerCase().includes(query));
    }

    function renderMetrics(groups) {
        const mids = groups.reduce((sum, group) => sum + group.total, 0);
        const compliant = groups.reduce((sum, group) => sum + group.compliant, 0);
        const full = groups.filter((group) => group.status === 'full').length;
        const none = groups.filter((group) => group.status === 'none').length;
        const rate = mids ? (compliant / mids) * 100 : 0;

        els.metricMids.textContent = formatNumber(mids);
        els.metricCompliantMids.textContent = formatNumber(compliant);
        els.metricNonCompliantMids.textContent = formatNumber(mids - compliant);
        els.metricGroups.textContent = formatNumber(groups.length);
        els.metricFull.textContent = formatNumber(full);
        els.metricNone.textContent = formatNumber(none);
        els.metricRate.textContent = formatPercent(rate);
    }

    function renderGroupTable() {
        const totalPages = Math.max(1, Math.ceil(filteredGroups.length / state.pageSize));
        state.page = Math.min(state.page, totalPages);
        const start = (state.page - 1) * state.pageSize;
        const pageItems = filteredGroups.slice(start, start + state.pageSize);

        els.resultCount.textContent = `${formatNumber(filteredGroups.length)} groups shown from ${formatNumber(allGroups.length)} in ${scopeLabels[state.scope]}`;

        els.groupsTableBody.innerHTML = pageItems.map((group) => `
            <tr data-delegate="${escapeAttr(group.delegate)}" class="${group.delegate === state.selectedDelegate ? 'selected' : ''}">
                <td class="delegate-cell">
                    <strong>${escapeHtml(group.delegate)}</strong>
                    <span>${escapeHtml(group.accountName || 'No representative account name')}</span>
                    <div class="rate-bar" aria-hidden="true"><span style="width:${clamp(group.rate, 0, 100)}%"></span></div>
                </td>
                <td>${renderStatusBadge(group.status)}</td>
                <td>${formatNumber(group.compliant)} / ${formatNumber(group.total)}</td>
                <td class="contact-cell">${escapeHtml(group.contact)}</td>
                <td class="why-cell">${renderBlockerBadges(group.topReasons, { showCounts: true })}</td>
            </tr>
        `).join('');

        els.groupsTableBody.querySelectorAll('tr').forEach((row) => {
            row.addEventListener('click', () => {
                state.selectedDelegate = row.dataset.delegate;
                renderGroupTable();
                renderDetail();
            });
        });

        renderPager(totalPages);
    }

    function renderPager(totalPages) {
        els.pager.innerHTML = `
            <button type="button" ${state.page === 1 ? 'disabled' : ''} data-page="prev">Previous</button>
            <span class="muted">Page ${formatNumber(state.page)} of ${formatNumber(totalPages)}</span>
            <button type="button" ${state.page === totalPages ? 'disabled' : ''} data-page="next">Next</button>
        `;

        els.pager.querySelectorAll('button').forEach((button) => {
            button.addEventListener('click', () => {
                if (button.dataset.page === 'prev') {
                    state.page = Math.max(1, state.page - 1);
                }
                else {
                    state.page = Math.min(totalPages, state.page + 1);
                }
                renderGroupTable();
            });
        });
    }

    function renderDetail() {
        const group = allGroups.find((item) => item.delegate === state.selectedDelegate);

        if (!group) {
            els.detailStatus.innerHTML = '';
            els.detailTitle.textContent = 'Select an AOC delegate';
            els.detailSubtitle.textContent = '';
            els.detailMetrics.innerHTML = '';
            els.detailReason.textContent = '';
            els.blockerList.innerHTML = '<li><span>No group selected</span></li>';
            els.midList.innerHTML = '';
            drawLineChart(els.delegateTrend, [], { maxY: 100, compact: true, interactive: true });
            return;
        }

        els.detailStatus.innerHTML = renderStatusBadge(group.status);
        els.detailTitle.textContent = group.delegate;
        els.detailSubtitle.textContent = group.accountName || 'No representative account name';
        els.detailMetrics.innerHTML = `
            <div class="detail-metric"><span>MIDs</span><strong>${formatNumber(group.total)}</strong></div>
            <div class="detail-metric"><span>Compliant</span><strong>${formatNumber(group.compliant)}</strong></div>
            <div class="detail-metric"><span>Contact</span><strong>${escapeHtml(group.contact)}</strong></div>
        `;
        els.detailReason.textContent = group.reason;

        if (group.topReasons.length) {
            els.blockerList.innerHTML = group.topReasons.map((item) => `
                <li>${renderBlockerBadges([item])}<strong>${formatNumber(item.count)}</strong></li>
            `).join('');
        }
        else {
            els.blockerList.innerHTML = `<li><span class="muted">${group.status === 'full' ? 'No blockers' : 'No listed blocker found'}</span></li>`;
        }

        drawDelegateTrend(group.delegate);
        renderMidList(group);
    }

    function renderMidList(group) {
        const rows = group.mids.slice(0, 220).map((mid) => {
            const reasons = getMidReasons(mid);
            const midCompliant = getMidCompliance(mid);
            return `
                <div class="mid-row">
                    <strong>${escapeHtml(mid.mid)} - ${escapeHtml(mid.accountName || mid.tradingAsName || 'Unnamed account')}</strong>
                    <div class="mid-meta">
                        <span>${midCompliant ? 'Compliant' : 'Not compliant'}</span>
                        <span>${escapeHtml(mid.programStatus || 'No program status')}</span>
                        <span>${escapeHtml(mid.contact || 'No contact listed')}</span>
                    </div>
                    <div class="mid-blockers">${renderBlockerBadges(reasons)}</div>
                </div>
            `;
        }).join('');

        const remainder = group.mids.length > 220
            ? `<p class="muted">${formatNumber(group.mids.length - 220)} additional MIDs are hidden in this panel.</p>`
            : '';

        els.midList.innerHTML = rows + remainder;
    }

    function drawDelegateTrend(delegate) {
        const scopeKey = state.scope === 'all' ? 'all' : 'current';
        const history = data.delegateHistory?.[scopeKey]?.[delegate] || [];
        const points = history.map(([dateIndex, total, compliant]) => ({
            date: data.dates[dateIndex],
            value: total ? (compliant / total) * 100 : 0
        }));

        drawLineChart(els.delegateTrend, points, { maxY: 100, compact: true, interactive: true });
    }

    function drawLineChart(svg, points, options = {}) {
        const width = options.compact ? 460 : 760;
        const height = options.compact ? 150 : 280;
        const margin = options.compact
            ? { top: 18, right: 18, bottom: 28, left: 36 }
            : { top: 22, right: 34, bottom: 42, left: 48 };
        const innerWidth = width - margin.left - margin.right;
        const innerHeight = height - margin.top - margin.bottom;
        const maxY = options.maxY || Math.max(1, ...points.map((point) => point.value));

        svg.setAttribute('viewBox', `0 0 ${width} ${height}`);
        svg.innerHTML = '';

        if (!points.length) {
            svg.appendChild(svgText(width / 2, height / 2, 'No history in this scope', 'axis-text', 'middle'));
            return;
        }

        const xFor = (index) => margin.left + (points.length === 1 ? innerWidth : (index / (points.length - 1)) * innerWidth);
        const yFor = (value) => margin.top + innerHeight - (clamp(value, 0, maxY) / maxY) * innerHeight;

        for (const tick of [0, 25, 50, 75, 100]) {
            const y = yFor(tick);
            svg.appendChild(svgEl('line', { x1: margin.left, y1: y, x2: width - margin.right, y2: y, class: 'grid-line' }));
            if (!options.compact || tick % 50 === 0) {
                svg.appendChild(svgText(margin.left - 8, y + 4, `${tick}%`, 'axis-text', 'end'));
            }
        }

        const path = points.map((point, index) => `${index === 0 ? 'M' : 'L'} ${xFor(index)} ${yFor(point.value)}`).join(' ');
        const area = `${path} L ${xFor(points.length - 1)} ${margin.top + innerHeight} L ${xFor(0)} ${margin.top + innerHeight} Z`;

        svg.appendChild(svgEl('path', { d: area, class: 'line-fill' }));
        svg.appendChild(svgEl('path', { d: path, class: 'line-path' }));

        const first = points[0];
        const latest = points[points.length - 1];
        svg.appendChild(svgEl('circle', { cx: xFor(points.length - 1), cy: yFor(latest.value), r: options.compact ? 4 : 5, class: 'marker' }));
        svg.appendChild(svgText(margin.left, height - 12, formatDate(first.date), 'axis-text', 'start'));
        svg.appendChild(svgText(width - margin.right, height - 12, formatDate(latest.date), 'axis-text', 'end'));

        if (!options.compact) {
            svg.appendChild(svgText(width - margin.right, yFor(latest.value) - 10, formatPercent(latest.value), 'axis-text', 'end'));
        }

        if (options.interactive) {
            addLineChartHover(svg, points, { width, height, margin, innerWidth, innerHeight, xFor, yFor });
        }
    }

    function addLineChartHover(svg, points, chart) {
        const plotLeft = chart.margin.left;
        const plotRight = chart.width - chart.margin.right;
        const plotTop = chart.margin.top;
        const plotBottom = chart.margin.top + chart.innerHeight;
        const tooltipWidth = 118;
        const tooltipHeight = 44;

        const hoverLine = svgEl('line', {
            x1: plotLeft,
            y1: plotTop,
            x2: plotLeft,
            y2: plotBottom,
            class: 'hover-line',
            visibility: 'hidden'
        });
        const hoverDot = svgEl('circle', {
            cx: plotLeft,
            cy: plotBottom,
            r: 4,
            class: 'hover-dot',
            visibility: 'hidden'
        });
        const tooltip = svgEl('g', {
            class: 'chart-tooltip',
            visibility: 'hidden'
        });
        const tooltipBg = svgEl('rect', {
            width: tooltipWidth,
            height: tooltipHeight,
            rx: 6,
            ry: 6
        });
        const tooltipDate = svgText(10, 17, '', 'tooltip-date', 'start');
        const tooltipValue = svgText(10, 34, '', 'tooltip-value', 'start');
        const hoverLayer = svgEl('rect', {
            x: plotLeft,
            y: plotTop,
            width: chart.innerWidth,
            height: chart.innerHeight,
            class: 'hover-layer',
            tabindex: '0'
        });

        tooltip.appendChild(tooltipBg);
        tooltip.appendChild(tooltipDate);
        tooltip.appendChild(tooltipValue);
        svg.appendChild(hoverLine);
        svg.appendChild(hoverDot);
        svg.appendChild(tooltip);
        svg.appendChild(hoverLayer);

        const hide = () => {
            hoverLine.setAttribute('visibility', 'hidden');
            hoverDot.setAttribute('visibility', 'hidden');
            tooltip.setAttribute('visibility', 'hidden');
        };

        const showAt = (clientX, clientY) => {
            const point = clientToSvgPoint(svg, clientX, clientY);
            const clampedX = clamp(point.x, plotLeft, plotRight);
            const ratio = chart.innerWidth ? (clampedX - plotLeft) / chart.innerWidth : 0;
            const index = clamp(Math.round(ratio * (points.length - 1)), 0, points.length - 1);
            const item = points[index];
            const x = chart.xFor(index);
            const y = chart.yFor(item.value);
            let tooltipX = x + 10;
            const tooltipY = y < plotTop + tooltipHeight + 8 ? y + 12 : y - tooltipHeight - 10;

            if (tooltipX + tooltipWidth > chart.width - 6) {
                tooltipX = x - tooltipWidth - 10;
            }

            hoverLine.setAttribute('x1', x);
            hoverLine.setAttribute('x2', x);
            hoverDot.setAttribute('cx', x);
            hoverDot.setAttribute('cy', y);
            tooltip.setAttribute('transform', `translate(${tooltipX} ${tooltipY})`);
            tooltipDate.textContent = formatDate(item.date);
            tooltipValue.textContent = formatPercent(item.value);
            hoverLine.setAttribute('visibility', 'visible');
            hoverDot.setAttribute('visibility', 'visible');
            tooltip.setAttribute('visibility', 'visible');
        };

        hoverLayer.addEventListener('pointermove', (event) => showAt(event.clientX, event.clientY));
        hoverLayer.addEventListener('pointerleave', hide);
        hoverLayer.addEventListener('blur', hide);
        hoverLayer.addEventListener('focus', () => {
            const index = points.length - 1;
            const x = chart.xFor(index);
            const y = chart.yFor(points[index].value);
            const screenPoint = svgPointToClient(svg, x, y);
            showAt(screenPoint.x, screenPoint.y);
        });
    }

    function clientToSvgPoint(svg, clientX, clientY) {
        const point = svg.createSVGPoint();
        point.x = clientX;
        point.y = clientY;
        return point.matrixTransform(svg.getScreenCTM().inverse());
    }

    function svgPointToClient(svg, x, y) {
        const point = svg.createSVGPoint();
        point.x = x;
        point.y = y;
        return point.matrixTransform(svg.getScreenCTM());
    }

    function renderStatusBadge(status) {
        return `<span class="status-badge ${status}">${statusLabels[status]}</span>`;
    }

    function renderBlockerBadges(blockers, options = {}) {
        const normalized = blockers
            .map((item) => typeof item === 'string' ? { reason: item } : item)
            .filter((item) => item?.reason && blockerClassNames[item.reason]);

        if (!normalized.length) {
            return '<span class="muted">No listed blockers</span>';
        }

        return `<div class="blocker-badges">${normalized.map((item) => {
            const count = options.showCounts && Number.isFinite(item.count)
                ? ` <span class="blocker-count">${formatNumber(item.count)}</span>`
                : '';
            return `<span class="blocker-badge ${blockerClassNames[item.reason]}">${escapeHtml(item.reason)}${count}</span>`;
        }).join('')}</div>`;
    }

    function svgEl(name, attrs) {
        const el = document.createElementNS('http://www.w3.org/2000/svg', name);
        Object.entries(attrs).forEach(([key, value]) => {
            el.setAttribute(key, value);
        });
        return el;
    }

    function svgText(x, y, text, className, anchor) {
        const el = svgEl('text', { x, y, class: className, 'text-anchor': anchor });
        el.textContent = text;
        return el;
    }

    function formatNumber(value) {
        return new Intl.NumberFormat('en-US').format(value || 0);
    }

    function formatPercent(value) {
        return `${(value || 0).toFixed(1)}%`;
    }

    function formatDate(value) {
        if (!value) {
            return '--';
        }

        const [year, month, day] = value.split('-');
        return `${month}/${day}/${year}`;
    }

    function friendly(value) {
        return String(value || '')
            .replace(/_/g, ' ')
            .toLowerCase()
            .replace(/\b[a-z]/g, (letter) => letter.toUpperCase());
    }

    function clamp(value, min, max) {
        return Math.min(max, Math.max(min, value));
    }

    function debounce(fn, wait) {
        let timer;
        return (...args) => {
            window.clearTimeout(timer);
            timer = window.setTimeout(() => fn(...args), wait);
        };
    }

    function escapeHtml(value) {
        return String(value ?? '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&#039;');
    }

    function escapeAttr(value) {
        return escapeHtml(value).replace(/`/g, '&#096;');
    }
})();
