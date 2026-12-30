(function () {
  const SLOT_LABELS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
  const SUBJECT_ORDER_STORAGE_KEY = 'hscredit_subject_order_v1';

  const form = document.getElementById('run-form');
  const submitBtn = document.getElementById('run-submit');
  const cancelJobBtn = document.getElementById('cancel-job-btn');
  const rerunBtn = document.getElementById('rerun-btn');
  const statusBadge = document.getElementById('status-badge');
  const statusNote = document.getElementById('status-note');
  const downloads = document.getElementById('downloads');
  const jobInfo = document.getElementById('job-info');
  const errBox = document.getElementById('error-box');
  const pivotWrap = document.getElementById('pivot-wrap');
  const pivotTable = document.getElementById('pivot-table');
  const progressWrap = document.getElementById('progress-wrap');
  const progressBar = document.getElementById('progress-bar');
  const summaryCards = document.getElementById('summary-cards');
  const summaryCallout = document.getElementById('summary-callout');

  const inputFile = form.querySelector('input[name="xlsx"]');
  const groupRow = document.getElementById('group-row');
  const groupSel = document.getElementById('group-select');
  const mascot = document.getElementById('mascot');
  const mascotVideo = document.getElementById('mascot-video');
  const mascotDone = document.getElementById('mascot-done');
  const inspectWrap = document.getElementById('inspect-wrap');
  const inspectBody = document.getElementById('inspect-body');
  const subjectPreviewWrap = document.getElementById('subject-preview-wrap');
  const subjectPreviewBody = document.getElementById('subject-preview-body');
  const applySectionRecommendBtn = document.getElementById('apply-section-recommend');
  const releaseAllSectionsBtn = document.getElementById('release-all-sections');

  const slotsInp = form.querySelector('input[name="slots"]');
  const roomsInp = form.querySelector('input[name="rooms"]');
  const extraInp = form.querySelector('input[name="extra"]');
  const capInput = form.querySelector('input[name="cap"]');
  const maxcapInput = form.querySelector('input[name="maxcap"]');
  const extraTotalInp = form.querySelector('input[name="extra_total"]');
  const timeLimitInput = document.getElementById('opt-time-limit');
  const timeLimitHelp = document.getElementById('opt-time-limit-help');
  const balanceTimeInput = document.getElementById('opt-balance-time');
  const fairUnassignedInput = document.getElementById('opt-fair-unassigned');

  const sharedGroupsPanel = document.getElementById('shared-groups-panel');
  const sharedGroupsBadge = document.getElementById('shared-groups-badge');
  const sgNameInput = document.getElementById('sg-name');
  const sgMaxPerSlotInput = document.getElementById('sg-max-per-slot');
  const sgMaxTotalInput = document.getElementById('sg-max-total');
  const sgSubjectChoices = document.getElementById('sg-subject-choices');
  const addSharedGroupBtn = document.getElementById('add-shared-group-btn');
  const sharedGroupList = document.getElementById('shared-group-list');

  const exportSettingsBtn = document.getElementById('export-settings-btn');
  const importSettingsBtn = document.getElementById('import-settings-btn');
  const importSettingsInput = document.getElementById('import-settings-input');

  const unassignedModal = document.getElementById('unassigned-modal');
  const unassignedTitle = document.getElementById('unassigned-title');
  const unassignedCount = document.getElementById('unassigned-count');
  const unassignedContent = document.getElementById('unassigned-content');
  const closeUnassignedBtn = document.getElementById('close-unassigned');

  const constraintModal = document.getElementById('constraint-modal');
  const modalTitle = document.getElementById('modal-subject-title');
  const maxPerSlotInput = document.getElementById('max-per-slot');
  const maxTotalInput = document.getElementById('max-total-sections');
  const subjCapInput = document.getElementById('subj-cap');
  const subjMaxcapInput = document.getElementById('subj-maxcap');
  const modalAllowedSlots = document.getElementById('modal-allowed-slots');
  const modalForbiddenSlots = document.getElementById('modal-forbidden-slots');
  const modalValidationError = document.getElementById('modal-validation-error');
  const closeModalBtn = document.getElementById('close-modal');
  const clearConstraintsBtn = document.getElementById('clear-constraints');
  const saveConstraintsBtn = document.getElementById('save-constraints');

  let serverConfig = {
    default_time_limit: 240,
    max_time_limit: 240,
    default_balance_time: 30,
    max_balance_time: 60,
  };

  let pollTimer = null;
  let tickTimer = null;
  let runStartMs = null;
  let activeTimeLimit = 240;
  let lastProgress = null;
  let pivotData = null;
  let lastInspect = null;
  let sortAsc = false;
  let pivotSortMode = 'subject';
  let subjectSortAsc = true;

  const subjectConstraints = new Map();  // subject -> {maxPerSlot?, maxTotal?}
  const fixedSectionTargets = new Map(); // subject -> number
  const subjectCaps = new Map();         // subject -> {cap?, maxcap?}
  const subjectSlotRules = new Map();    // subject -> {allowedSlots: string[], forbiddenSlots: string[]}
  let sharedGroups = [];                 // [{name, subjects, maxPerSlot, maxTotal}]

  let currentModalSubject = null;
  let modalAllowedSet = new Set();
  let modalForbiddenSet = new Set();

  const normalizeGroupValue = (val) => (val === undefined || val === null) ? '' : String(val).trim();
  let currentGroupFilter = new Set();
  let subjectCounts = Object.create(null);
  let currentJobId = null;
  let latestPivotJobId = null;
  let rowOrderMode = 'total';
  let manualSubjectOrder = [];
  let pivotDnDInitialized = false;
  let pivotDragSubject = null;
  let pivotDropPosition = 'before';

  // Fetch server runtime defaults (non-blocking)
  fetch('/config')
    .then((r) => (r.ok ? r.json() : null))
    .then((cfg) => {
      if (!cfg) return;
      serverConfig = { ...serverConfig, ...cfg };
      if (timeLimitInput && cfg.max_time_limit > 0) {
        timeLimitInput.max = String(cfg.max_time_limit);
        timeLimitInput.placeholder = `기본 ${cfg.default_time_limit}초 (최대 ${cfg.max_time_limit}초)`;
        if (timeLimitHelp) {
          timeLimitHelp.textContent = `1~${cfg.max_time_limit}초 사이 입력 (비워두면 기본 ${cfg.default_time_limit}초)`;
        }
      }
      if (balanceTimeInput) {
        if (cfg.max_balance_time > 0) {
          balanceTimeInput.max = String(cfg.max_balance_time);
          balanceTimeInput.placeholder = `기본 ${cfg.default_balance_time}초 (0=생략)`;
        } else {
          balanceTimeInput.max = '0';
          balanceTimeInput.placeholder = '비활성 (0초)';
        }
      }
    })
    .catch(() => {});

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function escapeSelector(str) {
    if (window.CSS && CSS.escape) return CSS.escape(str);
    return String(str).replace(/"/g, '\\"');
  }

  function currentSlotCount() {
    const n = parseInt(slotsInp?.value || '4', 10);
    if (!Number.isFinite(n) || n < 1) return 4;
    return Math.min(26, n);
  }

  function currentSlotLetters() {
    return SLOT_LABELS.slice(0, currentSlotCount()).split('');
  }

  function effectiveCapFor(subjectName) {
    const ov = subjectCaps.get(subjectName);
    if (ov && Number(ov.cap) > 0) return Number(ov.cap);
    return Math.max(1, parseInt(capInput?.value || '28', 10) || 28);
  }

  function recommendedSections(count, subjectName) {
    const capVal = effectiveCapFor(subjectName);
    const demand = Number(count || 0);
    if (demand <= 0) return 0;
    return Math.max(1, Math.ceil(demand / capVal));
  }

  function hasAnySubjectRule(subjectName) {
    return (
      subjectConstraints.has(subjectName) ||
      subjectCaps.has(subjectName) ||
      subjectSlotRules.has(subjectName)
    );
  }

  function renderRuleTagsHtml(subjectName) {
    const tags = [];
    const cons = subjectConstraints.get(subjectName);
    if (cons?.maxPerSlot !== undefined && cons.maxPerSlot !== null) {
      tags.push(`<span class="rule-tag">교사≤${cons.maxPerSlot}</span>`);
    }
    if (cons?.maxTotal !== undefined && cons.maxTotal !== null) {
      tags.push(`<span class="rule-tag">총≤${cons.maxTotal}반</span>`);
    }
    const caps = subjectCaps.get(subjectName);
    if (caps && (caps.cap || caps.maxcap)) {
      const cText = caps.cap ?? (capInput?.value || '28');
      const mText = caps.maxcap ?? (maxcapInput?.value || '30');
      tags.push(`<span class="rule-tag rule-tag-warn">정원 ${cText}/${mText}</span>`);
    }
    const rule = subjectSlotRules.get(subjectName);
    if (rule?.allowedSlots?.length) {
      tags.push(`<span class="rule-tag">${escapeHtml(rule.allowedSlots.join(','))}만</span>`);
    }
    if (rule?.forbiddenSlots?.length) {
      tags.push(`<span class="rule-tag rule-tag-danger">${escapeHtml(rule.forbiddenSlots.join(','))} 금지</span>`);
    }
    if (!tags.length) return '';
    return `<div class="rule-tags">${tags.join('')}</div>`;
  }

  function setStatus(text, tone = 'sage') {
    statusBadge.textContent = text;
    statusBadge.classList.remove('hidden', 'badge-sage', 'badge-rose', 'badge-amber', 'badge-emerald', 'badge-stone');
    statusBadge.classList.add(`badge-${tone}`);
  }

  function stopTimers() {
    if (pollTimer) {
      clearInterval(pollTimer);
      pollTimer = null;
    }
    if (tickTimer) {
      clearInterval(tickTimer);
      tickTimer = null;
    }
    runStartMs = null;
    lastProgress = null;
  }

  function clearDownloads() {
    downloads.innerHTML = '';
    downloads.classList.add('hidden');
  }

  function clearResultArea() {
    stopTimers();
    clearDownloads();
    pivotData = null;
    latestPivotJobId = null;
    currentJobId = null;
    pivotTable.innerHTML = '';
    pivotWrap.classList.add('hidden');
    summaryCards.innerHTML = '';
    summaryCards.classList.add('hidden');
    summaryCallout.textContent = '';
    summaryCallout.classList.add('hidden');
    progressWrap.classList.add('hidden');
    progressBar.style.width = '0%';
    if (mascot) mascot.classList.add('hidden');
    if (mascotVideo) mascotVideo.classList.add('hidden');
    if (mascotDone) mascotDone.classList.add('hidden');
    if (rerunBtn) rerunBtn.classList.add('hidden');
    if (cancelJobBtn) cancelJobBtn.classList.add('hidden');
    jobInfo.textContent = '';
    jobInfo.classList.add('hidden');
    statusBadge.classList.add('hidden');
    statusNote.textContent = '실행하면 여기에서 진행상황과 다운로드 링크가 표시됩니다.';
    submitBtn.disabled = false;
  }

  function loadStoredSubjectOrder() {
    try {
      const raw = localStorage.getItem(SUBJECT_ORDER_STORAGE_KEY);
      if (!raw) return [];
      const arr = JSON.parse(raw);
      return Array.isArray(arr) ? arr.map((s) => String(s)) : [];
    } catch (e) {
      return [];
    }
  }

  function saveStoredSubjectOrder(order) {
    try {
      const uniq = [];
      const seen = new Set();
      (Array.isArray(order) ? order : []).forEach((s) => {
        const v = String(s);
        if (!v || seen.has(v)) return;
        seen.add(v);
        uniq.push(v);
      });
      localStorage.setItem(SUBJECT_ORDER_STORAGE_KEY, JSON.stringify(uniq));
    } catch (e) {
      // ignore storage errors
    }
  }

  function initPivotDnD() {
    if (pivotDnDInitialized || !pivotTable) return;
    pivotDnDInitialized = true;

    const clearDragState = () => {
      pivotDragSubject = null;
      pivotTable.querySelectorAll('tr.dragging-row').forEach((el) => {
        el.classList.remove('dragging-row');
      });
    };

    const clearDropHighlights = () => {
      pivotTable.querySelectorAll('tr.drop-line-before, tr.drop-line-after').forEach((el) => {
        el.classList.remove('drop-line-before', 'drop-line-after');
      });
    };

    pivotTable.addEventListener('dragstart', (e) => {
      const handle = e.target.closest('.subject-drag-handle');
      if (!handle) return;
      const key = handle.getAttribute('data-subject-key');
      if (!key) return;
      try {
        pivotDragSubject = decodeURIComponent(key);
      } catch (err) {
        pivotDragSubject = key;
      }
      rowOrderMode = 'manual';
      const row = pivotTable.querySelector(`tr[data-subject-key="${escapeSelector(key)}"]`);
      if (row) row.classList.add('dragging-row');
      if (e.dataTransfer) {
        e.dataTransfer.effectAllowed = 'move';
        e.dataTransfer.setData('text/plain', key);
      }
    });

    pivotTable.addEventListener('dragover', (e) => {
      if (!pivotDragSubject) return;
      const row = e.target.closest('tr[data-subject-key]');
      if (!row || row.classList.contains('dragging-row')) return;
      e.preventDefault();
      clearDropHighlights();
      const rect = row.getBoundingClientRect();
      const before = (e.clientY - rect.top) < rect.height / 2;
      pivotDropPosition = before ? 'before' : 'after';
      row.classList.add(before ? 'drop-line-before' : 'drop-line-after');
    });

    pivotTable.addEventListener('drop', (e) => {
      if (!pivotDragSubject) return;
      const row = e.target.closest('tr[data-subject-key]');
      if (!row) return;
      e.preventDefault();
      clearDropHighlights();
      const dropKey = row.getAttribute('data-subject-key');
      if (!dropKey) return;
      let dropSubject = dropKey;
      try {
        dropSubject = decodeURIComponent(dropKey);
      } catch (err) {}
      if (!pivotData || !Array.isArray(pivotData.rows)) return;
      const subjectsNow = pivotData.rows.map((r) => String(r[0]));
      if (!manualSubjectOrder || !manualSubjectOrder.length) {
        manualSubjectOrder = subjectsNow.slice();
      }
      const inOrder = new Set(manualSubjectOrder);
      subjectsNow.forEach((s) => {
        if (!inOrder.has(s)) manualSubjectOrder.push(s);
      });

      const from = pivotDragSubject;
      const to = dropSubject;
      if (!from || !to || from === to) return;
      manualSubjectOrder = manualSubjectOrder.filter((s) => s !== from);
      const baseIndex = Math.max(0, manualSubjectOrder.indexOf(to));
      const insertAt = pivotDropPosition === 'after' ? baseIndex + 1 : baseIndex;
      manualSubjectOrder.splice(insertAt, 0, from);
      saveStoredSubjectOrder(manualSubjectOrder);
      drawPivot();
    });

    pivotTable.addEventListener('dragend', () => {
      clearDropHighlights();
      clearDragState();
    });
  }

  function applyGroupFilter(values) {
    const normalized = new Set((Array.isArray(values) ? values : []).map((v) => normalizeGroupValue(v)).filter(Boolean));
    if (groupSel) {
      Array.from(groupSel.options || []).forEach((opt) => {
        opt.selected = normalized.has(normalizeGroupValue(opt.value));
      });
    }
    currentGroupFilter = normalized;
  }

  if (groupSel) {
    groupSel.addEventListener('change', () => {
      const selected = Array.from(groupSel.selectedOptions || [])
        .map((opt) => normalizeGroupValue(opt.value))
        .filter(Boolean);
      currentGroupFilter = new Set(selected);
      if (lastInspect) renderSubjectPreview(lastInspect);
    });
  }

  function closeUnassignedModal() {
    if (unassignedModal) unassignedModal.classList.add('hidden');
  }

  async function openUnassignedModal(subjectName) {
    if (!unassignedModal || !subjectName) return;
    const jobId = latestPivotJobId || currentJobId;
    const safeName = String(subjectName);
    const targetSubjectKey = safeName.trim();
    if (unassignedTitle) unassignedTitle.textContent = `${safeName} - 미배정 학생`;
    if (unassignedCount) unassignedCount.textContent = '';
    if (unassignedContent) unassignedContent.innerHTML = '<div class="status-note">데이터를 불러오는 중...</div>';
    unassignedModal.classList.remove('hidden');
    if (!jobId) {
      if (unassignedContent) unassignedContent.innerHTML = '<div class="status-note">최근 실행 기록이 없습니다.</div>';
      return;
    }
    try {
      const res = await fetch(`/jobs/${jobId}/unassigned?subject=${encodeURIComponent(safeName)}`);
      if (!res.ok) throw new Error('조회 실패');
      const js = await res.json();
      const list = Array.isArray(js.students) ? js.students : [];
      if (unassignedCount) {
        unassignedCount.textContent = list.length ? `미배정 ${list.length}명` : '미배정 없음';
      }
      if (!unassignedContent) return;
      if (!list.length) {
        unassignedContent.innerHTML = '<div class="status-note">미배정 학생이 없습니다.</div>';
        return;
      }
      const rows = list.map((st, idx) => {
        const sid = escapeHtml(st.student_id ?? st.id ?? '');
        const nm = escapeHtml(st.name ?? '');
        const choices = Array.isArray(st.choices) ? st.choices : [];
        const choiceBadges = choices.map((ch) => {
          const rawSubj = (ch?.subject ?? '').toString();
          const subj = escapeHtml(rawSubj);
          const status = (ch?.status ?? '').toString();
          const slot = (ch?.slot ?? '').toString().trim();
          const badgeText = status === 'assigned' ? (slot || '배정') : '미배정';
          const badgeClass = status === 'assigned' ? 'badge-sage' : 'badge-rose';
          const weightStyle = rawSubj.trim() === targetSubjectKey ? 'font-weight:600; color:var(--stone-900);' : '';
          return `<span class="choice-pill"><span style="${weightStyle}">${subj}</span><span class="badge ${badgeClass}">${escapeHtml(badgeText)}</span></span>`;
        }).join(' ');
        return `<tr>
          <td class="text-right">${idx + 1}</td>
          <td class="mono">${sid}</td>
          <td>${nm || '-'}</td>
          <td><div class="choice-pills">${choiceBadges || '-'}</div></td>
        </tr>`;
      }).join('');
      unassignedContent.innerHTML = `
        <div class="table-wrap">
          <table class="data-table">
            <thead>
              <tr>
                <th class="text-right" style="width:40px;">#</th>
                <th class="text-left">학번</th>
                <th class="text-left">이름</th>
                <th class="text-left">선택 과목 (배정)</th>
              </tr>
            </thead>
            <tbody>${rows}</tbody>
          </table>
        </div>`;
    } catch (err) {
      if (unassignedContent) {
        unassignedContent.innerHTML = '<div style="color:var(--rose-600); font-size:0.875rem;">불러오는 중 오류가 발생했습니다.</div>';
      }
    }
  }

  async function downloadExportXlsx(jobId) {
    if (!jobId) throw new Error('작업 ID가 없습니다.');
    const order = Array.from(pivotTable?.querySelectorAll('tbody tr[data-subject-key]') || [])
      .map((tr) => {
        const key = tr.getAttribute('data-subject-key') || '';
        try { return decodeURIComponent(key); } catch (e) { return key; }
      })
      .filter((s) => s && s.trim());

    const res = await fetch(`/jobs/${jobId}/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ subject_order: order }),
    });
    if (!res.ok) {
      let msg = '내보내기 실패';
      try {
        const js = await res.json();
        msg = js.error || msg;
      } catch (e) {}
      throw new Error(msg);
    }
    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = '배정결과.xlsx';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  function slotClassFromCol(colName) {
    const slot = String(colName || '').split('-', 1)[0].trim().toUpperCase();
    if ('ABCDEF'.includes(slot) && slot.length === 1) return `slot-${slot}`;
    return 'slot-other';
  }

  function gearIconSvg() {
    return `<svg fill="none" stroke="currentColor" viewBox="0 0 24 24">
      <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M10.325 4.317c.426-1.756 2.924-1.756 3.35 0a1.724 1.724 0 002.573 1.066c1.543-.94 3.31.826 2.37 2.37a1.724 1.724 0 001.065 2.572c1.756.426 1.756 2.924 0 3.35a1.724 1.724 0 00-1.066 2.573c.94 1.543-.826 3.31-2.37 2.37a1.724 1.724 0 00-2.572 1.065c-.426 1.756-2.924 1.756-3.35 0a1.724 1.724 0 00-2.573-1.066c-1.543.94-3.31-.826-2.37-2.37a1.724 1.724 0 00-1.065-2.572c-1.756-.426-1.756-2.924 0-3.35a1.724 1.724 0 001.066-2.573c-.94-1.543.826-3.31 2.37-2.37.996.608 2.296.07 2.572-1.065z"></path>
      <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M15 12a3 3 0 11-6 0 3 3 0 016 0z"></path>
    </svg>`;
  }

  function drawPivot() {
    if (!pivotData) return;
    const cols = pivotData.columns;
    const rawRows = pivotData.rows.slice();
    let rows = [];
    if (rowOrderMode === 'manual') {
      if (!manualSubjectOrder || !manualSubjectOrder.length) {
        manualSubjectOrder = loadStoredSubjectOrder();
      }
      const rowBySubject = new Map(rawRows.map((r) => [String(r[0]), r]));
      const subjectsNow = rawRows.map((r) => String(r[0]));
      const subjectsSet = new Set(subjectsNow);
      const order = [];
      const seen = new Set();
      (Array.isArray(manualSubjectOrder) ? manualSubjectOrder : []).forEach((s) => {
        const subj = String(s);
        if (!subj || seen.has(subj) || !subjectsSet.has(subj)) return;
        seen.add(subj);
        order.push(subj);
      });
      subjectsNow.forEach((subj) => {
        if (!seen.has(subj)) {
          seen.add(subj);
          order.push(subj);
        }
      });
      manualSubjectOrder = order.slice();
      saveStoredSubjectOrder(manualSubjectOrder);
      rows = order.map((subj) => rowBySubject.get(subj)).filter(Boolean);
    } else if (pivotSortMode === 'total') {
      rows = rawRows.sort((a, b) => {
        const va = Number(a[1] || 0);
        const vb = Number(b[1] || 0);
        return sortAsc ? (va - vb) : (vb - va);
      });
    } else {
      const normSubj = (s) => String(s ?? '').trim().replace(/\s+/g, ' ');
      rows = rawRows.sort((a, b) => {
        const cmp = normSubj(a[0]).localeCompare(normSubj(b[0]), 'ko', { numeric: true, sensitivity: 'base' });
        return subjectSortAsc ? cmp : -cmp;
      });
    }

    const groups = pivotData.groups || [];
    const slotMeta = pivotData.slot_meta || {};
    const totalHeaderSuffix = rowOrderMode === 'manual' ? ' · 수동정렬' : '';
    const totalSortIndicator = (rowOrderMode === 'manual' || pivotSortMode !== 'total')
      ? ''
      : (' ' + (sortAsc ? '▲' : '▼'));
    const subjectSortIndicator = (rowOrderMode === 'manual' || pivotSortMode !== 'subject')
      ? ''
      : (' ' + (subjectSortAsc ? '▲' : '▼'));

    let hTop = '<tr>' +
      `<th id="th-subject" class="text-left sortable-th" rowspan="2">Subject${subjectSortIndicator}</th>` +
      `<th id="th-total" class="text-right sortable-th" rowspan="2">총인원(미배정)${totalSortIndicator}${totalHeaderSuffix}</th>`;
    for (const g of groups) {
      const meta = slotMeta[g.slot] || {};
      const opened = Number(meta.sections_open || 0).toLocaleString();
      hTop += `<th class="text-center" colspan="${g.sections.length}">
        <div>${escapeHtml(g.slot)}</div>
        <div style="font-size:0.72rem; font-weight:400; color:var(--stone-500);">총 ${opened}반</div>
      </th>`;
    }
    hTop += '</tr>';

    let hSub = '<tr>';
    for (const g of groups) {
      for (const n of g.sections) {
        hSub += `<th class="text-right">${n}</th>`;
      }
    }
    hSub += '</tr>';

    const trs = rows.map((r) => {
      const subject = String(r[0]);
      const subjectKey = encodeURIComponent(subject);
      const total = Number(r[1] || 0);
      const meta = (pivotData.row_meta && pivotData.row_meta[subject]) ? pivotData.row_meta[subject] : {};
      const ua = Number(meta.unassigned || 0);
      const subjCap = meta.cap !== undefined ? Number(meta.cap) : effectiveCapFor(subject);
      const safeSubject = escapeHtml(subject);
      const hasRules = hasAnySubjectRule(subject);
      const dot = hasRules ? '<span class="rule-dot" title="제약 조건 설정됨"></span>' : '';

      let cells = `<td class="text-left">
        <div class="subject-cell">
          <span class="subject-drag-handle" draggable="true" data-subject-key="${subjectKey}" title="드래그하여 과목 순서 변경">⋮⋮</span>
          <span>${safeSubject}</span>
          ${dot}
          <button type="button" data-subject="${safeSubject}" class="constraint-btn icon-btn" title="제약 조건 설정">${gearIconSvg()}</button>
        </div>
        ${renderRuleTagsHtml(subject)}
      </td>`;

      const uaBadge = ua > 0
        ? `<button type="button" class="unassigned-btn" data-subject="${safeSubject}" title="미배정 학번 보기">${ua.toLocaleString()}</button>`
        : `<span style="color:var(--stone-500);">${ua.toLocaleString()}</span>`;
      cells += `<td class="text-right">${total.toLocaleString()} (${uaBadge})</td>`;

      for (let i = 2; i < r.length; i++) {
        const v = Number(r[i] || 0);
        const colName = cols[i];
        const classes = ['text-right'];
        if (v > 0) classes.push(slotClassFromCol(colName));
        let titleAttr = '';
        if (v > subjCap) {
          classes.push('overcap-cell');
          titleAttr = ` title="정원(${subjCap}명) 초과: ${v}명"`;
        }
        cells += `<td class="${classes.join(' ')}"${titleAttr}>${v.toLocaleString()}</td>`;
      }
      return `<tr data-subject-key="${subjectKey}">${cells}</tr>`;
    }).join('');

    pivotTable.innerHTML = `<thead>${hTop}${hSub}</thead><tbody>${trs}</tbody>`;
    pivotWrap.classList.remove('hidden');
    initPivotDnD();

    const thSubject = document.getElementById('th-subject');
    if (thSubject) {
      thSubject.onclick = () => {
        rowOrderMode = 'total';
        pivotSortMode = 'subject';
        subjectSortAsc = !subjectSortAsc;
        drawPivot();
      };
      thSubject.title = '과목명 정렬 토글 (클릭 시 수동정렬 해제)';
    }
    const thTotal = document.getElementById('th-total');
    if (thTotal) {
      thTotal.onclick = () => {
        rowOrderMode = 'total';
        pivotSortMode = 'total';
        sortAsc = !sortAsc;
        drawPivot();
      };
      thTotal.title = '총인원 정렬 (클릭 시 수동정렬 해제)';
    }
  }

  function renderPivot(pivot) {
    pivotData = pivot;
    if (!pivot || !pivot.columns || !pivot.rows) {
      pivotWrap.classList.add('hidden');
      pivotTable.innerHTML = '';
      return;
    }
    const stored = loadStoredSubjectOrder();
    if (stored && stored.length) manualSubjectOrder = stored.slice();
    drawPivot();
  }

  function renderSummaryCards(summary) {
    if (!summary) {
      summaryCards.classList.add('hidden');
      summaryCallout.classList.add('hidden');
      return;
    }
    const ua = Number(summary.total_unassigned || 0);
    const uaStu = summary.students_with_unassigned != null ? Number(summary.students_with_unassigned) : null;
    const assigned = Number(summary.total_assigned || 0);
    const lb = summary.unassigned_lower_bound;
    const statusText = summary.optimal === true ? '최적해 보장' : '시간 내 최선해';
    const statusClass = summary.optimal === true ? 'badge-emerald' : 'badge-amber';
    const sectionsOpened = summary.total_sections_opened;
    const overflow = summary.total_overflow;
    const extraRooms = summary.total_extra_rooms;
    const spread = summary.class_size_spread;

    const slotLine = Array.isArray(summary.slot_usage)
      ? summary.slot_usage.map((u) => `${u.slot}:${u.sections_open}`).join(' · ')
      : '';

    const cards = [
      `<div class="kpi-card">
        <div class="kpi-label">탐색 결과</div>
        <div class="kpi-value"><span class="badge ${statusClass}" style="font-size:0.85rem;">${statusText}</span></div>
        <div class="kpi-sub">배정 완료 ${assigned.toLocaleString()}건</div>
      </div>`,
      `<div class="kpi-card">
        <div class="kpi-label">미배정 현황</div>
        <div class="kpi-value" style="color:${ua > 0 ? 'var(--rose-600)' : 'var(--emerald-700)'};">${uaStu != null ? `${uaStu.toLocaleString()}명 · ` : ''}${ua.toLocaleString()}건</div>
        <div class="kpi-sub">${lb != null ? `증명된 하한: ${Number(lb).toLocaleString()}건` : ''}</div>
      </div>`,
    ];

    if (sectionsOpened != null) {
      cards.push(`<div class="kpi-card">
        <div class="kpi-label">개설 반 수</div>
        <div class="kpi-value">총 ${Number(sectionsOpened).toLocaleString()}반</div>
        <div class="kpi-sub">${escapeHtml(slotLine)}</div>
      </div>`);
    }
    if (overflow != null || extraRooms != null) {
      cards.push(`<div class="kpi-card">
        <div class="kpi-label">정원 초과 · 추가 교실</div>
        <div class="kpi-value">초과 ${Number(overflow || 0).toLocaleString()}명</div>
        <div class="kpi-sub">추가 교실 ${Number(extraRooms || 0).toLocaleString()}실 사용</div>
      </div>`);
    }
    if (spread != null) {
      cards.push(`<div class="kpi-card">
        <div class="kpi-label">분반 인원 편차</div>
        <div class="kpi-value">합계 ${Number(spread).toLocaleString()}명</div>
        <div class="kpi-sub">과목별 (최대반 − 최소반) 합</div>
      </div>`);
    }

    summaryCards.innerHTML = cards.join('');
    summaryCards.classList.remove('hidden');

    if (summary.room_bound_unassigned > 0 && summary.lower_bound_reason) {
      summaryCallout.textContent =
        `교실·반 수 한도 때문에 최소 ${Number(summary.room_bound_unassigned).toLocaleString()}건은 배정할 수 없습니다 ` +
        `(${summary.lower_bound_reason}). 더 줄이려면 교실 수·최대 정원·과목별 반 수 제한을 완화하세요.`;
      summaryCallout.classList.remove('hidden');
    } else {
      summaryCallout.classList.add('hidden');
    }
  }

  function renderSharedGroupsUI() {
    if (!sharedGroupsPanel) return;
    const activeSubjects = Object.keys(subjectCounts);
    if (!activeSubjects.length) {
      sharedGroupsPanel.classList.add('hidden');
      return;
    }
    sharedGroupsPanel.classList.remove('hidden');

    // Keep previously checked subjects in the add-form
    const prevChecked = new Set(
      Array.from(sgSubjectChoices.querySelectorAll('input[type="checkbox"]:checked')).map((el) => el.value)
    );
    sgSubjectChoices.innerHTML = activeSubjects.map((name) => {
      const safe = escapeHtml(name);
      const checked = prevChecked.has(name) ? ' checked' : '';
      return `<label class="check-chip"><input type="checkbox" value="${safe}"${checked} /><span>${safe}</span></label>`;
    }).join('');

    const visibleGroups = sharedGroups
      .map((grp, idx) => ({ grp, idx }))
      .filter(({ grp }) => grp.subjects.some((s) => Object.hasOwn(subjectCounts, s)));

    if (sharedGroupsBadge) {
      sharedGroupsBadge.textContent = `${visibleGroups.length}개`;
      sharedGroupsBadge.className = visibleGroups.length ? 'badge badge-sage' : 'badge badge-stone';
    }

    if (!visibleGroups.length) {
      sharedGroupList.innerHTML = '';
      return;
    }

    sharedGroupList.innerHTML = visibleGroups.map(({ grp, idx }) => {
      const activeNames = grp.subjects.filter((s) => Object.hasOwn(subjectCounts, s));
      const parts = [];
      if (grp.maxPerSlot !== null && grp.maxPerSlot !== undefined) parts.push(`동시간대 ≤ ${grp.maxPerSlot}반`);
      if (grp.maxTotal !== null && grp.maxTotal !== undefined) parts.push(`총 ≤ ${grp.maxTotal}반`);
      return `<div class="shared-group-item">
        <div>
          <strong>${escapeHtml(grp.name)}</strong>
          <span class="badge badge-sage" style="margin-left:6px;">${escapeHtml(parts.join(' · '))}</span>
          <div class="field-help" style="margin-top:2px;">대상 과목: ${escapeHtml(activeNames.join(', '))}</div>
        </div>
        <button type="button" class="btn btn-outline btn-sm remove-shared-group" data-index="${idx}">삭제</button>
      </div>`;
    }).join('');
  }

  if (addSharedGroupBtn) {
    addSharedGroupBtn.addEventListener('click', () => {
      const selected = Array.from(sgSubjectChoices.querySelectorAll('input[type="checkbox"]:checked')).map((el) => el.value);
      const rawPerSlot = sgMaxPerSlotInput.value.trim();
      const rawTotal = sgMaxTotalInput.value.trim();
      if (!selected.length) {
        errBox.textContent = '공유 제약에 묶을 과목을 1개 이상 선택하세요.';
        errBox.classList.remove('hidden');
        return;
      }
      if (rawPerSlot === '' && rawTotal === '') {
        errBox.textContent = '동시간대 최대 반 수 또는 전체 최대 반 수 중 하나 이상 입력하세요.';
        errBox.classList.remove('hidden');
        return;
      }
      errBox.classList.add('hidden');
      const name = sgNameInput.value.trim() || `공유그룹 ${sharedGroups.length + 1}`;
      sharedGroups.push({
        name,
        subjects: selected,
        maxPerSlot: rawPerSlot === '' ? null : Number(rawPerSlot),
        maxTotal: rawTotal === '' ? null : Number(rawTotal),
      });
      sgNameInput.value = '';
      sgMaxPerSlotInput.value = '';
      sgMaxTotalInput.value = '';
      sgSubjectChoices.querySelectorAll('input[type="checkbox"]').forEach((cb) => { cb.checked = false; });
      renderSharedGroupsUI();
    });
  }

  function renderSubjectPreview(info) {
    try {
      const subjects = Array.isArray(info?.subjects) ? info.subjects : [];
      const hasGroupFilter = currentGroupFilter && currentGroupFilter.size > 0;
      const list = hasGroupFilter
        ? subjects.filter((s) => currentGroupFilter.has(normalizeGroupValue(s?.group)))
        : subjects;
      subjectCounts = Object.create(null);
      if (!list.length) {
        subjectPreviewBody.innerHTML = '<tr><td colspan="5" class="status-note" style="padding:12px;">표시할 과목이 없습니다.</td></tr>';
        subjectPreviewWrap.classList.remove('hidden');
        renderSharedGroupsUI();
        return;
      }
      const rows = list.map((s) => {
        const name = (s?.name ?? '').toString().trim();
        if (!name) return '';
        const count = Number(s?.count ?? 0);
        subjectCounts[name] = count;
        const recommended = recommendedSections(count, name);
        const displayVal = fixedSectionTargets.has(name) ? fixedSectionTargets.get(name) : '';
        const effectiveSections = displayVal !== '' ? Number(displayVal) : (recommended > 0 ? recommended : 0);
        const averageText = effectiveSections > 0 ? (count / effectiveSections).toFixed(1) : '-';
        const safeName = escapeHtml(name);
        const indicator = hasAnySubjectRule(name) ? '<span class="rule-dot" title="제약 조건 설정됨"></span>' : '';
        const groupLabel = (s?.group ?? '').toString().trim();
        const groupBadge = groupLabel ? `<span class="badge badge-sage">${escapeHtml(groupLabel)}</span>` : '';

        return `<tr>
          <td>
            <div class="subject-cell">
              <span class="subject-name" title="${safeName}">${safeName}</span>
              ${groupBadge}
              ${indicator}
              <button type="button" data-subject="${safeName}" class="constraint-btn icon-btn" title="제약 조건 설정">${gearIconSvg()}</button>
            </div>
            ${renderRuleTagsHtml(name)}
            <div class="field-help" style="margin-top:2px;">선택 ${count.toLocaleString()}명</div>
          </td>
          <td class="text-right">${count.toLocaleString()}</td>
          <td class="text-right">${recommended}</td>
          <td>
            <div class="section-input-wrap">
              <input type="number" min="0" class="section-input" data-subject="${safeName}" value="${displayVal}" placeholder="자동" />
              <button type="button" class="section-reset" data-subject="${safeName}" data-recommended="${recommended}" title="권장 반 수로 고정">↺</button>
            </div>
          </td>
          <td class="text-right">
            <span class="avg-text" data-subject="${safeName}" data-count="${count}" data-recommended="${recommended}">${averageText}</span>
          </td>
        </tr>`;
      }).filter(Boolean).join('');

      subjectPreviewBody.innerHTML = rows;
      subjectPreviewWrap.classList.remove('hidden');
      subjectPreviewBody.querySelectorAll('.section-input').forEach((inp) => {
        inp.addEventListener('input', () => handleSectionInput(inp));
      });
      subjectPreviewBody.querySelectorAll('.section-reset').forEach((btn) => {
        btn.addEventListener('click', () => resetSectionValue(btn));
      });
      renderSharedGroupsUI();
    } catch (err) {
      console.warn('preview render error', err);
      subjectPreviewBody.innerHTML = '';
      subjectPreviewWrap.classList.add('hidden');
    }
  }

  if (applySectionRecommendBtn) {
    applySectionRecommendBtn.addEventListener('click', () => {
      if (!lastInspect) return;
      Object.entries(subjectCounts).forEach(([name, count]) => {
        const rec = recommendedSections(count, name);
        if (rec > 0) fixedSectionTargets.set(name, rec);
        else fixedSectionTargets.delete(name);
      });
      renderSubjectPreview(lastInspect);
    });
  }

  if (releaseAllSectionsBtn) {
    releaseAllSectionsBtn.addEventListener('click', () => {
      fixedSectionTargets.clear();
      if (lastInspect) renderSubjectPreview(lastInspect);
    });
  }

  function handleSectionInput(inputEl) {
    const subj = inputEl?.dataset?.subject;
    if (!subj) return;
    const raw = inputEl.value.trim();
    if (raw === '') fixedSectionTargets.delete(subj);
    else fixedSectionTargets.set(subj, Number(raw));
    updateAverageDisplay(subj);
  }

  function resetSectionValue(btn) {
    const subj = btn?.dataset?.subject;
    if (!subj) return;
    const rec = parseInt(btn.dataset.recommended || '0', 10);
    const target = Array.from(subjectPreviewBody.querySelectorAll('.section-input')).find((el) => el.dataset.subject === subj);
    if (target) {
      target.value = rec > 0 ? rec : '';
      handleSectionInput(target);
    }
  }

  function updateAverageDisplay(subjectName) {
    const sel = escapeSelector(subjectName);
    const avgEl = subjectPreviewBody.querySelector(`.avg-text[data-subject="${sel}"]`);
    if (!avgEl) return;
    const count = Number(avgEl.dataset.count || subjectCounts[subjectName] || 0);
    const recommended = Number(avgEl.dataset.recommended || 0);
    const input = subjectPreviewBody.querySelector(`.section-input[data-subject="${sel}"]`);
    let sections = null;
    if (input) {
      const val = input.value.trim();
      if (val !== '') sections = Number(val);
    }
    if (sections === null) {
      sections = recommended > 0 ? recommended : null;
    }
    avgEl.textContent = (sections && sections > 0) ? (count / sections).toFixed(1) : '-';
  }

  async function inspectFile(file) {
    const fd = new FormData();
    fd.append('xlsx', file);
    const res = await fetch('/inspect', { method: 'POST', body: fd });
    const js = await res.json();
    if (!res.ok) throw new Error(js.error || '엑셀 파일을 읽지 못했습니다.');
    return js;
  }

  inputFile.addEventListener('change', async (e) => {
    const f = e.target.files && e.target.files[0];
    clearResultArea();
    if (groupSel) {
      groupSel.innerHTML = '';
      groupSel.multiple = false;
      groupSel.size = 1;
    }
    groupRow.classList.add('hidden');
    applyGroupFilter([]);
    closeConstraintModal();
    subjectConstraints.clear();
    fixedSectionTargets.clear();
    subjectCaps.clear();
    subjectSlotRules.clear();
    sharedGroups = [];
    subjectCounts = Object.create(null);
    lastInspect = null;
    errBox.classList.add('hidden');
    subjectPreviewBody.innerHTML = '';
    subjectPreviewWrap.classList.add('hidden');
    sharedGroupsPanel.classList.add('hidden');
    if (!f) return;
    try {
      const info = await inspectFile(f);
      if (inputFile.files[0] !== f) return;
      const groups = (info && Array.isArray(info.groups)) ? info.groups : [];
      if (roomsInp && Number(info?.class_count || 0) > 0) {
        roomsInp.value = String(Number(info.class_count));
      }
      lastInspect = info;
      inspectBody.innerHTML = '';
      inspectWrap.classList.add('hidden');
      if (groupSel) {
        groupSel.innerHTML = '';
        if (groups.length > 1) {
          groupSel.multiple = true;
          groupSel.size = Math.min(groups.length, 6);
          for (const g of groups) {
            const opt = document.createElement('option');
            opt.value = String(g);
            opt.textContent = String(g);
            groupSel.appendChild(opt);
          }
          applyGroupFilter([]);
          groupRow.classList.remove('hidden');
        } else if (groups.length === 1) {
          groupSel.multiple = false;
          groupSel.size = 1;
          const opt = document.createElement('option');
          opt.value = String(groups[0]);
          opt.textContent = String(groups[0]);
          opt.selected = true;
          groupSel.appendChild(opt);
          applyGroupFilter([groups[0]]);
          groupRow.classList.add('hidden');
        } else {
          groupSel.multiple = false;
          groupSel.size = 1;
          applyGroupFilter([]);
          groupRow.classList.add('hidden');
        }
      }
      renderSubjectPreview(lastInspect);
    } catch (err) {
      if (inputFile.files[0] !== f) return;
      console.warn('inspect error', err);
      errBox.textContent = err.message || String(err);
      errBox.classList.remove('hidden');
      inspectBody.innerHTML = '';
      inspectWrap.classList.add('hidden');
      subjectPreviewBody.innerHTML = '';
      subjectPreviewWrap.classList.add('hidden');
    }
  });

  const rerenderPreview = () => {
    if (lastInspect) renderSubjectPreview(lastInspect);
  };
  if (slotsInp) {
    slotsInp.addEventListener('input', () => {
      // Prune slot rules outside new slot count
      const valid = new Set(currentSlotLetters());
      for (const [subj, rule] of [...subjectSlotRules.entries()]) {
        const nextAllowed = (rule.allowedSlots || []).filter((s) => valid.has(s));
        const nextForbidden = (rule.forbiddenSlots || []).filter((s) => valid.has(s));
        if (!nextAllowed.length && !nextForbidden.length) subjectSlotRules.delete(subj);
        else subjectSlotRules.set(subj, { allowedSlots: nextAllowed, forbiddenSlots: nextForbidden });
      }
      rerenderPreview();
    });
    slotsInp.addEventListener('change', rerenderPreview);
  }
  if (capInput) {
    capInput.addEventListener('input', rerenderPreview);
    capInput.addEventListener('change', rerenderPreview);
  }

  // Modal slot chips rendering
  function renderModalSlotChips() {
    const letters = currentSlotLetters();
    modalAllowedSlots.innerHTML = letters.map((slot) => {
      const cls = modalAllowedSet.has(slot) ? 'slot-chip active-allow' : 'slot-chip';
      return `<button type="button" class="${cls}" data-slot-kind="allow" data-slot="${slot}">${slot}</button>`;
    }).join('');
    modalForbiddenSlots.innerHTML = letters.map((slot) => {
      const cls = modalForbiddenSet.has(slot) ? 'slot-chip active-forbid' : 'slot-chip';
      return `<button type="button" class="${cls}" data-slot-kind="forbid" data-slot="${slot}">${slot}</button>`;
    }).join('');
  }

  function openConstraintModal(subjectName) {
    currentModalSubject = subjectName;
    modalTitle.textContent = `${subjectName} - 제약 조건 설정`;
    if (modalValidationError) {
      modalValidationError.textContent = '';
      modalValidationError.classList.add('hidden');
    }

    const cons = subjectConstraints.get(subjectName);
    maxPerSlotInput.value = cons?.maxPerSlot ?? '';
    maxTotalInput.value = cons?.maxTotal ?? '';

    const caps = subjectCaps.get(subjectName);
    subjCapInput.value = caps?.cap ?? '';
    subjMaxcapInput.value = caps?.maxcap ?? '';

    const rule = subjectSlotRules.get(subjectName);
    modalAllowedSet = new Set(rule?.allowedSlots || []);
    modalForbiddenSet = new Set(rule?.forbiddenSlots || []);
    renderModalSlotChips();

    constraintModal.classList.remove('hidden');
  }

  function closeConstraintModal() {
    constraintModal.classList.add('hidden');
    currentModalSubject = null;
  }

  function refreshAllSubjectViews() {
    if (lastInspect) renderSubjectPreview(lastInspect);
    if (pivotData) drawPivot();
  }

  function saveConstraints() {
    if (!currentModalSubject) return;
    if (modalValidationError) {
      modalValidationError.textContent = '';
      modalValidationError.classList.add('hidden');
    }

    const maxPerSlot = maxPerSlotInput.value.trim();
    const maxTotal = maxTotalInput.value.trim();
    const rawCap = subjCapInput.value.trim();
    const rawMaxcap = subjMaxcapInput.value.trim();

    if (maxPerSlot && !maxPerSlotInput.reportValidity()) return;
    if (maxTotal && !maxTotalInput.reportValidity()) return;
    if (rawCap && !subjCapInput.reportValidity()) return;
    if (rawMaxcap && !subjMaxcapInput.reportValidity()) return;

    if (rawCap || rawMaxcap) {
      const effCap = rawCap ? Number(rawCap) : Number(capInput?.value || 28);
      const effMaxcap = rawMaxcap ? Number(rawMaxcap) : Math.max(Number(maxcapInput?.value || 30), effCap);
      if (effMaxcap < effCap) {
        modalValidationError.textContent = '개별 최대 정원은 개별 정원 이상이어야 합니다.';
        modalValidationError.classList.remove('hidden');
        return;
      }
    }

    // Save per-slot / total section limits (preserve exact key presence)
    const nextCons = {};
    if (maxPerSlot !== '') nextCons.maxPerSlot = Number(maxPerSlot);
    if (maxTotal !== '') nextCons.maxTotal = Number(maxTotal);
    if (Object.keys(nextCons).length) {
      subjectConstraints.set(currentModalSubject, nextCons);
    } else {
      subjectConstraints.delete(currentModalSubject);
    }

    // Save per-subject caps
    if (rawCap !== '' || rawMaxcap !== '') {
      const nextCaps = {};
      if (rawCap !== '') nextCaps.cap = Number(rawCap);
      if (rawMaxcap !== '') nextCaps.maxcap = Number(rawMaxcap);
      subjectCaps.set(currentModalSubject, nextCaps);
    } else {
      subjectCaps.delete(currentModalSubject);
    }

    // Save allowed/forbidden slot rules
    const letters = currentSlotLetters();
    const allowedList = letters.filter((s) => modalAllowedSet.has(s));
    const forbiddenList = letters.filter((s) => modalForbiddenSet.has(s));
    if (allowedList.length || forbiddenList.length) {
      subjectSlotRules.set(currentModalSubject, {
        allowedSlots: allowedList,
        forbiddenSlots: forbiddenList,
      });
    } else {
      subjectSlotRules.delete(currentModalSubject);
    }

    refreshAllSubjectViews();
    closeConstraintModal();
  }

  function clearConstraints() {
    if (!currentModalSubject) return;
    subjectConstraints.delete(currentModalSubject);
    subjectCaps.delete(currentModalSubject);
    subjectSlotRules.delete(currentModalSubject);
    refreshAllSubjectViews();
    closeConstraintModal();
  }

  closeModalBtn.addEventListener('click', closeConstraintModal);
  saveConstraintsBtn.addEventListener('click', saveConstraints);
  clearConstraintsBtn.addEventListener('click', clearConstraints);
  if (closeUnassignedBtn) closeUnassignedBtn.addEventListener('click', closeUnassignedModal);

  constraintModal.addEventListener('click', (e) => {
    if (e.target === constraintModal) {
      closeConstraintModal();
      return;
    }
    const chip = e.target.closest('button[data-slot-kind]');
    if (!chip) return;
    const kind = chip.getAttribute('data-slot-kind');
    const slot = chip.getAttribute('data-slot');
    if (kind === 'allow') {
      if (modalAllowedSet.has(slot)) modalAllowedSet.delete(slot);
      else {
        modalAllowedSet.add(slot);
        modalForbiddenSet.delete(slot);
      }
    } else if (kind === 'forbid') {
      if (modalForbiddenSet.has(slot)) modalForbiddenSet.delete(slot);
      else {
        modalForbiddenSet.add(slot);
        modalAllowedSet.delete(slot);
      }
    }
    renderModalSlotChips();
  });

  if (unassignedModal) {
    unassignedModal.addEventListener('click', (e) => {
      if (e.target === unassignedModal) closeUnassignedModal();
    });
  }

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      if (constraintModal && !constraintModal.classList.contains('hidden')) closeConstraintModal();
      if (unassignedModal && !unassignedModal.classList.contains('hidden')) closeUnassignedModal();
    }
  });

  // Settings JSON Export / Import (no student PII)
  if (exportSettingsBtn) {
    exportSettingsBtn.addEventListener('click', () => {
      const payload = {
        version: 1,
        params: {
          slots: slotsInp?.value || '4',
          rooms: roomsInp?.value || '7',
          extra: extraInp?.value || '1',
          cap: capInput?.value || '28',
          maxcap: maxcapInput?.value || '30',
          extra_total: extraTotalInp?.value || '',
          time_limit: timeLimitInput?.value || '',
          balance_time: balanceTimeInput?.value || '',
          fair_unassigned: Boolean(fairUnassignedInput?.checked),
        },
        subjectConstraints: Object.fromEntries(subjectConstraints),
        fixedSectionTargets: Object.fromEntries(fixedSectionTargets),
        subjectCaps: Object.fromEntries(subjectCaps),
        subjectSlotRules: Object.fromEntries(subjectSlotRules),
        sharedGroups,
      };
      const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = '이동반_편성설정.json';
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    });
  }

  if (importSettingsBtn && importSettingsInput) {
    importSettingsBtn.addEventListener('click', () => importSettingsInput.click());
    importSettingsInput.addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      importSettingsInput.value = '';
      if (!file) return;
      try {
        const text = await file.text();
        const data = JSON.parse(text);
        if (!data || typeof data !== 'object') throw new Error('유효한 설정 JSON 파일이 아닙니다.');
        const p = data.params || {};
        if (p.slots !== undefined && slotsInp) slotsInp.value = String(p.slots);
        if (p.rooms !== undefined && roomsInp) roomsInp.value = String(p.rooms);
        if (p.extra !== undefined && extraInp) extraInp.value = String(p.extra);
        if (p.cap !== undefined && capInput) capInput.value = String(p.cap);
        if (p.maxcap !== undefined && maxcapInput) maxcapInput.value = String(p.maxcap);
        if (p.extra_total !== undefined && extraTotalInp) extraTotalInp.value = String(p.extra_total);
        if (p.time_limit !== undefined && timeLimitInput) timeLimitInput.value = String(p.time_limit);
        if (p.balance_time !== undefined && balanceTimeInput) balanceTimeInput.value = String(p.balance_time);
        if (p.fair_unassigned !== undefined && fairUnassignedInput) fairUnassignedInput.checked = Boolean(p.fair_unassigned);

        subjectConstraints.clear();
        Object.entries(data.subjectConstraints || {}).forEach(([k, v]) => subjectConstraints.set(k, v));
        fixedSectionTargets.clear();
        Object.entries(data.fixedSectionTargets || {}).forEach(([k, v]) => fixedSectionTargets.set(k, Number(v)));
        subjectCaps.clear();
        Object.entries(data.subjectCaps || {}).forEach(([k, v]) => subjectCaps.set(k, v));
        subjectSlotRules.clear();
        Object.entries(data.subjectSlotRules || {}).forEach(([k, v]) => subjectSlotRules.set(k, v));
        sharedGroups = Array.isArray(data.sharedGroups) ? data.sharedGroups : [];

        errBox.classList.add('hidden');
        refreshAllSubjectViews();
      } catch (err) {
        errBox.textContent = `설정 불러오기 실패: ${err.message || err}`;
        errBox.classList.remove('hidden');
      }
    });
  }

  // Event delegation for dynamic buttons & links
  document.addEventListener('click', (e) => {
    const onceLink = e.target.closest('a[data-once]');
    if (onceLink) {
      setTimeout(() => {
        onceLink.removeAttribute('href');
        onceLink.classList.add('link-used');
        onceLink.title = '이미 내려받아 서버에서 삭제된 파일입니다.';
        if (!onceLink.textContent.includes('✓')) onceLink.textContent += ' ✓';
      }, 0);
      return;
    }
    const rmShared = e.target.closest('.remove-shared-group');
    if (rmShared) {
      const idx = parseInt(rmShared.getAttribute('data-index') || '-1', 10);
      if (idx >= 0 && idx < sharedGroups.length) {
        sharedGroups.splice(idx, 1);
        renderSharedGroupsUI();
      }
      return;
    }
    if (e.target.closest('.export-btn')) {
      const btn = e.target.closest('.export-btn');
      const jobId = btn.getAttribute('data-job') || (latestPivotJobId || currentJobId);
      btn.disabled = true;
      const prev = statusNote.textContent;
      statusNote.textContent = '배정결과.xlsx 생성 중...';
      downloadExportXlsx(jobId)
        .catch((err) => {
          console.warn('export error', err);
          errBox.textContent = String(err);
          errBox.classList.remove('hidden');
        })
        .finally(() => {
          btn.disabled = false;
          statusNote.textContent = prev;
        });
      return;
    }
    if (e.target.closest('.unassigned-btn')) {
      const btn = e.target.closest('.unassigned-btn');
      const subject = btn.getAttribute('data-subject');
      if (subject) openUnassignedModal(subject);
      return;
    }
    if (e.target.closest('.constraint-btn')) {
      const btn = e.target.closest('.constraint-btn');
      const subject = btn.getAttribute('data-subject');
      if (subject) openConstraintModal(subject);
    }
  });

  window.openConstraintModal = openConstraintModal;

  function selectedSettings(settings) {
    return Object.fromEntries(
      [...settings].filter(([subject]) => Object.hasOwn(subjectCounts, subject))
    );
  }

  function selectedSharedGroups() {
    return sharedGroups
      .map((grp) => ({
        ...grp,
        subjects: grp.subjects.filter((s) => Object.hasOwn(subjectCounts, s)),
      }))
      .filter((grp) => grp.subjects.length > 0);
  }

  function formatRunningStatus(elapsedSecs, progress) {
    const sols = (progress && progress.solutions !== undefined) ? Number(progress.solutions || 0).toLocaleString() : '0';
    const parts = [`${elapsedSecs}s`, `솔루션 ${sols}`];
    if (progress && progress.unassigned !== undefined) {
      parts.push(`미배정 ${Number(progress.unassigned || 0).toLocaleString()}건`);
    }
    if (progress && progress.stage === 'balance' && progress.spread !== undefined) {
      parts.push(`분반 편차 ${Number(progress.spread).toLocaleString()}명`);
    } else if (progress && progress.overflow !== undefined) {
      parts.push(`초과 ${Number(progress.overflow || 0).toLocaleString()}명`);
      if (progress.extra_rooms !== undefined) {
        parts.push(`추가교실 ${Number(progress.extra_rooms || 0).toLocaleString()}`);
      }
    }
    const phase = (progress && progress.stage === 'balance') ? '분반 인원 균형 조정 중' : '계산 중';
    return `${phase} · ${parts.join(' · ')}`;
  }

  function updateProgressBar(elapsedMs) {
    if (!progressBar || !activeTimeLimit || activeTimeLimit <= 0) return;
    const pct = Math.min(98, Math.round((elapsedMs / (activeTimeLimit * 1000)) * 100));
    progressBar.style.width = `${pct}%`;
  }

  if (cancelJobBtn) {
    cancelJobBtn.addEventListener('click', async () => {
      if (!currentJobId) return;
      cancelJobBtn.disabled = true;
      try {
        await fetch(`/jobs/${currentJobId}/cancel`, { method: 'POST' });
      } catch (err) {
        // poll will reflect state
      }
    });
  }

  if (rerunBtn) {
    rerunBtn.addEventListener('click', () => {
      if (!submitBtn.disabled) form.requestSubmit();
    });
  }

  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    stopTimers();
    clearDownloads();
    summaryCards.classList.add('hidden');
    summaryCallout.classList.add('hidden');
    errBox.classList.add('hidden');
    if (rerunBtn) rerunBtn.classList.add('hidden');
    statusNote.textContent = '업로드 중...';
    setStatus('PENDING', 'sage');
    submitBtn.disabled = true;
    try {
      const fd = new FormData(form);
      fd.set('constraints_json', JSON.stringify(selectedSettings(subjectConstraints)));
      fd.set('section_totals_json', JSON.stringify(selectedSettings(fixedSectionTargets)));
      const capsPayload = selectedSettings(subjectCaps);
      if (Object.keys(capsPayload).length) {
        fd.set('caps_json', JSON.stringify(capsPayload));
      } else {
        fd.delete('caps_json');
      }
      const slotRulesPayload = selectedSettings(subjectSlotRules);
      if (Object.keys(slotRulesPayload).length) {
        fd.set('slot_rules_json', JSON.stringify(slotRulesPayload));
      } else {
        fd.delete('slot_rules_json');
      }
      const sgPayload = selectedSharedGroups();
      if (sgPayload.length) {
        fd.set('shared_groups_json', JSON.stringify(sgPayload));
      } else {
        fd.delete('shared_groups_json');
      }
      if (!fairUnassignedInput?.checked) {
        fd.delete('fair_unassigned');
      }
      if (!timeLimitInput?.value.trim()) fd.delete('time_limit');
      if (!balanceTimeInput?.value.trim()) fd.delete('balance_time');

      const res = await fetch('/run', { method: 'POST', body: fd });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || '실행 실패');
      currentJobId = data.job;
      activeTimeLimit = Number(data.time_limit || serverConfig.default_time_limit || 240);
      jobInfo.classList.remove('hidden');
      jobInfo.textContent = `작업 ID: ${data.job}`;
      statusNote.textContent = '대기열에 추가되었습니다. 처리 중...';
      if (cancelJobBtn) {
        cancelJobBtn.disabled = false;
        cancelJobBtn.classList.remove('hidden');
      }

      pollTimer = setInterval(async () => {
        try {
          const st = await fetch(`/jobs/${data.job}`);
          const js = await st.json();
          if (!st.ok) {
            throw new Error(
              st.status === 404
                ? '작업이 만료되었거나 서버가 재시작되었습니다. 파일을 다시 업로드해 주세요.'
                : (js.error || '진행 상태를 불러오지 못했습니다.')
            );
          }
          if (js.status === 'RUNNING') {
            setStatus('RUNNING', 'sage');
            if (mascot) mascot.classList.remove('hidden');
            if (mascotVideo) mascotVideo.classList.remove('hidden');
            if (mascotDone) mascotDone.classList.add('hidden');
            progressWrap.classList.remove('hidden');
            if (js.progress) lastProgress = js.progress;
            if (runStartMs === null) {
              runStartMs = Date.now();
              if (tickTimer) { clearInterval(tickTimer); tickTimer = null; }
              tickTimer = setInterval(() => {
                const elapsed = Date.now() - runStartMs;
                statusNote.textContent = formatRunningStatus((elapsed / 1000).toFixed(1), lastProgress);
                updateProgressBar(elapsed);
              }, 200);
            }
            const elapsedNow = runStartMs ? (Date.now() - runStartMs) : 0;
            statusNote.textContent = formatRunningStatus((elapsedNow / 1000).toFixed(1), lastProgress);
            updateProgressBar(elapsedNow);
          } else if (js.status === 'DONE') {
            setStatus('DONE', 'emerald');
            stopTimers();
            progressBar.style.width = '100%';
            progressWrap.classList.add('hidden');
            if (cancelJobBtn) cancelJobBtn.classList.add('hidden');
            if (mascot) mascot.classList.remove('hidden');
            if (mascotVideo) mascotVideo.classList.add('hidden');
            if (mascotDone) mascotDone.classList.remove('hidden');
            if (rerunBtn) rerunBtn.classList.remove('hidden');

            if (js.summary && js.summary.total_unassigned !== undefined) {
              const uaNum = Number(js.summary.total_unassigned || 0);
              const students = js.summary.students_with_unassigned;
              const people = students == null ? '' : `${Number(students).toLocaleString()}명 · `;
              const lb = js.summary.unassigned_lower_bound;
              let proof = '';
              if (js.summary.optimal === true) {
                proof = ' 현재 설정에서 더 나은 배정은 없음이 확인되었습니다.';
              } else if (lb !== undefined && lb !== null) {
                proof = (Number(lb) >= uaNum)
                  ? ' 미배정 건수는 더 줄일 수 없음이 확인되었습니다.'
                  : ` 제한 시간 안에 찾은 최선의 결과입니다. 현재 조건에서는 최소 ${Number(lb).toLocaleString()}건이 미배정됩니다.`;
              }
              statusNote.textContent = `편성 완료 · 미배정 ${people}${uaNum.toLocaleString()}건.${proof}`;
              renderSummaryCards(js.summary);
            } else {
              statusNote.textContent = '완료되었습니다. 아래 파일을 다운로드하세요.';
            }

            downloads.classList.remove('hidden');
            const dlLinks = [
              `<a class="btn btn-primary btn-sm" href="${js.sections}" download data-once>sections_plan.csv</a>`,
              `<a class="btn btn-primary btn-sm" href="${js.assignments}" download data-once>assignments.csv</a>`,
              `<a class="btn btn-primary btn-sm" href="${js.report}" download>report.txt</a>`,
              `<a class="btn btn-primary btn-sm" href="${js.filled_template}" download data-once>원본 양식 결과.xlsx</a>`,
              `<button type="button" class="export-btn btn btn-primary btn-sm" data-job="${data.job}">배정결과.xlsx ⭐</button>`,
            ];
            if (js.constraints) dlLinks.push(`<a class="btn btn-outline-sage btn-sm" href="${js.constraints}" download>constraints.csv</a>`);
            if (js.caps) dlLinks.push(`<a class="btn btn-outline-sage btn-sm" href="${js.caps}" download>caps.csv</a>`);
            if (js.slot_rules) dlLinks.push(`<a class="btn btn-outline-sage btn-sm" href="${js.slot_rules}" download>slot_rules.csv</a>`);
            if (js.shared_groups) dlLinks.push(`<a class="btn btn-outline-sage btn-sm" href="${js.shared_groups}" download>shared_groups.csv</a>`);
            downloads.innerHTML = dlLinks.join('');

            latestPivotJobId = data.job;
            renderPivot(js.pivot || null);
            submitBtn.disabled = false;
          } else if (js.status === 'CANCELLED') {
            setStatus('CANCELLED', 'amber');
            stopTimers();
            progressWrap.classList.add('hidden');
            if (cancelJobBtn) cancelJobBtn.classList.add('hidden');
            if (mascot) mascot.classList.add('hidden');
            statusNote.textContent = js.error || '작업이 중단되었습니다.';
            submitBtn.disabled = false;
          } else if (js.status === 'ERROR') {
            setStatus('ERROR', 'rose');
            stopTimers();
            progressWrap.classList.add('hidden');
            if (cancelJobBtn) cancelJobBtn.classList.add('hidden');
            if (mascot) mascot.classList.add('hidden');
            statusNote.textContent = '오류가 발생했습니다.';
            errBox.textContent = js.error || 'Unknown error';
            errBox.classList.remove('hidden');
            renderPivot(null);
            submitBtn.disabled = false;
          } else if (js.status === 'PENDING') {
            setStatus('PENDING', 'sage');
            if (mascot) mascot.classList.add('hidden');
            statusNote.textContent = '대기 중...';
          }
        } catch (err) {
          stopTimers();
          progressWrap.classList.add('hidden');
          if (cancelJobBtn) cancelJobBtn.classList.add('hidden');
          setStatus('ERROR', 'rose');
          if (mascot) mascot.classList.add('hidden');
          statusNote.textContent = '진행 상태를 확인하지 못했습니다.';
          errBox.textContent = err.message || String(err);
          errBox.classList.remove('hidden');
          submitBtn.disabled = false;
        }
      }, 2000);
    } catch (err) {
      setStatus('ERROR', 'rose');
      statusNote.textContent = '요청 중 오류가 발생했습니다.';
      errBox.textContent = String(err);
      errBox.classList.remove('hidden');
      submitBtn.disabled = false;
    }
  });
})();
