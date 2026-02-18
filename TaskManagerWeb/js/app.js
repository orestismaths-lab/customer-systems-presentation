'use strict';

/* ============================================================
   Storage
   ============================================================ */
const STORAGE_KEY = 'taskmanager_tasks';

function loadTasks() {
  try {
    return JSON.parse(localStorage.getItem(STORAGE_KEY)) || null;
  } catch { return null; }
}

function saveTasks(tasks) {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(tasks));
}

/* ============================================================
   State
   ============================================================ */
let state = {
  tasks:      [],
  filter:     'all',        // all | active | completed | overdue
  sort:       'createdDate',
  search:     '',
  editingId:  null,         // task id being edited in modal
  detailId:   null,         // task id shown in detail modal
};

/* ============================================================
   Sample Data (first launch)
   ============================================================ */
function getSampleTasks() {
  const now = Date.now();
  const day = 86400000;
  return [
    {
      id: uid(), title: 'Design app wireframes',
      description: 'Create mockups for all main screens including list, detail, and add task views.',
      dueDate: new Date(now + 2 * day).toISOString(),
      priority: 'high', isCompleted: false, createdAt: new Date(now - 3 * day).toISOString(),
    },
    {
      id: uid(), title: 'Buy groceries',
      description: 'Milk, eggs, bread, and fresh vegetables.',
      dueDate: new Date(now + 1 * day).toISOString(),
      priority: 'medium', isCompleted: false, createdAt: new Date(now - 2 * day).toISOString(),
    },
    {
      id: uid(), title: 'Read documentation',
      description: 'Review the latest API updates and best practices.',
      dueDate: new Date(now + 7 * day).toISOString(),
      priority: 'low', isCompleted: false, createdAt: new Date(now - 1 * day).toISOString(),
    },
    {
      id: uid(), title: 'Team standup meeting',
      description: 'Daily sync with the development team.',
      dueDate: new Date(now - 2 * 3600000).toISOString(),
      priority: 'high', isCompleted: true, createdAt: new Date(now - 4 * day).toISOString(),
    },
    {
      id: uid(), title: 'Write unit tests',
      description: 'Add test coverage for the core logic.',
      dueDate: new Date(now + 5 * day).toISOString(),
      priority: 'medium', isCompleted: false, createdAt: new Date(now - 5 * day).toISOString(),
    },
  ];
}

/* ============================================================
   Helpers
   ============================================================ */
function uid() {
  return crypto.randomUUID
    ? crypto.randomUUID()
    : Date.now().toString(36) + Math.random().toString(36).slice(2);
}

function isOverdue(task) {
  if (!task.dueDate || task.isCompleted) return false;
  return new Date(task.dueDate) < new Date();
}

function fmtDate(iso) {
  if (!iso) return 'No due date';
  const d = new Date(iso);
  return d.toLocaleDateString(undefined, { month: 'short', day: 'numeric', year: 'numeric' }) +
    ' ' + d.toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' });
}

function fmtDateLong(iso) {
  if (!iso) return 'No due date';
  return new Date(iso).toLocaleString(undefined, {
    weekday: 'short', year: 'numeric', month: 'long', day: 'numeric',
    hour: '2-digit', minute: '2-digit',
  });
}

function priorityIcon(p) {
  return { low: '↓', medium: '–', high: '!' }[p] || '–';
}

/* ============================================================
   Derived / Filtered Tasks
   ============================================================ */
function getFilteredTasks() {
  let list = [...state.tasks];

  // Search
  if (state.search.trim()) {
    const q = state.search.toLowerCase();
    list = list.filter(t =>
      t.title.toLowerCase().includes(q) ||
      t.description.toLowerCase().includes(q)
    );
  }

  // Filter
  switch (state.filter) {
    case 'active':    list = list.filter(t => !t.isCompleted); break;
    case 'completed': list = list.filter(t => t.isCompleted);  break;
    case 'overdue':   list = list.filter(t => isOverdue(t));   break;
  }

  // Sort
  switch (state.sort) {
    case 'createdDate':
      list.sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));
      break;
    case 'dueDate':
      list.sort((a, b) => {
        if (!a.dueDate && !b.dueDate) return 0;
        if (!a.dueDate) return 1;
        if (!b.dueDate) return -1;
        return new Date(a.dueDate) - new Date(b.dueDate);
      });
      break;
    case 'priority': {
      const order = { high: 0, medium: 1, low: 2 };
      list.sort((a, b) => (order[a.priority] ?? 1) - (order[b.priority] ?? 1));
      break;
    }
    case 'title':
      list.sort((a, b) => a.title.localeCompare(b.title));
      break;
  }

  return list;
}

function getStats() {
  return {
    active:    state.tasks.filter(t => !t.isCompleted).length,
    completed: state.tasks.filter(t => t.isCompleted).length,
    overdue:   state.tasks.filter(t => isOverdue(t)).length,
  };
}

/* ============================================================
   DOM Selectors
   ============================================================ */
const $ = id => document.getElementById(id);

const taskList      = $('task-list');
const emptyState    = $('empty-state');
const emptyMessage  = $('empty-message');
const appFooter     = $('app-footer');
const footerDone    = $('footer-done-count');

const statActive    = $('stat-active');
const statDone      = $('stat-done');
const statOverdue   = $('stat-overdue');

const searchInput   = $('search-input');
const sortSelect    = $('sort-select');
const filterChips   = $('filter-chips');

const taskModal     = $('task-modal');
const taskForm      = $('task-form');
const taskIdInput   = $('task-id');
const taskTitle     = $('task-title');
const taskDesc      = $('task-desc');
const hasDueDate    = $('has-due-date');
const taskDueDate   = $('task-due-date');
const titleError    = $('title-error');
const modalTitle    = $('modal-title');
const modalSubmit   = $('modal-submit');

const detailModal   = $('detail-modal');
const detailTitle   = $('detail-title');
const detailBody    = $('detail-body');
const detailDelete  = $('detail-delete');
const detailEdit    = $('detail-edit');
const detailToggle  = $('detail-toggle-complete');

const confirmOverlay = $('confirm-overlay');
const confirmMsg    = $('confirm-message');
const confirmOk     = $('confirm-ok');
const confirmCancel = $('confirm-cancel');

/* ============================================================
   Render
   ============================================================ */
function render() {
  const filtered = getFilteredTasks();
  const stats    = getStats();

  // Stats bar
  statActive.textContent  = stats.active;
  statDone.textContent    = stats.completed;
  statOverdue.textContent = stats.overdue;

  // Footer
  if (stats.completed > 0) {
    appFooter.classList.remove('hidden');
    footerDone.textContent = stats.completed;
  } else {
    appFooter.classList.add('hidden');
  }

  // Task list
  taskList.innerHTML = '';

  if (filtered.length === 0) {
    emptyState.classList.remove('hidden');
    emptyMessage.textContent = emptyMsg();
    $('btn-empty-add').classList.toggle('hidden', state.filter !== 'all' || !!state.search);
  } else {
    emptyState.classList.add('hidden');
    filtered.forEach((task, i) => {
      const card = buildTaskCard(task, i);
      taskList.appendChild(card);
    });
  }
}

function emptyMsg() {
  if (state.search) return 'No results found';
  return { all: 'No tasks yet', active: 'No active tasks', completed: 'No completed tasks', overdue: 'No overdue tasks' }[state.filter];
}

function buildTaskCard(task, index) {
  const overdue = isOverdue(task);

  const card = document.createElement('div');
  card.className = [
    'task-card',
    `task-card--${task.priority}`,
    task.isCompleted ? 'task-card--completed' : '',
  ].join(' ');
  card.style.animationDelay = `${index * 30}ms`;
  card.dataset.id = task.id;

  // Checkbox
  const check = document.createElement('button');
  check.className = 'task-check' + (task.isCompleted ? ' task-check--checked' : '');
  check.setAttribute('aria-label', task.isCompleted ? 'Mark incomplete' : 'Mark complete');
  check.innerHTML = `<svg class="task-check__icon" xmlns="http://www.w3.org/2000/svg" width="14" height="14"
    viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="3" stroke-linecap="round" stroke-linejoin="round">
    <polyline points="20 6 9 17 4 12"/>
  </svg>`;
  check.addEventListener('click', e => { e.stopPropagation(); toggleComplete(task.id); });

  // Body
  const body = document.createElement('div');
  body.className = 'task-body';

  const title = document.createElement('div');
  title.className = 'task-title' + (task.isCompleted ? ' task-title--done' : '');
  title.textContent = task.title;

  body.appendChild(title);

  if (task.description) {
    const desc = document.createElement('div');
    desc.className = 'task-desc';
    desc.textContent = task.description;
    body.appendChild(desc);
  }

  const meta = document.createElement('div');
  meta.className = 'task-meta';

  const badge = document.createElement('span');
  badge.className = `badge badge--${task.priority}`;
  badge.textContent = priorityIcon(task.priority) + ' ' + task.priority.charAt(0).toUpperCase() + task.priority.slice(1);
  meta.appendChild(badge);

  if (task.isCompleted) {
    const cb = document.createElement('span');
    cb.className = 'badge badge--completed';
    cb.textContent = '✓ Done';
    meta.appendChild(cb);
  } else if (overdue) {
    const ob = document.createElement('span');
    ob.className = 'badge badge--overdue';
    ob.textContent = '⚠ Overdue';
    meta.appendChild(ob);
  }

  if (task.dueDate) {
    const due = document.createElement('span');
    due.className = 'task-due' + (overdue && !task.isCompleted ? ' task-due--overdue' : '');
    due.innerHTML = `<svg xmlns="http://www.w3.org/2000/svg" width="11" height="11" viewBox="0 0 24 24"
      fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
      <circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/>
    </svg> ${fmtDate(task.dueDate)}`;
    meta.appendChild(due);
  }

  body.appendChild(meta);

  // Chevron
  const chev = document.createElement('span');
  chev.className = 'task-chevron';
  chev.innerHTML = `<svg xmlns="http://www.w3.org/2000/svg" width="14" height="14" viewBox="0 0 24 24"
    fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round">
    <polyline points="9 18 15 12 9 6"/>
  </svg>`;

  card.appendChild(check);
  card.appendChild(body);
  card.appendChild(chev);

  card.addEventListener('click', () => openDetailModal(task.id));

  return card;
}

/* ============================================================
   CRUD
   ============================================================ */
function addTask(data) {
  state.tasks.unshift({
    id: uid(),
    title: data.title,
    description: data.description,
    dueDate: data.dueDate || null,
    priority: data.priority,
    isCompleted: false,
    createdAt: new Date().toISOString(),
  });
  saveTasks(state.tasks);
  render();
}

function updateTask(id, data) {
  state.tasks = state.tasks.map(t =>
    t.id === id ? { ...t, ...data } : t
  );
  saveTasks(state.tasks);
  render();
}

function deleteTask(id) {
  state.tasks = state.tasks.filter(t => t.id !== id);
  saveTasks(state.tasks);
  render();
}

function toggleComplete(id) {
  state.tasks = state.tasks.map(t =>
    t.id === id ? { ...t, isCompleted: !t.isCompleted } : t
  );
  saveTasks(state.tasks);
  render();

  // Animate the check on the card
  const card = taskList.querySelector(`[data-id="${id}"]`);
  if (card) {
    const check = card.querySelector('.task-check');
    if (check) check.classList.add('check-anim');
  }
}

function clearCompleted() {
  state.tasks = state.tasks.filter(t => !t.isCompleted);
  saveTasks(state.tasks);
  render();
}

function getTask(id) { return state.tasks.find(t => t.id === id); }

/* ============================================================
   Add / Edit Modal
   ============================================================ */
function openAddModal() {
  state.editingId = null;
  modalTitle.textContent = 'New Task';
  modalSubmit.textContent = 'Add Task';
  taskForm.reset();
  taskIdInput.value = '';
  taskDueDate.classList.add('hidden');
  titleError.classList.add('hidden');
  taskTitle.classList.remove('is-invalid');
  document.querySelector('[name="priority"][value="medium"]').checked = true;
  taskModal.classList.remove('hidden');
  setTimeout(() => taskTitle.focus(), 120);
}

function openEditModal(id) {
  const task = getTask(id);
  if (!task) return;
  state.editingId = id;
  modalTitle.textContent = 'Edit Task';
  modalSubmit.textContent = 'Save Changes';
  taskIdInput.value = id;
  taskTitle.value = task.title;
  taskDesc.value  = task.description;
  document.querySelector(`[name="priority"][value="${task.priority}"]`).checked = true;
  if (task.dueDate) {
    hasDueDate.checked = true;
    taskDueDate.classList.remove('hidden');
    // datetime-local input needs 'YYYY-MM-DDTHH:MM'
    taskDueDate.value = task.dueDate.slice(0, 16);
  } else {
    hasDueDate.checked = false;
    taskDueDate.classList.add('hidden');
    taskDueDate.value = '';
  }
  titleError.classList.add('hidden');
  taskTitle.classList.remove('is-invalid');
  taskModal.classList.remove('hidden');
  setTimeout(() => taskTitle.focus(), 120);
}

function closeTaskModal() {
  taskModal.classList.add('hidden');
  state.editingId = null;
}

taskForm.addEventListener('submit', e => {
  e.preventDefault();
  const titleVal = taskTitle.value.trim();
  if (!titleVal) {
    titleError.classList.remove('hidden');
    taskTitle.classList.add('is-invalid');
    taskTitle.focus();
    return;
  }
  const data = {
    title:       titleVal,
    description: taskDesc.value.trim(),
    priority:    document.querySelector('[name="priority"]:checked')?.value || 'medium',
    dueDate:     hasDueDate.checked && taskDueDate.value
                   ? new Date(taskDueDate.value).toISOString()
                   : null,
  };
  if (state.editingId) {
    updateTask(state.editingId, data);
    // Refresh detail modal if open on same task
    if (state.detailId === state.editingId) {
      renderDetailBody(state.detailId);
    }
  } else {
    addTask(data);
  }
  closeTaskModal();
});

hasDueDate.addEventListener('change', () => {
  taskDueDate.classList.toggle('hidden', !hasDueDate.checked);
  if (hasDueDate.checked && !taskDueDate.value) {
    const tomorrow = new Date(Date.now() + 86400000);
    tomorrow.setSeconds(0, 0);
    taskDueDate.value = tomorrow.toISOString().slice(0, 16);
  }
});

taskTitle.addEventListener('input', () => {
  if (taskTitle.value.trim()) {
    titleError.classList.add('hidden');
    taskTitle.classList.remove('is-invalid');
  }
});

$('btn-add-task').addEventListener('click', openAddModal);
$('btn-empty-add').addEventListener('click', openAddModal);
$('modal-close').addEventListener('click', closeTaskModal);
$('modal-cancel').addEventListener('click', closeTaskModal);

/* ============================================================
   Detail Modal
   ============================================================ */
function openDetailModal(id) {
  state.detailId = id;
  renderDetailBody(id);
  detailModal.classList.remove('hidden');
}

function renderDetailBody(id) {
  const task = getTask(id);
  if (!task) { closeDetailModal(); return; }

  detailTitle.textContent = 'Task Detail';
  detailToggle.textContent = task.isCompleted ? 'Mark Active' : 'Mark Done';
  detailBody.innerHTML = '';

  const overdue = isOverdue(task);

  // Title row with check
  const titleRow = document.createElement('div');
  titleRow.className = 'detail-title-row';

  const check = document.createElement('button');
  check.className = 'detail-check' + (task.isCompleted ? ' detail-check--checked' : '');
  check.setAttribute('aria-label', task.isCompleted ? 'Mark incomplete' : 'Mark complete');
  check.innerHTML = `<svg class="detail-check__icon" xmlns="http://www.w3.org/2000/svg"
    width="14" height="14" viewBox="0 0 24 24"
    fill="none" stroke="#fff" stroke-width="3" stroke-linecap="round" stroke-linejoin="round">
    <polyline points="20 6 9 17 4 12"/>
  </svg>`;
  check.addEventListener('click', () => {
    toggleComplete(id);
    renderDetailBody(id);
    detailToggle.textContent = getTask(id)?.isCompleted ? 'Mark Active' : 'Mark Done';
  });

  const titleEl = document.createElement('div');
  titleEl.className = 'detail-task-title' + (task.isCompleted ? ' detail-task-title--done' : '');
  titleEl.textContent = task.title;

  titleRow.appendChild(check);
  titleRow.appendChild(titleEl);
  detailBody.appendChild(titleRow);

  // Badges
  const badges = document.createElement('div');
  badges.className = 'detail-badges';
  const pb = document.createElement('span');
  pb.className = `badge badge--${task.priority}`;
  pb.textContent = priorityIcon(task.priority) + ' ' + task.priority.charAt(0).toUpperCase() + task.priority.slice(1);
  badges.appendChild(pb);
  if (task.isCompleted) {
    const cb = document.createElement('span');
    cb.className = 'badge badge--completed';
    cb.textContent = '✓ Completed';
    badges.appendChild(cb);
  } else if (overdue) {
    const ob = document.createElement('span');
    ob.className = 'badge badge--overdue';
    ob.textContent = '⚠ Overdue';
    badges.appendChild(ob);
  }
  detailBody.appendChild(badges);

  // Description
  if (task.description) {
    const sec = document.createElement('div');
    sec.className = 'detail-section';
    sec.innerHTML = `<div class="detail-section-label">Description</div>
      <div class="detail-section-value">${escHtml(task.description)}</div>`;
    detailBody.appendChild(sec);
  }

  // Dates
  const datesSec = document.createElement('div');
  datesSec.className = 'detail-section';
  datesSec.innerHTML = `<div class="detail-section-label">Dates</div>`;
  const dates = document.createElement('div');
  dates.className = 'detail-dates';

  dates.innerHTML = `
    <div class="detail-date-row">
      <svg class="detail-date-icon" xmlns="http://www.w3.org/2000/svg" width="14" height="14"
        viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
        <circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/>
      </svg>
      <div class="detail-date-info">
        <small>Created</small>
        <span>${fmtDateLong(task.createdAt)}</span>
      </div>
    </div>
    <div class="detail-date-row">
      <svg class="detail-date-icon" xmlns="http://www.w3.org/2000/svg" width="14" height="14"
        viewBox="0 0 24 24" fill="none" stroke="${overdue && !task.isCompleted ? 'var(--color-red)' : 'currentColor'}"
        stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
        <rect x="3" y="4" width="18" height="18" rx="2" ry="2"/><line x1="16" y1="2" x2="16" y2="6"/>
        <line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/>
      </svg>
      <div class="detail-date-info">
        <small>Due</small>
        <span style="${overdue && !task.isCompleted ? 'color:var(--color-red);font-weight:500' : ''}">
          ${task.dueDate ? fmtDateLong(task.dueDate) : 'No due date'}
        </span>
      </div>
    </div>`;

  datesSec.appendChild(dates);
  detailBody.appendChild(datesSec);
}

function closeDetailModal() {
  detailModal.classList.add('hidden');
  state.detailId = null;
}

function escHtml(str) {
  return str.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;')
            .replace(/"/g,'&quot;').replace(/'/g,'&#39;');
}

$('detail-close').addEventListener('click', closeDetailModal);

detailEdit.addEventListener('click', () => {
  const id = state.detailId;
  closeDetailModal();
  openEditModal(id);
});

detailToggle.addEventListener('click', () => {
  if (state.detailId) {
    toggleComplete(state.detailId);
    renderDetailBody(state.detailId);
    detailToggle.textContent = getTask(state.detailId)?.isCompleted ? 'Mark Active' : 'Mark Done';
  }
});

detailDelete.addEventListener('click', () => {
  const task = getTask(state.detailId);
  if (!task) return;
  openConfirm(
    'Delete Task',
    `Delete "${task.title}"? This cannot be undone.`,
    () => { deleteTask(task.id); closeDetailModal(); }
  );
});

/* ============================================================
   Confirm Dialog
   ============================================================ */
let confirmCallback = null;

function openConfirm(title, message, onConfirm) {
  $('confirm-title').textContent = title;
  confirmMsg.textContent = message;
  confirmCallback = onConfirm;
  confirmOverlay.classList.remove('hidden');
}

confirmOk.addEventListener('click', () => {
  confirmOverlay.classList.add('hidden');
  if (confirmCallback) { confirmCallback(); confirmCallback = null; }
});
confirmCancel.addEventListener('click', () => {
  confirmOverlay.classList.add('hidden');
  confirmCallback = null;
});

/* ============================================================
   Clear Completed
   ============================================================ */
$('btn-clear-done').addEventListener('click', () => {
  const count = state.tasks.filter(t => t.isCompleted).length;
  openConfirm(
    'Clear Completed',
    `Remove ${count} completed task${count !== 1 ? 's' : ''}?`,
    clearCompleted
  );
});

/* ============================================================
   Filter chips
   ============================================================ */
filterChips.addEventListener('click', e => {
  const chip = e.target.closest('[data-filter]');
  if (!chip) return;
  filterChips.querySelectorAll('.chip').forEach(c => c.classList.remove('chip--active'));
  chip.classList.add('chip--active');
  state.filter = chip.dataset.filter;
  render();
});

/* ============================================================
   Sort
   ============================================================ */
sortSelect.addEventListener('change', () => {
  state.sort = sortSelect.value;
  render();
});

/* ============================================================
   Search
   ============================================================ */
let searchTimer;
searchInput.addEventListener('input', () => {
  clearTimeout(searchTimer);
  searchTimer = setTimeout(() => {
    state.search = searchInput.value;
    render();
  }, 200);
});

/* ============================================================
   Overlay click-outside to close
   ============================================================ */
taskModal.addEventListener('click', e => {
  if (e.target === taskModal) closeTaskModal();
});
detailModal.addEventListener('click', e => {
  if (e.target === detailModal) closeDetailModal();
});
confirmOverlay.addEventListener('click', e => {
  if (e.target === confirmOverlay) {
    confirmOverlay.classList.add('hidden');
    confirmCallback = null;
  }
});

/* ============================================================
   Keyboard
   ============================================================ */
document.addEventListener('keydown', e => {
  if (e.key === 'Escape') {
    if (!confirmOverlay.classList.contains('hidden')) {
      confirmOverlay.classList.add('hidden');
      confirmCallback = null;
    } else if (!taskModal.classList.contains('hidden')) {
      closeTaskModal();
    } else if (!detailModal.classList.contains('hidden')) {
      closeDetailModal();
    }
  }
});

/* ============================================================
   Init
   ============================================================ */
function init() {
  const saved = loadTasks();
  state.tasks = saved !== null ? saved : getSampleTasks();
  if (saved === null) saveTasks(state.tasks);
  render();
}

init();
