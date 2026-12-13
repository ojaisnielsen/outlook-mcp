/**
 * Microsoft To Do handlers (Graph /me/todo).
 * Docs: https://learn.microsoft.com/graph/api/resources/todo-overview
 */
const { callGraphAPI, callGraphAPIPaginated } = require('../utils/graph-api');
const { ensureAuthenticated } = require('../auth');
const { MAX_LIST_COUNT } = require('../config');
const {
  TASK_STATUSES,
  IMPORTANCES,
  STATUS_FILTERS,
  textResponse,
  errorResponse,
  isClear,
  toDueDateTime,
  toReminderDateTime,
  formatDueDate,
  formatDateTime,
  bodyText,
  formatTaskLine
} = require('./format');

const tasksPath = listId => `me/todo/lists/${listId}/tasks`;
const taskPath = (listId, taskId) => `${tasksPath(listId)}/${taskId}`;

async function fetchLists(accessToken) {
  const response = await callGraphAPIPaginated(accessToken, 'GET', 'me/todo/lists', {}, MAX_LIST_COUNT);
  return response.value || [];
}

/**
 * Resolve a list given by ID or display name (case-insensitive).
 * No list given -> the default "Tasks" list.
 */
async function resolveList(accessToken, list) {
  const lists = await fetchLists(accessToken);
  const wanted = list ? String(list).trim() : '';
  let found;
  if (!wanted) {
    found = lists.find(l => l.wellknownListName === 'defaultList');
  } else {
    found = lists.find(l => l.id === wanted) ||
      lists.find(l => (l.displayName || '').toLowerCase() === wanted.toLowerCase());
  }
  if (!found) {
    const names = lists.map(l => `'${l.displayName}'`).join(', ') || '(none)';
    throw new Error(wanted
      ? `To Do list '${wanted}' not found. Available lists: ${names}`
      : `Default To Do list not found. Available lists: ${names}`);
  }
  return found;
}

/** Build the PATCH/POST body shared by create and update. Throws on bad input. */
function buildTaskFields(args, { forUpdate }) {
  const fields = {};
  if (args.title !== undefined) {
    if (!String(args.title).trim()) throw new Error('title cannot be empty');
    fields.title = String(args.title);
  }
  if (args.body !== undefined) {
    fields.body = { content: isClear(args.body) ? '' : String(args.body), contentType: 'text' };
  }
  if (args.dueDate !== undefined) {
    if (isClear(args.dueDate)) {
      if (forUpdate) fields.dueDateTime = null;
    } else {
      fields.dueDateTime = toDueDateTime(args.dueDate);
    }
  }
  if (args.reminder !== undefined) {
    if (isClear(args.reminder)) {
      if (forUpdate) {
        fields.isReminderOn = false;
        fields.reminderDateTime = null;
      }
    } else {
      fields.isReminderOn = true;
      fields.reminderDateTime = toReminderDateTime(args.reminder);
    }
  }
  if (args.importance !== undefined) {
    if (!IMPORTANCES.includes(args.importance)) {
      throw new Error(`importance must be one of: ${IMPORTANCES.join(', ')}`);
    }
    fields.importance = args.importance;
  }
  if (args.status !== undefined) {
    if (!TASK_STATUSES.includes(args.status)) {
      throw new Error(`status must be one of: ${TASK_STATUSES.join(', ')}`);
    }
    fields.status = args.status;
  }
  if (args.categories !== undefined) {
    fields.categories = Array.isArray(args.categories) ? args.categories : [];
  }
  return fields;
}

function toNameList(value) {
  if (value === undefined || value === null) return [];
  const items = Array.isArray(value) ? value : String(value).split('\n');
  return items.map(s => String(s).trim()).filter(Boolean);
}

// ---------------------------------------------------------------- lists

async function handleListTodoLists() {
  try {
    const accessToken = await ensureAuthenticated();
    const lists = await fetchLists(accessToken);
    if (lists.length === 0) return textResponse('No To Do lists found.');
    const lines = lists.map((l, i) => {
      const tags = [];
      if (l.wellknownListName === 'defaultList') tags.push('default');
      if (l.wellknownListName === 'flaggedEmails') tags.push('flagged emails');
      if (l.isShared) tags.push(l.isOwner ? 'shared by you' : 'shared with you');
      const meta = tags.length ? ` (${tags.join(', ')})` : '';
      return `${i + 1}. ${l.displayName}${meta}\n   ID: ${l.id}`;
    });
    return textResponse(`Found ${lists.length} To Do list(s):\n\n${lines.join('\n')}`);
  } catch (error) {
    return errorResponse('listing To Do lists', error);
  }
}

async function handleCreateTodoList(args = {}) {
  const name = String(args.name || '').trim();
  if (!name) return textResponse('A list name is required (name).');
  try {
    const accessToken = await ensureAuthenticated();
    const list = await callGraphAPI(accessToken, 'POST', 'me/todo/lists', { displayName: name });
    return textResponse(`To Do list '${list.displayName || name}' created.\nID: ${list.id}`);
  } catch (error) {
    return errorResponse('creating To Do list', error);
  }
}

// ---------------------------------------------------------------- tasks

async function handleListTasks(args = {}) {
  const status = args.status || 'open';
  if (!(status in STATUS_FILTERS)) {
    return textResponse(`status must be one of: ${Object.keys(STATUS_FILTERS).join(', ')}`);
  }
  const count = Math.min(Math.max(parseInt(args.count, 10) || 50, 1), MAX_LIST_COUNT);

  try {
    const accessToken = await ensureAuthenticated();
    const list = await resolveList(accessToken, args.list);
    const query = { $top: String(Math.min(count, 100)) };
    if (STATUS_FILTERS[status]) query.$filter = STATUS_FILTERS[status];
    const response = await callGraphAPIPaginated(accessToken, 'GET', tasksPath(list.id), query, count);
    const tasks = response.value || [];

    if (tasks.length === 0) {
      return textResponse(`No ${status === 'all' ? '' : status + ' '}tasks in '${list.displayName}'.`);
    }
    // Dated tasks first (soonest first), then undated in the order Graph returned them
    const ordered = tasks
      .map((t, i) => ({ t, i, due: formatDueDate(t.dueDateTime) }))
      .sort((a, b) => (a.due && b.due ? a.due.localeCompare(b.due) : a.due ? -1 : b.due ? 1 : a.i - b.i))
      .map(x => x.t);
    const lines = ordered.map(formatTaskLine);
    return textResponse(
      `${tasks.length} ${status === 'all' ? '' : status + ' '}task(s) in '${list.displayName}' (list ID: ${list.id}):\n\n` +
      lines.join('\n')
    );
  } catch (error) {
    return errorResponse('listing tasks', error);
  }
}

async function handleGetTask(args = {}) {
  if (!args.taskId) return textResponse('taskId is required.');
  try {
    const accessToken = await ensureAuthenticated();
    const list = await resolveList(accessToken, args.list);
    const path = taskPath(list.id, args.taskId);
    const [task, checklist, links] = await Promise.all([
      callGraphAPI(accessToken, 'GET', path),
      callGraphAPI(accessToken, 'GET', `${path}/checklistItems`).catch(() => ({ value: [] })),
      callGraphAPI(accessToken, 'GET', `${path}/linkedResources`).catch(() => ({ value: [] }))
    ]);

    const out = [`Title: ${task.title}`, `List: ${list.displayName}`, `Status: ${task.status}`];
    out.push(`Importance: ${task.importance}`);
    const due = formatDueDate(task.dueDateTime);
    if (due) out.push(`Due: ${due}`);
    if (task.isReminderOn && task.reminderDateTime) out.push(`Reminder: ${formatDateTime(task.reminderDateTime)}`);
    if (task.recurrence && task.recurrence.pattern) out.push(`Recurrence: ${task.recurrence.pattern.type}`);
    if (task.categories && task.categories.length) out.push(`Categories: ${task.categories.join(', ')}`);
    if (task.completedDateTime) out.push(`Completed: ${formatDateTime(task.completedDateTime)}`);
    out.push(`Created: ${task.createdDateTime}`);
    out.push(`ID: ${task.id}`);

    const items = checklist.value || [];
    if (items.length) {
      out.push('', 'Checklist:');
      items.forEach(c => out.push(`- [${c.isChecked ? 'x' : ' '}] ${c.displayName}  (ID: ${c.id})`));
    }
    const linked = links.value || [];
    if (linked.length) {
      out.push('', 'Linked:');
      linked.forEach(l => out.push(`- ${l.displayName || l.applicationName || 'link'}${l.webUrl ? `: ${l.webUrl}` : ''}`));
    }
    const notes = bodyText(task.body);
    if (notes) out.push('', 'Notes:', notes);
    return textResponse(out.join('\n'));
  } catch (error) {
    return errorResponse('reading task', error);
  }
}

async function handleCreateTask(args = {}) {
  if (!args.title || !String(args.title).trim()) return textResponse('A task title is required (title).');
  let fields;
  try {
    fields = buildTaskFields(args, { forUpdate: false });
  } catch (error) {
    return textResponse(error.message);
  }
  const checklist = toNameList(args.checklist);

  try {
    const accessToken = await ensureAuthenticated();
    const list = await resolveList(accessToken, args.list);
    const task = await callGraphAPI(accessToken, 'POST', tasksPath(list.id), fields);
    const failed = [];
    for (const displayName of checklist) {
      try {
        await callGraphAPI(accessToken, 'POST', `${taskPath(list.id, task.id)}/checklistItems`, { displayName });
      } catch (error) {
        failed.push(`'${displayName}': ${error.message}`);
      }
    }
    const added = checklist.length - failed.length;
    const due = formatDueDate(task.dueDateTime || fields.dueDateTime);
    let text = `Task '${task.title || fields.title}' added to '${list.displayName}'` +
      `${due ? ` (due ${due})` : ''}${added ? ` with ${added} checklist item(s)` : ''}.\n` +
      `ID: ${task.id}`;
    if (failed.length) text += `\n\nChecklist items not added:\n${failed.map(f => `- ${f}`).join('\n')}`;
    return textResponse(text);
  } catch (error) {
    return errorResponse('creating task', error);
  }
}

async function handleUpdateTask(args = {}) {
  if (!args.taskId) return textResponse('taskId is required.');
  let fields;
  try {
    fields = buildTaskFields(args, { forUpdate: true });
  } catch (error) {
    return textResponse(error.message);
  }
  const addItems = toNameList(args.addChecklistItems);
  const checkItems = toNameList(args.checkChecklistItems);
  if (Object.keys(fields).length === 0 && !addItems.length && !checkItems.length) {
    return textResponse('Nothing to update: pass at least one field to change.');
  }

  try {
    const accessToken = await ensureAuthenticated();
    const list = await resolveList(accessToken, args.list);
    const path = taskPath(list.id, args.taskId);
    const done = [];
    const problems = [];

    if (Object.keys(fields).length) {
      await callGraphAPI(accessToken, 'PATCH', path, fields);
      const labels = { dueDateTime: 'dueDate', reminderDateTime: 'reminder', isReminderOn: null };
      done.push(`updated ${Object.keys(fields).map(k => (k in labels ? labels[k] : k)).filter(Boolean).join(', ')}`);
    }
    for (const displayName of addItems) {
      try {
        await callGraphAPI(accessToken, 'POST', `${path}/checklistItems`, { displayName });
      } catch (error) {
        problems.push(`add '${displayName}': ${error.message}`);
      }
    }
    if (addItems.length) done.push(`added ${addItems.length - problems.length} checklist item(s)`);

    if (checkItems.length) {
      const existing = (await callGraphAPI(accessToken, 'GET', `${path}/checklistItems`)).value || [];
      let checked = 0;
      for (const ref of checkItems) {
        const item = existing.find(c => c.id === ref) ||
          existing.find(c => (c.displayName || '').toLowerCase() === ref.toLowerCase());
        if (!item) {
          problems.push(`checklist item '${ref}' not found`);
          continue;
        }
        try {
          await callGraphAPI(accessToken, 'PATCH', `${path}/checklistItems/${item.id}`, { isChecked: true });
          checked++;
        } catch (error) {
          problems.push(`check '${ref}': ${error.message}`);
        }
      }
      done.push(`checked ${checked} checklist item(s)`);
    }

    let text = `Task updated in '${list.displayName}': ${done.join('; ')}.`;
    if (problems.length) text += `\n\nProblems:\n${problems.map(p => `- ${p}`).join('\n')}`;
    return textResponse(text);
  } catch (error) {
    return errorResponse('updating task', error);
  }
}

async function handleDeleteTask(args = {}) {
  if (!args.taskId) return textResponse('taskId is required.');
  try {
    const accessToken = await ensureAuthenticated();
    const list = await resolveList(accessToken, args.list);
    await callGraphAPI(accessToken, 'DELETE', taskPath(list.id, args.taskId));
    return textResponse(`Task ${args.taskId} deleted from '${list.displayName}'.`);
  } catch (error) {
    return errorResponse('deleting task', error);
  }
}

module.exports = {
  resolveList,
  buildTaskFields,
  handleListTodoLists,
  handleCreateTodoList,
  handleListTasks,
  handleGetTask,
  handleCreateTask,
  handleUpdateTask,
  handleDeleteTask
};
