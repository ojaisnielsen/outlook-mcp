/**
 * Helpers shared by the Microsoft To Do tools.
 */
const { DEFAULT_TIMEZONE } = require('../config');
const { sanitizeHtmlToText } = require('../utils/html-sanitizer');

const TASK_STATUSES = ['notStarted', 'inProgress', 'completed', 'waitingOnOthers', 'deferred'];
const IMPORTANCES = ['low', 'normal', 'high'];
const STATUS_FILTERS = {
  open: "status ne 'completed'",
  completed: "status eq 'completed'",
  all: null
};
// Values that mean "remove this field" in update-task
const CLEAR_VALUES = ['none', 'null', 'clear', ''];

function textResponse(text) {
  return { content: [{ type: 'text', text }] };
}

function errorResponse(action, error) {
  if (error.message === 'Authentication required') {
    return textResponse("Authentication required. Please use the 'authenticate' tool first.");
  }
  if (/status 403/.test(error.message)) {
    return textResponse(
      `Error ${action}: access denied by Microsoft Graph. The saved token probably lacks the ` +
      `Tasks.ReadWrite scope - run the 'authenticate' tool again to grant it.\n\n${error.message}`
    );
  }
  return textResponse(`Error ${action}: ${error.message}`);
}

function isClear(value) {
  return value === null || CLEAR_VALUES.includes(String(value).trim().toLowerCase());
}

/**
 * "2026-12-15" or "2026-12-15T09:00" -> Graph dateTimeTimeZone for the due *date*.
 * To Do due dates are date-only; the native apps store midnight in the user's zone.
 */
function toDueDateTime(value) {
  const match = /^(\d{4}-\d{2}-\d{2})/.exec(String(value).trim());
  if (!match || Number.isNaN(Date.parse(match[1]))) {
    throw new Error(`Invalid due date '${value}' (use YYYY-MM-DD)`);
  }
  return { dateTime: `${match[1]}T00:00:00`, timeZone: DEFAULT_TIMEZONE };
}

/**
 * "2026-12-15T09:30" -> Graph dateTimeTimeZone, read as local time in DEFAULT_TIMEZONE.
 * A trailing Z / offset is honoured by sending the instant in UTC instead.
 */
function toReminderDateTime(value) {
  const str = String(value).trim();
  if (/(Z|[+-]\d{2}:?\d{2})$/.test(str)) {
    const date = new Date(str);
    if (Number.isNaN(date.getTime())) throw new Error(`Invalid reminder '${value}'`);
    return { dateTime: date.toISOString().replace(/\.\d{3}Z$/, ''), timeZone: 'UTC' };
  }
  const match = /^(\d{4}-\d{2}-\d{2})T(\d{2}):(\d{2})(?::(\d{2}))?/.exec(str);
  if (!match) throw new Error(`Invalid reminder '${value}' (use YYYY-MM-DDTHH:mm)`);
  return { dateTime: `${match[1]}T${match[2]}:${match[3]}:${match[4] || '00'}`, timeZone: DEFAULT_TIMEZONE };
}

/**
 * Graph returns due dates as the UTC instant of local midnight
 * (e.g. 2026-12-14T23:00:00 UTC for 15 Dec in Paris). Round to the nearest
 * midnight so the calendar date is right for any zone within +/-12h of UTC.
 */
function formatDueDate(dueDateTime) {
  if (!dueDateTime || !dueDateTime.dateTime) return null;
  const base = dueDateTime.dateTime.replace(/\.\d+$/, '');
  if (dueDateTime.timeZone && dueDateTime.timeZone !== 'UTC') return base.slice(0, 10);
  const ms = Date.parse(`${base}Z`);
  if (Number.isNaN(ms)) return base.slice(0, 10);
  return new Date(ms + 12 * 3600 * 1000).toISOString().slice(0, 10);
}

function formatDateTime(dt) {
  if (!dt || !dt.dateTime) return null;
  return `${dt.dateTime.replace(/\.\d+$/, '').slice(0, 16)} ${dt.timeZone || ''}`.trim();
}

function bodyText(body) {
  if (!body || !body.content) return '';
  const text = body.contentType === 'html' ? sanitizeHtmlToText(body.content) : body.content;
  return String(text).trim();
}

function formatTaskLine(task, index) {
  const check = task.status === 'completed' ? '[x]' : '[ ]';
  const bits = [];
  const due = formatDueDate(task.dueDateTime);
  if (due) bits.push(`due ${due}`);
  if (task.importance === 'high') bits.push('important');
  if (task.status && !['notStarted', 'completed'].includes(task.status)) bits.push(task.status);
  if (task.isReminderOn && task.reminderDateTime) bits.push(`reminder ${formatDateTime(task.reminderDateTime)}`);
  if (task.recurrence) bits.push('recurring');
  const meta = bits.length ? ` (${bits.join(', ')})` : '';
  return `${index + 1}. ${check} ${task.title}${meta}\n   ID: ${task.id}`;
}

module.exports = {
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
};
