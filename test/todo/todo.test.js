const {
  handleListTasks,
  handleCreateTask,
  handleUpdateTask,
  handleGetTask,
  handleDeleteTask,
  todoTools
} = require('../../todo');
const { formatDueDate, toDueDateTime, toReminderDateTime } = require('../../todo/format');
const { callGraphAPI, callGraphAPIPaginated } = require('../../utils/graph-api');
const { ensureAuthenticated } = require('../../auth');
const { DEFAULT_TIMEZONE, DEFAULT_GRAPH_SCOPES } = require('../../config');

jest.mock('../../utils/graph-api');
jest.mock('../../auth');

const LISTS = [
  { id: 'L1', displayName: 'Tasks', wellknownListName: 'defaultList' },
  { id: 'L2', displayName: 'Groceries', wellknownListName: 'none' }
];

beforeEach(() => {
  jest.resetAllMocks();
  ensureAuthenticated.mockResolvedValue('token');
  callGraphAPIPaginated.mockImplementation(async (token, method, path) =>
    path === 'me/todo/lists' ? { value: LISTS } : { value: [] });
  jest.spyOn(console, 'error').mockImplementation(() => {});
});

afterEach(() => console.error.mockRestore());

describe('scopes and registration', () => {
  test('Tasks.ReadWrite is requested', () => {
    expect(DEFAULT_GRAPH_SCOPES).toContain('Tasks.ReadWrite');
  });

  test('tool names are unique and prefixed', () => {
    const names = todoTools.map(t => t.name);
    expect(new Set(names).size).toBe(names.length);
    names.forEach(n => expect(n).toMatch(/^todo-/));
  });
});

describe('date helpers', () => {
  test('due date is midnight in the default timezone', () => {
    expect(toDueDateTime('2026-12-15')).toEqual({ dateTime: '2026-12-15T00:00:00', timeZone: DEFAULT_TIMEZONE });
    expect(toDueDateTime('2026-12-15T17:00')).toEqual({ dateTime: '2026-12-15T00:00:00', timeZone: DEFAULT_TIMEZONE });
    expect(() => toDueDateTime('tomorrow')).toThrow('Invalid due date');
  });

  test('due dates returned in UTC round to the nearest calendar day', () => {
    // 15 Dec midnight in Paris (UTC+1)
    expect(formatDueDate({ dateTime: '2026-12-14T23:00:00.0000000', timeZone: 'UTC' })).toBe('2026-12-15');
    // 15 Dec midnight in New York (UTC-5)
    expect(formatDueDate({ dateTime: '2026-12-15T05:00:00.0000000', timeZone: 'UTC' })).toBe('2026-12-15');
    expect(formatDueDate({ dateTime: '2026-12-15T00:00:00.0000000', timeZone: 'UTC' })).toBe('2026-12-15');
    expect(formatDueDate(null)).toBeNull();
  });

  test('reminder is local unless an offset is given', () => {
    expect(toReminderDateTime('2026-12-15T09:30')).toEqual({ dateTime: '2026-12-15T09:30:00', timeZone: DEFAULT_TIMEZONE });
    expect(toReminderDateTime('2026-12-15T09:30:00+01:00')).toEqual({ dateTime: '2026-12-15T08:30:00', timeZone: 'UTC' });
    expect(() => toReminderDateTime('2026-12-15')).toThrow('Invalid reminder');
  });
});

describe('todo-list-tasks', () => {
  test('uses the default list and filters open tasks, sorted by due date', async () => {
    callGraphAPIPaginated.mockImplementation(async (token, method, path) => {
      if (path === 'me/todo/lists') return { value: LISTS };
      return {
        value: [
          { id: 't1', title: 'No date', status: 'notStarted' },
          { id: 't2', title: 'Later', status: 'notStarted', dueDateTime: { dateTime: '2026-12-20T23:00:00', timeZone: 'UTC' } },
          { id: 't3', title: 'Soon', status: 'inProgress', importance: 'high', dueDateTime: { dateTime: '2026-12-11T23:00:00', timeZone: 'UTC' } }
        ]
      };
    });
    const result = await handleListTasks({});
    const call = callGraphAPIPaginated.mock.calls[1];
    expect(call[2]).toBe('me/todo/lists/L1/tasks');
    expect(call[3].$filter).toBe("status ne 'completed'");
    const text = result.content[0].text;
    expect(text.indexOf('Soon')).toBeLessThan(text.indexOf('Later'));
    expect(text.indexOf('Later')).toBeLessThan(text.indexOf('No date'));
    expect(text).toContain('Soon (due 2026-12-12, important, inProgress)');
  });

  test('resolves a list by name, case-insensitively, with no filter for status=all', async () => {
    await handleListTasks({ list: 'groceries', status: 'all' });
    const call = callGraphAPIPaginated.mock.calls[1];
    expect(call[2]).toBe('me/todo/lists/L2/tasks');
    expect(call[3].$filter).toBeUndefined();
  });

  test('reports an unknown list with the available names', async () => {
    const result = await handleListTasks({ list: 'Nope' });
    expect(result.content[0].text).toContain("'Nope' not found");
    expect(result.content[0].text).toContain("'Groceries'");
  });

  test('explains a 403 as a missing scope', async () => {
    callGraphAPIPaginated.mockRejectedValue(new Error('API call failed with status 403: {}'));
    const result = await handleListTasks({});
    expect(result.content[0].text).toContain('Tasks.ReadWrite');
  });
});

describe('todo-create-task', () => {
  test('posts the task then its checklist items', async () => {
    callGraphAPI.mockResolvedValueOnce({ id: 'T9', title: 'Buy milk' }).mockResolvedValue({});
    const result = await handleCreateTask({
      list: 'Groceries', title: 'Buy milk', dueDate: '2026-12-15', importance: 'high',
      reminder: '2026-12-15T08:00', checklist: ['oat', 'whole']
    });
    expect(callGraphAPI).toHaveBeenNthCalledWith(1, 'token', 'POST', 'me/todo/lists/L2/tasks', {
      title: 'Buy milk',
      dueDateTime: { dateTime: '2026-12-15T00:00:00', timeZone: DEFAULT_TIMEZONE },
      importance: 'high',
      isReminderOn: true,
      reminderDateTime: { dateTime: '2026-12-15T08:00:00', timeZone: DEFAULT_TIMEZONE }
    });
    expect(callGraphAPI).toHaveBeenNthCalledWith(2, 'token', 'POST', 'me/todo/lists/L2/tasks/T9/checklistItems', { displayName: 'oat' });
    expect(callGraphAPI).toHaveBeenCalledTimes(3);
    expect(result.content[0].text).toContain("added to 'Groceries' (due 2026-12-15) with 2 checklist item(s)");
  });

  test('validates input before calling the API', async () => {
    expect((await handleCreateTask({})).content[0].text).toContain('title is required');
    expect((await handleCreateTask({ title: 'x', importance: 'urgent' })).content[0].text).toContain('importance must be');
    expect(callGraphAPI).not.toHaveBeenCalled();
  });
});

describe('todo-update-task', () => {
  test('completes a task and clears due date and reminder', async () => {
    callGraphAPI.mockResolvedValue({});
    const result = await handleUpdateTask({ taskId: 'T1', status: 'completed', dueDate: 'none', reminder: 'none' });
    expect(callGraphAPI).toHaveBeenCalledWith('token', 'PATCH', 'me/todo/lists/L1/tasks/T1', {
      status: 'completed', dueDateTime: null, isReminderOn: false, reminderDateTime: null
    });
    expect(result.content[0].text).toContain('updated dueDate, reminder, status');
  });

  test('ticks checklist items by name and reports missing ones', async () => {
    callGraphAPI.mockImplementation(async (token, method, path) =>
      method === 'GET' ? { value: [{ id: 'c1', displayName: 'Oat' }] } : {});
    const result = await handleUpdateTask({ taskId: 'T1', checkChecklistItems: ['oat', 'soy'] });
    expect(callGraphAPI).toHaveBeenCalledWith('token', 'PATCH', 'me/todo/lists/L1/tasks/T1/checklistItems/c1', { isChecked: true });
    expect(result.content[0].text).toContain('checked 1 checklist item(s)');
    expect(result.content[0].text).toContain("'soy' not found");
  });

  test('refuses an empty update', async () => {
    const result = await handleUpdateTask({ taskId: 'T1' });
    expect(result.content[0].text).toContain('Nothing to update');
    expect(callGraphAPIPaginated).not.toHaveBeenCalled();
  });
});

describe('todo-get-task / todo-delete-task', () => {
  test('shows notes, checklist and linked email', async () => {
    callGraphAPI.mockImplementation(async (token, method, path) => {
      if (path.endsWith('/checklistItems')) return { value: [{ id: 'c1', displayName: 'Step', isChecked: true }] };
      if (path.endsWith('/linkedResources')) return { value: [{ displayName: 'Re: invoice', webUrl: 'https://outlook.live.com/x' }] };
      return { id: 'T1', title: 'Pay', status: 'notStarted', importance: 'normal', createdDateTime: 'now', body: { contentType: 'text', content: 'Before Friday' } };
    });
    const text = (await handleGetTask({ taskId: 'T1' })).content[0].text;
    expect(text).toContain('- [x] Step');
    expect(text).toContain('Re: invoice: https://outlook.live.com/x');
    expect(text).toContain('Before Friday');
  });

  test('deletes from the resolved list', async () => {
    callGraphAPI.mockResolvedValue({});
    await handleDeleteTask({ taskId: 'T1', list: 'L2' });
    expect(callGraphAPI).toHaveBeenCalledWith('token', 'DELETE', 'me/todo/lists/L2/tasks/T1');
  });
});
