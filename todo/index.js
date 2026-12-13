/**
 * Microsoft To Do module (Graph /me/todo). Needs the Tasks.ReadWrite scope.
 */
const handlers = require('./handlers');
const { TASK_STATUSES, IMPORTANCES } = require('./format');

const listParam = {
  type: "string",
  description: "To Do list name (case-insensitive) or ID. Default: the default 'Tasks' list"
};
const taskIdParam = {
  type: "string",
  description: "Task ID (from todo-list-tasks)"
};
const editableFields = {
  body: {
    type: "string",
    description: "Notes (plain text)"
  },
  dueDate: {
    type: "string",
    description: "Due date YYYY-MM-DD"
  },
  reminder: {
    type: "string",
    description: "Reminder date/time YYYY-MM-DDTHH:mm (local time, server's default timezone)"
  },
  importance: {
    type: "string",
    enum: IMPORTANCES,
    description: "Importance; 'high' marks the task as important (star)"
  },
  categories: {
    type: "array",
    items: { type: "string" },
    description: "Category names"
  }
};

const todoTools = [
  {
    name: "todo-list-lists",
    description: "Lists your Microsoft To Do lists (including the default 'Tasks' list and 'Flagged email')",
    inputSchema: { type: "object", properties: {}, required: [] },
    handler: handlers.handleListTodoLists
  },
  {
    name: "todo-create-list",
    description: "Creates a new Microsoft To Do list",
    inputSchema: {
      type: "object",
      properties: {
        name: { type: "string", description: "Name of the new list" }
      },
      required: ["name"]
    },
    handler: handlers.handleCreateTodoList
  },
  {
    name: "todo-list-tasks",
    description: "Lists tasks in a Microsoft To Do list, dated tasks first (soonest due first)",
    inputSchema: {
      type: "object",
      properties: {
        list: listParam,
        status: {
          type: "string",
          enum: ["open", "completed", "all"],
          description: "Which tasks to show (default: open)"
        },
        count: {
          type: "number",
          description: "Maximum number of tasks (default: 50, max: 500)"
        }
      },
      required: []
    },
    handler: handlers.handleListTasks
  },
  {
    name: "todo-get-task",
    description: "Shows one To Do task in full: notes, checklist (steps), reminder, linked email/resources",
    inputSchema: {
      type: "object",
      properties: { list: listParam, taskId: taskIdParam },
      required: ["taskId"]
    },
    handler: handlers.handleGetTask
  },
  {
    name: "todo-create-task",
    description: "Adds a task to a Microsoft To Do list",
    inputSchema: {
      type: "object",
      properties: {
        list: listParam,
        title: { type: "string", description: "Task title" },
        ...editableFields,
        checklist: {
          type: "array",
          items: { type: "string" },
          description: "Checklist items (steps) to add to the task"
        }
      },
      required: ["title"]
    },
    handler: handlers.handleCreateTask
  },
  {
    name: "todo-update-task",
    description: "Updates a To Do task: rename, change notes/due date/reminder/importance, complete or reopen it (status), add or tick checklist items. Pass 'none' for dueDate, reminder or body to clear it. Tasks cannot be moved between lists.",
    inputSchema: {
      type: "object",
      properties: {
        list: listParam,
        taskId: taskIdParam,
        title: { type: "string", description: "New title" },
        ...editableFields,
        status: {
          type: "string",
          enum: TASK_STATUSES,
          description: "'completed' to complete the task, 'notStarted' to reopen it"
        },
        addChecklistItems: {
          type: "array",
          items: { type: "string" },
          description: "Checklist items to add"
        },
        checkChecklistItems: {
          type: "array",
          items: { type: "string" },
          description: "Checklist items to tick, by name (case-insensitive) or ID"
        }
      },
      required: ["taskId"]
    },
    handler: handlers.handleUpdateTask
  },
  {
    name: "todo-delete-task",
    description: "Deletes a To Do task permanently",
    inputSchema: {
      type: "object",
      properties: { list: listParam, taskId: taskIdParam },
      required: ["taskId"]
    },
    handler: handlers.handleDeleteTask
  }
];

module.exports = { todoTools, ...handlers };
