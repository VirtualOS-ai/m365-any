import type { ToolDef } from './tool.js';
import { tools as auth } from './tools/auth.js';
import { tools as directory } from './tools/directory.js';
import { tools as mail } from './tools/mail.js';
import { tools as calendar } from './tools/calendar.js';
import { tools as todo } from './tools/todo.js';
import { tools as teams } from './tools/teams.js';
import { tools as sharepoint } from './tools/sharepoint.js';
import { tools as files } from './tools/files.js';
import { tools as devops } from './tools/devops.js';

export const ALL_TOOLS: ToolDef[] = [...auth, ...directory, ...mail, ...calendar, ...todo, ...teams, ...sharepoint, ...files, ...devops];
