// Same settings as the stock canvas-lms-mcp stdio entry, plus the quiz-taking tools.
import { createCanvasMCPServer } from 'canvas-lms-mcp';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { registerQuizTools } from './quiz-tools.mjs';

const token = process.env.CANVAS_API_TOKEN;
const baseUrl = process.env.CANVAS_BASE_URL;
if (!token || !baseUrl) {
  console.error('CANVAS_API_TOKEN and CANVAS_BASE_URL are required.');
  process.exit(1);
}
const readOnly = ['true', '1'].includes((process.env.CANVAS_READ_ONLY ?? '').toLowerCase());

const { server } = createCanvasMCPServer({
  token,
  baseUrl,
  readOnly,
  role: process.env.CANVAS_ROLE,
  enableAssignmentSubmission: process.env.CANVAS_ENABLE_ASSIGNMENT_SUBMISSION === 'true',
  destructiveTools: process.env.CANVAS_DESTRUCTIVE_TOOLS,
  toolsets: new Set(process.env.CANVAS_TOOLSETS.split(',')),
  sharedAcrossCallers: false,
});
registerQuizTools(server, { token, baseUrl, readOnly });
await server.connect(new StdioServerTransport());
