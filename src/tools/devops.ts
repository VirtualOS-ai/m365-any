import { z } from 'zod';
import { defineTool, ToolDef, authFor } from '../tool.js';
import { ado } from '../http.js';

const org = z
  .string()
  .optional()
  .describe('The Azure DevOps organization (the name in dev.azure.com/<name>). Default: the one set for the signed-in account (see auth_list_accounts).');
const project = z.string().min(1).describe('The project name.');
const repo = z.string().min(1).describe('The repository name or id.');
const enc = encodeURIComponent;
const repoPath = (p: string, r: string) => `/${enc(p)}/_apis/git/repositories/${enc(r)}`;
const heads = (b: string) => (b.startsWith('refs/') ? b : `refs/heads/${b}`);

// Azure DevOps Git: reading, and opening or commenting on pull requests. Nothing here pushes, merges, completes or deletes.
export const tools: ToolDef[] = [
  defineTool({
    name: 'devops_projects',
    description: 'List the projects in an Azure DevOps organization you can see.',
    group: 'devops_read',
    shape: { organization: org },
    handler: async (a, ctx) =>
      (await ado(authFor(ctx, 'devops_read'), 'GET', a.organization, '/_apis/projects', { query: { $top: 200 } })).value.map((p: any) => ({
        id: p.id,
        name: p.name,
        description: p.description,
        state: p.state,
      })),
  }),
  defineTool({
    name: 'devops_repos',
    description: 'List the Git repositories in a project.',
    group: 'devops_read',
    shape: { organization: org, project },
    handler: async (a, ctx) =>
      (await ado(authFor(ctx, 'devops_read'), 'GET', a.organization, `/${enc(a.project)}/_apis/git/repositories`)).value.map((r: any) => ({
        id: r.id,
        name: r.name,
        default_branch: r.defaultBranch,
        web_url: r.webUrl,
        size: r.size,
      })),
  }),
  defineTool({
    name: 'devops_branches',
    description: 'List a repository\'s branches with the commit each points to.',
    group: 'devops_read',
    shape: { organization: org, project, repo, contains: z.string().optional().describe('Only branches whose name contains this.') },
    handler: async (a, ctx) =>
      (
        await ado(authFor(ctx, 'devops_read'), 'GET', a.organization, `${repoPath(a.project, a.repo)}/refs`, {
          query: { filter: 'heads/', filterContains: a.contains, $top: 500 },
        })
      ).value.map((r: any) => ({ branch: r.name.replace('refs/heads/', ''), commit: r.objectId, created_by: r.creator?.displayName })),
  }),
  defineTool({
    name: 'devops_commits',
    description: 'List the latest commits on a branch.',
    group: 'devops_read',
    shape: { organization: org, project, repo, branch: z.string().min(1), top: z.number().int().min(1).max(100).default(20) },
    handler: async (a, ctx) =>
      (
        await ado(authFor(ctx, 'devops_read'), 'GET', a.organization, `${repoPath(a.project, a.repo)}/commits`, {
          query: { 'searchCriteria.itemVersion.version': a.branch, 'searchCriteria.$top': a.top },
        })
      ).value.map((c: any) => ({ commit: c.commitId, author: c.author?.name, date: c.author?.date, comment: c.comment, url: c.remoteUrl })),
  }),
  defineTool({
    name: 'devops_items',
    description: 'List the files and folders in a folder of a repository, on a branch.',
    group: 'devops_read',
    shape: { organization: org, project, repo, branch: z.string().min(1), path: z.string().default('/') },
    handler: async (a, ctx) =>
      (
        await ado(authFor(ctx, 'devops_read'), 'GET', a.organization, `${repoPath(a.project, a.repo)}/items`, {
          query: { scopePath: a.path, recursionLevel: 'OneLevel', 'versionDescriptor.version': a.branch, 'versionDescriptor.versionType': 'branch' },
        })
      ).value.map((i: any) => ({ path: i.path, kind: i.isFolder ? 'folder' : 'file', size: i.size })),
  }),
  defineTool({
    name: 'devops_file',
    description: 'Read one text file from a repository, on a branch.',
    group: 'devops_read',
    shape: { organization: org, project, repo, branch: z.string().min(1), path: z.string().min(1) },
    handler: async (a, ctx) => {
      const r = await ado(authFor(ctx, 'devops_read'), 'GET', a.organization, `${repoPath(a.project, a.repo)}/items`, {
        query: { path: a.path, includeContent: true, 'versionDescriptor.version': a.branch, 'versionDescriptor.versionType': 'branch' },
      });
      return { path: r.path, size: r.size, content: r.content };
    },
  }),
  defineTool({
    name: 'devops_pull_requests',
    description: 'List a repository\'s pull requests (active by default).',
    group: 'devops_read',
    shape: {
      organization: org,
      project,
      repo,
      status: z.enum(['active', 'completed', 'abandoned', 'all']).default('active'),
      top: z.number().int().min(1).max(100).default(25),
    },
    handler: async (a, ctx) =>
      (
        await ado(authFor(ctx, 'devops_read'), 'GET', a.organization, `${repoPath(a.project, a.repo)}/pullrequests`, {
          query: { 'searchCriteria.status': a.status, $top: a.top },
        })
      ).value.map((p: any) => ({
        id: p.pullRequestId,
        title: p.title,
        status: p.status,
        created_by: p.createdBy?.displayName,
        created: p.creationDate,
        from: p.sourceRefName?.replace('refs/heads/', ''),
        into: p.targetRefName?.replace('refs/heads/', ''),
        merge_status: p.mergeStatus,
        is_draft: p.isDraft,
      })),
  }),
  defineTool({
    name: 'devops_pull_request',
    description: 'Read one pull request in full: its description, reviewers and comment threads.',
    group: 'devops_read',
    shape: { organization: org, project, repo, pull_request_id: z.number().int().min(1) },
    handler: async (a, ctx) => {
      const auth = authFor(ctx, 'devops_read');
      const base = `${repoPath(a.project, a.repo)}/pullrequests/${a.pull_request_id}`;
      const [pr, threads] = await Promise.all([ado(auth, 'GET', a.organization, base), ado(auth, 'GET', a.organization, `${base}/threads`)]);
      return {
        id: pr.pullRequestId,
        title: pr.title,
        description: pr.description,
        status: pr.status,
        merge_status: pr.mergeStatus,
        created_by: pr.createdBy?.displayName,
        from: pr.sourceRefName,
        into: pr.targetRefName,
        reviewers: (pr.reviewers ?? []).map((r: any) => ({ name: r.displayName, vote: r.vote, required: r.isRequired })),
        threads: (threads.value ?? [])
          .filter((t: any) => !t.isDeleted)
          .map((t: any) => ({
            id: t.id,
            status: t.status,
            file: t.threadContext?.filePath,
            comments: (t.comments ?? []).filter((c: any) => c.commentType !== 'system').map((c: any) => ({ id: c.id, by: c.author?.displayName, text: c.content })),
          })),
      };
    },
  }),
  defineTool({
    name: 'devops_pull_request_create',
    description: 'Open a pull request from one branch into another.',
    group: 'devops_write',
    write: true,
    shape: {
      organization: org,
      project,
      repo,
      source_branch: z.string().min(1),
      target_branch: z.string().min(1),
      title: z.string().min(1),
      description: z.string().optional(),
      draft: z.boolean().optional(),
    },
    handler: async (a, ctx) => {
      const pr = await ado(authFor(ctx, 'devops_write'), 'POST', a.organization, `${repoPath(a.project, a.repo)}/pullrequests`, {
        body: { sourceRefName: heads(a.source_branch), targetRefName: heads(a.target_branch), title: a.title, description: a.description, isDraft: a.draft },
      });
      return { id: pr.pullRequestId, status: pr.status, merge_status: pr.mergeStatus };
    },
  }),
  defineTool({
    name: 'devops_pull_request_comment',
    description: 'Comment on a pull request: a new thread, or a reply when thread_id is given.',
    group: 'devops_write',
    write: true,
    shape: {
      organization: org,
      project,
      repo,
      pull_request_id: z.number().int().min(1),
      text: z.string().min(1),
      thread_id: z.number().int().min(1).optional().describe('Reply in this thread (from devops_pull_request). Leave out to start a new thread.'),
    },
    handler: async (a, ctx) => {
      const auth = authFor(ctx, 'devops_write');
      const base = `${repoPath(a.project, a.repo)}/pullrequests/${a.pull_request_id}/threads`;
      if (a.thread_id) {
        const c = await ado(auth, 'POST', a.organization, `${base}/${a.thread_id}/comments`, { body: { content: a.text, parentCommentId: 1, commentType: 'text' } });
        return { thread_id: a.thread_id, comment_id: c.id };
      }
      const t = await ado(auth, 'POST', a.organization, base, { body: { comments: [{ parentCommentId: 0, content: a.text, commentType: 'text' }], status: 'active' } });
      return { thread_id: t.id };
    },
  }),
];
