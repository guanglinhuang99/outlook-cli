import { McpServer } from '@modelcontextprotocol/server';
import { definitionsForPlatform, schemaForPlatform } from './tools.mjs';
import { workflowToolsForPlatform } from './workflow-tools.mjs';
import { errorBody, withNextSteps } from './error-hints.mjs';
import { version } from './version.mjs';
import { assertSafeMacPath } from './mac-paths.mjs';
import { runtimeDir } from './runtime.mjs';
import appleMailCompatCatalog from './applemail-compat-schema.json' with { type: 'json' };
import {
  appleMailContextSchema,
  appleMailProfileToolNames,
  registerAppleMailProfile
} from './mcp-applemail-profile.mjs';
import { appleContext, appleList, appleSearch } from './applemail-context.mjs';
import { appleMailReadTools, callAppleMailReadTool } from './applemail-read.mjs';
import { appleBundles as defaultAppleBundles } from './applemail-bundles.mjs';
import { appleExtra as defaultAppleExtra } from './applemail-extra.mjs';

// Every tool only reads mail. Private index and cache upkeep does not change the user's
// mailbox or files, so tools are annotated read-only and clients need not prompt for them.
const annotations = { readOnlyHint: true, destructiveHint: false, idempotentHint: false, openWorldHint: false };

function reply(result) {
  const data = withNextSteps(result);
  return { content: [{ type: 'text', text: JSON.stringify(data) }], structuredContent: data };
}

function failure(error) {
  return { isError: true, content: [{ type: 'text', text: JSON.stringify({ error: errorBody(error, 'OUTLOOK_ERROR') }) }] };
}

export function toolNamesForPlatform(platform = process.platform, profile = 'full') {
  if (profile === 'search') return platform === 'darwin' ? appleMailProfileToolNames() : [];
  return [...definitionsForPlatform(platform), ...workflowToolsForPlatform(platform)].map(([name]) => `outlook_${name}`);
}

function createAppleMailProfile(server, call, { platform, workflows, appleExtra }) {
  const serviceCall = workflows?.call ?? call;
  const workflowEntries = new Map(workflowToolsForPlatform(platform));
  const service = {
    platform, call: serviceCall, readState: workflows?.readState, stateDir: runtimeDir,
    async workflowCall(name, args, options) {
      const tool = workflowEntries.get(name);
      return tool ? tool.run(args, workflows) : serviceCall(name, args, options);
    }
  };
  if (platform === 'darwin' && workflows?.readState) {
    // The SSH reader has already canonicalized the protected roots. The socket
    // adapter can check its own index path without scanning Outlook again.
    service.assertSafePath = async target => {
      const state = await workflows.readState({ requireMacProtectedRoots: true });
      return assertSafeMacPath(target, { profileDir: null, protectedRoots: state.protected_mail_roots });
    };
  }
  const readers = new Set(appleMailReadTools.map(tool => tool.name));
  const handlers = {
    applemail_context_bundle: appleContext, applemail_list: appleList, applemail_search: appleSearch
  };
  function callTool(name, args) {
    if (Object.hasOwn(handlers, name)) return handlers[name](args, service);
    if (readers.has(name)) return callAppleMailReadTool(name, args, service);
    if (['applemail_today_bundle', 'applemail_folder_bundle', 'applemail_task_bundle'].includes(name)) {
      return defaultAppleBundles(name, args, service);
    }
    return appleExtra(name, args, service);
  }
  return registerAppleMailProfile(server, {
    context: { inputSchema: appleMailContextSchema, call: args => appleContext(args, service) },
    catalog: appleMailCompatCatalog, callTool, annotations, reply, failure
  });
}

export function createMcp(call, { platform = process.platform, workflows, profile = 'full', appleExtra = defaultAppleExtra } = {}) {
  const server = new McpServer({ name: 'outlook-local', version });
  if (profile === 'search') {
    // The Apple Mail compatible names replace the retired Apple Mail server on the Mac only.
    if (platform !== 'darwin') {
      throw Object.assign(new Error('The Apple Mail compatible MCP profile (--profile search) is only available on macOS. Use the default profile.'), { code: 'UNSUPPORTED_PLATFORM' });
    }
    return createAppleMailProfile(server, call, { platform, workflows, appleExtra });
  }
  if (profile !== 'full') throw Object.assign(new Error(`Unknown MCP profile: ${profile}`), { code: 'INVALID_ARGUMENT' });
  const note = ' Original mail is never modified.';
  for (const [name, definition] of definitionsForPlatform(platform)) {
    server.registerTool(`outlook_${name}`, { description: definition.description + note, inputSchema: definition.schema, annotations },
      async args => { try { return reply(await call(name, args)); } catch (error) { return failure(error); } });
  }
  if (workflows) {
    for (const [name, tool] of workflowToolsForPlatform(platform)) {
      server.registerTool(`outlook_${name}`, { description: tool.description + note, inputSchema: schemaForPlatform(tool.schema, platform), annotations },
        async args => { try { return reply(await tool.run(args, workflows)); } catch (error) { return failure(error); } });
    }
  }
  return server;
}
