import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import { createHash, randomUUID } from 'node:crypto';
import { createServer } from 'node:http';
import { createRequire } from 'node:module';
import { cp, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import vm from 'node:vm';
import test from 'node:test';
import { unzipSync } from 'fflate';
import { JSDOM } from 'jsdom';
import yaml from 'js-yaml';
import { Context } from '@deepseek-ai/cordis';
import { agentEvents, assembleContextFor } from '@deepseek-ai/dsh-agent';
import { createUserMessage } from '@deepseek-ai/dsh-llm';
import { SkillRegistry } from '@deepseek-ai/dsh-skill';
import { SystemPrompt, renderPrompt } from '@deepseek-ai/dsh-system-prompt';
import manifest from '../package.json' with { type: 'json' };
import { definitions } from '../lib/catalog.js';
import { previewFiles } from '../lib/preview-manifest.js';
import { createPreviewHandler } from '../lib/preview-assets.js';
import { checkPptdProject, loadPptdProject } from '../lib/pptd.js';
import * as pptPreset from '../lib/preset.js';
import { createSession, provideSessionProjections } from './helpers/session.mjs';

const root = fileURLToPath(new URL('../', import.meta.url));
const references = path.join(root, 'skills/dsh-ppt/references');
const cli = path.join(root, 'lib/bin.js');

async function loadSlotCore() {
  let entry;
  const source = await readFile(path.join(root, 'node_modules/@deepseek-ai/dsh-client-ui-slots/lib/client.js'), 'utf8');
  vm.runInNewContext(source, { window: { __ModuleLoader__: { load: value => { entry = value; } } }, queueMicrotask });
  return entry.factory(createRequire(import.meta.url)).SlotCore;
}

test('PPT persona renders with the prompt variables provided by Harness rc.5', async t => {
  const schema = yaml.DEFAULT_SCHEMA.extend(new yaml.Type('tag:yaml.org,2002:js', { kind: 'scalar' }));
  const [{ insert: [preset] }] = yaml.load(await readFile(path.join(root, 'presets/ppt.patch.yml'), 'utf8'), { schema });
  const { config } = preset.config.plugins.find(plugin => plugin.id === 'persona');
  const ctx = new Context();
  t.after(() => ctx.fiber.dispose());
  provideSessionProjections(ctx);
  await ctx.plugin(SystemPrompt, { includeHarnessIdentity: false, personaPrefix: config.prefix, personaSuffix: config.suffix ?? '' });
  ctx.systemPrompt.variable('provider', () => 'test-provider');
  ctx.systemPrompt.variable('model', () => 'test-model');
  assert.match(renderPrompt(await ctx.systemPrompt.assemble()), /powered by the test-model model/);
});

test('all 16 templates include valid bilingual source and matching previews', async () => {
  assert.equal(definitions.length, 16);
  assert.equal(definitions.reduce((sum, template) => sum + template.referencePageCount, 0), 192);
  assert.equal(Object.keys(previewFiles).length, 192);
  for (const template of definitions) {
    for (const language of ['source', 'source-zh']) {
      const project = await loadPptdProject(path.join(references, template.referenceDirectory, language));
      const check = checkPptdProject(project);
      assert.equal(project.pages.length, template.referencePageCount);
      assert.equal(check.errorCount, 0, `${template.id}/${language}: ${JSON.stringify(check.issues)}`);
    }
  }
  for (const [hash, relative] of Object.entries(previewFiles)) {
    const bytes = await readFile(path.join(references, relative));
    assert.equal(createHash('sha256').update(bytes).digest('hex'), hash);
  }
});

test('Cordis loads the single bundle, scopes PPT mode, and exports an editable deck', async t => {
  assert(pptPreset.inject.includes('dshPptService'), 'The preset must inject the host PPT service inside DSH preset scopes');
  assert(pptPreset.inject.includes('dshPptSkillRoot'), 'The preset must inject the host Skill root inside DSH preset scopes');
  const schema = yaml.DEFAULT_SCHEMA.extend(new yaml.Type('tag:yaml.org,2002:js', { kind: 'scalar' }));
  const [{ insert: [entry] }] = yaml.load(await readFile(path.join(root, 'cordis.patch.yml'), 'utf8'), { schema });
  assert.equal(entry.name, manifest.name);
  const plugin = await import(entry.name);
  const scratch = await mkdtemp(path.join(os.tmpdir(), 'dsh-ppt-test-'));
  t.after(() => rm(scratch, { recursive: true, force: true }));
  const workspace = path.join(scratch, 'workspace');
  await mkdir(workspace);
  await cp(path.join(references, 'business/dsh-blue-professional/source-zh'), path.join(workspace, 'deck'), { recursive: true });

  const ctx = new Context();
  const tools = new Map();
  const routes = new Map();
  let rpc;
  ctx.provide('connection', { rpc: { handle: (_channel, handler) => { rpc = handler; } } });
  ctx.provide('tools', { register: tool => tools.set(tool.name, tool) });
  ctx.provide('workingDirectory', { ensure: async () => workspace });
  ctx.provide('sandboxPolicy', { resolve: () => ({ mode: 'workspace-write', workspaceRoot: workspace }) });
  ctx.provide('webServer', { register: route => {
    routes.set(route.path, route);
    return () => routes.delete(route.path);
  } });
  provideSessionProjections(ctx);
  const prompt = ctx.plugin(SystemPrompt, { includeHarnessIdentity: false, personaPrefix: 'Default persona.' });
  const skills = ctx.plugin(SkillRegistry);
  await prompt;
  await skills;
  const runtime = ctx.plugin(plugin, { root: path.join(scratch, 'storage') });
  t.after(async () => { await runtime.dispose(); await skills.dispose(); await prompt.dispose(); });
  await runtime;
  const presetRuntime = ctx.plugin(pptPreset);
  t.after(async () => presetRuntime.dispose());
  await presetRuntime;
  assert(tools.has('pptd_render'));
  assert(routes.has('/dsh-ppt/previews'));
  assert(routes.has('/dsh-ppt'));
  assert(await ctx.skills.get('dsh-ppt', {}));

  const sessionId = randomUUID();
  assert.equal((await rpc('state', { sessionId })).value.data.templates.length, 16);
  assert.equal((await rpc('template/select', { sessionId, templateId: 'dsh-blue-professional', mode: 'ppt' })).value.status, 'ok');
  const createAgent = (id, preset) => ({ id, session: createSession(id, undefined, {
    version: 4, id, createdAt: Date.now(), cwd: workspace, isSeeded: false,
    ...(preset === undefined ? {} : { agentPreset: preset }),
  }) });
  const agent = createAgent(sessionId, 'standard');
  agent.session.append('agent-preset/selected', { agentPreset: 'ppt' });
  const input = createUserMessage({ content: [{ type: 'text', text: '用这个模板制作两页 PPT' }], source: { kind: 'user' } });
  const preStep = (current, step = 1) => agentEvents(ctx, current).waterfall('agent/pre-step', {
    messages: [input], turn: 1, step, signal: new AbortController().signal,
  }, async () => ({ kind: 'enter', messages: [input] }));
  const decision = await preStep(agent);
  assert.deepEqual(decision.messages.slice(1).map(message => message.source.kind), ['skill-invocation', 'dsh-ppt-composer']);
  for (const message of decision.messages.slice(1)) assert.notEqual(message.source.kind, 'plugin');
  assert.match(decision.messages[1].content[0].text, /DSH-PPT-AUTHORING-20260910-V4/);
  assert.match(decision.messages[2].content[0].text, /selected_template_id: dsh-blue-professional/);
  for (const message of decision.messages) agent.session.append('user/message', message, { surfaceOp: 'append' });
  assert.deepEqual((await preStep(agent, 2)).messages.slice(1).map(message => message.source.kind), ['dsh-ppt-composer'], 'Tool steps replace authoritative context and retain the active Skill');
  assert.deepEqual((await preStep(agent)).messages.slice(1).map(message => message.source.kind), ['dsh-ppt-composer'], 'Later turns retain the existing skill');
  const restored = { id: agent.id, session: createSession(agent.id, agent.session.snapshotEvents(), agent.session.header) };
  assert.match((await preStep(restored)).messages.at(-1).content[0].text, /selected_template_id: dsh-blue-professional/);
  const standard = createAgent(randomUUID(), 'ppt');
  standard.session.append('agent-preset/selected', { agentPreset: 'standard' });
  await rpc('template/select', { sessionId: standard.id, templateId: 'dsh-broadside', mode: 'ppt' });
  await rpc('presentation/mode', { sessionId: standard.id, mode: 'ppt' });
  assert.equal((await preStep(standard)).messages.length, 1, 'The latest standard preset must override old PPT state');
  assert.equal((await preStep(createAgent(randomUUID(), 'ppt'))).messages.length, 3, 'A session created as PPT must inject without a selection event');
  const legacy = createAgent(randomUUID());
  await rpc('presentation/mode', { sessionId: legacy.id, mode: 'ppt' });
  assert.equal((await preStep(legacy)).messages.length, 3, 'Legacy PPT sessions keep their context');
  const active = await ctx.systemPrompt.assemble(assembleContextFor(agent));
  const inactive = await ctx.systemPrompt.assemble(assembleContextFor(standard));
  assert(active.sections.some(section => section.name === 'tool:dsh-ppt'));
  assert(!inactive.sections.some(section => section.name === 'tool:dsh-ppt'));
  assert.equal((await rpc('presentation/mode', { sessionId, mode: null })).value.status, 'ok');
  assert((await ctx.systemPrompt.assemble(assembleContextFor(agent))).sections.some(section => section.name === 'tool:dsh-ppt'));

  const execution = { agent: { id: sessionId, session: { header: { cwd: workspace } } }, signal: new AbortController().signal };
  const run = (name, args) => tools.get(name).execute(args, execution);
  assert.equal((await run('pptd_check', { project_path: 'deck' })).errorCount, 0);
  await assert.rejects(run('pptd_check', { project_path: '../outside' }), /inside the active workspace/);
  const output = await run('pptd_render', { project_path: 'deck', output_file: 'example.pptx' });
  assert.equal(output.status, 'exported');
  assert.equal(output.pageCount, 12);
  const zip = unzipSync(await readFile(path.join(workspace, output.outputPath)));
  const slides = Object.keys(zip).filter(file => /^ppt\/slides\/slide\d+\.xml$/.test(file));
  assert.equal(slides.length, 12);
  assert(slides.some(file => Buffer.from(zip[file]).toString().includes('<a:t>')), 'Export must retain editable text');
  assert.equal((await rpc('state', { sessionId })).value.data.decks.length, 1);

  const args = { project_path: 'invalid', file_path: 'deck.pptd', content: 'version: v2\nsize: [960, 540]\npages: [pages/1.page]\n' };
  await run('pptd_write_file', args);
  await assert.rejects(run('pptd_write_file', { ...args, content: 'overwritten' }));
  const previous = await run('pptd_read_file', { project_path: 'invalid', file_path: 'deck.pptd' });
  await run('pptd_write_file', { ...args, expected_sha256: previous.sha256 });
  await run('pptd_write_file', { project_path: 'invalid', file_path: 'pages/1.page', content: JSON.stringify({ elements: [
    { elementId: 'caption', elementType: 'text', bounds: [48, 80, 800, 1], content: { text: 'Overflow must block export', fontSize: 32 } }
  ] }) });
  const invalid = await run('pptd_render', { project_path: 'invalid', output_file: 'invalid.pptx' });
  assert.equal(invalid.status, 'needs_revision');
  assert(invalid.check.issues.some(issue => issue.code === 'text-overflow'));
  assert.equal((await rpc('state', { sessionId })).value.data.decks.length, 1);
  const failedCli = spawnSync(process.execPath, [cli, 'render', path.join(workspace, 'invalid'), '-o', path.join(scratch, 'invalid.pptx'), '--json'], { encoding: 'utf8' });
  assert.equal(failedCli.status, 1, failedCli.stderr);
  assert.equal(JSON.parse(failedCli.stdout).exported, false);

  const screenshots = path.join(scratch, 'screenshots');
  execFileSync(process.execPath, [cli, 'screenshot', path.join(workspace, 'deck'), '-p', '1', '-o', screenshots, '--json']);
  const screenshot = JSON.parse(await readFile(path.join(screenshots, 'index.json'), 'utf8'));
  const png = await readFile(path.join(screenshots, screenshot.pages[0].file));
  assert.equal(png.subarray(1, 4).toString(), 'PNG');
  await runtime.dispose();
  assert.equal(routes.size, 0, 'Plugin disposal must release HTTP routes');
});

test('native PPT preset shows a one-time template picker below the composer', async t => {
  const dom = new JSDOM('<!doctype html><div id="root"></div>', { pretendToBeVisual: true, url: 'http://localhost' });
  const saved = ['window', 'document', 'IS_REACT_ACT_ENVIRONMENT'].map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]);
  globalThis.window = dom.window;
  globalThis.document = dom.window.document;
  globalThis.IS_REACT_ACT_ENVIRONMENT = true;
  let unmount;
  t.after(async () => {
    await unmount?.();
    dom.window.close();
    for (const [key, descriptor] of saved) {
      if (descriptor) Object.defineProperty(globalThis, key, descriptor);
      else delete globalThis[key];
    }
  });
  let entry;
  let scrollWidth = 900, scrollBottom = 900, cardWidth = 720, panelTop = 500;
  const observers = [];
  const frames = new Map();
  let frameId = 0;
  dom.window.requestAnimationFrame = callback => { frames.set(++frameId, callback); return frameId; };
  dom.window.cancelAnimationFrame = id => frames.delete(id);
  const flushFrames = () => {
    const pending = [...frames.values()];
    frames.clear();
    for (const callback of pending) callback();
  };
  class ResizeObserver {
    targets = new Set();
    constructor(callback) { this.callback = callback; observers.push(this); }
    observe(target) { this.targets.add(target); }
    disconnect() { this.targets.clear(); }
  }
  dom.window.HTMLElement.prototype.getBoundingClientRect = function () {
    if (this.hasAttribute('data-conversation-scroll')) return { width: scrollWidth, bottom: scrollBottom };
    if (this.hasAttribute('data-composer-card')) return { width: cardWidth };
    if (this.hasAttribute('data-office-ppt-template-panel')) return { top: panelTop };
    return { width: 0, bottom: 0, top: 0 };
  };
  dom.window.__ModuleLoader__ = { load: value => { entry = value; } };
  vm.runInNewContext(await readFile(path.join(root, 'lib/client.js'), 'utf8'), {
    window: dom.window, document: dom.window.document, AbortController, Node: dom.window.Node, performance, ResizeObserver,
  });
  assert.equal(entry.id, manifest.name);
  const require = createRequire(import.meta.url);
  const React = require('react');
  const { createRoot } = require('react-dom/client');
  const client = entry.factory(require);
  const SlotCore = await loadSlotCore();
  const slots = new SlotCore();
  slots.register({ name: 'root', children: {
    'conversation.input.dock': { kind: 'list', scope: 'session' },
  } }, () => null);
  const seats = new Map();
  let dictionary, failSelect = false, blank = true, agentPreset = 'standard';
  const state = { templates: definitions, selectedTemplateId: null, presentationMode: null };
  const requests = [];
  const rpc = { async call(channel, endpoint, payload) {
    assert.equal(channel, '/dsh-ppt');
    requests.push({ endpoint, payload });
    if (endpoint === 'template/select' && failSelect) {
      throw new Error('Connection unavailable');
    }
    if (endpoint === 'template/select') state.selectedTemplateId = payload.templateId;
    return { ok: true, value: { status: 'ok', data: state } };
  } };
  client.apply({
    effect: run => run(),
    locale: { register: (_name, value) => { dictionary = value.en; return () => {}; } },
    get: () => ({ rpc }),
    sessions: { binding: () => undefined, scope: () => undefined },
    slots: { inject: (_name, callback) => callback(), register: (options, component) => {
      slots.register(options, component);
      seats.set(options.name, { options, component, injected: options.inject('ui-test') });
    } },
  });
  const mount = createRoot(dom.window.document.getElementById('root'));
  unmount = () => React.act(async () => mount.unmount());
  const render = () => mount.render(React.createElement('div', { 'data-conversation-scroll': '' },
    React.createElement('div', { 'data-composer-seat': '' },
    React.createElement('div', { style: { display: 'flex', flexDirection: 'column', gap: '8px', rowGap: '8px', '--dsh-composer-stack-gap': '6px' } },
    React.createElement('div', { 'data-hero-shell': '' }, 'What can I help with?'),
    ...[...seats].map(([name, seat]) => React.createElement('div', { key: name, 'data-slot': name, style: { display: 'contents' } }, React.createElement(seat.component, {
      ...seat.injected, sessionId: 'ui-test', useSession: select => select({ blank }),
      useSessions: select => select({ byId: { 'ui-test': { projectionValues: { agentPreset } } } }),
      t: key => dictionary[key] ?? key,
    }))), React.createElement('div', { 'data-composer-card': '' }, React.createElement('textarea'))))));
  await React.act(async () => render());
  const doc = dom.window.document;
  const panel = () => doc.querySelector('[data-office-ppt-template-panel]');
  const choice = () => [...doc.querySelectorAll('button[aria-label]')].find(node => node.getAttribute('aria-label') === definitions[0].name);
  assert.equal(panel(), null);
  agentPreset = 'ppt';
  await React.act(async () => render());
  assert(panel());
  const anchor = panel().parentElement;
  assert.equal(dom.window.getComputedStyle(anchor).height, '0px', 'The picker must not add height to the centered composer stack');
  assert.equal(dom.window.getComputedStyle(anchor).order, '1', 'The compatibility dock anchors after the input card');
  assert.equal(dom.window.getComputedStyle(anchor).marginTop, '-8px', 'The compatibility dock cancels the actual hero gap');
  assert.equal(dom.window.getComputedStyle(panel()).position, 'absolute');
  assert(['', 'none'].includes(dom.window.getComputedStyle(panel()).boxShadow));
  assert(['', 'none'].includes(dom.window.getComputedStyle(panel()).borderTopStyle));
  assert(doc.querySelector('[data-office-ppt-template-viewport]').hasAttribute('data-native-wheel-owner'));
  flushFrames();
  assert.equal(anchor.style.getPropertyValue('--office-ppt-template-panel-width'), '720px');
  assert.equal(anchor.style.getPropertyValue('--office-ppt-template-panel-height'), '388px');
  assert.equal(observers.length, 1);
  assert.deepEqual([...observers[0].targets], [doc.querySelector('[data-conversation-scroll]'), doc.querySelector('[data-composer-card]')]);
  cardWidth = 600; scrollBottom = 1000;
  observers[0].callback();
  assert.equal(anchor.style.getPropertyValue('--office-ppt-template-panel-width'), '600px');
  assert.equal(anchor.style.getPropertyValue('--office-ppt-template-panel-height'), '488px');
  scrollWidth = 550; scrollBottom = 620; panelTop = 450;
  dom.window.dispatchEvent(new dom.window.Event('resize'));
  assert.equal(anchor.style.getPropertyValue('--office-ppt-template-panel-width'), '550px');
  assert.equal(anchor.style.getPropertyValue('--office-ppt-template-panel-height'), '200px');
  assert.equal(anchor.dataset.placement, 'fixed');
  assert.equal(requests.filter(request => request.endpoint === 'state').length, 1);
  assert.equal(doc.querySelector('button[data-desktop-ppt]'), null, 'The old toolbar trigger is gone');
  failSelect = true;
  await React.act(async () => choice().click());
  assert.match(doc.querySelector('[role="alert"]').textContent, /Connection unavailable/);
  assert(panel(), 'Failed selections keep the picker visible');
  failSelect = false;
  await React.act(async () => choice().click());
  assert.equal(state.selectedTemplateId, definitions[0].id);
  assert(panel(), 'The selected template remains visible before the first message');
  assert.equal(choice().getAttribute('aria-pressed'), 'true');
  assert.equal(choice().closest('article').dataset.selected, 'true');
  assert.equal(doc.querySelector('.dsh-ppt-selected'), null);
  assert(requests.some(request => request.endpoint === 'template/select' && request.payload.sessionId === 'ui-test'));
  assert.equal(doc.querySelector('.dsh-ppt-trigger'), null);
  agentPreset = 'standard';
  await React.act(async () => render());
  assert.equal(panel(), null, 'Switching the native preset hides the picker');
  assert.equal(observers[0].targets.size, 0, 'Unmount disconnects geometry observations');
  assert.equal(anchor.style.getPropertyValue('--office-ppt-template-panel-width'), '');
  assert.equal(anchor.style.getPropertyValue('--office-ppt-template-panel-height'), '');
  dom.window.dispatchEvent(new dom.window.Event('resize'));
  assert.equal(anchor.style.getPropertyValue('--office-ppt-template-panel-width'), '', 'Unmount removes the resize listener');
  agentPreset = 'ppt';
  await React.act(async () => render());
  assert(panel());
  assert.equal(frames.size, 1);
  blank = false;
  await React.act(async () => render());
  assert.equal(panel(), null, 'The picker disappears after the session starts');
  assert.equal(frames.size, 0, 'Unmount cancels a pending geometry frame');
  assert.equal(observers.at(-1).targets.size, 0);
});

test('packaged previews are served locally and unknown paths stay inaccessible', async t => {
  const handler = createPreviewHandler(previewFiles, references);
  const server = createServer(handler);
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  t.after(() => new Promise(resolve => { server.closeAllConnections(); server.close(resolve); }));
  const base = `http://127.0.0.1:${server.address().port}/dsh-ppt/previews/`;
  const [hash, relative] = Object.entries(previewFiles)[0];
  const response = await fetch(`${base}${hash}.jpg`);
  assert.equal(response.status, 200);
  assert.deepEqual(Buffer.from(await response.arrayBuffer()), await readFile(path.join(references, relative)));
  assert.equal((await fetch(`${base}${hash}.jpg`, { headers: { 'If-None-Match': response.headers.get('etag') } })).status, 304);
  assert.equal((await fetch(`${base}${'f'.repeat(64)}.jpg`)).status, 404);
  assert.equal((await fetch(`${base}%2e%2e%2fpackage.json`)).status, 404);
  assert.equal((await fetch(`${base}${hash}.jpg`, { method: 'POST' })).status, 405);
});
