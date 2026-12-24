async (page) => {
  const consoleErrors = [];
  const requests = [];
  page.on('console', message => {
    if (message.type() === 'error') consoleErrors.push(message.text());
  });
  page.on('pageerror', error => consoleErrors.push(error.message));
  page.on('request', request => requests.push(request.url()));
  page.on('worker', worker => worker.on('console', message => {
    if (message.type() === 'error') consoleErrors.push('worker: ' + message.text());
  }));
  await page.addInitScript(() => {
    const tools = Object.create(null);
    const objectUrlBlobs = new Map();
    const createObjectURL = URL.createObjectURL.bind(URL);
    const revokeObjectURL = URL.revokeObjectURL.bind(URL);
    Object.defineProperty(window, '__officeImoWebMcpTools', { value: tools, configurable: true });
    Object.defineProperty(window, '__officeImoObjectUrlBlobs', { value: objectUrlBlobs, configurable: true });
    URL.createObjectURL = blob => {
      const url = createObjectURL(blob);
      objectUrlBlobs.set(url, blob);
      return url;
    };
    URL.revokeObjectURL = url => {
      objectUrlBlobs.delete(url);
      revokeObjectURL(url);
    };
    Object.defineProperty(document, 'modelContext', {
      configurable: true,
      value: {
        registerTool: async (tool, options) => {
          tools[tool.name] = tool;
          options?.signal?.addEventListener('abort', () => { delete tools[tool.name]; }, { once: true });
        }
      }
    });
  });
  await page.setViewportSize({ width: 1440, height: 1000 });
  // run-code has no URL global; the harness opens the site's /convert/ page first.
  const origin = page.url().match(/^https?:\/\/[^/]+/)[0];
  const tools = [
    { routeId: 'docx-pdf', toolId: 'word-to-pdf' },
    { routeId: 'xlsx-pdf', toolId: 'excel-to-pdf' },
    { routeId: 'pptx-pdf', toolId: 'powerpoint-to-pdf' }
  ];

  // The directory is plain HTML: it must not start the engine or expose the Website Tool.
  await page.goto(`${origin}/convert/`, { waitUntil: 'domcontentloaded' });
  await page.locator('.imo-browser-tools').waitFor({ state: 'visible', timeout: 60000 });
  await page.waitForTimeout(500);
  const directoryMilliseconds = await page.evaluate(() => performance.now());
  const prematureRuntime = requests.find(name => /\/apps\/officeimo-converter\/|\/_framework\/|\.wasm(?:\?|$)/.test(name));
  if (prematureRuntime || await page.locator('iframe').count()) {
    throw new Error(`The directory started the document runtime before a tool was opened: ${prematureRuntime || 'iframe'}`);
  }
  const removedOutsideConverter = await page.evaluate(() => !window.__officeImoWebMcpTools?.convert_selected_document);

  // Opening a tool shows the page immediately; the engine finishes downloading in a worker.
  requests.length = 0;
  await page.locator('.imo-browser-tools a[data-tool="word-to-pdf"]').click();
  await page.locator('[data-browser-tool="word-to-pdf"]').waitFor({ state: 'visible', timeout: 60000 });
  const interactiveMilliseconds = await page.evaluate(() => performance.now());
  await page.locator('[data-bt-engine-status][data-state="ready"]').waitFor({ state: 'attached', timeout: 120000 });
  const startupMilliseconds = await page.evaluate(() => performance.now());
  // The Excel, PowerPoint, Project and Visio engines themselves (OfficeIMO.Excel.<fingerprint>.wasm); small *.Pdf bridges are shared.
  const unrelatedOfficeEngine = requests.find(url => /\/OfficeIMO\.(?:Excel|PowerPoint|Visio|Project)\.[a-z0-9]+\.wasm$/.test(url));
  if (unrelatedOfficeEngine) throw new Error(`Word conversion downloaded an unrelated engine: ${unrelatedOfficeEngine}`);
  await page.waitForFunction(() => Boolean(window.__officeImoWebMcpTools?.convert_selected_document), null, { timeout: 60000 });
  const restoredWithConverter = await page.evaluate(() => Boolean(window.__officeImoWebMcpTools?.convert_selected_document));

  const readMemory = async () => page.evaluate(async () => {
    const memory = performance.memory;
    if (!memory || !Number.isFinite(memory.usedJSHeapSize) || memory.totalJSHeapSize <= 0) return null;
    const engine = window.OfficeIMOBrowserTool ? await window.OfficeIMOBrowserTool.engineMemory() : 0;
    return { used: memory.usedJSHeapSize, total: memory.totalJSHeapSize, engine: Number(engine) || 0 };
  });

  const results = [];
  let maximumBrowserHeapBytes = 0;
  let maximumEngineMemoryBytes = 0;
  let webMcp = null;
  for (let index = 0; index < tools.length; index++) {
    const { routeId, toolId } = tools[index];
    if (index > 0) await page.goto(`${origin}/browser/${toolId}/`, { waitUntil: 'domcontentloaded' });
    await page.locator('[data-bt-engine-status][data-state="ready"]').waitFor({ state: 'attached', timeout: 120000 });
    await page.locator('[data-bt-sample]').click();
    await page.locator('[data-bt-files] li').waitFor({ state: 'visible', timeout: 60000 });
    await page.locator('[data-bt-run]:not([disabled])').waitFor({ state: 'visible', timeout: 60000 });

    const measureConversion = async (previousDownloadUrl, useWebMcp) => {
      let sampling = true;
      let memorySamples = 0;
      let peakBrowserHeapBytes = 0;
      let peakBrowserUsedHeapBytes = 0;
      let peakEngineMemoryBytes = 0;
      const sample = async () => {
        const memory = await readMemory();
        if (!memory) throw new Error('Chromium performance.memory is unavailable; peak-memory evidence is required.');
        memorySamples++;
        peakBrowserHeapBytes = Math.max(peakBrowserHeapBytes, memory.total);
        peakBrowserUsedHeapBytes = Math.max(peakBrowserUsedHeapBytes, memory.used);
        peakEngineMemoryBytes = Math.max(peakEngineMemoryBytes, memory.engine);
      };
      await sample();
      const sampler = (async () => {
        while (sampling) {
          await page.waitForTimeout(20);
          await sample();
        }
      })();

      let webMcpOutput = null;
      if (useWebMcp) {
        webMcpOutput = await page.evaluate(async () => {
          const tool = window.__officeImoWebMcpTools.convert_selected_document;
          const cancelledSignal = new AbortController();
          cancelledSignal.abort();
          const cancelled = await tool.execute({}, { signal: cancelledSignal.signal });
          const output = await tool.execute({}, { signal: new AbortController().signal });
          return {
            registeredTools: Object.keys(window.__officeImoWebMcpTools).sort(),
            schema: tool.inputSchema,
            annotations: tool.annotations,
            cancelled,
            output,
            outputCharacters: JSON.stringify(output).length
          };
        });
      } else {
        await page.locator('[data-bt-run]').click();
      }
      try {
        await page.waitForFunction(previousUrl => {
          const output = document.querySelector('[data-bt-output]');
          const link = document.querySelector('[data-bt-download="primary"]');
          return output?.getAttribute('data-result-state') === 'error' ||
            output?.getAttribute('data-result-state') === 'ok' && Boolean(link?.href?.startsWith('blob:') && link.href !== previousUrl);
        }, previousDownloadUrl, { timeout: 120000 });
        const output = page.locator('[data-bt-output]');
        if (await output.getAttribute('data-result-state') === 'error') {
          throw new Error(`${routeId} conversion failed: ${await output.innerText()}\n${consoleErrors.join('\n')}`);
        }
      } finally {
        sampling = false;
        await sampler;
      }
      await sample();

      const downloadUrl = await page.locator('[data-bt-download="primary"]').getAttribute('href');
      const pdfMagic = await page.evaluate(async url => {
        const blob = window.__officeImoObjectUrlBlobs?.get(url);
        if (!(blob instanceof Blob)) throw new Error(`Generated output blob is unavailable for ${url}.`);
        const bytes = new Uint8Array(await blob.arrayBuffer());
        return String.fromCharCode(...bytes.slice(0, 4));
      }, downloadUrl);
      const metrics = await page.locator('[data-bt-output]').evaluate(element => ({
        conversionMilliseconds: Number(element.getAttribute('data-conversion-ms') || '0'),
        peakRetainedBytes: Number(element.getAttribute('data-peak-retained-bytes') || '0'),
        resultBytes: Number(element.getAttribute('data-result-bytes') || '0')
      }));
      return { downloadUrl, pdfMagic, memorySamples, peakBrowserHeapBytes, peakBrowserUsedHeapBytes, peakEngineMemoryBytes, webMcpOutput, ...metrics };
    };

    const first = await measureConversion('', index === 0);
    const repeat = await measureConversion(first.downloadUrl, false);
    if (first.webMcpOutput) webMcp = first.webMcpOutput;
    maximumBrowserHeapBytes = Math.max(maximumBrowserHeapBytes, first.peakBrowserHeapBytes, repeat.peakBrowserHeapBytes);
    maximumEngineMemoryBytes = Math.max(maximumEngineMemoryBytes, first.peakEngineMemoryBytes, repeat.peakEngineMemoryBytes);
    results.push({
      routeId,
      toolId,
      memorySamples: first.memorySamples,
      peakBrowserHeapBytes: first.peakBrowserHeapBytes,
      peakBrowserUsedHeapBytes: first.peakBrowserUsedHeapBytes,
      peakEngineMemoryBytes: first.peakEngineMemoryBytes,
      conversionMilliseconds: first.conversionMilliseconds,
      peakRetainedBytes: first.peakRetainedBytes,
      resultBytes: first.resultBytes,
      pdfMagic: first.pdfMagic,
      repeatMemorySamples: repeat.memorySamples,
      repeatPeakBrowserHeapBytes: repeat.peakBrowserHeapBytes,
      repeatPeakBrowserUsedHeapBytes: repeat.peakBrowserUsedHeapBytes,
      repeatConversionMilliseconds: repeat.conversionMilliseconds,
      repeatPeakRetainedBytes: repeat.peakRetainedBytes,
      repeatResultBytes: repeat.resultBytes,
      repeatPdfMagic: repeat.pdfMagic
    });
  }

  const chooseFile = async (name, bytesOrSample) => {
    await page.locator('[data-bt-file-input]').evaluate(async (input, args) => {
      const bytes = Array.isArray(args.bytes)
        ? new Uint8Array(args.bytes)
        : new Uint8Array(await (await fetch(args.bytes)).arrayBuffer());
      const file = new File([bytes], args.name, { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
      const transfer = new DataTransfer();
      transfer.items.add(file);
      input.files = transfer.files;
      input.dispatchEvent(new Event('change', { bubbles: true }));
    }, { name, bytes: bytesOrSample });
    await page.locator('[data-bt-files] li').filter({ hasText: name.slice(0, 20) }).waitFor({ state: 'visible', timeout: 60000 });
    // The filename appears before asynchronous staging completes. Exercise conversion
    // only after the same readiness gate as the visible Run button has settled.
    await page.waitForFunction(() => !document.querySelector('[data-bt-run]')?.disabled, null, { timeout: 60000 });
  };

  await page.goto(`${origin}/browser/word-to-pdf/`, { waitUntil: 'domcontentloaded' });
  await page.locator('[data-bt-engine-status][data-state="ready"]').waitFor({ state: 'attached', timeout: 120000 });
  await page.waitForFunction(() => Boolean(window.__officeImoWebMcpTools?.convert_selected_document), null, { timeout: 60000 });
  await chooseFile(`${'a'.repeat(179)}🚀.docx`, '/apps/officeimo-converter/samples/basic.docx');
  const longNameWebMcp = await page.evaluate(async () => {
    const tool = window.__officeImoWebMcpTools.convert_selected_document;
    const output = await tool.execute({}, { signal: new AbortController().signal });
    const fileName = String(output.outputFileName || '');
    const hasUnpairedSurrogate = /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?:^|[^\uD800-\uDBFF])[\uDC00-\uDFFF]/.test(fileName);
    return { output, outputCharacters: JSON.stringify(output).length, outputFileNameCharacters: fileName.length, hasUnpairedSurrogate };
  });

  await chooseFile(`${'malformed-'.repeat(18)}document.docx`, [110, 111, 116, 45, 97, 110, 45, 111, 112, 101, 110, 45, 120, 109, 108, 45, 112, 97, 99, 107, 97, 103, 101]);
  const malformedWebMcp = await page.evaluate(async () => {
    const tool = window.__officeImoWebMcpTools.convert_selected_document;
    const output = await tool.execute({}, { signal: new AbortController().signal });
    return { output, outputCharacters: JSON.stringify(output).length };
  });
  malformedWebMcp.visibleState = await page.locator('[data-bt-output]').getAttribute('data-result-state');
  malformedWebMcp.visibleDiagnostics = await page.locator('.bt-verdict').allTextContents().then(items => items.join(' '));

  requests.length = 0;
  await page.goto(origin + '/browser/inspect-project/', { waitUntil: 'domcontentloaded' });
  await page.locator('[data-bt-sample]').click();
  const projectVerdict = page.locator('.bt-verdict');
  await projectVerdict.waitFor({ timeout: 90000 });
  if (!(await projectVerdict.innerText()).includes('Schedule inspected'))
    throw new Error('Project sample failed: ' + await projectVerdict.innerText());
  if (requests.some(url => /\/OfficeIMO\.Pdf\.[a-z0-9]+\.wasm$/.test(url)))
    throw new Error('Project inspection loaded the PDF engine.');
  const projectPreview = page.locator('.bt-preview__text');
  const projection = await projectPreview.innerText();
  const uid = projection.match(/^(\d+)\t/m)?.[1];
  const projectDownload = page.locator('[data-bt-download="primary"]');
  if (!uid || await projectDownload.getAttribute('download') !== 'schedule-tasks.txt' ||
      !(await projectDownload.evaluate(async link => (await (await fetch(link.href)).text()).replace(/\r/g, '').trim() ===
        document.querySelector('.bt-preview__text').textContent.replace(/\r/g, '').trim())))
    throw new Error('The task list does not match the preview.');
  await page.locator('input[name="uid"]').fill(uid);
  await page.locator('[data-bt-run]').click();
  await projectVerdict.filter({ hasText: 'Check both fields' }).waitFor({ timeout: 10000 });
  if (await projectDownload.count()) throw new Error('A partial Project edit retained a download.');
  await page.locator('input[name="name"]').fill('Review scope');
  await page.locator('[data-bt-run]').click();
  await projectVerdict.filter({ hasText: 'Task renamed in a new copy' }).waitFor({ timeout: 10000 });
  if (!(await projectPreview.innerText()).includes(uid + '\tReview scope') ||
      await projectDownload.getAttribute('download') !== 'schedule-edited.mpp' ||
      !(await projectDownload.evaluate(async link => {
        const bytes = new Uint8Array(await (await fetch(link.href)).arrayBuffer());
        return [208, 207, 17, 224, 161, 177, 26, 225].every((b, i) => bytes[i] === b);
      }))) throw new Error('The edited Project file is missing or the wrong task changed.');
  await page.locator('input[name="uid"]').fill('9000000');
  await page.locator('[data-bt-run]').click();
  await projectVerdict.filter({ hasText: 'Task UID not found' }).waitFor({ timeout: 10000 });
  if (await projectDownload.count()) throw new Error('A missing task retained an earlier download.');

  await page.locator('input[name="uid"]').fill('');
  await page.locator('input[name="name"]').fill('');
  const chooseProjectOutput = async format => {
    await page.locator('label').filter({ has: page.locator('input[name="output"][value="' + format + '"]') }).click();
  };
  await chooseProjectOutput('gantt');
  await page.locator('[data-bt-run]').click();
  await projectVerdict.filter({ hasText: 'Gantt report ready' }).waitFor({ timeout: 30000 });
  if (await projectDownload.getAttribute('download') !== 'schedule.svg' ||
      !(await projectDownload.evaluate(async link => {
        const document = new DOMParser().parseFromString(await (await fetch(link.href)).text(), 'image/svg+xml');
        return document.documentElement.localName === 'svg' && document.documentElement.textContent.includes('Build');
      }))) throw new Error('Gantt download did not contain the stored task.');
  await chooseProjectOutput('xml');
  await page.locator('[data-bt-run]').click();
  await projectVerdict.filter({ hasText: 'Project XML ready' }).waitFor({ timeout: 30000 });
  if (!(await projectDownload.evaluate(async link => {
    const document = new DOMParser().parseFromString(await (await fetch(link.href)).text(), 'application/xml');
    return Array.from(document.querySelectorAll('Task > Name')).some(node => node.textContent === 'Build');
  }))) throw new Error('Project XML download did not contain the stored task.');
  await chooseProjectOutput('mpp');
  await page.locator('[data-bt-run]').click();
  await projectVerdict.filter({ hasText: 'Check the source format' }).waitFor({ timeout: 10000 });
  if (await projectDownload.count()) throw new Error('A rejected conversion retained an earlier download.');
  const projectXml = '<Project xmlns="http://schemas.microsoft.com/project"><StartDate>2026-10-05T08:00:00</StartDate>' +
    '<CalendarUID>1</CalendarUID><Calendars><Calendar><UID>1</UID><Name>Standard</Name><IsBaseCalendar>1</IsBaseCalendar></Calendar></Calendars>' +
    '<Tasks><Task><UID>1</UID><ID>1</ID><Name>Install</Name><OutlineLevel>1</OutlineLevel><Manual>0</Manual><Active>1</Active>' +
    '<IsNull>0</IsNull><Milestone>0</Milestone><EffortDriven>0</EffortDriven><Critical>1</Critical></Task></Tasks></Project>';
  await chooseFile('install.xml', Array.from(projectXml, c => c.charCodeAt(0)));
  await projectVerdict.filter({ hasText: 'MPP14 copy ready' }).waitFor({ timeout: 30000 });
  if (await projectDownload.getAttribute('download') !== 'schedule.mpp' || !(await projectPreview.innerText()).includes('Install'))
    throw new Error('Project XML did not produce the requested MPP14 copy.');

  // Every tool in the directory runs its sample once with only the engine files its page declares. A shared class that
  // needs an engine the page doesn't load fails here, even when the tools that do load it keep working.
  const typePages = pages => page.locator('.bt-grid-picker__field input').fill(pages);
  const settings = {
    'extract-pages': () => typePages('1-2'),
    'delete-pages': () => typePages('2'),
    'rotate-pages': () => typePages('1'),
    'reorder-pages': () => typePages('6,1-5'),
    'fill-pdf-form': () => page.locator('[data-bt-stage]').getByLabel('Inspector').fill('Anna Nowak'),
    'sign-pdf': async () => {
      await page.locator('[data-bt-stage] [data-way="type"]').click();
      await page.locator('[data-bt-stage]').getByLabel('Your name').fill('Anna Nowak');
    },
    'protect-pdf': async () => {
      await page.locator('input[name="userPassword"]').fill('officeimo-sample');
      await page.locator('input[name="userPassword__confirm"]').fill('officeimo-sample');
    }
  };
  const lazyEngines = await page.evaluate(async () => {
    const loader = await (await fetch('/apps/officeimo-converter/_framework/dotnet.js')).text();
    const list = loader.match(/"lazyAssembly":\s*(\[[^\]]*\])/);
    return list ? JSON.parse(list[1]).map(asset => ({ file: asset.name, assembly: asset.virtualPath })) : [];
  });
  if (!lazyEngines.length) throw new Error('The published engine lists no on-demand files.');
  await page.goto(`${origin}/convert/`, { waitUntil: 'domcontentloaded' });
  const toolIds = await page.locator('.imo-browser-tools a[data-tool]').evaluateAll(links => [...new Set(links.map(link => link.getAttribute('data-tool')))]);
  const toolFailures = [];
  for (const toolId of toolIds) {
    requests.length = 0;
    try {
      await page.goto(`${origin}/browser/${toolId}/`, { waitUntil: 'domcontentloaded' });
      const tool = page.locator('[data-browser-tool]');
      const output = page.locator('[data-bt-output]');
      const run = page.locator('[data-bt-run]');
      const finished = () => page.waitForFunction(() => document.querySelector('[data-bt-output]')?.hasAttribute('data-result-state'), null, { timeout: 60000 });
      if (await page.locator('[data-bt-sample]').count()) {
        await page.locator('[data-bt-sample]').click();
        await page.locator('[data-bt-files] li').first().waitFor({ state: 'visible', timeout: 60000 });
      }
      if (settings[toolId]) await settings[toolId]();
      if (!await tool.getAttribute('data-auto') && !await tool.getAttribute('data-live')) {
        await page.waitForFunction(() => !document.querySelector('[data-bt-run]').disabled, null, { timeout: 60000 });
        await run.click();
      }
      await finished();
      if (await output.getAttribute('data-result-state') !== 'ok') throw new Error((await page.locator('.bt-verdict').innerText()).replace(/\s+/g, ' '));
      // The preview brings its own fonts; everything else has to be declared by the page.
      const declared = (await tool.getAttribute('data-assemblies')).split(',').concat('OfficeIMO.Web.Fonts.wasm', 'OfficeIMO.Web.Fonts.Fallback.wasm');
      const undeclared = lazyEngines.filter(engine => !declared.includes(engine.assembly) && requests.some(url => url.endsWith('/' + engine.file)));
      if (undeclared.length) throw new Error('loaded undeclared engine files: ' + undeclared.map(engine => engine.assembly).join(', '));
    } catch (error) {
      toolFailures.push(`${toolId}: ${error.message.split('\n')[0]}`);
    }
  }
  if (!toolIds.length || toolFailures.length) throw new Error(`${toolFailures.length} of ${toolIds.length} browser tools failed on their sample. ${toolFailures.join(' | ')}`);

  return JSON.stringify({
    toolsRun: toolIds.length,
    directoryMilliseconds,
    interactiveMilliseconds,
    startupMilliseconds,
    maximumBrowserHeapBytes,
    maximumEngineMemoryBytes,
    routes: results,
    webMcp,
    webMcpLifecycle: { removedOutsideConverter, restoredWithConverter },
    longNameWebMcp,
    malformedWebMcp,
    consoleErrors
  });
}
