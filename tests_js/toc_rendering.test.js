const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const test = require('node:test');

const repoRoot = path.resolve(__dirname, '..');
const appSource = fs.readFileSync(path.join(repoRoot, 'wandao_electron', 'renderer', 'app.js'), 'utf8');
const htmlSource = fs.readFileSync(path.join(repoRoot, 'wandao_electron', 'renderer', 'index.html'), 'utf8');
const cssSource = fs.readFileSync(path.join(repoRoot, 'wandao_electron', 'renderer', 'styles.css'), 'utf8');
const qualityCheckSource = fs.readFileSync(path.join(repoRoot, 'scripts', 'quality_check.py'), 'utf8');
const ensureTocSelectorSource = appSource.slice(
  appSource.indexOf('function ensureTocSelector(toolId) {'),
  appSource.indexOf('\nfunction normalizeZsxqTimingArg(')
);
const renderTocSource = appSource.slice(
  appSource.indexOf('function renderToc(toolId) {'),
  appSource.indexOf('\nfunction selectedTocArgs(toolId) {')
);
const tocItemRule = cssSource.match(/\.toc-item\s*\{[\s\S]*?\n\}/)?.[0] || '';
const guideBaseRule = cssSource.match(/\.toc-item:not\(\.toc-depth-0\)::before,\s*\.toc-item:not\(\.toc-depth-0\)::after\s*\{[\s\S]*?\n\}/)?.[0] || '';
const tocGuideRules = cssSource.slice(cssSource.indexOf('.toc-item:not(.toc-depth-0)::before'));
const tocNodeMapsSource = appSource.slice(
  appSource.indexOf('function tocNodeMaps(nodes) {'),
  appSource.indexOf('\nfunction descendantExportIds(nodes, nodeId) {')
);
const descendantExportIdsSource = appSource.slice(
  appSource.indexOf('function descendantExportIds(nodes, nodeId) {'),
  appSource.indexOf('\nfunction selectableTocIds(nodes) {')
);
const selectableTocIdsSource = appSource.slice(
  appSource.indexOf('function selectableTocIds(nodes) {'),
  appSource.indexOf('\nfunction renderToc(toolId) {')
);
const descendantExportIds = vm.runInNewContext(
  `${tocNodeMapsSource}\n${descendantExportIdsSource}\ndescendantExportIds;`,
  { window: { WandaoTocTree: require(path.join(repoRoot, 'wandao_electron', 'renderer', 'toc_tree.js')) } }
);

function createTocList() {
  const list = {
    _items: [],
    _html: '',
    scrollTop: 0,
    querySelectorAll(selector) {
      assert.equal(selector, '.toc-item[data-depth]');
      return this._items;
    }
  };

  Object.defineProperty(list, 'innerHTML', {
    get() { return this._html; },
    set(html) {
      this._html = html;
      this._items = Array.from(html.matchAll(/<div class="toc-item\b([^>]*)>/g), ([, attributes]) => {
        const depth = attributes.match(/data-depth="([^"]+)"/)?.[1] || '';
        const values = new Map();
        return {
          dataset: { depth },
          style: {
            setProperty(name, value) { values.set(name, value); },
            getPropertyValue(name) { return values.get(name) || ''; }
          }
        };
      });
    }
  });
  return list;
}

function createMockButton() {
  return {
    disabled: false,
    title: '',
    removeAttribute(name) {
      if (name === 'title') this.title = '';
    }
  };
}

function createTocHarness(tocStates, options = {}) {
  const list = createTocList();
  const status = { textContent: '' };
  const expandButton = createMockButton();
  const collapseButton = createMockButton();
  const notices = [];
  const elements = {
    'test-toc-list': list,
    'test-toc-status': status,
    'test-toc-expand-all': expandButton,
    'test-toc-collapse-all': collapseButton
  };
  const api = vm.runInNewContext(
    `${tocNodeMapsSource}\n${descendantExportIdsSource}\n${selectableTocIdsSource}\n${renderTocSource}\n({ renderToc, toggleTocCollapse, setAllTocCollapsed, toggleTocNode, syncTocCollapseControls });`,
    {
      tocStates,
      window: {
        WandaoTocTree: require(path.join(repoRoot, 'wandao_electron', 'renderer', 'toc_tree.js')),
        ...(options.withBrowser === false
          ? {}
          : { WandaoTocBrowser: require(path.join(repoRoot, 'wandao_electron', 'renderer', 'toc_browser.js')) })
      },
      document: {
        getElementById: (id) => elements[id] || null
      },
      notifyUser: (message, level) => notices.push({ message, level }),
      escapeHtml: (value) => String(value ?? '')
    }
  );
  return { ...api, list, status, expandButton, collapseButton, notices };
}

test('shared TOC renderer applies depth indentation through CSSOM after rendering', () => {
  const tocStates = {
    test: {
      loaded: true,
      selected: new Set(['child-export', 'grandchild-export']),
      nodes: [
        { nodeId: 'root', parentNodeId: '', title: 'Root', selectable: false, exportId: '' },
        { nodeId: 'child', parentNodeId: 'root', title: 'Child', selectable: true, exportId: 'child-export' },
        { nodeId: 'grandchild', parentNodeId: 'child', title: 'Grandchild', selectable: true, exportId: 'grandchild-export' }
      ]
    }
  };
  const { renderToc, list } = createTocHarness(tocStates, { withBrowser: false });

  renderToc('test');
  assert.deepEqual(
    list._items.map((item) => item.style.getPropertyValue('--toc-indent')),
    ['0px', '40px', '80px']
  );
  assert.match(renderTocSource, /data-depth="\$\{depth\}"/);
  assert.doesNotMatch(renderTocSource, /style="--depth:/);
});

test('TOC selection includes a document itself and all selectable descendants', () => {
  const nodes = [
    { nodeId: 'folder', exportId: '', selectable: false, parentNodeId: '' },
    { nodeId: 'leaf', exportId: 'leaf-export-id', selectable: true, parentNodeId: 'folder' },
    { nodeId: 'nested-folder', exportId: '', selectable: false, parentNodeId: 'folder' },
    { nodeId: 'nested-leaf', exportId: 'nested-export-id', selectable: true, parentNodeId: 'nested-folder' }
  ];

  assert.deepEqual(Array.from(descendantExportIds(nodes, 'leaf')), ['leaf-export-id']);
  assert.deepEqual(Array.from(descendantExportIds(nodes, 'folder')), ['leaf-export-id', 'nested-export-id']);

  const selectableParentNodes = [
    { nodeId: 'document-with-children', exportId: 'parent-export-id', selectable: true, parentNodeId: '' },
    { nodeId: 'child-document', exportId: 'child-export-id', selectable: true, parentNodeId: 'document-with-children' }
  ];
  assert.deepEqual(
    Array.from(descendantExportIds(selectableParentNodes, 'document-with-children')),
    ['parent-export-id', 'child-export-id']
  );
});

test('TOC clearly disables modules without exportable documents', () => {
  assert.match(renderTocSource, /const hasSelectableItems = ids\.length > 0;/);
  assert.match(renderTocSource, /const selectionAttributes = hasSelectableItems \? '' : ' disabled aria-disabled="true" title=/);
  assert.match(renderTocSource, /<div class="toc-item toc-depth-\$\{depth\}\$\{hasSelectableItems \? '' : ' toc-item-empty'\}" data-depth="\$\{depth\}">/);
  assert.match(renderTocSource, /<button class="toc-select" type="button" data-node-id="\$\{escapeHtml\(node\.nodeId\)\}"\$\{selectionAttributes\}>/);
});

test('TOC supports collapsing individual levels, collapsing all, and expanding all while preserving selection', () => {
  const tocStates = {
    test: {
      loaded: true,
      selected: new Set(['doc-a', 'doc-b', 'doc-c']),
      collapsed: new Set(),
      nodes: [
        { nodeId: 'root-1', parentNodeId: '', title: '产品文档', selectable: false, exportId: '' },
        { nodeId: 'sub-1', parentNodeId: 'root-1', title: '快速上手', selectable: false, exportId: '' },
        { nodeId: 'doc-a-node', parentNodeId: 'sub-1', title: '安装指南', selectable: true, exportId: 'doc-a' },
        { nodeId: 'doc-b-node', parentNodeId: 'root-1', title: '更新日志', selectable: true, exportId: 'doc-b' },
        { nodeId: 'doc-c-node', parentNodeId: '', title: '独立文档', selectable: true, exportId: 'doc-c' }
      ]
    }
  };
  const {
    renderToc,
    toggleTocCollapse,
    setAllTocCollapsed,
    toggleTocNode,
    list,
    expandButton,
    collapseButton
  } = createTocHarness(tocStates);

  renderToc('test');
  assert.equal(list._items.length, 5);
  assert.equal(expandButton.disabled, true);
  assert.equal(collapseButton.disabled, false);
  assert.match(list.innerHTML, /data-toc-toggle="root-1" aria-expanded="true"/);
  assert.match(list.innerHTML, /data-toc-toggle="sub-1" aria-expanded="true"/);
  assert.doesNotMatch(list.innerHTML, /data-toc-toggle="doc-c-node"/);

  // Collapse a nested subfolder only
  toggleTocCollapse('test', 'sub-1');
  assert.equal(list._items.length, 4);
  assert.doesNotMatch(list.innerHTML, /data-node-id="doc-a-node"/);
  assert.match(list.innerHTML, /data-toc-toggle="sub-1" aria-expanded="false"/);
  assert.equal(expandButton.disabled, false);
  assert.equal(collapseButton.disabled, false);

  // Collapse all expandable levels
  setAllTocCollapsed('test', true);
  assert.equal(list._items.length, 2);
  assert.deepEqual(
    list._items.map((item) => item.style.getPropertyValue('--toc-indent')),
    ['0px', '0px']
  );
  assert.match(list.innerHTML, /data-toc-toggle="root-1" aria-expanded="false"/);
  assert.doesNotMatch(list.innerHTML, /data-node-id="sub-1"/);
  assert.equal(expandButton.disabled, false);
  assert.equal(collapseButton.disabled, true);

  // Selection still works on a collapsed folder without expanding it
  toggleTocNode('test', 'root-1');
  assert.deepEqual(Array.from(tocStates.test.selected), ['doc-c']);
  assert.equal(list._items.length, 2);
  assert.match(list.innerHTML, /<span class="toc-count">0\/2<\/span>/);

  // Expand all levels again
  setAllTocCollapsed('test', false);
  assert.equal(list._items.length, 5);
  assert.equal(expandButton.disabled, true);
  assert.equal(collapseButton.disabled, false);
  assert.deepEqual(Array.from(tocStates.test.selected), ['doc-c']);
});

test('TOC disables expand/collapse-all controls when TOC is unloaded or flat', () => {
  const tocStates = {
    test: {
      loaded: false,
      nodes: [],
      selected: new Set(),
      collapsed: new Set()
    }
  };
  const {
    renderToc,
    setAllTocCollapsed,
    syncTocCollapseControls,
    expandButton,
    collapseButton,
    notices
  } = createTocHarness(tocStates);

  syncTocCollapseControls('test');
  assert.equal(expandButton.disabled, true);
  assert.equal(collapseButton.disabled, true);

  setAllTocCollapsed('test', true);
  assert.equal(notices.length, 1);

  tocStates.test = {
    loaded: true,
    nodes: [
      { nodeId: 'doc-1', parentNodeId: '', title: '文档 1', selectable: true, exportId: '1' },
      { nodeId: 'doc-2', parentNodeId: '', title: '文档 2', selectable: true, exportId: '2' }
    ],
    selected: new Set(['1', '2']),
    collapsed: new Set()
  };
  renderToc('test');
  assert.equal(expandButton.disabled, true);
  assert.equal(collapseButton.disabled, true);
});

test('TOC shells and index.html wire expand-all and collapse-all actions', () => {
  assert.match(htmlSource, /<script src="toc_browser\.js"><\/script>/);
  const expandMatches = ensureTocSelectorSource.match(/id="\$\{toolId\}-toc-expand-all"[^>]*>全部展开<\/button>/g) || [];
  const collapseMatches = ensureTocSelectorSource.match(/id="\$\{toolId\}-toc-collapse-all"[^>]*>全部折叠<\/button>/g) || [];
  assert.equal(expandMatches.length, 2);
  assert.equal(collapseMatches.length, 2);
  assert.match(ensureTocSelectorSource, /data-toc-toggle/);
});

test('TOC stylesheet applies valid indentation and non-interactive hierarchy guides', () => {
  assert.match(
    tocItemRule,
    /padding:\s*7px\s+10px\s+7px\s+calc\(10px\s*\+\s*var\(--toc-indent,\s*0px\)\)/
  );
  assert.match(tocItemRule, /position:\s*relative/);
  assert.doesNotMatch(tocItemRule, /var\(--depth,\s*0\)\s*\*\s*18px/);
  assert.match(guideBaseRule, /content:\s*""/);
  assert.match(guideBaseRule, /position:\s*absolute/);
  assert.match(guideBaseRule, /pointer-events:\s*none/);
  assert.match(
    tocGuideRules,
    /\.toc-item:not\(\.toc-depth-0\)::before\s*\{[^}]*top:\s*0;[^}]*bottom:\s*0;[^}]*left:\s*calc\(10px\s*\+\s*var\(--toc-indent,\s*0px\)\s*-\s*11px\);[^}]*width:\s*1px;[^}]*background:\s*var\(--border\);/
  );
  assert.match(
    tocGuideRules,
    /\.toc-item:not\(\.toc-depth-0\)::after\s*\{[^}]*top:\s*50%;[^}]*left:\s*calc\(10px\s*\+\s*var\(--toc-indent,\s*0px\)\s*-\s*11px\);[^}]*width:\s*11px;[^}]*border-top:\s*1px\s+solid\s+var\(--border\);/
  );
});

test('quality checks run the shared TOC rendering regression', () => {
  assert.match(qualityCheckSource, /NODE_TEST_DIR\s*=\s*"tests_js"/);
  assert.match(qualityCheckSource, /glob\("\*\.test\.js"\)/);
});
