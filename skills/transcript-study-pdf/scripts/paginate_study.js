/* Measure the original design at print size. Never shrink or discard study text. */
window.paginateStudy = function () {
  const root = document.getElementById('pages');
  root.replaceChildren();
  const expected = new Map();
  const pageRecords = [];
  for (const template of document.querySelectorAll('template[data-chapter]')) {
    const original = template.content.firstElementChild;
    const chapter = Number(original.dataset.chapter);
    const queue = Array.from(original.querySelector('.content').children, node => node.cloneNode(true));
    original.querySelectorAll('[data-unit]').forEach(node => expected.set(node.dataset.unit, node.textContent));
    let sheet, content, footer;
    let chapterPages = 0;
    function newPage() {
      sheet = original.cloneNode(true);
      if (chapterPages++) sheet.querySelector('.cover')?.remove();
      content = sheet.querySelector('.content');
      content.replaceChildren();
      footer = sheet.querySelector('.footer');
      root.append(sheet);
      pageRecords.push({sheet, chapter});
    }
    function fits() {
      const limit = footer.getBoundingClientRect().top - 12;
      return content.getBoundingClientRect().bottom <= limit + 0.5;
    }
    function nextPage() {
      // A heading belongs to the content after it, including the first table row.
      const headings = [];
      while (content.lastElementChild?.matches('h3,h4,h5')) {
        headings.unshift(content.lastElementChild);
        content.lastElementChild.remove();
      }
      if (!content.children.length) {
        sheet.remove();
        pageRecords.pop();
      }
      newPage();
      content.append(...headings);
    }
    function fail(node) {
      throw new Error(`Content ${node.dataset.block || node.dataset.unit} exceeds one page. Split this paragraph, card, or table row in the reviewed JSON.`);
    }
    function addAtom(node) {
      content.append(node);
      if (fits()) return;
      node.remove();
      nextPage();
      content.append(node);
      if (!fits()) fail(node);
    }
    function addTable(table) {
      // Keep a table whole if it fits here or on one fresh page with its heading.
      content.append(table);
      if (fits()) return;
      table.remove();
      const testSheet = original.cloneNode(true);
      testSheet.querySelector('.cover')?.remove();
      const testContent = testSheet.querySelector('.content');
      const headings = [];
      let previous = content.lastElementChild;
      while (previous?.matches('h3,h4,h5')) {
        headings.unshift(previous.cloneNode(true));
        previous = previous.previousElementSibling;
      }
      testContent.replaceChildren(...headings, table.cloneNode(true));
      root.append(testSheet);
      const fitsFresh = testContent.getBoundingClientRect().bottom <= testSheet.querySelector('.footer').getBoundingClientRect().top - 12 + 0.5;
      testSheet.remove();
      if (fitsFresh) {
        nextPage();
        content.append(table);
        return;
      }
      const rows = Array.from(table.querySelector('tbody').children);
      if (!rows.length) { addAtom(table); return; }
      let fragment;
      let first = true;
      function makeFragment() {
        fragment = table.cloneNode(true);
        fragment.querySelector('tbody').replaceChildren();
        if (!first) fragment.querySelectorAll('thead [data-unit]').forEach(node => {
          node.dataset.repeatUnit = node.dataset.unit;
          node.removeAttribute('data-unit');
        });
        content.append(fragment);
      }
      makeFragment();
      for (const row of rows) {
        let body = fragment.querySelector('tbody');
        body.append(row);
        if (fits()) continue;
        row.remove();
        if (!body.children.length) fragment.remove();
        else first = false;
        nextPage();
        makeFragment();
        body = fragment.querySelector('tbody');
        body.append(row);
        if (!fits()) fail(table);
      }
    }
    newPage();
    for (const node of queue) {
      if (node.dataset.pageBreak === 'before' && content.children.length) nextPage();
      if (node.tagName === 'TABLE') addTable(node);
      else addAtom(node);
    }
  }
  const seen = new Map();
  root.querySelectorAll('[data-unit]').forEach(node => {
    const id = node.dataset.unit;
    if (seen.has(id)) throw new Error(`Duplicate content unit: ${id}`);
    seen.set(id, node.textContent);
  });
  if (seen.size !== expected.size || Array.from(expected).some(([id, text]) => seen.get(id) !== text)) {
    throw new Error('Pagination changed or omitted a study content unit');
  }
  const pages = pageRecords.map(({sheet, chapter}, index) => {
    sheet.querySelector('.page-number').textContent = `${String(index + 1).padStart(2, '0')} / ${pageRecords.length}`;
    const content = sheet.querySelector('.content');
    const box = content.getBoundingClientRect();
    for (const node of content.querySelectorAll('*')) {
      const rect = node.getBoundingClientRect();
      if (rect.width && (rect.left < box.left - 1 || rect.right > box.right + 1)) {
        throw new Error(`Horizontal overflow on page ${index + 1}: ${node.tagName}`);
      }
    }
    return {
      page: index + 1,
      chapter,
      section_index: chapter === 0 ? null : chapter - 1,
      title: sheet.querySelector('.pagehead h2').textContent,
      text_units: Array.from(sheet.querySelectorAll('[data-unit],[data-repeat-unit]'), node => ({id: node.dataset.unit || node.dataset.repeatUnit + '-repeat', text: node.textContent})),
      blocks: [...sheet.querySelectorAll(':scope > .cover'), ...content.children].map(node => ({
        id: node.dataset.block,
        type: node.tagName.toLowerCase(),
        rows: node.tagName === 'TABLE' ? Array.from(node.querySelectorAll('tr'), row => Number(row.dataset.row)) : undefined,
        top_px: node.getBoundingClientRect().top - sheet.getBoundingClientRect().top,
        height_px: node.getBoundingClientRect().height
      })),
      content_bottom_px: content.getBoundingClientRect().bottom - sheet.getBoundingClientRect().top,
      footer_top_px: sheet.querySelector('.footer').getBoundingClientRect().top - sheet.getBoundingClientRect().top,
      fill_ratio: box.height / (sheet.querySelector('.footer').getBoundingClientRect().top - 12 - box.top)
    };
  });
  const warnings = pages.filter((page, index) => index > 0 && pages[index - 1].chapter === page.chapter && page.fill_ratio < 0.35)
    .map(page => `page ${page.page}: sparse continuation (${Math.round(page.fill_ratio * 100)}%); review subsection grouping`);
  return {pages, content_units: seen.size, issues: [], warnings, font: 'RIDIBatang', pagination: 'measured-blocks-and-table-rows'};
};
