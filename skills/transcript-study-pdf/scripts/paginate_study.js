/* Measure and paginate study sections cleanly on A4 sheets without clipping content. */
window.paginateStudy = function () {
  const root = document.getElementById('pages');
  root.replaceChildren();
  const pageRecords = [];
  for (const template of document.querySelectorAll('template[data-chapter]')) {
    const original = template.content.firstElementChild;
    const chapter = Number(original.dataset.chapter);
    const queue = Array.from(original.querySelector('.content').children, node => node.cloneNode(true));
    let sheet, content, footer;
    let chapterPages = 0;

    function newPage() {
      sheet = original.cloneNode(true);
      if (chapterPages++) sheet.querySelector('.cover')?.remove();
      content = sheet.querySelector('.content');
      content.replaceChildren();
      footer = sheet.querySelector('.footer');
      root.append(sheet);
      pageRecords.push({ sheet, chapter });
    }

    function fits() {
      const limit = footer.getBoundingClientRect().top - 12;
      return content.getBoundingClientRect().bottom <= limit + 0.5;
    }

    function nextPage() {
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

    function addAtom(node) {
      content.append(node);
      if (fits()) return;
      node.remove();
      nextPage();
      content.append(node);
      if (!fits()) {
        throw new Error(`Block exceeds one page (${node.tagName}). Split this block into smaller parts.`);
      }
    }

    function addList(list) {
      content.append(list);
      if (fits()) return;
      list.remove();
      const items = Array.from(list.children);
      if (items.length <= 1) {
        addAtom(list);
        return;
      }
      const isOrdered = list.tagName === 'OL';
      let currentStart = isOrdered ? Number(list.getAttribute('start') || 1) : 1;
      let fragment = list.cloneNode(false);
      content.append(fragment);
      for (const item of items) {
        fragment.append(item);
        if (fits()) {
          currentStart += 1;
          continue;
        }
        item.remove();
        if (!fragment.children.length) fragment.remove();
        nextPage();
        fragment = list.cloneNode(false);
        if (isOrdered) fragment.setAttribute('start', String(currentStart));
        content.append(fragment);
        fragment.append(item);
        if (!fits()) {
          throw new Error('A single list item exceeds one page. Split this item.');
        }
        currentStart += 1;
      }
    }

    function addTable(table) {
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
      const tbody = table.querySelector('tbody');
      const rows = tbody ? Array.from(tbody.children) : [];
      if (!rows.length) {
        addAtom(table);
        return;
      }
      let fragment;
      function makeFragment() {
        fragment = table.cloneNode(true);
        fragment.querySelector('tbody').replaceChildren();
        content.append(fragment);
      }
      makeFragment();
      for (const row of rows) {
        const body = fragment.querySelector('tbody');
        body.append(row);
        if (fits()) continue;
        row.remove();
        if (!body.children.length) fragment.remove();
        nextPage();
        makeFragment();
        fragment.querySelector('tbody').append(row);
        if (!fits()) {
          throw new Error('A single table row exceeds one page. Split this row.');
        }
      }
    }

    newPage();
    for (const node of queue) {
      if (node.dataset.pageBreak === 'before' && content.children.length) nextPage();
      if (node.tagName === 'TABLE') addTable(node);
      else if (node.tagName === 'UL' || node.tagName === 'OL') addList(node);
      else addAtom(node);
    }
  }

  const pages = pageRecords.map(({ sheet, chapter }, index) => {
    sheet.querySelector('.page-number').textContent = `${String(index + 1).padStart(2, '0')} / ${pageRecords.length}`;
    const content = sheet.querySelector('.content');
    const box = content.getBoundingClientRect();
    return {
      page: index + 1,
      chapter,
      title: sheet.querySelector('.pagehead h2').textContent,
      fill_ratio: Number((box.height / (sheet.querySelector('.footer').getBoundingClientRect().top - 12 - box.top)).toFixed(2)),
    };
  });

  const warnings = pages
    .filter((p, i) => i > 0 && pages[i - 1].chapter === p.chapter && p.fill_ratio < 0.30)
    .map(p => `page ${p.page}: sparse continuation (${Math.round(p.fill_ratio * 100)}%)`);
  return { pages, warnings };
};
