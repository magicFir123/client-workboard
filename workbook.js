'use strict';
(function () {
  function zipEntries(buffer) {
    const view = new DataView(buffer);
    const u16 = (at) => view.getUint16(at, true);
    const u32 = (at) => view.getUint32(at, true);
    const bytes = (start, length) => new Uint8Array(buffer, start, length);
    const decoder = new TextDecoder();
    const entries = new Map();
    let directory = buffer.byteLength - 22;
    while (directory >= Math.max(0, buffer.byteLength - 65557) &&
      (u32(directory) !== 0x06054b50 || directory + 22 + u16(directory + 20) !== buffer.byteLength)) directory--;
    if (directory < Math.max(0, buffer.byteLength - 65557)) throw Error('文件不是可读的 .xlsx 工作簿。');
    let offset = u32(directory + 16);
    for (let i = 0; i < u16(directory + 10); i++) {
      if (u32(offset) !== 0x02014b50) throw Error('工作簿目录损坏。');
      const length = u16(offset + 28);
      const name = decoder.decode(bytes(offset + 46, length));
      entries.set(name, {local: u32(offset + 42), size: u32(offset + 20), method: u16(offset + 10)});
      offset += 46 + length + u16(offset + 30) + u16(offset + 32);
    }
    return async (path) => {
      const entry = entries.get(path);
      if (!entry) throw Error('工作簿缺少所需的 Excel 数据。');
      const {local, size, method} = entry;
      if (u32(local) !== 0x04034b50) throw Error('工作簿数据损坏。');
      const start = local + 30 + u16(local + 26) + u16(local + 28);
      const data = bytes(start, size);
      if (method === 0) return decoder.decode(data);
      if (method !== 8) throw Error('工作簿使用了无法读取的压缩格式。');
      const stream = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
      return decoder.decode(await new Response(stream).arrayBuffer());
    };
  }
  const all = (node, tag) => Array.from(node.getElementsByTagNameNS('*', tag));
  const first = (node, tag) => all(node, tag)[0];
  const strings = (node) => all(node,'t').filter((t) => t.parentElement.localName !== 'rPh').map((t) => t.textContent).join('');
  function readRows(xml, shared, required) {
    const rows = all(xml, 'row').map((row) => new Map(all(row, 'c').map((c) => {
      const column = c.getAttribute('r').match(/^[A-Z]+/)[0];
      const type = c.getAttribute('t') || 'n';
      const raw = first(c, 'v')?.textContent || '';
      const value = type === 's' ? shared[Number(raw)] : type === 'inlineStr' ? strings(c) : type === 'e' ? '' : raw;
      return [column, {value: (value || '').trim(), type}];
    })));
    const index = rows.findIndex((row) => required.every((title) => [...row.values()].some((cell) => cell.value === title)));
    if (index < 0) throw Error('找不到所需表头 ' + required.join('、') + '。');
    const headers = new Map([...rows[index]].map(([col,cell]) => [cell.value,col]));
    return rows.slice(index+1).map((row) => (name) => row.get(headers.get(name)) || {});
  }
  function indexed(rows, key) {
    const index = new Map();
    for (const row of rows) {
      const id = row(key).value;
      if (id) index.set(id, index.has(id) ? null : row);
    }
    return index;
  }
  window.readWorkbook = async function (file) {
    const unpack = zipEntries(await file.arrayBuffer());
    const xml = async (path) => {
      const doc = new DOMParser().parseFromString(await unpack(path), 'application/xml');
      if (first(doc,'parsererror')) throw Error('工作簿 XML 损坏。');
      return doc;
    };
    const [workbook, rels] = await Promise.all([xml('xl/workbook.xml'), xml('xl/_rels/workbook.xml.rels')]);
    const relations = all(rels,'Relationship').filter((r) => r.getAttribute('TargetMode') !== 'External');
    const target = (r) => {
      const name = r.getAttribute('Target');
      return new URL(name,'https://workbook.invalid/xl/').pathname.slice(1);
    };
    const sharedRel = relations.find((r) => r.getAttribute('Type').endsWith('/sharedStrings'));
    const shared = sharedRel ? all(await xml(target(sharedRel)), 'si').map(strings) : [];
    async function sheet(name, headers) {
      const row = all(workbook,'sheet').find((s) => s.getAttribute('name') === name);
      if (!row) throw Error('工作簿缺少「' + name + '」工作表。');
      const id = row.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id') || row.getAttribute('r:id');
      const rel = relations.find((r) => r.getAttribute('Id') === id);
      if (!rel) throw Error('无法定位工作表「' + name + '」。');
      return readRows(await xml(target(rel)), shared, headers);
    }
    const [tasks, clients, deals] = await Promise.all([
      sheet('任务管理',['任务编号','任务名称','截止日期','任务状态']),
      sheet('客户档案',['客户编号','客户脱敏代号']),
      sheet('业务机会',['业务编号','业务类型']),
    ]);
    const customerIndex = indexed(clients,'客户编号');
    const dealIndex = indexed(deals,'业务编号');
    const system1904 = ['1','true'].includes(first(workbook,'workbookPr')?.getAttribute('date1904'));
    return tasks.filter((task) => task('任务编号').value).map((task) => {
      const deal = dealIndex.get(task('业务编号').value);
      const customer = customerIndex.get(task('客户编号').value || deal?.('客户编号').value);
      const due = task('截止日期');
      const date = !due.value ? '' : due.type === 'n' ? WorkModel.excelDate(Number(due.value),system1904) : WorkModel.textDate(due.value);
      return {
        title: task('任务名称').value || '事项名称待补充',
        alias: customer?.('客户脱敏代号').value || '未登记',
        type: deal?.('业务类型').value || task('任务类型').value || '未分类',
        date,
        status: task('任务状态').value || '',
        action: task('下一步行动').value || deal?.('下一步行动').value || '待补充',
      };
    });
  };
})();
