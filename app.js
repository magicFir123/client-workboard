'use strict';
const byId = (id) => document.getElementById(id);
const labels = {overdue:'逾期', today:'今天', week:'未来 7 天', review:'待核实'};
const formatDay = new Intl.DateTimeFormat('sv-SE',{timeZone:'Asia/Shanghai',year:'numeric',month:'2-digit',day:'2-digit'});
const pick = byId('pick'), refresh = byId('refresh'), fileInput = byId('file'), business = byId('business');
const source = byId('source');
let tasks = null, handle = null, busy = false;
function element(tag, text, className) {
  const node = document.createElement(tag);
  if (text !== undefined) node.textContent = text;
  if (className) node.className = className;
  return node;
}
function render() {
  const day = formatDay.format();
  byId('day').textContent = day + ' 北京时间';
  const buckets = Object.fromEntries(Object.keys(labels).map((key) => [key, []]));
  const matching = (tasks || []).filter((task) => !business.value || task.type === business.value);
  for (const task of matching) {
    for (const key of WorkModel.classify(task, day)) buckets[key].push(task);
  }
  byId('lists').replaceChildren(...Object.entries(labels).map(([key, label]) => {
    const rows = buckets[key].sort((a,b) => (a.date || '9999').localeCompare(b.date || '9999'));
    byId('n-' + key).textContent = tasks ? rows.length : '—';
    const section = element('section',undefined,'task-section');
    section.id = key;
    section.append(element('h2',label,key));
    if (!rows.length) {
      section.append(element('p',tasks ? '暂无事项' : '等待选择工作簿','empty'));
      return section;
    }
    const table = element('table');
    table.setAttribute('aria-label',label);
    const head = table.createTHead().insertRow();
    for (const heading of ['事项名称','脱敏代号','截止时间','状态','下一步行动']) {
      const cell = element('th',heading);
      cell.scope = 'col';
      head.append(cell);
    }
    const body = table.createTBody();
    for (const task of rows) {
      const row = body.insertRow();
      for (const value of [task.title,task.alias,task.date || '待核实',task.status || '待核实',task.action]) {
        row.append(element('td',value));
      }
    }
    const scroll = element('div',undefined,'scroller');
    scroll.append(table);
    section.append(scroll);
    return section;
  }));
}
function setBusy(value) {
  busy = value;
  pick.disabled = busy;
  refresh.disabled = busy || (!handle && !tasks);
}
async function load(filePromise) {
  if (busy) return;
  setBusy(true);
  source.removeAttribute('data-error');
  source.textContent = '正在读取工作簿…';
  try {
    const file = await filePromise();
    tasks = await readWorkbook(file);
    const types = [...new Set(tasks.map((task) => task.type))].sort((a,b) => a.localeCompare(b,'zh-CN'));
    const previous = business.value;
    business.replaceChildren(new Option('全部业务',''), ...types.map((type) => new Option(type,type)));
    if (types.includes(previous)) business.value = previous;
    business.disabled = types.length === 0;
    const time = new Intl.DateTimeFormat('zh-CN',{timeZone:'Asia/Shanghai',hour:'2-digit',minute:'2-digit',second:'2-digit',hour12:false}).format();
    source.textContent = file.name + ' · 更新于北京时间 ' + time + (handle ? '' : ' · 刷新时请重选已保存的文件');
  } catch (error) {
    source.setAttribute('data-error','');
    source.textContent = '读取失败。' + (tasks ? '当前保留上次成功读取的数据。' : '') + (error.message || '');
  } finally {
    render();
    setBusy(false);
  }
}
pick.addEventListener('click', async () => {
  if (!window.showOpenFilePicker) {
    fileInput.click();
    return;
  }
  try {
    [handle] = await showOpenFilePicker({id:'workbook',multiple:false,types:[{description:'Excel 工作簿',accept:{'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':['.xlsx']}}]});
    await load(() => handle.getFile());
  } catch (error) {
    if (error.name !== 'AbortError') fileInput.click();
  }
});
fileInput.addEventListener('change', () => {
  const file = fileInput.files[0];
  fileInput.value = '';
  if (!file) return;
  handle = null;
  load(() => file);
});
refresh.addEventListener('click', () => handle ? load(() => handle.getFile()) : fileInput.click());
business.addEventListener('change',render);
render();
