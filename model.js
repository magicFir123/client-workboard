'use strict';
(function (root) {
  const dayMs = 86400000;
  const terminal = new Set(['执行成功', '已完成', '完成', '已取消', '取消', '已关闭']);
  function classify(task, day) {
    if (terminal.has(task.status)) return [];
    const result = [];
    const date = task.date.slice(0, 10);
    if (date && date < day) result.push('overdue');
    if (date === day) result.push('today');
    const difference = (Date.parse(date) - Date.parse(day)) / dayMs;
    if (difference >= 1 && difference <= 7) result.push('week');
    if (!date || !task.status || task.status === '待核实') result.push('review');
    return result;
  }
  function excelDate(serial, system1904) {
    if (!Number.isFinite(serial) || serial < (system1904 ? 0 : 1) || serial >= 2958466 || (!system1904 && Math.floor(serial) === 60)) return '';
    const epoch = Date.UTC(system1904 ? 1904 : 1899, system1904 ? 0 : 11, system1904 ? 1 : 31);
    const date = new Date(epoch + Math.floor(serial) * dayMs + Math.floor((serial % 1) * 1440 + 1e-7) * 60000 - (!system1904 && serial >= 61 ? dayMs : 0));
    const iso = date.toISOString();
    if (iso.length !== 24) return '';
    return iso.slice(0, 10) + (serial % 1 ? ' ' + iso.slice(11, 16) : '');
  }
  function textDate(value) {
    const match = /^(\d{4})[-\/年](\d{1,2})[-\/月](\d{1,2})日?(?:[ T](\d{1,2}):(\d{2})(?::\d{2})?)?$/.exec(value);
    if (!match) return '';
    const [,year,month,date,hour,minute] = match;
    const pad = (part) => part.padStart(2, '0');
    const day = [year,pad(month),pad(date)].join('-');
    const timestamp = Date.parse(day);
    if (!Number.isFinite(timestamp) || new Date(timestamp).toISOString().slice(0,10) !== day) return '';
    if (hour === undefined) return day;
    if (+hour > 23 || +minute > 59) return '';
    return day + ' ' + pad(hour) + ':' + minute;
  }
  Object.assign(root, {classify, excelDate, textDate});
})(typeof module === 'object' ? module.exports : (window.WorkModel = {}));
