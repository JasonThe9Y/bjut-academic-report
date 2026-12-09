# 浏览器采集参考（BJUT 学业情况）

以下代码在 `Exec` 中配合浏览器工具使用，仅作骨架。正方教务系统表格多为异步渲染，**每次翻页/切换学期后必须重新读取，禁止复用旧 ref**。

## 基础

```js
async function evalText(script) {
  const r = await tools.browser_evaluate({ script });
  return (r?.content?.[0]?.text || "").trim();
}
async function snapText(args) {
  const s = await tools.browser_snapshot(args);
  return s?.content?.[0]?.text || "";
}
```

## 导出当前页全部可见表格（通用，不依赖具体 id）

返回表头与每行文本，agent 再按表头映射成 `courses`。

```js
const tables = await evalText(`(()=>{
  const vis = el => el && el.offsetParent !== null;
  const list = [...document.querySelectorAll('table')].filter(vis);
  return JSON.stringify(list.slice(0, 6).map((t, ti) => {
    const rows = [...t.querySelectorAll('tr')].map(tr =>
      [...tr.querySelectorAll('th,td')].map(td => (td.innerText || '').replace(/\\s+/g, ' ').trim())
    ).filter(r => r.length);
    return { index: ti, rows: rows.slice(0, 300) };
  }));
})()`);
```

## 页头汇总（GPA / 学分）

```js
const summary = await evalText(`(()=>{
  const t = (document.body.innerText || '').replace(/\\s+/g, ' ');
  const pick = re => { const m = t.match(re); return m ? Number(m[1]) : null; };
  return JSON.stringify({
    gpa: pick(/平均学分绩点[:：]?\\s*([\\d.]+)/),
    earnedCredits: pick(/(?:已修|已获得)学分[:：]?\\s*([\\d.]+)/),
    requiredCredits: pick(/(?:总|应修)学分[:：]?\\s*([\\d.]+)/),
    avgScore: pick(/(?:平均分|平均成绩)[:：]?\\s*([\\d.]+)/)
  });
})()`);
```

## 成绩筛选：切「全部学期」与每页 100 条

先用 `browser_snapshot({ interactive: true, compact: true })` 拿 select 的 ref，再用 `browser_select_option` 选择含「全部」的选项；若工具不可用，退化为 DOM 设值：

```js
await evalText(`(()=>{
  const sels = [...document.querySelectorAll('select')].filter(s => s.offsetParent !== null);
  for (const s of sels) {
    const opt = [...s.options].find(o => /全部|不限/.test(o.text));
    if (opt) { s.value = opt.value; s.dispatchEvent(new Event('change', { bubbles: true })); }
  }
  return 'ok';
})()`);
```

每页条数同理，优先选含「100」的 option。改动后等待表格行数稳定再读。

## 翻页读取（防止死循环）

```js
async function collectAllPages() {
  const out = [];
  for (let i = 1; i <= 30; i++) {
    const txt = await evalText(`(()=>{
      const t = [...document.querySelectorAll('table')].filter(x => x.offsetParent !== null).pop();
      if (!t) return '[]';
      return JSON.stringify([...t.querySelectorAll('tr')].map(tr =>
        [...tr.querySelectorAll('th,td')].map(td => (td.innerText || '').replace(/\\s+/g, ' ').trim())
      ));
    })()`);
    const rows = JSON.parse(txt || '[]');
    const sig = rows.map(r => r.join('|')).join(';');
    if (out.length && sig === out[out.length - 1].sig) break; // 翻页无变化 = 到底
    out.push({ sig, rows });
    const next = await evalText(`(()=>{
      const btn = [...document.querySelectorAll('a,button,span')].find(el =>
        el.offsetParent !== null && /^(下一页|下页|>|›)$/.test((el.innerText || '').trim()));
      if (!btn || btn.classList.contains('disabled') || btn.getAttribute('disabled') !== null) return 'no';
      btn.click(); return 'clicked';
    })()`);
    if (next !== 'clicked') break;
    await new Promise(r => setTimeout(r, 900));
  }
  return out;
}
```

## 排名 / 预警页面读取

```js
const rankText = await evalText(`(()=>{
  const t = (document.body.innerText || '').replace(/\\s+/g, ' ');
  const m = t.match(/(专业|班级)[^\\d]{0,6}排名[:：]?\\s*(\\d+)\\s*\\/\\s*(\\d+)/);
  return JSON.stringify({
    raw: t.slice(0, 1500),
    majorRank: m && m[1] === '专业' ? Number(m[2]) : null,
    majorTotal: m && m[1] === '专业' ? Number(m[3]) : null
  });
})()`);
```

预警页同理：优先读表格行（`级别 | 学期 | 原因 | 处理要求`），无表格时对正文做关键词截取（预警/警示/不及格/学分），保留原文片段供人工复核。

## 校验

```js
const check = await evalText(`(()=>{
  const rows = [...document.querySelectorAll('table tr')].filter(tr => tr.querySelectorAll('td').length >= 6);
  return JSON.stringify({ courseRows: rows.length });
})()`);
```

- 课程行数与本页分页信息「共 N 条」核对。
- 采集完成后重算：`Σ学分(成绩合格)` 对比页头「已修学分」，差值 > 0.5 时回查等级成绩与免修课程。

## 注意

- 页面提示框会遮挡点击：先按 `Escape` 关闭再操作。
- 点击行/单元格报 hit test 失败时，改用表格容器 selector 做局部 snapshot 后点 `cell`。
- 成绩表可能有「成绩排名」列，那不是专业排名，不要混用。
- 全程只读：任何「报名」「申请」「确认」按钮一律不点。
