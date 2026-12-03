# DataRange 使用 DataManager 的协同示例

两种方案都在普通 Worksheet 上用 DataRange 显示 DataManager 的本地 JSON 数据。初始区域为 `C3:E7`，包含 `ID`、`Name`、`Age` 三列和四条记录。深蓝色为表头，浅蓝色为可编辑记录。

| 方案 | 字段读写 | 记录增删 | 源码入口 |
| --- | --- | --- | --- |
| Designer + 绑定源 | `CellBindingSource(view).getValue/setValue` | 工作表行命令触发 `onRowChange`，由 Provider 调用 View API | [data-range-provider.ts](src/client/data-range-provider.ts) |
| 独立页 + View API | `view.getRowData()` / `view.updateItem()` | 工具栏按钮直接调用 `view.insertItem()` / `view.removeItem()` | [app.js](app.js) |

## 运行

使用 Node.js 20.17.0 或以上版本。SpreadJS、Designer 与协同组件均为 19.2.0。两个页面使用 TableSheet 插件提供的 DataManager 运行时，工作簿中的数据区域都是普通 Worksheet 上的 DataRange。

```bash
npm ci
npm run start
npm run start-server
```

`npm run start` 一次构建两个页面。服务端将房间的快照和操作保存到本地 SQLite `docs.db`。如需授权，请在客户端入口和 [服务端入口](src/server/app.mjs) 配置自己的许可证。

- [Designer + 绑定源](http://localhost:8081/index.html?room=datamanager-provider-v1)。右键点击数据记录所在的工作表行号，选「插入」或「删除」。插入会在该记录上方创建空白记录。
- [独立页 + View API](http://localhost:8081/view-api.html?room=demo)。点击任一端的「新增记录」在末尾追加空白记录。选中数据区内的单元格或其工作表行号，再点「删除所选记录」。

两个页面都默认打开两个客户端。直接编辑浅蓝色单元格，或选中字段按 Delete 清空，另一端会同步显示。刷新页面时会恢复相同房间的记录。修改 URL 中的 `room` 可以进入另一个房间。独立页会给房间名加上 `view-api-` 前缀，方便分别验证两种方案。

## 方案一 · Designer + CellBindingSource

### getValue 和 setValue

DataRange 传给 Provider 的 `row` 和 `col` 是区域内坐标。`row === 0` 用于显示表头，数据行通过 `row - 1` 映射到 View 记录。Provider 使用 `activeRecordIndex` 定位后，以列名读写字段。以下片段省略了坐标校验、撤销记录和重绘。

```ts
const source = new GC.Spread.Sheets.Bindings.CellBindingSource(view);

function getValue(row: number, col: number) {
    const field = fields[col];
    if (row === 0) return field;
    source.activeRecordIndex(row - 1);
    return source.getValue(field) ?? null;
}

function setValue(row: number, col: number, value: unknown) {
    if (row === 0) return true;
    source.activeRecordIndex(row - 1);
    source.setValue(fields[col], value as Object);
    return true;
}
```

### 新增和删除

工作表行操作触发 `CustomDataProvider.onRowChange`。Provider 将区域内行号换算为记录下标，从插入位置起创建空白记录，或从删除位置起移除记录。以下是单行操作的核心调用。

```ts
const index = row - 1;
// 新增一条记录。原示例保留插入后调用 saveItem 的写法。
view.insertItem(index, { ID: null, Name: null, Age: null }, () => view.saveItem(index));
// 从该位置删除一条记录。
view.removeItem(index, 1);
```

`onClear` 复用 `setValue` 将字段写为 `null`。工作表右键行菜单以及 Designer 的撤销、重做可用于验证行操作。

## 方案二 · 直接使用 View API

### getValue 和 setValue

直接按记录下标读取整行。写入时浅拷贝记录，根据列名修改字段，再交给 `updateItem()`。返回 `true` 由 DataRange 接管该单元格的值。清空字段仍走 `setValue(row, col, null)`。

```js
function getValue(row, col) {
    const field = fields[col];
    if (row === 0) return field;
    return view.getRowData(row - 1)?.[field] ?? null;
}

function setValue(row, col, value) {
    const index = row - 1;
    const field = fields[col];
    if (index < 0 || index >= view.length() || !field) return true;
    const data = { ...view.getRowData(index) };
    if (Object.is(data[field], value)) return true;
    data[field] = value;
    view.updateItem(index, data);
    return true;
}
```

### 新增和删除

「新增记录」用 `view.length()` 定位记录末尾。「删除所选记录」取当前活动行，将工作表行号减去 DataRange 起始行和表头后传给 `removeItem`。调用之后按记录数调整区域。

```js
// 新增记录。空白字段可在新行中直接填写。
view.insertItem(view.length(), { ID: null, Name: null, Age: null });

// 删除所选记录。DataRange 从 C3 开始，startRow 为 2。
const index = sheet.getActiveRowIndex() - startRow - 1;
if (index >= 0 && index < view.length()) view.removeItem(index, 1);
```

在这个本地 JSON 表上，单独调用 `updateItem`、`insertItem` 或 `removeItem` 就能同步和持久化。额外调用 `saveItem` 未产生新的字段更新 op。

## 协同操作和刷新

| DataManager op | 触发操作 |
| --- | --- |
| `441 updateLocalRecord` | 修改字段、给空白字段填值、将字段清空为 `null` |
| `442 insertLocalRecord` | 新增记录 |
| `443 removeLocalRecord` | 删除记录 |

`bind(workbook, doc)` 提交和回放协同操作，服务端把操作写入 SQLite。另一端应用 DataManager op 后，串行执行 `await view.fetch(true)` 刷新 View 缓存，再用 `DataRange.range()` 调整区域或用 `DataRange.repaint()` 重绘。Designer 方案通过工作表行命令增删时，还会产生工作表行操作。

- [Designer 房间和远端刷新](src/client/iframe-entry.ts)
- [独立页布局](public/view-api.html)
- [协同服务和 SQLite 表](src/server/app.mjs)

清空字段时请选择数据行内的单元格。含表头的整个区域被清除时，SpreadJS 的默认工作表操作可能移除 DataRange。本示例验证范围为 SpreadJS 19.2.0 的本地 JSON 表。直接调用的 View 记录方法在该版本的 TypeScript 声明中未公开，升级时请重新验证。

[GitHub 仓库](https://github.com/qianbeichenchen/dataRangeTest)
