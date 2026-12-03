# DataRange 使用 DataManager 数据源的协同示例

示例在普通 Worksheet 上使用自定义 DataRange，通过 `CustomDataProvider` 连接工作簿 DataManager 中的本地 JSON 表。初始区域为 C3:E7，包含 ID、Name、Age 三列和四条记录。深蓝色为只读表头，浅蓝色为记录区域。

## 运行

- Node.js >= 20.17.0；SpreadJS、Designer 与协同组件均为 19.2.0。
- 保留原项目的 TableSheet 插件导入，用来提供 DataManager 运行时；页面不创建 TableSheet。
- 如需授权，在 `src/client/iframe-entry.ts` 和 `src/server/app.mjs` 中配置自己的许可证，不要提交许可证。

```bash
npm ci
npm run start
npm run start-server
```

`npm run start` 执行一次 webpack 构建，修改源码后需重新执行。服务端在首次启动时自动创建 SQLite 表，数据库保存在本地 `docs.db`，不纳入 Git。

打开 http://localhost:8081/index.html?room=datamanager-provider-v1 。默认两个 iframe 用户加入同一房间；右上方“+”可增加用户。地址中 `room` 可切换房间，不填时默认 `room3`。

## 操作与实现

1. 打开新房间，等待两个工作簿都显示数据。编辑任意浅蓝色单元格，或选中数据单元格按 Delete 清空内容，另一端会显示相同结果。
2. 右键点击浅蓝色记录所在的工作表行号，例如第 6 行，选择“插入”。两个工作簿会在该记录前显示一条空白记录，可继续填写。
3. 右键点击记录所在的工作表行号，选择“删除”。两端会删除对应记录并收缩显示区域。删除所有记录后，右键表头下方的浅蓝色空白行并选择“插入”，即可继续添加。
4. 可使用 Designer 的撤销、重做按钮。刷新页面后可以继续读取同一房间的数据。控制台输出 `DataRange 已连接 DataManager`，也可在 Designer 的数据源中查看 `dataRangePeople` 表。

核心代码：

- `src/client/data-range-provider.ts`：建表、视图、Provider 读写、记录增删与样式。数据由 DataManager 保存，Provider 的序列化信息包含表名和视图名。
- `src/client/iframe-entry.ts`：注册 Provider，创建或加入房间，快照恢复后重新连接数据源，处理新房间并发创建。
- `src/server/app.mjs`：协同服务与 SQLite 自动建表。
- `src/client/userManager.ts`：用户 iframe 与房间参数。

Provider 使用 19.2.0 运行时已验证可用的 `CellBindingSource(view)` 连接 View，`getValue/setValue` 处理字段读写，避免直接修改普通数组而绕过协同操作。该 View 参数在公开构造类型中只列为 Object，并非专门的 View 重载，后续升级需重新验证。

多个用户首次进入新房间时，服务端只保存一份初始文档。尝试创建房间的客户端通过 `SharedDoc.hardRollback()` 重新获取服务端保存的快照，再调用 `bind()`，确保各工作簿使用同一个 DataManager 表 ID。

`onClear` 将数据字段写为 `null`，与普通字段编辑一样产生 `updateLocalRecord`（441）。`onRowChange` 使用 19.2.0 View 的行操作产生 `insertLocalRecord`（442）或 `removeLocalRecord`（443）。这组行操作在当前版本的 View 类型声明中尚未公开。

远端 DataManager 操作到达后，客户端串行执行 `view.fetch(true)`，按记录数调整 DataRange 范围并重绘。本地记录增删的撤销、重做也会刷新区域。区域样式由 Provider 的 `getStyle` 根据行位置绘制。

## 使用范围

清空字段时请选择记录单元格。整块区域连同表头被清除时，SpreadJS 会按默认规则移除 DataRange。行增删从记录所在的工作表行号发起，请保留表头。示例使用固定的 ID、Name、Age 三列和本地 JSON 数据源。收到远端操作后的撤销行为遵循 DataManager 协同规则。

首次进入尚无 DataManager 表的旧房间时，会初始化四条演示记录。旧版数组数据源中从未持久化的编辑无法恢复。

[GitHub 仓库](https://github.com/qianbeichenchen/dataRangeTest)
