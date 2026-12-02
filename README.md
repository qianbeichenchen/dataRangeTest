# DataRange 使用 DataManager 数据源的协同示例

保留普通 Worksheet 的自定义 DataRange，通过 `CustomDataProvider` 连接工作簿 DataManager 中的本地 JSON 表；不创建 TableSheet。示例包含 ID、Name、Age 三列和四条记录，显示在 C3:E7，第一行为只读表头。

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

1. 首次打开新房间，等待两个工作簿都显示数据。在任一用户的 D4:E7 中编辑姓名或年龄，另一用户会显示相同数据。
2. 可多单元格粘贴并执行撤销、重做；刷新页面后继续读取同一房间的数据。
3. 控制台输出 `DataRange 已连接 DataManager`，可在 Designer 数据源中查看 `dataRangePeople` 表。

核心代码：

- `src/client/data-range-provider.ts`：建表、视图、Provider 读写与序列化；数据由 DataManager 统一保存，Provider 仅保存表名和视图名。
- `src/client/iframe-entry.ts`：注册 Provider，创建或加入房间，快照恢复后重新连接数据源，处理新房间并发创建。
- `src/server/app.mjs`：协同服务与 SQLite 自动建表。
- `src/client/userManager.ts`：用户 iframe 与房间参数。

Provider 使用 19.2.0 运行时已验证可用的 `CellBindingSource(view)` 连接 View，`getValue/setValue` 处理字段读写，避免直接修改普通数组而绕过协同操作。该 View 参数在公开构造类型中只列为 Object，并非专门的 View 重载，后续升级需重新验证。

多个用户首次进入新房间时，服务端只保存一份初始文档。尝试创建房间的客户端通过 `SharedDoc.hardRollback()` 重新获取服务端保存的快照，再调用 `bind()`，确保各工作簿使用同一个 DataManager 表 ID。

远端 DataManager 操作到达后，会串行执行 `view.fetch(true)`，等待视图强制刷新完成再调用 `DataRange.repaint()`。单独重绘可能仍读取视图缓存，导致另一端显示旧值；只刷新远端数据操作，本地编辑仍由 Provider 写入。

## 使用范围

示例覆盖固定记录的字段协同编辑。清除内容命令、记录增删、字段结构变更、区域内插入或删除行列，以及远程数据源不在示例范围内。远端操作后的撤销栈行为遵循 DataManager 协同规则。

首次进入尚无 DataManager 表的旧房间时，会初始化四条演示记录。旧版数组数据源中从未持久化的编辑无法恢复。
