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

1. 在任一用户的 D4:E7 中编辑姓名或年龄，另一用户应显示相同数据。
2. 可多单元格粘贴并执行撤销、重做；刷新页面后继续读取同一房间的数据。
3. 控制台输出 `DataRange 已连接 DataManager`，可在 Designer 数据源中查看 `dataRangePeople` 表。

核心代码：

- `src/client/data-range-provider.ts`：建表、视图、Provider 读写与序列化；数据由 DataManager 统一保存，Provider 仅保存表名和视图名。
- `src/client/iframe-entry.ts`：注册 Provider，创建或加入房间，快照恢复后重新连接数据源，处理新房间并发创建。
- `src/server/app.mjs`：协同服务与 SQLite 自动建表。
- `src/client/userManager.ts`：用户 iframe 与房间参数。

Provider 使用 19.2.0 运行时已验证可用的 `CellBindingSource(view)` 连接 View，`getValue/setValue` 处理字段读写，避免直接修改普通数组而绕过协同操作。该 View 参数在公开构造类型中只列为 Object，并非专门的 View 重载，后续升级需重新验证。

远端 DataManager 操作到达后，会串行执行 `view.fetch(true)`，等待视图强制刷新完成再调用 `DataRange.repaint()`。单独重绘可能仍读取视图缓存，导致另一端显示旧值；只刷新远端数据操作，本地编辑仍由 Provider 写入。

## 验证与范围

已执行 TypeScript 检查、webpack 构建，以及浏览器中的双工作簿协同操作生成/回放、快照恢复、字段编辑、通过 setValue 清空、多格粘贴、撤销和重做验证。另通过临时 SQLite 协同服务器验证了实际页面中新房间双用户加入、双向字段编辑、撤销与刷新恢复；测试使用独立数据库，未写入原 docs.db。另用实际 room12 的数据库副本验证了连续单元格编辑、双向同步以及 fetch(true) 后编辑数据的保留。

本轮聚焦固定记录的字段读写；Delete/清除内容钩子尚未扩展。未实现数据记录增删、字段结构变更、区域内插入删除行列的映射及远程数据源。自定义 DataRange 的结构操作不应视作已支持协同。远端操作后的撤销栈行为遵循 DataManager 协同规则。

旧版本 Provider 没有保存业务数据的序列化实现，旧房间中未持久化的数组编辑无法恢复；首次进入不含此 DataManager 表的房间会初始化四条演示记录。验证时建议使用新 room，原本地数据库保留。

`skipLibCheck` 用于避开现有 TypeScript 5.3 与已安装 Node 类型声明的依赖库兼容报错；项目源码仍参与类型检查。

## GitHub 与回退

私有仓库：https://github.com/qianbeichenchen/dataRangeTest

修改前的源码检查点为 `08b189c`。回退时先保存当前未提交修改，再使用 `git revert <改动后的提交号>` 创建反向提交，可保留完整历史。Git 回退仅恢复源码，不回退本地 `docs.db` 房间数据。

上传已排除 node_modules、生成 bundle/声明文件、本地数据库、临时验证脚本、日志和截图。
