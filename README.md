# SpreadJS 协同的demo

>这个示例展示如何使用Designer做协同

## 快速使用方法

``` bash
# 安装依赖
npm install

# 启动客户端
npm run start

# 启动服务端
npm run start-server

# 打开 localhost:8081
```

## 通过地址指定房间

打开 http://localhost:8081/index.html?room=room1 即可进入 room1。修改 room 参数并刷新页面即可切换房间，无需重启项目或重新打包。未填写 room 或值为空时默认使用 room3。同一页面中的所有用户使用同一房间。
