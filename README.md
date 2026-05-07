# ToDoList

ToDoList 是一款本地桌面待办事务管理应用，基于 Tauri + React + TypeScript 构建。当前版本使用本地存储保存数据，后续可以直接通过 Tauri 打包为 Windows 或 macOS 安装包。

## 功能

- 新增、查看、编辑、删除待办事项
- 字段包含：考核项目、承担职责、交付标准、优先级、权重
- 考核项目、优先级、权重为关键字段
- 支持按优先级、权重升序或降序排序
- 支持导入 `.xlsx` Excel 文件
- 数据保存在本机浏览器/桌面 WebView 的本地存储中

## Excel 导入格式

请将字段名放在第一行：

```text
考核项目 | 承担职责 | 交付标准 | 优先级 | 权重
```

优先级支持填写：`高`、`中`、`低`，也支持 `high`、`medium`、`low`。空白的考核项目行会被自动跳过。

## 开发运行

```bash
npm install
npm run dev
```

## 桌面端运行

确保已安装 Rust 环境后执行：

```bash
npm run tauri:dev
```

## 后续打包

```bash
npm run tauri:build
```

打包产物会生成在 `src-tauri/target/release/bundle` 目录下。
