# USD / RMB Price Converter

一个本地运行的 USD/RMB 价格转换器，支持手动金额换算和 Excel `.xlsx` 批量转换。所有计算都在浏览器本地完成，不需要数据库、登录或业务后端。

## 功能

- 手动输入金额，支持 `USD -> RMB` 和 `RMB -> USD`
- 默认汇率 `6.6`，页面可手动修改
- 上传 `.xlsx` 文件后自动分析候选价格列
- 转换前显示候选列预览，可勾选或取消
- 支持同一个工作表中多个价格列
- 已经存在 `￥ / RMB / 人民币` 的列不会重复转换
- 在每个价格列右侧新增 `RMB Price / 人民币价格`
- RMB 结果默认四舍五入到个位数，并显示为 `￥xxx`
- 导出的表格会自动调整为适中列宽
- 空单元格保持为空
- 非纯数字价格会尽量提取数字部分，例如 `$1,299.50`

## Excel 识别能力

支持显式价格表头：

- `USD`
- `USD Price`
- `Price USD`
- `美金`
- `美金价格`
- `美元`
- `美元价格`
- `Price`
- `Unit price`
- `FOB`
- `报价`
- `价格`
- `单价`
- `Origional Screen`
- `Original Screen`
- `OEM Screen`
- `OEM`

也支持没有明确价格表头的报价表结构推断，例如：

```text
Model | Ram    | 价格数字
型号  | 配置   | 价格数字
```

程序会综合判断：

- 当前列是否大量是数字
- 当前列是否大量出现 `$` 并且能提取价格数字
- 是否不像内存容量列，例如 `64g`、`8+256g`
- 左侧是否有 `Model / Ram / Config / CPU / 型号 / 内存 / 配置`
- 是否属于报价表结构

未识别到价格列时会提示：

```text
未识别到美金价格列，请确认表格中是否包含 USD / 美金 / 美元 / Price 等字段，或价格列是否为纯数字报价列。
```

## 安装依赖

如果 PowerShell 直接运行 `npm` 被执行策略拦截，请使用 `npm.cmd`。

```bash
npm.cmd install
```

## 本地运行

最简单方式：

```text
双击 打开价格转换器.bat
```

这个脚本会打开：

```text
dist/index.html
```

不要直接打开项目根目录下的 `index.html`，它是 Vite 开发入口，直接用浏览器文件方式打开会是空白页。

开发模式：

```bash
npm.cmd run dev
```

构建后本地静态运行：

```bash
npm.cmd run build
node local-server.cjs 5188
```

访问：

```text
http://127.0.0.1:5188/
```

也可以双击：

```text
start-converter.bat
```

使用期间请保持启动窗口打开。

## 测试建议

1. 上传报价表 `.xlsx`
2. 检查页面显示的“候选价格列”
3. 取消不需要转换的列
4. 汇率保持 `6.6` 或手动修改
5. 点击“转换并下载”
6. 检查新 Excel 中每个被选价格列右侧是否新增 `RMB Price / 人民币价格`

## 构建网页版本

```bash
npm.cmd run build
```

构建产物会生成在：

```text
dist/
```

## 打包成 Windows 桌面软件

推荐后续用 Electron + electron-builder 包装当前 Vite 前端。

1. 安装桌面打包依赖：

```bash
npm.cmd install -D electron electron-builder
```

2. 新建 `electron/main.cjs`：

```js
const { app, BrowserWindow } = require("electron");
const path = require("path");

function createWindow() {
  const win = new BrowserWindow({
    width: 1100,
    height: 760,
    webPreferences: {
      contextIsolation: true,
      nodeIntegration: false,
    },
  });

  win.loadFile(path.join(__dirname, "../dist/index.html"));
}

app.whenReady().then(createWindow);

app.on("window-all-closed", () => {
  if (process.platform !== "darwin") app.quit();
});
```

3. 在 `package.json` 增加字段和脚本：

```json
{
  "main": "electron/main.cjs",
  "scripts": {
    "build": "tsc --noEmit && vite build",
    "desktop": "npm run build && electron-builder --win"
  },
  "build": {
    "appId": "com.company.usd-rmb-price-converter",
    "productName": "USD RMB Price Converter",
    "files": ["dist/**/*", "electron/**/*"]
  }
}
```

4. 执行打包：

```bash
npm.cmd run desktop
```

## 依赖安全说明

当前按需求使用 `xlsx` 处理 Excel。`npm audit` 会提示 `xlsx` 存在已知高危告警，且 npm 上目前没有官方修复版本。这个工具只在本地浏览器处理用户主动选择的文件，不上传服务器；如果后续需要处理来源不可信的大量 Excel 文件，可以考虑评估替换为其他 Excel 处理库。
