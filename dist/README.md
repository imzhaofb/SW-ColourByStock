# dist — 预编译宏

`ColourByStock.swp` 是 SolidWorks 宏二进制，双击或在 `工具 → 宏 → 运行` 里选它即可执行，不用自己粘贴代码。

## 版本

| 项 | 值 |
|---|---|
| 文件大小 | 633,856 字节 |
| 对应源码 | 仓库根目录 `ColourByStock.bas`（v2.5） |
| 类型库引用 | SldWorks 2020 + SOLIDWORKS 2020 Constant + Commands + Utilities 2015 |
| 实测环境 | SolidWorks 2020（Revision 28.5.0.0078） |

与根目录源码**同版本**，可直接使用。

## 关于类型库引用

这个二进制内置的引用指向 **SolidWorks 2020**。在 2020 上可直接运行。

如果你的 SolidWorks 是别的版本，可能在 VBA 编辑器里报「找不到工程或库」。两个解决办法：

1. 用根目录的 `ColourByStock_LateBound.bas`（后期绑定版，不依赖任何类型库引用）自己编译一次
2. 在 VBA 编辑器里 `工具 → 引用`，取消勾选显示「丢失」的条目，改勾本机实际安装的版本

## 入口

| 入口 | 零件 | 装配体 | 说明 |
|---|---|---|---|
| `main` | ✅ | ✅ | 正式上色，自动按文档类型分流 |
| `previewOnly` | ✅ | ✅ | 只预览分组写日志，不改颜色 |
| `clearColours` | ✅ | ✅ | 零件清实体级，装配体清组件级 |
| `diagBodies` | ✅ | ❌ | 只针对零件文档 |

建议先跑 `previewOnly` 核对分组，再跑 `main`。
