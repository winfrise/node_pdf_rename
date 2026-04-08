#!/bin/bash

# 获取当前脚本所在的目录
cd "$(dirname "$0")"

# 打印当前路径，方便调试
echo "当前路径：$(pwd)"

# 执行 npm 脚本 (假设你的代码逻辑在 src/index.js 或 app.js)
# 请根据你实际的入口文件名修改下面的 src/index.js
node src/GenRenameMapExcel.js

# 防止窗口运行完立刻关闭，让你能看到报错信息
echo "--------------------------------"
echo "任务执行完毕。如果有报错请看上面。"
read -n 1 -s -r -p "按任意键关闭窗口..."