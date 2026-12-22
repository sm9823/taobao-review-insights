# 淘宝商品评论采集脚本使用说明

## 这个文件是干什么的

`taobao_reviews.py` 会连接本机已经登录淘宝的 Chrome 浏览器，打开你提供的商品详情页，点击“查看全部评价”，然后监听页面发出的评论接口，把评论保存成 CSV 和 JSON 文件。

脚本不会自己计算淘宝接口签名，也不会保存你的账号密码；它使用你手动登录后的 Chrome 登录态。

---

## 一、脚本目录在哪里

本脚本当前所在目录：

```text
C:\Users\夏紫轩\Desktop\Python\基于真实淘宝评论的不同品牌充电宝用户关注点对比分析 - 副本\爬取淘宝评论
```

运行脚本前，PowerShell 要先进入这个目录：

```powershell
cd "C:\Users\夏紫轩\Desktop\Python\基于真实淘宝评论的不同品牌充电宝用户关注点对比分析 - 副本\爬取淘宝评论"
```

进入目录后可以用下面的命令确认脚本存在：

```powershell
dir taobao_reviews.py
```

如果你以后把脚本复制到别的文件夹，就把上面的 `cd` 路径改成脚本实际所在的位置。

---

## 二、调试端口是什么

脚本通过 Chrome 的“远程调试端口”（CDP，Chrome DevTools Protocol）来控制浏览器。

脚本里写的是：

```python
CDP_URL = "http://127.0.0.1:9222"
```

含义：

- `127.0.0.1`：本机；
- `9222`：Chrome 远程调试端口；
- 脚本通过这个地址连接到已经打开的 Chrome，而不是重新启动一个浏览器。

### 为什么必须带调试端口启动 Chrome

普通双击打开的 Chrome 默认没有开启调试端口，脚本无法连接。需要关闭所有 Chrome，然后使用下面的命令重新启动：

```powershell
& "C:\Program Files\Google\Chrome\Application\chrome.exe" `
  --remote-debugging-port=9222 `
  --user-data-dir="C:\chrome-taobao" `
  --no-first-run
```

参数解释：

| 参数 | 作用 |
|---|---|
| `--remote-debugging-port=9222` | 开启 9222 调试端口，供脚本连接 |
| `--user-data-dir="C:\chrome-taobao"` | 使用独立 Chrome 配置目录，保存淘宝登录态，不和你日常使用的 Chrome 配置混在一起 |
| `--no-first-run` | 跳过首次启动引导 |

启动后的 Chrome 窗口里，手动登录淘宝账号一次即可。以后再用同一个 `C:\chrome-taobao` 目录启动，登录态一般会保留。

如果 Chrome 没安装在这个路径，可以在 PowerShell 里用下面的命令查找：

```powershell
Get-ChildItem "$env:ProgramFiles\Google\Chrome\Application\chrome.exe",
              "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe" -ErrorAction SilentlyContinue
```

---

## 三、确认调试端口已经开启

启动带调试端口的 Chrome 后，可以执行：

```powershell
(Invoke-RestMethod 'http://127.0.0.1:9222/json/version').Browser
```

如果返回类似：

```text
Chrome/159.0.8154.110
```

说明调试端口正常，脚本可以连接。

也可以检查 9222 端口：

```powershell
Test-NetConnection 127.0.0.1 -Port 9222
```

看到 `TcpTestSucceeded : True` 就表示端口已打开。

---

## 四、如何运行脚本

### 1. 安装依赖

本机已经安装过 Playwright，一般不需要重复安装。换电脑时执行：

```powershell
python -m pip install playwright
```

不需要运行 `playwright install`，因为脚本使用的是本机 Chrome。

### 2. 获取商品链接

在 Chrome 中打开淘宝或天猫商品详情页，复制地址栏中的链接，例如：

```text
https://item.taobao.com/item.htm?id=834565650681
https://detail.tmall.com/item.htm?id=834565650681
```

链接后面带有 `skuId` 等附加参数也可以直接使用。

### 3. 运行命令

```powershell
python .\taobao_reviews.py "https://item.taobao.com/item.htm?id=你的商品ID" --max-pages 30 --out 我的评论
```

说明：

- `"商品链接"`：必填，用双引号括起来，避免 `&` 被 PowerShell 当成命令分隔符；
- `--max-pages`：最多加载多少个评论响应页，每页大约 20 条；
- `--out`：输出文件名前缀，不需要写扩展名；
- `--per-page-wait`：每次滚动后等待接口响应的秒数，默认 6 秒，网络慢时可以调大，例如 `--per-page-wait 10`。

先小规模测试：

```powershell
python .\taobao_reviews.py "商品链接" --max-pages 2 --out 测试评论
```

成功后会生成：

```text
测试评论.csv
测试评论.json
```

两个文件默认保存在执行命令时所在的目录，也就是脚本目录。

---

## 五、运行成功的判断方法

终端会输出类似内容：

```text
打开商品页 …
点击‘查看全部评价’：成功
[接口#1] 返回 20 条，新增 20 条，累计 20 条，hasNext=True
评价滚动容器： {'cls': 'comments--ChxC7GEN beautify-scroll-bar', ...}
[接口#2] 返回 20 条，新增 20 条，累计 40 条，hasNext=True
—— 已加载第 2 个评论响应页 ——

已导出 40 条：测试评论.csv（UTF-8 BOM，Excel 打开不乱码）
完整 JSON：测试评论.json
```

出现“已导出 XX 条”就说明运行成功。

---

## 六、常见问题

### 1. 提示连不上 Chrome（9222）

需要确认：

- Chrome 是用带 `--remote-debugging-port=9222` 的命令启动的；
- 启动前其他 Chrome 窗口已经关闭；
- 执行 `(Invoke-RestMethod 'http://127.0.0.1:9222/json/version').Browser` 能返回版本号。

### 2. 点击“查看全部评价”失败

可能原因：

- 页面还没加载完，脚本会自动等待 15 秒；
- 页面被淘宝验证浮层挡住，需要在 Chrome 窗口里手动完成验证；
- 商品详情页结构有变化。

### 3. 提示检测到验证浮层

说明淘宝触发了风控验证。请在脚本控制的 Chrome 窗口里手动完成滑块或验证，脚本会最多等待 120 秒后继续。

建议不要频繁连续刷新商品页。

### 4. 滚动后没有新评论

可能已经加载到最后一页，或者评论接口短时间内没响应。脚本会连续尝试两次，仍无响应就结束并导出已有数据。

### 5. 直接双击 `taobao_reviews.py` 没反应

脚本需要商品链接参数，并且需要在终端里运行，不能只靠双击。请使用：

```powershell
cd "D:\夏紫轩\Documents\deepseek-harness\default-workspace"
python .\taobao_reviews.py "商品链接" --max-pages 5 --out 测试评论
```

---

## 七、输出字段说明

CSV 常用列：

| 列名 | 含义 |
|---|---|
| `rateId` | 评论唯一 ID |
| `rateDate` | 评论日期 |
| `rateContent` | 评论内容 |
| `skuInfo` | 购买规格 |
| `userNick` | 用户昵称（淘宝通常脱敏） |
| `userStar` | 用户等级 |
| `rateType` | 评论类型 |
| `sellerReply` | 商家回复 |
| `rateTags` | 评论标签 |
| `images` | 评论图片 |
| `appendContent` | 追评内容（如果接口提供） |
| `appendImages` | 追评图片（如果接口提供） |

JSON 文件保存完整记录，包括原始响应字段 `raw`，适合后续进一步处理。
