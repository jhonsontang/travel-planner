# travel-planner

旅行行程的云端部分：OneDrive 上的 `travel/旅行计划.xlsx` 是唯一数据源，这个仓库负责：

- **出门提醒**（`.github/workflows/remind.yml`）：旅行期间每 10 分钟读一次 OneDrive 上的 Excel，用 SerpApi（Google 地图）算从上一站到下一站的路程，在建议出门时间前推送到手机 ntfy；每天早上推送当日行程和天气。平时每天跑一次，只把最新的 Excel 拉回 `plan/`。
- **Claude 修改行程**：Claude 改好 `plan/旅行计划.xlsx` 推送到仓库后，`upload.yml` 自动上传到 OneDrive。如果 OneDrive 上的文件在这期间被你改过，就不覆盖，而是把云端版本另存下来，等合并后再上传。
- 整个过程不需要 Mac 开机。

## 一次性设置

### 1. 在 Azure 建一个应用（只需要做一次，约 10 分钟）
1. 打开 https://portal.azure.com ，用你 OneDrive 的那个微软账号登录。如果提示没有目录或订阅，先在 https://azure.microsoft.com/free 注册免费账号（要用信用卡验证身份，免费额度内不扣费；这个应用本身不产生费用）。
2. 搜索并打开 **Microsoft Entra ID** → 左侧 **应用注册** → **新注册**：
   - 名称：`travel-planner`
   - 受支持的帐户类型：**仅个人 Microsoft 帐户**
   - 重定向 URI：留空
   - 点 **注册**
3. 在应用的「概述」页复制 **应用程序(客户端) ID**，发给 Claude。这个 ID 不是密码。
4. 左侧 **身份验证** → 拉到最下面「高级设置」→ **允许公共客户端流** 选 **是** → 保存。
5. （可选）**API 权限** → 添加权限 → Microsoft Graph → 委托的权限 → 勾选 `Files.ReadWrite` 和 `offline_access`。

### 2. 仓库 Secrets（Settings → Secrets and variables → Actions）
| 名称 | 说明 | 谁来填 |
|---|---|---|
| AZURE_CLIENT_ID | 上一步复制的客户端 ID | Claude |
| TOKEN_KEY | 加密微软刷新令牌用的随机口令 | Claude（随机生成，谁也不需要记住） |
| NTFY_TOPIC | ntfy 频道名 | Claude |
| SERPAPI_KEY | 可选；不填就用 OneDrive 上 配置.xlsx 里的 Key | 你 |

### 3. 登录 OneDrive（一次性）
Actions → 「OneDrive 登录」→ Run workflow。验证码会出现在运行日志里，同时推送到手机 ntfy。打开 https://microsoft.com/devicelogin 输入验证码，登录并同意授权。之后刷新令牌加密保存在 `state/token.enc`，每次使用都会自动续期。如果超过 90 天没有运行过，需要重新登录。

## 测试
Actions → 「出门提醒」→ Run workflow，在 now 里填一个行程当地时间（例如 `2027-05-11 14:40`），只打印、不推送。

## 新行程
在 `remind.yml` 里把第一行 cron 改成新行程的日期（UTC 时间，前后各多留一天）。Claude 改行程时会顺手改好。
