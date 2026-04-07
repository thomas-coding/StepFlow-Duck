# StepFlow Duck

ChatGPT OAuth 批量注册自动化 Chrome 扩展。

**这次完全不用自己手动点了！！！** 点击 Auto，全程自动完成。

## 前提

- `163 / QQ` 模式：注册 [DuckDuckGo Email Protection](https://duckduckgo.com/email/)，获取 @duck.com 邮箱地址，转发目标设为 163 或 QQ 邮箱
- `Outlook` 模式：准备 Outlook 账号串，格式为 `邮箱----密码----client_id----refresh_token`
- Chrome 浏览器，开发者模式加载本扩展
- 提前登录好 CPA 管理面板和对应的邮箱
- `Outlook` 模式当前优先走 `login.live.com + outlook.office.com/api/v2.0` 收件，Graph 只做兜底；单次 Auto 仅支持 1 个 Outlook 账号

## 安装

1. 打开 `chrome://extensions/`，开启「开发者模式」
2. 点击「加载已解压的扩展程序」，选择本项目文件夹
3. 点击浏览器工具栏的扩展图标，打开侧边面板
4. 修改代码后，回到 `chrome://extensions/` 点击这个扩展的刷新按钮即可重新加载

## 本地调试辅助

- `python scripts/sidepanel_log_sink.py`
  将扩展内日志镜像写入仓库根目录的 `sidepanel-runtime.log`
- `python scripts/outlook_local_helper.py`
  在 `http://127.0.0.1:1458/outlook/poll` 提供本地 Outlook 轮询接口，扩展会优先使用它，避免部分 Outlook 账号在扩展上下文里直接换 token 时遇到的限制
- `node scripts/outlook-graph-probe.cjs`
  可用来单独验证某个 Outlook 串的 REST / Graph 能力，输入通过环境变量 `STEPFLOW_OUTLOOK_INPUT` 提供

## 代理面板

侧边面板内置了一个**手动代理**区域，用于联调和网络排查：

- `Apply`：将当前代理配置应用到当前 Chrome 配置文件
- `Browser Default`：清除扩展设置的代理覆盖，恢复浏览器默认网络设置
- `Check IP`：检测当前出口公网 IP，并显示 Cloudflare trace 的 `loc`

说明：

- 代理配置仍然是手动录入，但每次新的注册流程在 step 1 前都会自动准备一次运行时代理
- 对 `iproyal.com` 这类带 `_session-...` 的粘性代理，扩展会自动切换新 session，并在出口 IP 与上一轮重复时最多重试 4 次
- 代理密码只缓存到当前浏览器会话，不会持久化到 `chrome.storage.local`
- 如果你勾选 `Remember Pass`，代理密码会保存在本机的 `chrome.storage.local`，扩展 reload 后可自动恢复
- `localhost / 127.0.0.1 / [::1]` 默认绕过代理，避免影响 OAuth 回调
- 应用代理后，影响的是当前 Chrome 配置文件的浏览器流量，不只是插件自身请求

## 自动化步骤说明

在侧边面板填入 CPA 认证页面地址（格式插件内有提示），选择邮箱类型，设置运行次数，点击 Auto：

1. **获取 OAuth 链接** — 打开 CPA 认证页面，点击 CodeX OAuth 获取登录链接
2. **打开注册页** — 跳转 ChatGPT 官网，进行账号注册
3. **生成邮箱 / 读取 Outlook 配置 & 填写表单** — `163 / QQ` 模式会跳转 DuckDuckGo 生成随机邮箱；`Outlook` 模式直接使用 Outlook 地址注册
4. **获取注册验证码** — `163 / QQ` 模式在网页邮箱里轮询；`Outlook` 模式优先通过本地 helper 轮询，helper 不可用时再回退到 Outlook REST API，然后去 ChatGPT 页面回填
5. **完善资料** — 补充 ChatGPT 官网的姓名、生日等信息（这一步可能会跳 add-phone，**不用理会**）
6. **OAuth 登录** — 打开无痕浏览器，进入 OAuth 登录页，输入账号密码，触发验证码
7. **获取登录验证码** — 和步骤 4 一样，根据当前邮箱类型自动轮询验证码并回填
8. **完成 OAuth 授权** — 点击继续，等待页面跳转到 localhost（期间可能遇到 invalid workspace ID，会自动刷新，捕获一闪而过的 localhost。如果是其他错误，建议换个 IP 或邮箱试试）
9. **回填验证** — 把 localhost 地址回填到 CPA 的验证地址上，**这个号就验证成功，可以愉快的使用了**

## v2.0 新功能

- 账号支持单独复制邮箱、密码，也可以导出为 JSON
- 账号按时间倒序排列，最新的在最上面
- 步骤失败时自动暂停，支持**重试 / 跳过 / 停止**三种操作，5 分钟超时自动停止
- 手动模式下点击对应步骤按钮即可重试
- 全新图标设计

## 安全说明

- CPA 地址在面板中以密码框显示，不会明文泄露
- 每次注册自动生成随机强密码（14 位，含大小写 + 数字 + 符号）
- 所有状态存储在 `chrome.storage.session`，浏览器关闭即清除
- Outlook 账号串也只存放在 `chrome.storage.session`，不会写入 `chrome.storage.local`
- 代码中无硬编码的密码、IP 地址等敏感信息

## 开发文档

- AI 维护入口：`AGENT.md`
- 当前状态：`PROJECT_STATE.md`
- 稳定结构：`ARCHITECTURE.md`
- 分层知识库：`docs/knowledge/`

## 致谢

本项目受 [LINUX DO](https://linux.do/) 社区启发和支持。
