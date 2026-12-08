# WorkBuddy Skills

个人 WorkBuddy 技能集合，共 7 个技能。每个子目录都是一个可直接安装到 WorkBuddy 的 skill（目录内包含 `SKILL.md`）。

## 技能列表

| 目录 | 技能名 | 说明 | 来源 |
|---|---|---|---|
| `weekly-report` | B2B2C 周报生成 | ERP 发货筛选 → 店铺订单核对 → 重复订单高亮 → 透视表 → 周报模板填充 | 自建 |
| `target-keyword-optimization` | Target+ 关键词优化 | 广告关键词导出标注、否词清单、跨尺寸 Listing 文案优化 | 自建 |
| `target-price-monitor` | Target 价格监控 | 通过 RedSky API 抓取 Target 前台价格、评星、评论数 | 自建 |
| `e-commerce-find-skills` | 电商技能搜索 | 通过 LinkFox 市场搜索并安装电商领域技能 | 自建 |
| `browser-use` | 浏览器自动化 (v2.0.7) | 导航、点击、截图、数据提取、多会话、云浏览器 | SkillHub 市场 |
| `minimax-xlsx` | Excel 文件处理 (v1.0.0) | 创建/读取/编辑/校验 xlsx，公式重算与专业格式 | SkillHub 市场 |
| `stealth-browser` | Stealth Browser (v1.0.0) | 四层反检测浏览器、持久登录会话、验证码处理 | SkillHub 市场 |

> 注：市场来源的 3 个技能保留了 `_skillhub_meta.json` / `workbuddy.json` 中的来源、版本和 skillId 信息，仅删除了指向本机的绝对路径。版权归原作者所有，此处仅作个人备份与分享。

## 安装方法

将任一子目录复制到 WorkBuddy 的用户级技能目录：

```bash
# Windows
cp -r <skill-folder> "C:/Users/<用户名>/.workbuddy/skills/"

# macOS / Linux
cp -r <skill-folder> ~/.workbuddy/skills/
```

重启 WorkBuddy 或刷新技能列表后即可使用。

## 安全说明

- 本仓库不含任何真实凭证、Cookie、登录会话或代理账号。
- `target-price-monitor` 中出现的 Target RedSky API key 是其前端公开值（来自商品页 `__CONFIG__`），不是私密凭证。
- `stealth-browser` 脚本中的验证码服务 / 代理凭证均从本机 `~/.clawdbot/secrets/` 读取，仓库内只有读取逻辑，没有实际密钥。
- 自建技能文档中提到的 `D:\运营\...` 仅为历史工作路径示例，可按自己的目录调整。

## 发布到 GitHub

1. 在 https://github.com/new 创建新仓库，例如 `workbuddy-skills`，选择 **Public**，**不要**勾选初始化 README / .gitignore（本地已有）。
2. 在本目录执行：

```bash
git remote add origin https://github.com/<你的GitHub用户名>/workbuddy-skills.git
git push -u origin main
```

Git for Windows 通常会弹出凭证窗口：用户名填 GitHub 账号，密码填 Personal Access Token（需要 `repo` 权限，在 GitHub → Settings → Developer settings → Personal access tokens 生成）。

如想修改提交者身份：

```bash
git config user.name "你的名字"
git config user.email "你的邮箱"
git commit --amend --reset-author --no-edit
git push -f origin main
```

## 目录结构

```
.
├── README.md
├── .gitignore
├── .gitattributes
├── weekly-report/
├── target-keyword-optimization/
├── target-price-monitor/
├── e-commerce-find-skills/
├── browser-use/
├── minimax-xlsx/
└── stealth-browser/
```
