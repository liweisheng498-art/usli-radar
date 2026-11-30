# 美股流动性与风险雷达日报 · USLI Radar

- **线上访问（iPhone Safari 添加到主屏幕全屏运行）**：`https://liweisheng498-art.github.io/usli-radar/`
- **云端自动更新**：由 `.github/workflows/daily_usli.yml` 每天北京时间 `09:30` 自动在海外节点拉取 FRED / NYFed / Treasury DTS / Stooq / Yahoo 公开数据，重算 USLI 四支柱得分、更新近 1 年历史序列并发布网页。
- **免装新 App 手机每日推送（任选其一，在仓库 `Settings → Secrets and variables → Actions` 配置对应 Secret 即可）**：
  - **飞书卡片推送（推荐）**：Secret 名 `FEISHU_WEBHOOK` → 填飞书群自定义机器人的 Webhook 链接
  - **微信推送（PushPlus 免费）**：Secret 名 `PUSHPLUS_TOKEN` → 填 `pushplus.plus` 微信扫码获取的 Token
  - **企业微信推送**：Secret 名 `WECOM_WEBHOOK` → 填企业微信群机器人 Webhook 链接
  - **Bark 推送**：Secret 名 `BARK_URL` → 填 Bark 推送链接
- **随时手动刷新**：在 GitHub 仓库的 `Actions → Daily USLI Liquidity & Risk Radar → Run workflow` 点一下即可立即重跑并触发推送。
