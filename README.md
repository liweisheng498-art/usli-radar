# 美股流动性与风险雷达日报 · USLI Radar

- **线上访问（iPhone Safari 添加到主屏幕全屏运行）**：`https://liweisheng498-art.github.io/usli-radar/`
- **云端自动更新**：由 `.github/workflows/daily_usli.yml` 每天北京时间 `09:30` 自动在海外节点拉取 FRED / NYFed / Treasury DTS / Stooq / Yahoo 公开数据，重算 USLI 四支柱得分、更新近 1 年历史序列并发布网页。
- **iPhone Bark 每日推送**：在仓库 `Settings → Secrets and variables → Actions → New repository secret` 中添加：
  - Name: `BARK_URL`
  - Secret: 你在 iPhone **Bark** App 复制的专属推送链接（例如 `https://api.day.app/你的Key`）
- **随时手动刷新**：在 GitHub 仓库的 `Actions → Daily USLI Liquidity & Risk Radar → Run workflow` 点一下即可立即重跑并触发推送。
