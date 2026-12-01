# MPACC 论文：熵权-TOPSIS 全库选指标与多维可视化工作台

本工作台服务于 MPACC 毕业论文《双碳目标下能源企业新质生产力投入与碳排放权交易收益的研究——基于熵权-TOPSIS法的案例分析》，支持全库 504 项指标实时检索、勾选即入模、一键剔除、多级维度自由配置以及 MPACC 财务绩效闭环协同验证。

## 🚀 本地运行
```bash
pip install -r requirements.txt
streamlit run app.py
```

## ☁️ 如何推送到 GitHub 并免费部署到云端（供导师在线访问）

1. **在 GitHub 新建仓库**（如 `mpacc-entropy-topsis`）。
2. **在本文件夹 (`04_熵权TOPSIS工作台与成果`) 打开终端执行推送**：
   ```bash
   git init
   git add .
   git commit -m "Initial commit: MPACC Entropy-TOPSIS Workbench"
   git branch -M main
   git remote add origin https://github.com/<你的用户名>/mpacc-entropy-topsis.git
   git push -u origin main
   ```
3. **部署到 Streamlit Community Cloud（完全免费）**：
   - 打开 [https://share.streamlit.io/](https://share.streamlit.io/) 并用 GitHub 账号登录；
   - 点击 **New app**，选择仓库 `mpacc-entropy-topsis`，Branch 填 `main`，Main file path 填 `app.py`；
   - 点击 **Deploy!**，等待约 1~2 分钟即可获得一个公开网址，直接发给导师即可在线交互查看所有指标、权重与图表！
