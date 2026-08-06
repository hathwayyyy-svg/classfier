# 渠道名称自动归类工具

一个 Streamlit 应用：上传 Excel，选择渠道名称列，自动新增“渠道归类（主体名）”列并下载结果。

## 本地运行

```bash
python3 -m pip install -r requirements.txt
streamlit run app.py
```

## 部署到 Streamlit Community Cloud

1. 将本目录上传到 GitHub 仓库。
2. 登录 [Streamlit Community Cloud](https://share.streamlit.io/)。
3. 选择 **Create app**，连接该 GitHub 仓库。
4. Main file path 填写 `app.py`，然后点击 **Deploy**。

部署后会获得可分享的 `https://…streamlit.app` 在线地址。

## 默认归类逻辑

- 去掉 `_Indirect Retailer`、`_BRA`、`_HSC`、`_CN` 等渠道后缀。
- 识别公司法定主体名，将后续分公司、营业部或门店名称归入主体。
- 可按连续相同字符数进行增强匹配。
- 新增列只写文本值，不添加颜色和样式。
