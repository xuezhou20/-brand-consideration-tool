# Brand Consideration Matrix Processor

## 部署到 Streamlit Community Cloud
1. 创建 GitHub 仓库，将 `app.py` 和 `requirements.txt` 上传到仓库根目录。
2. 打开 https://share.streamlit.io/ 并登录，点击 Create app。
3. 选择 GitHub 仓库、分支和入口文件 `app.py`，点击 Deploy。
4. 部署后获得可分享的 HTTPS 网页地址。

## 使用
上传品牌交叉矩阵 Excel，输入目标品牌（每行一个），点击生成并下载。
输出包括按 Total Consideration 降序排列的目标品牌组、每组其他品牌的交叉考虑度降序排名、Index（×100）和 Original Data。

## 重要事项
- 行代表被考虑品牌 B，列代表考虑品牌 A 的人群。
- Index = P(B|A) / P(B) × 100；数值保留精度，显示为整数。
- 排除目标品牌自身及 None of the above。
- 数据上传到托管应用服务器内存中处理。若涉及客户保密数据，应先核实公司的数据安全政策，必要时使用企业私有部署。
- 当前版本面向与示例相同结构的单个工作表，建议先用已知文件对照测试。
