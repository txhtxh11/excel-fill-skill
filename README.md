# excel-fill-skill — OpenClaw 预算报价/结算单自动填写技能

> 根据维修工单数据自动填写 Excel 模板：预算报价表、结算单、维修照片

## ✨ 功能

- 📝 自动填写三页 Excel：预算报价表、结算单、维修照片
- 🔧 支持可变行数的服务和配件数据
- 🖼️ 照片自动嵌入指定单元格
- ⚙️ 公司信息独立配置，一次设置全局复用

## 📦 安装

### 一键安装（推荐）

在 OpenClaw 聊天中发送：

> 请帮我安装 excel-fill-skill 技能：git clone https://github.com/txhtxh11/excel-fill-skill.git 到 skills 目录，然后 pip install openpyxl pillow

或手动执行：

```bash
# Mac / Linux
cd ~/.openclaw/workspace/skills
git clone https://github.com/txhtxh11/excel-fill-skill.git
pip install openpyxl pillow

# Windows (PowerShell)
cd $env:USERPROFILE\.openclaw\workspace\skills
git clone https://github.com/txhtxh11/excel-fill-skill.git
pip install openpyxl pillow
```

## 🚀 使用

```bash
python scripts/fill_excel.py 模板.xlsx 输出.xlsx --json data.json --photos 照片目录
```

JSON 数据格式：
```json
{
  "company": {"name": "XX修理厂", "tel": "0751-xxx"},
  "customer": {"name": "张三", "plate": "粤F12345"},
  "services": [{"name": "更换机油", "qty": 1, "price": 380}],
  "parts": [{"name": "机油滤清器", "qty": 1, "price": 80}]
}
```

## 📄 License

MIT
