# 门店督导关系导出工具

脚本 `export_location_relations.py` 用于调用接口并生成 `.xlsx` Excel 文件。

## 用法

```bash
python export_location_relations.py \
  --url 'https://dks360.dicos.com.cn/prod-api/sheet/store/locationList' \
  --header 'Authorization: Bearer <你的token>' \
  --output dks_location_relations.xlsx
```

如果在当前环境无法直连接口，也可以先把接口 JSON 响应保存为本地文件，再导出：

```bash
python export_location_relations.py --input-json locationList.json --output dks_location_relations.xlsx
```

## 参数

- `--header`: 自定义请求头，可重复。
- `--timeout`: 请求超时秒数，默认 30。
- `--output`: 输出文件路径，默认自动生成时间戳文件名。
- `--input-json`: 从本地 JSON 导入，跳过网络请求。
