# C419E_unique_parts_vs_C219B_C41A8
C419E_unique_parts_vs_C219B_C41A8
# C419E vs C219B/C41A8 差異比對小工具

## 使用方式

```bash
python c419e_diff_tool.py \
  --file1 "/mnt/data/C419E_Geo_Diversity_Template_1030.xlsm" \
  --file2 "/mnt/data/C219B MP_Multi-source_Geo_Diversity_Template_01202025 2.xlsx" \
  --file3 "/mnt/data/Confidential_C41A8 Multi-source_Geo_Diversity_Wiwynn 250424 3.xlsx" \
  --out   "/mnt/data/C419E_unique_parts_vs_C219B_C41A8_custom.xlsx"
```

- 會自動偵測每個工作表的表頭列（掃描前 40 列），找出像「PN/料號/Part Number」等欄位。
- 正規化 PN（去空白、轉大寫），跨 sheet 去重，再做差集。
- 輸出 Excel 包含：三檔的展開結果、Summary、Only_in_File1 差異清單。
