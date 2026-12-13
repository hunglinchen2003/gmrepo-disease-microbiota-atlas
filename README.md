# 🦠 腸道菌相大冒險 · GMrepo v3 疾病標誌菌卡通互動圖鑑

**Live Interactive Site (GitHub Pages)**: https://hunglinchen2003.github.io/gmrepo-disease-microbiota-atlas/

一個 **100% 獨立運作 (Standalone HTML + Vanilla JS)**、卡通漫畫風格的互動式網站，完整整理並視覺化 **GMrepo v3** 的人類疾病腸道菌相標誌物資料（`GMrepo_disease_marker_taxa.xlsx`）。不需任何外部後端或 CDN 圖表套件，下載 `index.html` 即可離線開啟瀏覽！

---

## 📊 資料集總覽 (GMrepo v3, Retrieved 2026-12-14)

- **159 種人類疾病**（涵蓋 8 大系統：神經精神 32、腫瘤癌症 24、代謝內分泌 22、腸胃消化 20、肝膽腎臟 20、免疫皮膚 20、感染疾病 12、心血管眼科 9）
- **333 項獨立臨床研究專案 (BioProjects)**（`16S`: 224 專案 · `mNGS`: 109 專案）
- **17,839 筆 LEfSe 標誌菌紀錄**（`9,278` 屬 Genus + `8,561` 種 Species；其中 `16,668` 筆為疾病 vs 健康、`1,171` 筆為疾病 vs 疾病）
- **1,315 種獨特標誌菌群**（`595` 個 Genus 條目、`920` 個 Species 條目）

---

## ✨ 網站五大互動功能

1. **🦠 疾病圖鑑 (Disease Explorer)**
   - 依 8 大系統分類、搜尋中英文病名或 MeSH ID、切換 Genus / Species 層級。
   - 每個疾病皆附有 **拔河比例條**、**雙向棒棒糖圖 (Diverging Lollipop)**、以及支援篩選與 **CSV 匯出** 的完整標誌菌列表。
2. **🦸 菌群英雄榜 & 任意菌株反查 (Microbe Hall of Fame)**
   - 卡通角色收集卡展示跨疾病一致下降的 **腸道守護神 (Gut Guardians ↓)**（如 *Fusicatenibacter*, *Lachnospira*, *Faecalibacterium*, *Roseburia*）與跨疾病一致上升的 **搗蛋菌團 (Troublemakers ↑)**（如 *Enterococcus*, *Thomasclavelia*, *Fusobacterium*, *Streptococcus*）。
   - 內建 **跨疾病菌群泡泡地圖** 與任意菌名反查檔案（附 NCBI Taxonomy 與 BioProject 連結）。
3. **🗺️ 跨疾病互動熱圖 (Pan-Disease Heatmap)**
   - 自由切換 Genus / Species、疾病系統分群與守護神／搗蛋菌視角，點擊格子即可鑽取細節。
4. **⚔️ 疾病對決競技場 (Disease vs Disease Arena)**
   - 完整收錄 **25 組疾病對疾病 (1,171 筆)** LEfSe 比較（包含 *潰瘍性結腸炎 vs 克隆氏症* 615 筆、*腸道息肉 vs 大腸直腸癌* 85 筆、*肝細胞癌 vs 膽管癌* 73 筆等），附雙向 `|LDA|` 對決圖與 CSV 下載。
5. **📊 測序分析 & 卡通菌相大挑戰 (Stats & Quiz)**
   - 視覺化呈現 `16S vs mNGS` 差異、跨研究重複度金字塔、Top 10 BioProjects，並內建 6 題根據真實 GMrepo 數據出題的互動小測驗！

---

## 🛠️ 重新建置 (Rebuild from Excel)

若更新 `GMrepo_disease_marker_taxa.xlsx`，只需執行：

```bash
uv run --with openpyxl python build_site.py
```

即可重新生成完整的獨立 `index.html`。
