#!/usr/bin/env python3
"""
Build standalone cartoon-style interactive HTML/JS website from GMrepo_disease_marker_taxa.xlsx.
Output: index.html (100% self-contained, zero external JS/CSS library dependencies).
"""

import collections
import json
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parent
XLSX_PATH = ROOT / "GMrepo_disease_marker_taxa.xlsx"
OUT_HTML = ROOT / "index.html"

CATEGORY_RULES = [
    ("Cancer", ["Neoplasm", "Carcinoma", "Adenoma", "Glioma", "Meningioma", "Lymphoma", "Leukemia", "Neuroblastoma", "Cholangiocarcinoma", "Metaplasia", "Polyps", "Peutz-Jeghers"]),
    ("GI", ["Crohn", "Colitis", "Bowel", "Gastro", "Diarrhea", "Celiac", "Appendicitis", "Esophag", "Enterocolitis", "Flatulence", "Digestive", "Helicobacter", "Clostridium", "Campylobacter", "Rotavirus", "Amebiasis", "Caliciviridae"]),
    ("HepaticRenal", ["Liver", "Hepatitis", "Cholestasis", "Biliary", "Gallstones", "Cholelithiasis", "Kidney", "Renal", "Glomerulonephritis", "Nephrotic", "Hepatolenticular", "Alcoholism"]),
    ("Metabolic", ["Diabetes", "Obesity", "Overweight", "Metabolic", "Prediabetic", "Hypercholesterolemia", "Cushing", "Polycystic Ovary", "Graves", "Hashimoto", "Osteoporosis", "Menopause", "Dwarfism", "Growth", "Premenstrual", "Endometriosis", "Low Birth Weight"]),
    ("NeuroPsych", ["Parkinson", "Alzheimer", "Autism", "Autistic", "Depress", "Schizo", "Psychotic", "Multiple Sclerosis", "Neuromyelitis", "Multiple System Atrophy", "Amyotrophic", "Myasthenia", "Epilepsy", "Narcolepsy", "Encephalitis", "Nervous System", "Mental", "Spinal Cord", "Anorexia", "Feeding", "Tic ", "Rett", "Delirium", "Moyamoya", "Fibromyalgia", "Fatigue Syndrome"]),
    ("ImmuneSkin", ["Arthritis", "Lupus", "Psoriasis", "Spondyl", "Behcet", "IgA Deficiency", "Immunoglobulin", "Scleroderma", "Purpura", "Alopecia", "Acne", "Dermatitis", "Eczema", "Hidradenitis", "Rhinitis", "Asthma", "Mucocutaneous", "Cystic Fibrosis"]),
    ("CardioEye", ["Hypertension", "Prehypertension", "Coronary", "Atrial Fibrillation", "Hemangioma", "Macular", "Retinopathy", "Retinal", "Chorioretinopathy"]),
    ("Infectious", ["COVID-19", "HIV", "Tuberculosis", "Malaria", "Sepsis", "Schistosomiasis", "Respiratory Syncytial", "Hand, Foot", "Mastitis"]),
]

ZH_NAMES = {
    "Colorectal Neoplasms": "大腸直腸癌",
    "Crohn Disease": "克隆氏症",
    "Colitis, Ulcerative": "潰瘍性結腸炎",
    "Diabetes Mellitus, Type 2": "第二型糖尿病",
    "Autism Spectrum Disorder": "自閉症類群障礙",
    "Parkinson Disease": "巴金森氏症",
    "COVID-19": "新冠肺炎 (COVID-19)",
    "Renal Insufficiency, Chronic": "慢性腎功能不全",
    "Obesity": "肥胖症",
    "HIV Infections": "HIV 感染",
    "Multiple Sclerosis": "多發性硬化症",
    "Non-alcoholic Fatty Liver Disease": "非酒精性脂肪肝",
    "Irritable Bowel Syndrome": "大腸激躁症 (IBS)",
    "Inflammatory Bowel Diseases": "發炎性腸道疾病 (IBD)",
    "Arthritis, Rheumatoid": "類風濕性關節炎",
    "Diabetes Mellitus, Type 1": "第一型糖尿病",
    "Kidney Failure, Chronic": "慢性腎衰竭",
    "Liver Cirrhosis": "肝硬化",
    "Fatigue Syndrome, Chronic": "慢性疲勞症候群",
    "Alzheimer Disease": "阿茲海默症",
    "Adenoma": "腺瘤",
    "Psoriasis": "乾癬 (銀屑病)",
    "Arthritis, Juvenile": "幼年型關節炎",
    "Depressive Disorder, Major": "重度憂鬱症",
    "Clostridium Infections": "梭狀芽孢桿菌感染",
    "Myasthenia Gravis": "重症肌無力",
    "Lupus Erythematosus, Systemic": "全身性紅斑狼瘡",
    "Prostatic Neoplasms": "攝護腺癌",
    "Diabetes, Gestational": "妊娠糖尿病",
    "Diarrhea": "腹瀉",
    "Asthma": "氣喘",
    "Neuromyelitis Optica": "視神經脊髓炎",
    "Multiple System Atrophy": "多發性系統萎縮症",
    "Neuroblastoma": "神經母細胞瘤",
    "IgA Deficiency": "IgA 缺乏症",
    "Gastrointestinal Diseases": "胃腸道疾病",
    "Hand, Foot and Mouth Disease": "手足口病",
    "Lung Neoplasms": "肺癌",
    "Macular Degeneration": "黃斑部病變",
    "Spinal Cord Injuries": "脊髓損傷",
    "Spondylitis, Ankylosing": "僵直性脊椎炎",
    "Tuberculosis": "結核病",
    "Rhinitis, Allergic": "過敏性鼻炎",
    "Purpura, Thrombocytopenic, Idiopathic": "特發性血小板減少紫斑症",
    "Osteoporosis, Postmenopausal": "停經後骨質疏鬆",
    "Peutz-Jeghers Syndrome": "黑斑息肉症候群",
    "Polycystic Ovary Syndrome": "多囊性卵巢症候群",
    "Fibromyalgia": "纖維肌痛症",
    "Cholestasis": "膽汁鬱積",
    "Atrial Fibrillation": "心房顫動",
    "Anorexia Nervosa": "神經性厭食症",
    "Celiac Disease": "乳糜瀉",
    "Carcinoma, Hepatocellular": "肝細胞癌 (HCC)",
    "Breast Neoplasms": "乳癌",
    "Autistic Disorder": "自閉症",
    "Hepatitis C": "C 型肝炎",
    "Hypertension": "高血壓",
    "Infant, Low Birth Weight": "低出生體重嬰兒",
    "Diabetic Retinopathy": "糖尿病視網膜病變",
    "Cystic Fibrosis": "囊性纖維化",
    "Diabetes Mellitus": "糖尿病",
    "Coronary Disease": "冠狀動脈疾病",
    "Dwarfism": "侏儒症",
    "Cholangiocarcinoma": "膽管癌",
    "Central Serous Chorioretinopathy": "中心性漿液性脈絡膜視網膜病變",
    "Carcinoma, Renal Cell": "腎細胞癌",
    "Carcinoma": "上皮癌",
    "Caliciviridae Infections": "杯狀病毒感染",
    "Campylobacter Infections": "曲狀桿菌感染",
    "Brain Neoplasms": "腦瘤",
    "Biliary Atresia": "膽道閉鎖",
    "Autoimmune Diseases of the Nervous System": "神經系統自體免疫疾病",
    "Behcet Syndrome": "貝西氏症",
    "Amebiasis": "阿米巴症",
    "Alopecia Areata": "圓禿",
    "Acne Vulgaris": "尋常性痤瘡",
    "Anti-N-Methyl-D-Aspartate Receptor Encephalitis": "抗 NMDA 受體腦炎",
    "Appendicitis": "闌尾炎",
    "Arthritis, Reactive": "反應性關節炎",
    "Amyotrophic Lateral Sclerosis": "漸凍人症 (ALS)",
    "Anorexia": "厭食症",
    "Fatty Liver, Alcoholic": "酒精性脂肪肝",
    "Esophagitis": "食道炎",
    "Endometriosis": "子宮內膜異位症",
    "Enterocolitis, Necrotizing": "壞死性腸炎",
    "Esophageal Neoplasms": "食道癌",
    "Epilepsy": "癲癇",
    "Dermatitis, Atopic": "異位性皮膚炎",
    "Depression, Postpartum": "產後憂鬱症",
    "Cushing Syndrome": "庫欣氏症候群",
    "Depression": "憂鬱症",
    "Colorectal Neoplasms, Hereditary Nonpolyposis": "遺傳性非息肉大腸癌",
    "Cholelithiasis": "膽結石",
    "Coronary Artery Disease": "冠狀動脈心臟病",
    "Digestive System Diseases": "消化系統疾病",
    "Immunoglobulin G4-Related Disease": "IgG4 相關疾病",
    "Hepatolenticular Degeneration": "威爾森氏症",
    "Hidradenitis Suppurativa": "化膿性汗腺炎",
    "Hypercholesterolemia": "高膽固醇血症",
    "Hepatitis, Viral, Human": "人類病毒性肝炎",
    "Hepatitis B virus": "B 型肝炎病毒感染",
    "Hepatitis B, Chronic": "慢性 B 型肝炎",
    "Hepatitis, Autoimmune": "自體免疫性肝炎",
    "Helicobacter Infections": "幽門螺旋桿菌感染",
    "Hemangioma, Cavernous": "海綿狀血管瘤",
    "Hashimoto Disease": "橋本氏甲狀腺炎",
    "Hematologic Neoplasms": "血液腫瘤",
    "Growth Hormone-Secreting Pituitary Adenoma": "生長激素腦垂體腺瘤",
    "Growth Disorders": "生長障礙",
    "HIV": "HIV",
    "HIV-1": "HIV-1 感染",
    "Feeding and Eating Disorders": "餵食與飲食障礙",
    "Flatulence": "脹氣",
    "Gastroesophageal Reflux": "胃食道逆流",
    "Gallstones": "膽囊結石",
    "Graves Ophthalmopathy": "葛瑞夫茲氏眼病變",
    "Graves Disease": "葛瑞夫茲氏病",
    "Glioma": "神經膠質瘤",
    "Glomerulonephritis, IGA": "IgA 腎病變",
    "Eczema": "濕疹",
    "Emergence Delirium": "麻醉甦醒譫妄",
    "Malaria": "瘧疾",
    "Lymphoma, Large B-Cell, Diffuse": "瀰漫大 B 細胞淋巴瘤",
    "Meningioma": "腦膜瘤",
    "Mastitis": "乳腺炎",
    "Liver Cirrhosis, Alcoholic": "酒精性肝硬化",
    "Kidney Calculi": "腎結石",
    "Nephrotic Syndrome": "腎病症候群",
    "Narcolepsy": "猝睡症",
    "Nervous System Diseases": "神經系統疾病",
    "Mental Disorders": "精神障礙",
    "Metaplasia": "腸上皮化生",
    "Metabolic Syndrome": "代謝症候群",
    "Mucocutaneous Lymph Node Syndrome": "川崎氏症",
    "Moyamoya Disease": "毛毛樣腦血管病",
    "Menopause": "更年期",
    "Leukemia, Myeloid, Acute": "急性骨髓性白血病",
    "Intestinal Polyps": "腸道息肉",
    "Liver Diseases, Alcoholic": "酒精性肝病",
    "Prediabetic State": "糖尿病前期",
    "Osteoporosis": "骨質疏鬆症",
    "Overweight": "過重",
    "Pancreatic Neoplasms": "胰臟癌",
    "Respiratory Syncytial Virus Infections": "呼吸道融合病毒感染",
    "Psychotic Disorders": "精神病性障礙",
    "Premenstrual Syndrome": "經前症候群",
    "Prehypertension": "高血壓前期",
    "Schistosomiasis haematobia": "埃及血吸蟲病",
    "Retinal Artery Occlusion": "視網膜動脈阻塞",
    "Rett Syndrome": "雷特氏症",
    "Rotavirus Infections": "輪狀病毒感染",
    "Scleroderma, Systemic": "全身性硬皮症",
    "Schizophrenia": "思覺失調症",
    "Schistosomiasis japonica": "日本血吸蟲病",
    "Sepsis": "敗血症",
    "Spondylarthritis": "脊椎關節炎",
    "Thyroid Neoplasms": "甲狀腺癌",
    "Tic Disorders": "抽動症",
    "Tuberculosis, Gastrointestinal": "腸胃道結核",
    "Alcoholism": "酒精成癮症",
    "Hepatitis, Alcoholic": "酒精性肝炎",
}


def classify_disease(name: str) -> str:
    low = name.lower()
    for cat, kws in CATEGORY_RULES:
        for kw in kws:
            if kw.lower() in low:
                return cat
    return "Other"


def extract_dataset():
    wb = openpyxl.load_workbook(XLSX_PATH, read_only=True, data_only=True)

    # 1. Disease_summary
    ws_d = wb["Disease_summary"]
    d_rows = list(ws_d.iter_rows(values_only=True))[1:]
    diseases = []
    dis_idx = {}
    for i, r in enumerate(d_rows):
        name = str(r[0])
        dis_idx[name] = i
        diseases.append([
            name,
            str(r[1] or ""),
            ZH_NAMES.get(name, ""),
            classify_disease(name),
            int(r[2] or 0),
            int(r[3] or 0),
            int(r[4] or 0),
            int(r[5] or 0),
            int(r[6] or 0),
            int(r[7] or 0),
            int(r[8] or 0),
        ])

    # 2. Genus_vs_Health & Species_vs_Health
    def pack_vh(sheet_name: str):
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))[1:]
        taxa_list = []
        taxa_map = {}
        proj_list = []
        proj_map = {}
        seq_map = {"16S": 1, "mNGS": 2, "16S, mNGS": 3}
        packed = []
        for r in rows:
            dis, mesh, tax, ncbi, sup, sdn, tot, net, direc, lu, ld, seq, projs = r
            di = dis_idx[str(dis)]
            key = (str(tax), int(ncbi or 0))
            if key not in taxa_map:
                taxa_map[key] = len(taxa_list)
                taxa_list.append([str(tax), int(ncbi or 0)])
            ti = taxa_map[key]
            pids = []
            for p in str(projs or "").split(","):
                p = p.strip()
                if not p:
                    continue
                if p not in proj_map:
                    proj_map[p] = len(proj_list)
                    proj_list.append(p)
                pids.append(proj_map[p])
            lu_v = round(float(lu), 2) if lu is not None else None
            ld_v = round(float(ld), 2) if ld is not None else None
            packed.append([
                di, ti, int(sup or 0), int(sdn or 0),
                lu_v, ld_v, seq_map.get(str(seq), 0), pids
            ])
        return taxa_list, proj_list, packed

    g_taxa, g_projs, g_rows = pack_vh("Genus_vs_Health")
    s_taxa, s_projs, s_rows = pack_vh("Species_vs_Health")

    # 3. Disease_vs_Disease
    ws_dd = wb["Disease_vs_Disease"]
    dd_raw = list(ws_dd.iter_rows(values_only=True))[1:]
    dd_packed = []
    for r in dd_raw:
        rank, ncbi, tax, proj, seq, m1, p1, m2, p2, enr, lda, pval = r
        p1_s, p2_s, enr_s = str(p1), str(p2), str(enr)
        assert enr_s in (p1_s, p2_s), f"Unexpected enriched group: {enr_s} vs {p1_s}, {p2_s}"
        dd_packed.append([
            0 if rank == "genus" else 1,
            str(tax),
            int(ncbi or 0),
            str(proj),
            1 if seq == "16S" else 2,
            p1_s,
            p2_s,
            1 if enr_s == p1_s else 2,
            round(float(lda), 2),
            float(f"{float(pval):.2e}"),
        ])

    # 4. All_records aggregate stats
    ws_all = wb["All_records"]
    all_rows = list(ws_all.iter_rows(values_only=True))[1:]
    seq_counts = collections.Counter()
    rank_seq = collections.Counter()
    proj_counts = collections.Counter()
    proj_seq = {}
    unique_taxa_names = set()
    for r in all_rows:
        rank, ncbi, tax, proj, seq = r[0], r[1], r[2], r[3], r[4]
        seq_counts[str(seq)] += 1
        rank_seq[(str(rank), str(seq))] += 1
        proj_counts[str(proj)] += 1
        proj_seq[str(proj)] = str(seq)
        unique_taxa_names.add(str(tax))

    # Replication histogram for Genus & Species vs Health
    def rep_hist(rows):
        buckets = {"1": 0, "2": 0, "3-4": 0, "5+": 0}
        for r in rows:
            tot = r[2] + r[3]
            if tot == 1:
                buckets["1"] += 1
            elif tot == 2:
                buckets["2"] += 1
            elif tot <= 4:
                buckets["3-4"] += 1
            else:
                buckets["5+"] += 1
        return buckets

    meta = {
        "source": "GMrepo v3 (https://gmrepo.humangut.info)",
        "retrieved": "2026-12-14",
        "totalRecords": len(all_rows),
        "genusRecords": sum(1 for r in all_rows if r[0] == "genus"),
        "speciesRecords": sum(1 for r in all_rows if r[0] == "species"),
        "vsHealthRecords": sum(1 for r in all_rows if r[6] == "Health"),
        "vsDiseaseRecords": len(dd_packed),
        "totalProjects": len(proj_counts),
        "totalDiseases": len(diseases),
        "uniqueTaxa": len(unique_taxa_names),
        "seqCounts": {"16S": seq_counts["16S"], "mNGS": seq_counts["mNGS"]},
        "rankSeq": {
            "genus_16S": rank_seq[("genus", "16S")],
            "genus_mNGS": rank_seq[("genus", "mNGS")],
            "species_16S": rank_seq[("species", "16S")],
            "species_mNGS": rank_seq[("species", "mNGS")],
        },
        "projSeq": {
            "16S": sum(1 for s in proj_seq.values() if s == "16S"),
            "mNGS": sum(1 for s in proj_seq.values() if s == "mNGS"),
        },
        "topProjects": [[p, c, proj_seq[p]] for p, c in proj_counts.most_common(12)],
        "repGenus": rep_hist(g_rows),
        "repSpecies": rep_hist(s_rows),
        "zhExtra": {"Alcoholism": "酒精成癮症", "Hepatitis, Alcoholic": "酒精性肝炎"},
    }

    return {
        "meta": meta,
        "diseases": diseases,
        "gTaxa": g_taxa,
        "gProjs": g_projs,
        "gRows": g_rows,
        "sTaxa": s_taxa,
        "sProjs": s_projs,
        "sRows": s_rows,
        "dd": dd_packed,
    }


HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="zh-Hant">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>腸道菌相大冒險 · GMrepo 疾病標誌菌卡通互動圖鑑</title>
<link rel="preconnect" href="https://fonts.googleapis.com" />
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
<link href="https://fonts.googleapis.com/css2?family=Fredoka:wght@500;600;700&family=Noto+Sans+TC:wght@400;500;700;900&display=swap" rel="stylesheet" />
<style>
:root {
  --ink: #1e293b;
  --bg: #fffdf2;
  --paper: #ffffff;
  --cream: #fef9e7;
  --dot: #efe5c5;
  --mint: #10b981;
  --mint-light: #a7f3d0;
  --mint-soft: #ecfdf5;
  --coral: #ff5a5f;
  --coral-light: #fecdd3;
  --coral-soft: #fff1f2;
  --amber: #f59e0b;
  --amber-light: #fde68a;
  --amber-soft: #fffbeb;
  --sky: #38bdf8;
  --sky-soft: #e0f2fe;
  --purple: #a78bfa;
  --purple-soft: #ede9fe;
  --yellow: #fde047;
  --shadow: 5px 5px 0 var(--ink);
  --shadow-sm: 3px 3px 0 var(--ink);
  --shadow-lg: 7px 7px 0 var(--ink);
  --radius: 22px;
  --radius-sm: 14px;
  --font: 'Fredoka', 'Noto Sans TC', 'Segoe UI Rounded', 'Microsoft JhengHei', sans-serif;
}

* { box-sizing: border-box; }
html { scroll-behavior: smooth; }
body {
  margin: 0;
  font-family: var(--font);
  color: var(--ink);
  background-color: var(--bg);
  background-image: radial-gradient(var(--dot) 2px, transparent 2px);
  background-size: 26px 26px;
  line-height: 1.55;
  overflow-x: hidden;
}

a { color: #0284c7; font-weight: 700; text-decoration: none; }
a:hover { text-decoration: underline; }

/* Cartoon Utilities */
.comic-card {
  background: var(--paper);
  border: 3px solid var(--ink);
  border-radius: var(--radius);
  box-shadow: var(--shadow);
  padding: 20px;
}
.comic-card.cream { background: var(--cream); }
.comic-card.mint { background: var(--mint-soft); }
.comic-card.coral { background: var(--coral-soft); }
.comic-card.sky { background: var(--sky-soft); }
.comic-card.amber { background: var(--amber-soft); }

.comic-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 6px;
  font-family: var(--font);
  font-weight: 700;
  font-size: 0.92rem;
  color: var(--ink);
  background: var(--paper);
  border: 3px solid var(--ink);
  border-radius: 999px;
  padding: 8px 16px;
  cursor: pointer;
  box-shadow: var(--shadow-sm);
  transition: transform 0.12s ease, box-shadow 0.12s ease, background 0.12s ease;
  user-select: none;
}
.comic-btn:hover { transform: translate(-2px, -2px); box-shadow: 5px 5px 0 var(--ink); }
.comic-btn:active { transform: translate(2px, 2px); box-shadow: 1px 1px 0 var(--ink); }
.comic-btn.active, .comic-btn.primary { background: var(--yellow); }
.comic-btn.mint { background: var(--mint-light); }
.comic-btn.coral { background: var(--coral-light); }
.comic-btn.sky { background: var(--sky-soft); }
.comic-btn.purple { background: var(--purple-soft); }
.comic-btn.sm { padding: 5px 12px; font-size: 0.82rem; border-width: 2.5px; box-shadow: 2px 2px 0 var(--ink); }

.badge {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  padding: 2px 10px;
  border-radius: 999px;
  border: 2px solid var(--ink);
  font-size: 0.78rem;
  font-weight: 700;
  background: #fff;
  white-space: nowrap;
}
.badge.up { background: var(--coral-light); color: #9f1239; }
.badge.dn { background: var(--mint-light); color: #065f46; }
.badge.mix { background: var(--amber-light); color: #92400e; }
.badge.seq16s { background: #dbeafe; color: #1e40af; }
.badge.seqmngs { background: #ede9fe; color: #5b21b6; }
.badge.seqboth { background: #fef08a; color: #854d0e; }

.input-comic, .select-comic {
  font-family: var(--font);
  font-size: 0.95rem;
  font-weight: 600;
  color: var(--ink);
  background: #fff;
  border: 3px solid var(--ink);
  border-radius: 14px;
  padding: 9px 14px;
  box-shadow: var(--shadow-sm);
  outline: none;
}
.input-comic:focus, .select-comic:focus {
  background: #fefce8;
  box-shadow: 4px 4px 0 #0284c7;
}

/* Header & Topbar */
.topbar {
  position: sticky;
  top: 0;
  z-index: 60;
  background: rgba(255, 253, 242, 0.94);
  backdrop-filter: blur(8px);
  border-bottom: 3.5px solid var(--ink);
  padding: 10px 18px;
}
.topbar-inner {
  max-width: 1320px;
  margin: 0 auto;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  flex-wrap: wrap;
}
.brand {
  display: flex;
  align-items: center;
  gap: 10px;
  font-weight: 900;
  font-size: 1.15rem;
  cursor: pointer;
}
.brand-logo {
  width: 42px;
  height: 42px;
  border-radius: 14px;
  border: 3px solid var(--ink);
  background: var(--mint-light);
  box-shadow: 3px 3px 0 var(--ink);
  display: grid;
  place-items: center;
}
.nav-tabs {
  display: flex;
  gap: 8px;
  flex-wrap: wrap;
}
.nav-tab {
  font-family: var(--font);
  font-weight: 700;
  font-size: 0.9rem;
  padding: 8px 14px;
  border-radius: 14px;
  border: 3px solid var(--ink);
  background: #fff;
  cursor: pointer;
  box-shadow: 3px 3px 0 var(--ink);
  transition: all 0.12s;
  display: inline-flex;
  align-items: center;
  gap: 6px;
}
.nav-tab:hover { transform: translate(-1px, -2px); box-shadow: 4px 5px 0 var(--ink); }
.nav-tab.active { background: var(--yellow); transform: translate(1px, 1px); box-shadow: 2px 2px 0 var(--ink); }

.container {
  max-width: 1320px;
  margin: 0 auto;
  padding: 22px 18px 60px;
}

/* Hero Section */
.hero {
  background: linear-gradient(135deg, #fef9c3 0%, #e0f2fe 52%, #d1fae5 100%);
  border: 3.5px solid var(--ink);
  border-radius: 28px;
  box-shadow: var(--shadow-lg);
  padding: 26px 28px;
  display: grid;
  grid-template-columns: 1.25fr 1fr;
  gap: 24px;
  align-items: center;
  position: relative;
  overflow: hidden;
  margin-bottom: 24px;
}
.hero-tag {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  background: #fff;
  border: 2.5px solid var(--ink);
  border-radius: 999px;
  padding: 4px 14px;
  font-size: 0.82rem;
  font-weight: 800;
  box-shadow: 3px 3px 0 var(--ink);
  margin-bottom: 12px;
}
.hero h1 {
  margin: 0 0 10px;
  font-size: clamp(1.75rem, 3.2vw, 2.55rem);
  line-height: 1.18;
  font-weight: 900;
  letter-spacing: -0.01em;
}
.hero h1 .hl-mint {
  background: var(--mint-light);
  padding: 0 8px;
  border-radius: 10px;
  border: 2.5px solid var(--ink);
  display: inline-block;
}
.hero h1 .hl-coral {
  background: var(--coral-light);
  padding: 0 8px;
  border-radius: 10px;
  border: 2.5px solid var(--ink);
  display: inline-block;
}
.hero-desc {
  margin: 0 0 16px;
  font-size: 0.98rem;
  color: #334155;
  font-weight: 500;
}
.hero-actions { display: flex; flex-wrap: wrap; gap: 10px; }

/* Cartoon Gut Village Stage */
.gut-stage {
  background: linear-gradient(180deg, #ffe4e6 0%, #fecdd3 55%, #fed7aa 100%);
  border: 3.5px solid var(--ink);
  border-radius: 36px;
  box-shadow: inset 0 -10px 0 rgba(251, 113, 133, 0.25), 5px 5px 0 var(--ink);
  padding: 16px;
  position: relative;
  min-height: 255px;
  display: flex;
  flex-direction: column;
  justify-content: space-between;
}
.stage-title {
  font-size: 0.8rem;
  font-weight: 800;
  background: #fff;
  border: 2px solid var(--ink);
  border-radius: 999px;
  padding: 3px 12px;
  align-self: flex-start;
  box-shadow: 2px 2px 0 var(--ink);
}
.mascot-row {
  display: flex;
  justify-content: space-around;
  align-items: flex-end;
  gap: 6px;
  padding: 8px 4px 4px;
}
.mascot-btn {
  background: none;
  border: none;
  cursor: pointer;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 4px;
  padding: 4px;
  transition: transform 0.18s cubic-bezier(.34,1.56,.64,1);
}
.mascot-btn:hover { transform: translateY(-8px) scale(1.08); }
.mascot-btn .m-wrap { animation: floatY 3.2s ease-in-out infinite; }
.mascot-btn:nth-child(2) .m-wrap { animation-delay: 0.5s; }
.mascot-btn:nth-child(3) .m-wrap { animation-delay: 1.0s; }
.mascot-btn:nth-child(4) .m-wrap { animation-delay: 1.5s; }
.mascot-btn:nth-child(5) .m-wrap { animation-delay: 2.0s; }
.mascot-lbl {
  font-family: var(--font);
  font-size: 0.72rem;
  font-weight: 800;
  background: #fff;
  border: 2px solid var(--ink);
  border-radius: 999px;
  padding: 1px 7px;
  box-shadow: 2px 2px 0 var(--ink);
  white-space: nowrap;
}
.speech-bubble {
  background: #fff;
  border: 3px solid var(--ink);
  border-radius: 16px;
  padding: 10px 14px;
  font-size: 0.86rem;
  font-weight: 600;
  box-shadow: 3px 3px 0 var(--ink);
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  margin-top: 8px;
}

@keyframes floatY {
  0%, 100% { transform: translateY(0px) rotate(0deg); }
  50% { transform: translateY(-7px) rotate(2deg); }
}
@keyframes popIn {
  0% { transform: scale(0.92); opacity: 0; }
  100% { transform: scale(1); opacity: 1; }
}

/* KPI Strip */
.kpi-grid {
  display: grid;
  grid-template-columns: repeat(4, 1fr);
  gap: 16px;
  margin-bottom: 22px;
}
.kpi-card {
  background: #fff;
  border: 3px solid var(--ink);
  border-radius: 20px;
  box-shadow: var(--shadow);
  padding: 16px 18px;
  display: flex;
  align-items: center;
  gap: 14px;
  transition: transform 0.14s;
}
.kpi-card:hover { transform: translateY(-3px); }
.kpi-icon {
  width: 54px;
  height: 54px;
  border-radius: 16px;
  border: 3px solid var(--ink);
  display: grid;
  place-items: center;
  font-size: 1.6rem;
  flex-shrink: 0;
  box-shadow: 3px 3px 0 var(--ink);
}
.kpi-num { font-size: 1.7rem; font-weight: 900; line-height: 1.05; }
.kpi-lbl { font-size: 0.84rem; font-weight: 700; color: #475569; }
.kpi-sub { font-size: 0.74rem; color: #64748b; font-weight: 600; }

/* 3-Panel Comic Strip Explainer */
.comic-strip {
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 14px;
  margin-bottom: 24px;
}
.comic-panel {
  background: #fff;
  border: 3px solid var(--ink);
  border-radius: 18px;
  box-shadow: var(--shadow-sm);
  padding: 14px 16px;
  position: relative;
}
.panel-num {
  position: absolute;
  top: -12px;
  left: 14px;
  background: var(--yellow);
  border: 2.5px solid var(--ink);
  border-radius: 999px;
  padding: 1px 10px;
  font-size: 0.76rem;
  font-weight: 900;
}
.comic-panel h4 { margin: 6px 0 4px; font-size: 0.98rem; font-weight: 900; }
.comic-panel p { margin: 0; font-size: 0.84rem; color: #334155; }

/* Tab Views */
.tab-view { display: none; animation: popIn 0.22s ease; }
.tab-view.active { display: block; }

.section-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  flex-wrap: wrap;
  margin-bottom: 16px;
}
.section-title {
  margin: 0;
  font-size: 1.4rem;
  font-weight: 900;
  display: flex;
  align-items: center;
  gap: 10px;
}

/* Filter Bar */
.filter-bar {
  display: flex;
  flex-wrap: wrap;
  gap: 10px;
  align-items: center;
  margin-bottom: 16px;
}
.cat-pills {
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
  margin-bottom: 16px;
}
.cat-pill {
  font-family: var(--font);
  font-size: 0.84rem;
  font-weight: 700;
  padding: 6px 12px;
  border-radius: 999px;
  border: 2.5px solid var(--ink);
  background: #fff;
  cursor: pointer;
  box-shadow: 2px 2px 0 var(--ink);
  transition: all 0.12s;
}
.cat-pill:hover { transform: translateY(-2px); }
.cat-pill.active { background: var(--sky-soft); box-shadow: 1px 1px 0 var(--ink); }

/* Disease Cards Grid */
.disease-grid {
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(255px, 1fr));
  gap: 14px;
  margin-top: 16px;
}
.dis-card {
  background: #fff;
  border: 3px solid var(--ink);
  border-radius: 18px;
  padding: 14px;
  box-shadow: 4px 4px 0 var(--ink);
  cursor: pointer;
  transition: transform 0.12s, box-shadow 0.12s, background 0.12s;
  display: flex;
  flex-direction: column;
  gap: 8px;
}
.dis-card:hover { transform: translate(-2px, -3px); box-shadow: 6px 7px 0 var(--ink); background: #fefce8; }
.dis-card.selected { background: #fef9c3; border-color: #0284c7; box-shadow: 5px 5px 0 #0284c7; }
.dis-card-top { display: flex; justify-content: space-between; align-items: flex-start; gap: 8px; }
.dis-title-zh { font-size: 1rem; font-weight: 900; line-height: 1.25; }
.dis-title-en { font-size: 0.78rem; color: #475569; font-weight: 700; }

/* Tug of War Mini Bar */
.tug-bar {
  height: 14px;
  border-radius: 999px;
  border: 2px solid var(--ink);
  background: #e2e8f0;
  overflow: hidden;
  display: flex;
}
.tug-up { background: var(--coral); height: 100%; }
.tug-mix { background: var(--amber); height: 100%; }
.tug-dn { background: var(--mint); height: 100%; }

/* Dossier Panel */
.dossier {
  background: #fff;
  border: 3.5px solid var(--ink);
  border-radius: 24px;
  box-shadow: var(--shadow-lg);
  padding: 22px;
  margin-bottom: 22px;
}
.dossier-head {
  display: flex;
  justify-content: space-between;
  align-items: flex-start;
  flex-wrap: wrap;
  gap: 14px;
  padding-bottom: 14px;
  border-bottom: 3px dashed #cbd5e1;
  margin-bottom: 18px;
}

/* Charts Container */
.chart-box {
  background: #fffdf7;
  border: 3px solid var(--ink);
  border-radius: 18px;
  padding: 14px;
  overflow-x: auto;
}
.chart-box svg { display: block; max-width: 100%; height: auto; }

/* Tables */
.table-wrap {
  overflow-x: auto;
  border: 3px solid var(--ink);
  border-radius: 16px;
  background: #fff;
}
table.comic-table {
  width: 100%;
  border-collapse: collapse;
  font-size: 0.88rem;
}
table.comic-table th {
  background: #fef9c3;
  border-bottom: 3px solid var(--ink);
  padding: 10px 12px;
  text-align: left;
  font-weight: 900;
  white-space: nowrap;
  cursor: pointer;
  user-select: none;
}
table.comic-table td {
  padding: 9px 12px;
  border-bottom: 1.5px solid #e2e8f0;
  vertical-align: middle;
}
table.comic-table tr:hover td { background: #f8fafc; }
.taxon-link {
  font-weight: 800;
  color: var(--ink);
  cursor: pointer;
  display: inline-flex;
  align-items: center;
  gap: 6px;
  border-bottom: 2px dashed #94a3b8;
}
.taxon-link:hover { color: #0284c7; border-bottom-color: #0284c7; }

/* Trading Cards for Hall of Fame */
.two-col {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 18px;
  margin-bottom: 20px;
}
.hero-cards-grid {
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(175px, 1fr));
  gap: 12px;
}
.microbe-card {
  background: #fff;
  border: 3px solid var(--ink);
  border-radius: 18px;
  box-shadow: 4px 4px 0 var(--ink);
  padding: 12px;
  text-align: center;
  cursor: pointer;
  transition: transform 0.14s, box-shadow 0.14s;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 6px;
}
.microbe-card:hover { transform: translate(-2px, -4px); box-shadow: 6px 8px 0 var(--ink); }
.microbe-card.guardian { background: linear-gradient(180deg, #ecfdf5 0%, #ffffff 55%); }
.microbe-card.troublemaker { background: linear-gradient(180deg, #fff1f2 0%, #ffffff 55%); }
.mc-name { font-weight: 900; font-size: 0.86rem; word-break: break-word; line-height: 1.2; }
.mc-stat { font-size: 0.78rem; font-weight: 700; }

/* Heatmap */
.hm-wrap {
  overflow-x: auto;
  border: 3px solid var(--ink);
  border-radius: 18px;
  background: #fff;
  padding: 14px;
}
table.hm-table {
  border-collapse: separate;
  border-spacing: 4px;
  font-size: 0.76rem;
}
table.hm-table th.hm-col {
  writing-mode: vertical-rl;
  transform: rotate(180deg);
  text-align: left;
  padding: 6px 2px;
  font-weight: 800;
  max-height: 155px;
  cursor: pointer;
}
table.hm-table th.hm-col:hover { color: #0284c7; }
table.hm-table th.hm-row {
  text-align: right;
  padding-right: 8px;
  font-weight: 800;
  white-space: nowrap;
  cursor: pointer;
}
table.hm-table th.hm-row:hover { color: #0284c7; }
.hm-cell {
  width: 28px;
  height: 26px;
  border-radius: 7px;
  border: 2px solid #cbd5e1;
  text-align: center;
  font-weight: 900;
  font-size: 0.72rem;
  cursor: pointer;
  transition: transform 0.1s;
}
.hm-cell:hover { transform: scale(1.22); z-index: 5; position: relative; border-color: var(--ink); }
.hm-cell.empty { background: #f8fafc; border-color: #f1f5f9; cursor: default; }
.hm-cell.empty:hover { transform: none; }

/* VS Arena */
.vs-banner {
  display: grid;
  grid-template-columns: 1fr auto 1fr;
  gap: 16px;
  align-items: center;
  background: linear-gradient(90deg, #e0f2fe 0%, #fef9c3 50%, #fce7f3 100%);
  border: 3.5px solid var(--ink);
  border-radius: 22px;
  padding: 18px 22px;
  box-shadow: var(--shadow);
  margin-bottom: 18px;
}
.vs-circle {
  width: 66px;
  height: 66px;
  border-radius: 50%;
  background: var(--yellow);
  border: 3.5px solid var(--ink);
  box-shadow: 4px 4px 0 var(--ink);
  display: grid;
  place-items: center;
  font-size: 1.5rem;
  font-weight: 900;
  transform: rotate(-8deg);
}
.vs-side { text-align: center; }
.vs-side h3 { margin: 0 0 4px; font-size: 1.2rem; font-weight: 900; }

/* Quiz */
.quiz-opt {
  display: block;
  width: 100%;
  text-align: left;
  font-family: var(--font);
  font-size: 0.95rem;
  font-weight: 700;
  background: #fff;
  border: 3px solid var(--ink);
  border-radius: 14px;
  padding: 12px 16px;
  margin-bottom: 10px;
  cursor: pointer;
  box-shadow: 3px 3px 0 var(--ink);
  transition: all 0.12s;
}
.quiz-opt:hover:not(:disabled) { background: #fefce8; transform: translate(-2px, -2px); box-shadow: 5px 5px 0 var(--ink); }
.quiz-opt:disabled { color: var(--ink); opacity: 0.95; cursor: default; }
.quiz-opt.correct { background: var(--mint-light); color: #064e3b; }
.quiz-opt.wrong { background: var(--coral-light); color: #881337; }

/* Floating Tooltip */
#tooltip {
  position: fixed;
  z-index: 200;
  pointer-events: none;
  background: #fff;
  border: 3px solid var(--ink);
  border-radius: 14px;
  box-shadow: 4px 4px 0 var(--ink);
  padding: 10px 13px;
  font-size: 0.82rem;
  font-weight: 600;
  max-width: 300px;
  display: none;
}

/* Footer */
footer {
  margin-top: 38px;
  border-top: 3.5px solid var(--ink);
  background: #fef9c3;
  padding: 22px 18px;
  text-align: center;
  font-size: 0.86rem;
  font-weight: 600;
}

/* Responsive */
@media (max-width: 960px) {
  .hero { grid-template-columns: 1fr; }
  .kpi-grid { grid-template-columns: repeat(2, 1fr); }
  .comic-strip { grid-template-columns: 1fr; }
  .two-col { grid-template-columns: 1fr; }
  .vs-banner { grid-template-columns: 1fr; text-align: center; }
  .vs-circle { margin: 0 auto; }
}
@media (max-width: 560px) {
  .kpi-grid { grid-template-columns: 1fr; }
  .nav-tab { padding: 6px 10px; font-size: 0.8rem; }
}
</style>
</head>
<body>

<div id="tooltip"></div>

<header class="topbar">
  <div class="topbar-inner">
    <div class="brand" onclick="switchTab('diseases')">
      <div class="brand-logo" id="brand-svg"></div>
      <div>
        <div data-i18n="brandTitle">腸道菌相大冒險</div>
        <div style="font-size:0.72rem;font-weight:700;color:#475569;" data-i18n="brandSub">GMrepo v3 疾病標誌菌圖鑑</div>
      </div>
    </div>
    <nav class="nav-tabs" id="nav-tabs">
      <button class="nav-tab active" data-tab="diseases" onclick="switchTab('diseases')">🦠 <span data-i18n="tabDiseases">疾病圖鑑</span></button>
      <button class="nav-tab" data-tab="microbes" onclick="switchTab('microbes')">🦸 <span data-i18n="tabMicrobes">菌群英雄榜</span></button>
      <button class="nav-tab" data-tab="heatmap" onclick="switchTab('heatmap')">🗺️ <span data-i18n="tabHeatmap">跨疾病熱圖</span></button>
      <button class="nav-tab" data-tab="arena" onclick="switchTab('arena')">⚔️ <span data-i18n="tabArena">疾病對決</span></button>
      <button class="nav-tab" data-tab="insights" onclick="switchTab('insights')">📊 <span data-i18n="tabInsights">統計與測驗</span></button>
    </nav>
    <button class="comic-btn sm sky" id="lang-btn" onclick="toggleLang()">🌐 EN / 繁中</button>
  </div>
</header>

<main class="container">
  <!-- HERO -->
  <section class="hero">
    <div>
      <div class="hero-tag">✨ GMrepo v3 · LEfSe Marker Taxa Atlas · 2026-12-14</div>
      <h1 id="hero-title">
        探索 159 種疾病的<br/>
        <span class="hl-mint">腸道守護神</span> 與 <span class="hl-coral">搗蛋菌團</span>！
      </h1>
      <p class="hero-desc" data-i18n="heroDesc">
        本網站完整收錄 GMrepo v3 的 17,839 筆 LEfSe 菌相差異標誌紀錄（橫跨 333 項研究專案、595 屬與 920 種腸道菌），用可愛的卡通圖鑑、互動圖表與跨疾病熱圖，帶你一眼看懂誰在生病時飆升、誰又悄悄消失！
      </p>
      <div class="hero-actions">
        <button class="comic-btn primary" onclick="switchTab('diseases'); document.getElementById('disease-dossier').scrollIntoView({behavior:'smooth'});">🔎 <span data-i18n="ctaExplore">立即探索 159 種疾病</span></button>
        <button class="comic-btn mint" onclick="switchTab('microbes')">🦸 <span data-i18n="ctaHeroes">看菌群英雄榜</span></button>
        <button class="comic-btn coral" onclick="switchTab('arena')">⚔️ <span data-i18n="ctaArena">潰瘍性結腸炎 vs 克隆氏症</span></button>
      </div>
    </div>
    <div class="gut-stage">
      <div class="stage-title" data-i18n="stageTitle">🎪 點擊卡通細菌看看牠們的真實戰績！</div>
      <div class="mascot-row" id="hero-mascots"></div>
      <div class="speech-bubble" id="mascot-bubble">
        <span id="mascot-speech">嗨！我是 <b>Faecalibacterium</b>，在 46 種疾病中都會顯著下降，是超罩的丁酸守護神！</span>
        <button class="comic-btn sm mint" id="mascot-jump" onclick="inspectTaxon('genus', 'Faecalibacterium')">查看檔案 →</button>
      </div>
    </div>
  </section>

  <!-- KPI STRIP -->
  <section class="kpi-grid" id="kpi-grid"></section>

  <!-- 3-PANEL COMIC STRIP -->
  <section class="comic-strip">
    <div class="comic-panel">
      <span class="panel-num" data-i18n="comic1Num">漫畫小教室 #1</span>
      <h4 data-i18n="comic1Title">🔬 什麼是標誌菌 (Marker Taxa)？</h4>
      <p data-i18n="comic1Body">在同一個臨床研究專案中，GMrepo 使用 <b>LEfSe</b> 統計找出「疾病組 vs 健康組」相對豐度顯著不同的菌屬 (Genus) 或菌種 (Species)。</p>
    </div>
    <div class="comic-panel" style="background:var(--coral-soft);">
      <span class="panel-num" style="background:var(--coral-light);" data-i18n="comic2Num">漫畫小教室 #2</span>
      <h4 data-i18n="comic2Title">📈 搗蛋菌 ↑ vs 守護神 ↓</h4>
      <p data-i18n="comic2Body"><b>↑ 疾病富集 (LDA &gt; 0)</b> 表示該菌在病人腸道偏高；<b>↓ 疾病下降 (LDA &lt; 0)</b> 表示在健康人偏高、生病時流失！</p>
    </div>
    <div class="comic-panel" style="background:var(--mint-soft);">
      <span class="panel-num" style="background:var(--mint-light);" data-i18n="comic3Num">漫畫小教室 #3</span>
      <h4 data-i18n="comic3Title">🏆 跨研究重複性 (Replication)</h4>
      <p data-i18n="comic3Body">若同一種菌在<b>越多獨立專案</b>都呈現相同方向（例如 <i>Parvimonas</i> 在 22 個大腸癌研究中都 ↑），代表它越可能是穩健的生物標誌物！</p>
    </div>
  </section>

  <!-- TAB 1: DISEASE EXPLORER -->
  <section id="tab-diseases" class="tab-view active">
    <div class="section-header">
      <h2 class="section-title">🦠 <span data-i18n="disExplorerTitle">疾病菌相圖鑑 (All 159 Diseases)</span></h2>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <button class="comic-btn sm active" id="dis-rank-genus" onclick="setDisRank('genus')">屬 Genus (159 疾病)</button>
        <button class="comic-btn sm" id="dis-rank-species" onclick="setDisRank('species')">種 Species (69 疾病)</button>
      </div>
    </div>

    <!-- Selected Disease Dossier -->
    <div class="dossier" id="disease-dossier"></div>

    <!-- Top Diseases Overview Chart -->
    <div class="comic-card" style="margin-bottom:20px;">
      <div class="section-header" style="margin-bottom:10px;">
        <h3 style="margin:0;font-size:1.1rem;font-weight:900;" data-i18n="topDisChartTitle">📊 熱門疾病標誌菌分布（點擊長條直接查看該疾病！）</h3>
        <div style="display:flex;gap:10px;font-size:0.8rem;font-weight:700;">
          <span><span class="badge up">↑ 疾病富集</span></span>
          <span><span class="badge dn">↓ 健康富集</span></span>
          <span><span class="badge mix">⇄ 不一致</span></span>
        </div>
      </div>
      <div class="chart-box" id="top-diseases-chart"></div>
    </div>

    <!-- Filter & All Diseases Grid -->
    <div class="comic-card cream">
      <div class="filter-bar">
        <input type="text" class="input-comic" id="dis-search" placeholder="🔍 搜尋疾病中文 / 英文 / MeSH ID（例：大腸癌、Parkinson、D015179）" style="flex:1;min-width:250px;" oninput="renderDiseaseGrid()" />
        <select class="select-comic" id="dis-sort" onchange="renderDiseaseGrid()">
          <option value="projects">依研究專案數排序 (Projects)</option>
          <option value="markers">依標誌菌總數排序 (Markers)</option>
          <option value="up">依 ↑ 疾病富集數排序</option>
          <option value="dn">依 ↓ 疾病下降數排序</option>
          <option value="alpha">依英文字母 A-Z</option>
        </select>
        <span class="badge sky" id="dis-count-badge">159 疾病</span>
      </div>
      <div class="cat-pills" id="cat-pills"></div>
      <div class="disease-grid" id="disease-grid"></div>
      <div style="text-align:center;margin-top:16px;" id="dis-more-wrap"></div>
    </div>
  </section>

  <!-- TAB 2: MICROBE HALL OF FAME & TAXON SEARCH -->
  <section id="tab-microbes" class="tab-view">
    <div class="section-header">
      <h2 class="section-title">🦸 <span data-i18n="microbeHallTitle">菌群英雄榜 &amp; 任意菌株反查</span></h2>
      <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
        <button class="comic-btn sm active" id="mic-rank-genus" onclick="setMicRank('genus')">屬 Genus (595)</button>
        <button class="comic-btn sm" id="mic-rank-species" onclick="setMicRank('species')">種 Species (920)</button>
      </div>
    </div>

    <!-- Search any microbe -->
    <div class="comic-card sky" style="margin-bottom:20px;">
      <div style="display:flex;gap:10px;flex-wrap:wrap;align-items:center;">
        <div style="font-weight:900;font-size:1rem;">🔎 <span data-i18n="searchAnyTaxon">搜尋任何細菌：</span></div>
        <input type="text" class="input-comic" id="taxon-search" list="taxon-datalist" placeholder="輸入菌名（如 Faecalibacterium, Fusobacterium, Akkermansia, Escherichia coli）" style="flex:1;min-width:260px;" oninput="onTaxonSearchInput()" />
        <datalist id="taxon-datalist"></datalist>
        <button class="comic-btn sm primary" onclick="pickSearchedTaxon()">查看檔案</button>
      </div>
      <div id="taxon-quick-chips" style="display:flex;flex-wrap:wrap;gap:6px;margin-top:10px;"></div>
    </div>

    <!-- Taxon Deep-Dive Dossier -->
    <div class="dossier" id="taxon-dossier"></div>

    <!-- Hall of Fame Trading Cards -->
    <div class="two-col">
      <div class="comic-card mint">
        <h3 style="margin:0 0 6px;font-weight:900;">🛡️ <span data-i18n="guardiansTitle">腸道守護神 TOP 8（跨疾病一致 ↓ 下降）</span></h3>
        <p style="margin:0 0 12px;font-size:0.84rem;color:#065f46;font-weight:600;" data-i18n="guardiansSub">在健康人腸道豐富、卻在數十種疾病中一致流失的益生/產丁酸守護菌！</p>
        <div class="hero-cards-grid" id="guardians-cards"></div>
      </div>
      <div class="comic-card coral">
        <h3 style="margin:0 0 6px;font-weight:900;">😈 <span data-i18n="troublemakersTitle">搗蛋菌團 TOP 8（跨疾病一致 ↑ 上升）</span></h3>
        <p style="margin:0 0 12px;font-size:0.84rem;color:#9f1239;font-weight:600;" data-i18n="troublemakersSub">跨越多種疾病反覆顯著升高的伺機性/發炎相關標誌菌！</p>
        <div class="hero-cards-grid" id="troublemakers-cards"></div>
      </div>
    </div>

    <!-- Pan-Disease Bubble Map -->
    <div class="comic-card">
      <div class="section-header" style="margin-bottom:8px;">
        <h3 style="margin:0;font-size:1.1rem;font-weight:900;" data-i18n="bubbleTitle">🫧 跨疾病菌群泡泡地圖（X = 上升疾病數 · Y = 下降疾病數 · 泡泡大小 = 總研究次數）</h3>
        <span class="badge sky" data-i18n="bubbleHint">點擊泡泡可立即打開該菌檔案</span>
      </div>
      <div class="chart-box" id="pan-bubble-chart"></div>
    </div>
  </section>

  <!-- TAB 3: HEATMAP -->
  <section id="tab-heatmap" class="tab-view">
    <div class="section-header">
      <h2 class="section-title">🗺️ <span data-i18n="heatmapTitle">跨疾病標誌菌互動熱圖 (Pan-Disease Matrix)</span></h2>
    </div>
    <div class="comic-card cream" style="margin-bottom:18px;">
      <div class="filter-bar" style="margin-bottom:8px;">
        <label style="font-weight:800;">分類層級：</label>
        <select class="select-comic" id="hm-rank" onchange="renderHeatmap()">
          <option value="genus">菌屬 Genus</option>
          <option value="species">菌種 Species</option>
        </select>
        <label style="font-weight:800;">疾病群組：</label>
        <select class="select-comic" id="hm-group" onchange="renderHeatmap()">
          <option value="top18">研究最多的前 18 種疾病</option>
          <option value="GI">消化道與腸胃 (GI)</option>
          <option value="Cancer">腫瘤與癌症 (Cancer)</option>
          <option value="NeuroPsych">神經與精神 (Neuro/Psych)</option>
          <option value="Metabolic">代謝與內分泌 (Metabolic)</option>
          <option value="HepaticRenal">肝膽與腎臟 (Hepatic/Renal)</option>
          <option value="ImmuneSkin">免疫與皮膚 (Immune/Skin)</option>
        </select>
        <label style="font-weight:800;">顯示菌群：</label>
        <select class="select-comic" id="hm-taxa-mode" onchange="renderHeatmap()">
          <option value="balanced">守護神 + 搗蛋菌（各 12 種）</option>
          <option value="guardians">前 24 名腸道守護神 (↓)</option>
          <option value="troublemakers">前 24 名搗蛋菌 (↑)</option>
        </select>
      </div>
      <div style="display:flex;gap:12px;flex-wrap:wrap;font-size:0.8rem;font-weight:700;align-items:center;">
        <span>圖例：</span>
        <span class="badge up">數字 = ↑ 疾病富集研究數</span>
        <span class="badge dn">數字 = ↓ 健康富集研究數</span>
        <span class="badge mix">⇄ 方向不一致（同時有 ↑ 與 ↓）</span>
        <span style="color:#475569;">點擊格子可查看詳情！</span>
      </div>
    </div>
    <div class="hm-wrap" id="heatmap-container"></div>
  </section>

  <!-- TAB 4: DISEASE VS DISEASE ARENA -->
  <section id="tab-arena" class="tab-view">
    <div class="section-header">
      <h2 class="section-title">⚔️ <span data-i18n="arenaTitle">疾病對決競技場 (Disease vs Disease · 25 組對戰 / 1,171 筆紀錄)</span></h2>
    </div>
    <div class="comic-card cream" style="margin-bottom:18px;">
      <div class="filter-bar" style="margin-bottom:0;">
        <label style="font-weight:900;">🥊 選擇對決組合：</label>
        <select class="select-comic" id="arena-pair" style="flex:1;min-width:280px;" onchange="renderArena()"></select>
        <select class="select-comic" id="arena-rank" onchange="renderArena()">
          <option value="all">全部層級 (Genus + Species)</option>
          <option value="genus">僅看屬 (Genus)</option>
          <option value="species">僅看種 (Species)</option>
        </select>
        <input type="text" class="input-comic" id="arena-search" placeholder="篩選菌名或專案..." oninput="renderArenaTable()" />
        <button class="comic-btn sm mint" onclick="exportArenaCSV()">📥 匯出 CSV</button>
      </div>
    </div>
    <div id="arena-banner"></div>
    <div class="comic-card" style="margin-bottom:18px;">
      <h3 style="margin:0 0 10px;font-weight:900;">🥊 代表性差異標誌菌（依 |LDA| 效應值排序）</h3>
      <div class="chart-box" id="arena-chart"></div>
    </div>
    <div class="table-wrap" id="arena-table-wrap"></div>
  </section>

  <!-- TAB 5: INSIGHTS & CARTOON QUIZ -->
  <section id="tab-insights" class="tab-view">
    <div class="section-header">
      <h2 class="section-title">📊 <span data-i18n="insightsTitle">測序平台分析、資料總覽 &amp; 卡通菌相大挑戰</span></h2>
    </div>

    <div class="two-col">
      <div class="comic-card">
        <h3 style="margin:0 0 8px;font-weight:900;">🧬 16S rRNA vs mNGS 測序分布</h3>
        <p style="margin:0 0 12px;font-size:0.84rem;color:#475569;font-weight:600;">
          在屬層級 (Genus)，16S 與 mNGS 並駕齊驅；但在種層級 (Species)，<b>mNGS 貢獻了高達 89% 的標誌紀錄</b>，展現宏基因體測序對物種解析的強大優勢！
        </p>
        <div class="chart-box" id="seq-chart"></div>
      </div>
      <div class="comic-card">
        <h3 style="margin:0 0 8px;font-weight:900;">🏥 159 種疾病的八大系統分類</h3>
        <p style="margin:0 0 12px;font-size:0.84rem;color:#475569;font-weight:600;">
          除了傳統腸胃與癌症研究，神經/精神疾病（32 種）與代謝內分泌（22 種）也是腸腦軸與代謝軸的超級熱點！
        </p>
        <div class="chart-box" id="cat-chart"></div>
      </div>
    </div>

    <div class="two-col">
      <div class="comic-card">
        <h3 style="margin:0 0 8px;font-weight:900;">🔁 跨研究重複度金字塔 (Replication)</h3>
        <p style="margin:0 0 12px;font-size:0.84rem;color:#475569;font-weight:600;">
          約 79% 的疾病-菌群關聯僅在單一研究出現；跨 3 個以上研究重複驗證的標誌菌是高可信度核心候選！
        </p>
        <div class="chart-box" id="rep-chart"></div>
      </div>
      <div class="comic-card">
        <h3 style="margin:0 0 8px;font-weight:900;">🧪 貢獻最多標誌紀錄的 TOP 10 BioProjects</h3>
        <div class="chart-box" id="proj-chart"></div>
      </div>
    </div>

    <!-- Cartoon Quiz -->
    <div class="comic-card amber" id="quiz-box" style="margin-top:8px;">
      <div class="section-header" style="margin-bottom:12px;">
        <h3 style="margin:0;font-size:1.25rem;font-weight:900;">🎮 腸道菌相卡通大挑戰（根據真實 GMrepo 數據出題！）</h3>
        <span class="badge" id="quiz-score-badge" style="background:var(--yellow);font-size:0.9rem;">分數：0 / 6</span>
      </div>
      <div id="quiz-content"></div>
    </div>
  </section>
</main>

<footer>
  <div>🦠 <b>腸道菌相大冒險 · GMrepo v3 Disease Marker Taxa Cartoon Atlas</b></div>
  <div style="margin-top:4px;color:#475569;">
    Data Source: <a href="https://gmrepo.humangut.info/taxon/marker" target="_blank" rel="noopener">GMrepo v3</a> (Retrieved 2026-12-14) · 159 Diseases · 333 BioProjects · 17,839 LEfSe Marker Records · 100% Standalone HTML/JS
  </div>
</footer>

<script>
const DATA = __DATA_JSON__;

// ============================================================
// I18N & CATEGORY METADATA
// ============================================================
let LANG = 'zh';
const CATS = {
  All:          { zh: '全部疾病', en: 'All Diseases', icon: '🌈', color: '#fef08a' },
  GI:           { zh: '腸胃消化', en: 'GI & Gut', icon: '🌀', color: '#bbf7d0' },
  Cancer:       { zh: '腫瘤癌症', en: 'Cancer', icon: '🎗️', color: '#fecdd3' },
  NeuroPsych:   { zh: '神經精神', en: 'Neuro & Psych', icon: '🧠', color: '#ddd6fe' },
  Metabolic:    { zh: '代謝內分泌', en: 'Metabolic', icon: '🍬', color: '#fed7aa' },
  HepaticRenal: { zh: '肝膽腎臟', en: 'Hepatic & Renal', icon: '🫘', color: '#bae6fd' },
  ImmuneSkin:   { zh: '免疫皮膚', en: 'Immune & Skin', icon: '🛡️', color: '#fbcfe8' },
  Infectious:   { zh: '感染疾病', en: 'Infectious', icon: '🧫', color: '#fde68a' },
  CardioEye:    { zh: '心血管眼科', en: 'Cardio & Eye', icon: '❤️', color: '#fca5a5' },
};

const I18N = {
  zh: {
    brandTitle: '腸道菌相大冒險',
    brandSub: 'GMrepo v3 疾病標誌菌圖鑑',
    tabDiseases: '疾病圖鑑',
    tabMicrobes: '菌群英雄榜',
    tabHeatmap: '跨疾病熱圖',
    tabArena: '疾病對決',
    tabInsights: '統計與測驗',
    heroDesc: '本網站完整收錄 GMrepo v3 的 17,839 筆 LEfSe 菌相差異標誌紀錄（橫跨 333 項研究專案、595 屬與 920 種腸道菌），用可愛的卡通圖鑑、互動圖表與跨疾病熱圖，帶你一眼看懂誰在生病時飆升、誰又悄悄消失！',
    ctaExplore: '立即探索 159 種疾病',
    ctaHeroes: '看菌群英雄榜',
    ctaArena: '潰瘍性結腸炎 vs 克隆氏症',
    stageTitle: '🎪 點擊卡通細菌看看牠們的真實戰績！',
    comic1Num: '漫畫小教室 #1',
    comic1Title: '🔬 什麼是標誌菌 (Marker Taxa)？',
    comic1Body: '在同一個臨床研究專案中，GMrepo 使用 <b>LEfSe</b> 統計找出「疾病組 vs 健康組」相對豐度顯著不同的菌屬 (Genus) 或菌種 (Species)。',
    comic2Num: '漫畫小教室 #2',
    comic2Title: '📈 搗蛋菌 ↑ vs 守護神 ↓',
    comic2Body: '<b>↑ 疾病富集 (LDA &gt; 0)</b> 表示該菌在病人腸道偏高；<b>↓ 疾病下降 (LDA &lt; 0)</b> 表示在健康人偏高、生病時流失！',
    comic3Num: '漫畫小教室 #3',
    comic3Title: '🏆 跨研究重複性 (Replication)',
    comic3Body: '若同一種菌在<b>越多獨立專案</b>都呈現相同方向（例如 <i>Parvimonas</i> 在 22 個大腸癌研究中都 ↑），代表它越可能是穩健的生物標誌物！',
    disExplorerTitle: '疾病菌相圖鑑 (All 159 Diseases)',
    topDisChartTitle: '📊 熱門疾病標誌菌分布（點擊長條直接查看該疾病！）',
    microbeHallTitle: '菌群英雄榜 & 任意菌株反查',
    searchAnyTaxon: '搜尋任何細菌：',
    guardiansTitle: '腸道守護神 TOP 8（跨疾病一致 ↓ 下降）',
    guardiansSub: '在健康人腸道豐富、卻在數十種疾病中一致流失的益生/產丁酸守護菌！',
    troublemakersTitle: '搗蛋菌團 TOP 8（跨疾病一致 ↑ 上升）',
    troublemakersSub: '跨越多種疾病反覆顯著升高的伺機性/發炎相關標誌菌！',
    bubbleTitle: '🫧 跨疾病菌群泡泡地圖（X = 上升疾病數 · Y = 下降疾病數 · 泡泡大小 = 總研究次數）',
    bubbleHint: '點擊泡泡可立即打開該菌檔案',
    heatmapTitle: '跨疾病標誌菌互動熱圖 (Pan-Disease Matrix)',
    arenaTitle: '疾病對決競技場 (Disease vs Disease · 25 組對戰 / 1,171 筆紀錄)',
    insightsTitle: '測序平台分析、資料總覽 & 卡通菌相大挑戰',
  },
  en: {
    brandTitle: 'Gut Microbe Adventure',
    brandSub: 'GMrepo v3 Marker Taxa Atlas',
    tabDiseases: 'Diseases',
    tabMicrobes: 'Hall of Fame',
    tabHeatmap: 'Heatmap',
    tabArena: 'VS Arena',
    tabInsights: 'Stats & Quiz',
    heroDesc: 'Explore all 17,839 LEfSe marker records from GMrepo v3 across 159 human diseases, 333 BioProjects, 595 genera, and 920 species — presented in a playful cartoon atlas with interactive charts, heatmaps, and head-to-head disease comparisons!',
    ctaExplore: 'Explore 159 Diseases',
    ctaHeroes: 'Microbe Hall of Fame',
    ctaArena: 'Ulcerative Colitis vs Crohn',
    stageTitle: '🎪 Click any cartoon microbe to hear its real stats!',
    comic1Num: 'Comic Note #1',
    comic1Title: '🔬 What are Marker Taxa?',
    comic1Body: 'Within each clinical study, GMrepo uses <b>LEfSe</b> to find genera or species with significantly different relative abundance between Disease and Health.',
    comic2Num: 'Comic Note #2',
    comic2Title: '📈 Troublemakers ↑ vs Guardians ↓',
    comic2Body: '<b>↑ Enriched in Disease (LDA &gt; 0)</b> rises in patients; <b>↓ Depleted in Disease (LDA &lt; 0)</b> thrives in healthy guts and drops in illness!',
    comic3Num: 'Comic Note #3',
    comic3Title: '🏆 Cross-Study Replication',
    comic3Body: 'When a microbe shows the same direction across <b>many independent studies</b> (e.g., <i>Parvimonas</i> ↑ in 22 CRC cohorts), it is a robust biomarker!',
    disExplorerTitle: 'Disease Microbiota Explorer (All 159 Diseases)',
    topDisChartTitle: '📊 Top Diseases by Marker Taxa (Click any bar to inspect!)',
    microbeHallTitle: 'Microbe Hall of Fame & Taxon Lookup',
    searchAnyTaxon: 'Search any microbe:',
    guardiansTitle: 'Gut Guardians TOP 8 (Pan-Disease ↓)',
    guardiansSub: 'Beneficial/butyrate-producing taxa consistently depleted across dozens of diseases!',
    troublemakersTitle: 'Troublemakers TOP 8 (Pan-Disease ↑)',
    troublemakersSub: 'Opportunistic or inflammation-linked taxa repeatedly enriched across diseases!',
    bubbleTitle: '🫧 Pan-Disease Microbe Bubble Map (X = Diseases ↑ · Y = Diseases ↓ · Size = Studies)',
    bubbleHint: 'Click any bubble to open its dossier',
    heatmapTitle: 'Pan-Disease Marker Heatmap',
    arenaTitle: 'Disease vs Disease Arena (25 Matchups / 1,171 Records)',
    insightsTitle: 'Sequencing Breakdown, Insights & Cartoon Quiz',
  }
};

function applyI18n() {
  const dict = I18N[LANG];
  document.querySelectorAll('[data-i18n]').forEach(el => {
    const k = el.getAttribute('data-i18n');
    if (dict[k]) el.innerHTML = dict[k];
  });
  const h1 = document.getElementById('hero-title');
  h1.innerHTML = LANG === 'zh'
    ? '探索 159 種疾病的<br/><span class="hl-mint">腸道守護神</span> 與 <span class="hl-coral">搗蛋菌團</span>！'
    : 'Meet the <span class="hl-mint">Gut Guardians</span> &amp;<br/><span class="hl-coral">Troublemakers</span> of 159 Diseases!';
  renderKPIs();
  renderCatPills();
  renderDiseaseDossier();
  renderDiseaseGrid();
  renderTopDiseasesChart();
  renderHallOfFame();
  renderTaxonDossier();
  renderHeatmap();
  renderArena();
}

function toggleLang() {
  LANG = LANG === 'zh' ? 'en' : 'zh';
  applyI18n();
}

// ============================================================
// PROCEDURAL CARTOON MICROBE SVG GENERATOR
// ============================================================
function hashStr(s) {
  let h = 2166136261;
  for (let i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return Math.abs(h);
}

function renderMicrobeSVG(name, role = 'guardian', size = 64) {
  const h = hashStr(name || 'microbe');
  const shape = h % 4; // 0=bacillus, 1=coccus, 2=diplococci, 3=spiky-blob
  const palettes = {
    guardian:     { fill: '#34d399', hi: '#a7f3d0', cheek: '#f472b6', acc: '#059669' },
    troublemaker: { fill: '#ff6b6b', hi: '#fecdd3', cheek: '#fb923c', acc: '#be123c' },
    mixed:        { fill: '#fbbf24', hi: '#fef08a', cheek: '#fb7185', acc: '#b45309' },
  };
  const p = palettes[role] || palettes.guardian;
  let body = '';
  if (shape === 0) {
    // Cute capsule bacillus with wavy flagella
    body = `
      <path d="M12 46 Q4 40 10 32 Q5 24 14 22" fill="none" stroke="#1e293b" stroke-width="3" stroke-linecap="round"/>
      <path d="M68 46 Q76 40 70 32 Q75 24 66 22" fill="none" stroke="#1e293b" stroke-width="3" stroke-linecap="round"/>
      <rect x="16" y="16" width="48" height="48" rx="24" fill="${p.fill}" stroke="#1e293b" stroke-width="3.5"/>
      <ellipse cx="30" cy="26" rx="8" ry="4" fill="${p.hi}" opacity="0.85" transform="rotate(-18 30 26)"/>
    `;
  } else if (shape === 1) {
    // Chubby round coccus with cute antennae/pili
    body = `
      <line x1="22" y1="18" x2="14" y2="8" stroke="#1e293b" stroke-width="3" stroke-linecap="round"/>
      <circle cx="13" cy="7" r="3.5" fill="${p.hi}" stroke="#1e293b" stroke-width="2.5"/>
      <line x1="58" y1="18" x2="66" y2="8" stroke="#1e293b" stroke-width="3" stroke-linecap="round"/>
      <circle cx="67" cy="7" r="3.5" fill="${p.hi}" stroke="#1e293b" stroke-width="2.5"/>
      <circle cx="40" cy="42" r="25" fill="${p.fill}" stroke="#1e293b" stroke-width="3.5"/>
      <ellipse cx="30" cy="29" rx="7" ry="4" fill="${p.hi}" opacity="0.85" transform="rotate(-25 30 29)"/>
    `;
  } else if (shape === 2) {
    // Twin peanut / diplococci
    body = `
      <path d="M16 58 Q8 66 15 72" fill="none" stroke="#1e293b" stroke-width="3" stroke-linecap="round"/>
      <path d="M64 58 Q72 66 65 72" fill="none" stroke="#1e293b" stroke-width="3" stroke-linecap="round"/>
      <path d="M27 18 C14 18 10 34 16 44 C10 54 16 66 30 66 C36 66 39 62 40 60 C41 62 44 66 50 66 C64 66 70 54 64 44 C70 34 66 18 53 18 C46 18 42 22 40 24 C38 22 34 18 27 18 Z" fill="${p.fill}" stroke="#1e293b" stroke-width="3.5"/>
      <circle cx="26" cy="28" r="5" fill="${p.hi}" opacity="0.8"/>
    `;
  } else {
    // Fluffy star/spiky blob
    body = `
      <path d="M40 10 L47 19 L59 15 L60 27 L71 33 L64 44 L70 56 L58 59 L54 70 L42 65 L32 71 L27 60 L15 58 L19 46 L11 36 L22 29 L21 17 L33 20 Z" fill="${p.fill}" stroke="#1e293b" stroke-width="3.5" stroke-linejoin="round"/>
      <circle cx="31" cy="29" r="5" fill="${p.hi}" opacity="0.8"/>
    `;
  }

  let face = '';
  if (role === 'guardian') {
    // Sparkling happy eyes + rosy cheeks + big smile + tiny sparkle
    face = `
      <circle cx="30" cy="40" r="4.5" fill="#1e293b"/>
      <circle cx="28.6" cy="38.5" r="1.6" fill="#fff"/>
      <circle cx="50" cy="40" r="4.5" fill="#1e293b"/>
      <circle cx="48.6" cy="38.5" r="1.6" fill="#fff"/>
      <ellipse cx="23" cy="46" rx="4" ry="2.2" fill="${p.cheek}" opacity="0.7"/>
      <ellipse cx="57" cy="46" rx="4" ry="2.2" fill="${p.cheek}" opacity="0.7"/>
      <path d="M33 48 Q40 55 47 48" fill="none" stroke="#1e293b" stroke-width="3" stroke-linecap="round"/>
      <path d="M64 14 L66 9 L68 14 L73 16 L68 18 L66 23 L64 18 L59 16 Z" fill="#fde047" stroke="#1e293b" stroke-width="1.5"/>
    `;
  } else if (role === 'troublemaker') {
    // Mischievous angled brows + smirk with tiny tooth
    face = `
      <circle cx="30" cy="42" r="4.3" fill="#1e293b"/>
      <circle cx="29" cy="40.8" r="1.4" fill="#fff"/>
      <circle cx="50" cy="42" r="4.3" fill="#1e293b"/>
      <circle cx="49" cy="40.8" r="1.4" fill="#fff"/>
      <line x1="23" y1="34" x2="35" y2="38" stroke="#1e293b" stroke-width="3.2" stroke-linecap="round"/>
      <line x1="57" y1="34" x2="45" y2="38" stroke="#1e293b" stroke-width="3.2" stroke-linecap="round"/>
      <path d="M32 51 Q40 46 48 51" fill="none" stroke="#1e293b" stroke-width="3" stroke-linecap="round"/>
      <polygon points="44,49 46,54 48,50" fill="#fff" stroke="#1e293b" stroke-width="1.3"/>
    `;
  } else {
    // Confused / dizzy eyes + wavy mouth
    face = `
      <circle cx="30" cy="40" r="5" fill="#fff" stroke="#1e293b" stroke-width="2.5"/>
      <circle cx="31.5" cy="40" r="2" fill="#1e293b"/>
      <circle cx="50" cy="40" r="5" fill="#fff" stroke="#1e293b" stroke-width="2.5"/>
      <circle cx="48.5" cy="39" r="2" fill="#1e293b"/>
      <path d="M32 51 Q36 47 40 51 T48 51" fill="none" stroke="#1e293b" stroke-width="3" stroke-linecap="round"/>
    `;
  }
  return `<svg width="${size}" height="${size}" viewBox="0 0 80 80" aria-hidden="true">${body}${face}</svg>`;
}

// ============================================================
// DATA INDEXING & HELPERS
// ============================================================
// Disease tuple: [0:name, 1:mesh, 2:zh, 3:cat, 4:proj, 5:mGen, 6:gUp, 7:gDn, 8:mSp, 9:sUp, 10:sDn]
// VH row tuple:  [0:dIdx, 1:tIdx, 2:sup, 3:sdn, 4:ldaUp, 5:ldaDn, 6:seqFlag, 7:projIndices]
const DIS_ZH_MAP = Object.assign({}, DATA.meta.zhExtra || {});
DATA.diseases.forEach(d => { if (d[2]) DIS_ZH_MAP[d[0]] = d[2]; });

function disDisplay(name) {
  const zh = DIS_ZH_MAP[name];
  if (LANG === 'zh' && zh) return `${zh} (${name})`;
  return name;
}
function disShort(name) {
  const zh = DIS_ZH_MAP[name];
  if (LANG === 'zh' && zh) return zh;
  return name;
}

function seqBadge(flag) {
  if (flag === 1) return '<span class="badge seq16s">16S</span>';
  if (flag === 2) return '<span class="badge seqmngs">mNGS</span>';
  if (flag === 3) return '<span class="badge seqboth">16S + mNGS</span>';
  return '';
}

function dirFromCounts(sup, sdn) {
  if (sup > 0 && sdn === 0) return 'up';
  if (sdn > 0 && sup === 0) return 'dn';
  return 'mix';
}

// Precompute Pan-Disease Taxon Stats for both Genus and Species
function buildTaxonStats(taxa, rows) {
  const stats = taxa.map((t, idx) => ({
    idx, name: t[0], ncbi: t[1],
    upDis: 0, dnDis: 0, mixDis: 0,
    upSt: 0, dnSt: 0, totSt: 0,
    rows: []
  }));
  rows.forEach(r => {
    const s = stats[r[1]];
    const sup = r[2], sdn = r[3];
    s.upSt += sup; s.dnSt += sdn; s.totSt += sup + sdn;
    const d = dirFromCounts(sup, sdn);
    if (d === 'up') s.upDis++;
    else if (d === 'dn') s.dnDis++;
    else s.mixDis++;
    s.rows.push(r);
  });
  return stats;
}

const TAXON_STATS = {
  genus: buildTaxonStats(DATA.gTaxa, DATA.gRows),
  species: buildTaxonStats(DATA.sTaxa, DATA.sRows),
};

// Precompute Disease -> rows index
const DIS_ROWS = {
  genus: DATA.diseases.map(() => []),
  species: DATA.diseases.map(() => []),
};
DATA.gRows.forEach(r => DIS_ROWS.genus[r[0]].push(r));
DATA.sRows.forEach(r => DIS_ROWS.species[r[0]].push(r));

// Precompute Disease vs Disease pairs
const DD_PAIRS_MAP = new Map();
DATA.dd.forEach(r => {
  const key = `${r[5]}|||${r[6]}`;
  if (!DD_PAIRS_MAP.has(key)) DD_PAIRS_MAP.set(key, { p1: r[5], p2: r[6], rows: [] });
  DD_PAIRS_MAP.get(key).rows.push(r);
});
const DD_PAIRS = Array.from(DD_PAIRS_MAP.values()).sort((a, b) => b.rows.length - a.rows.length);

// Tooltip helper
const tooltipEl = document.getElementById('tooltip');
function showTip(evt, html) {
  tooltipEl.innerHTML = html;
  tooltipEl.style.display = 'block';
  moveTip(evt);
}
function moveTip(evt) {
  const pad = 14;
  let x = evt.clientX + pad;
  let y = evt.clientY + pad;
  const w = tooltipEl.offsetWidth || 220;
  const h = tooltipEl.offsetHeight || 80;
  if (x + w > window.innerWidth - 10) x = evt.clientX - w - pad;
  if (y + h > window.innerHeight - 10) y = evt.clientY - h - pad;
  tooltipEl.style.left = x + 'px';
  tooltipEl.style.top = y + 'px';
}
function hideTip() { tooltipEl.style.display = 'none'; }

function esc(s) {
  return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}

// CSV Export helper
function downloadCSV(filename, headers, rows) {
  const csv = [headers.join(',')]
    .concat(rows.map(r => r.map(v => `"${String(v ?? '').replace(/"/g, '""')}"`).join(',')))
    .join('\r\n');
  const blob = new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = filename; a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

// ============================================================
// HERO MASCOTS & KPI CARDS
// ============================================================
const HERO_MASCOTS = [
  { name: 'Faecalibacterium', role: 'guardian', short: 'Faecali', zh: '我是 <b>Faecalibacterium</b>！在 46 種疾病中顯著下降（100 筆研究），是經典的產丁酸腸道守護神！', en: 'Hi! I am <b>Faecalibacterium</b> — depleted in 46 diseases (100 studies), a flagship butyrate guardian!' },
  { name: 'Fusicatenibacter', role: 'guardian', short: 'Fusica', zh: '我是 <b>Fusicatenibacter</b>！跨 49 種疾病一致下降（105 筆研究），是 GMrepo 淨值最高的腸道守護冠軍！', en: 'I am <b>Fusicatenibacter</b> — consistently depleted in 49 diseases (105 studies), #1 pan-disease guardian!' },
  { name: 'Roseburia', role: 'guardian', short: 'Rosie', zh: '我是 <b>Roseburia</b>！在 43 種疾病中流失（83 筆研究），專長製造抗發炎短鏈脂肪酸！', en: 'I am <b>Roseburia</b> — depleted in 43 diseases (83 studies), keeping the gut barrier happy!' },
  { name: 'Enterococcus', role: 'troublemaker', short: 'Entero', zh: '嘿嘿！我是 <b>Enterococcus</b>，在 44 種疾病中都會飆升（58 筆研究），是跨疾病頭號搗蛋菌！', en: 'Hehe! I am <b>Enterococcus</b> — enriched in 44 diseases (58 studies), a top pan-disease troublemaker!' },
  { name: 'Fusobacterium', role: 'troublemaker', short: 'Fuso', zh: '我是 <b>Fusobacterium</b>！在大腸癌、克隆氏症等 29 種疾病中顯著上升（67 筆研究），超愛出來搗亂！', en: 'I am <b>Fusobacterium</b> — enriched in 29 diseases (67 studies), famous in CRC & Crohn disease!' },
];

function renderHeroMascots() {
  document.getElementById('brand-svg').innerHTML = renderMicrobeSVG('Faecalibacterium', 'guardian', 34);
  const row = document.getElementById('hero-mascots');
  row.innerHTML = HERO_MASCOTS.map((m, i) => `
    <button class="mascot-btn" onclick="selectMascot(${i})" title="${m.name}">
      <div class="m-wrap">${renderMicrobeSVG(m.name, m.role, 68)}</div>
      <span class="mascot-lbl" style="background:${m.role==='guardian'?'#d1fae5':'#ffe4e6'}">${m.short}</span>
    </button>
  `).join('');
}

function selectMascot(idx) {
  const m = HERO_MASCOTS[idx];
  document.getElementById('mascot-speech').innerHTML = LANG === 'zh' ? m.zh : m.en;
  const btn = document.getElementById('mascot-jump');
  btn.textContent = LANG === 'zh' ? '查看檔案 →' : 'Inspect →';
  btn.className = `comic-btn sm ${m.role === 'guardian' ? 'mint' : 'coral'}`;
  btn.onclick = () => inspectTaxon('genus', m.name);
}

function renderKPIs() {
  const m = DATA.meta;
  const items = [
    { icon: '🏥', bg: '#fef08a', num: m.totalDiseases, lbl: LANG==='zh'?'疾病種類 (Diseases)':'Diseases Studied', sub: LANG==='zh'?'涵蓋 8 大身體系統':'Across 8 organ systems' },
    { icon: '🧪', bg: '#bae6fd', num: m.totalProjects, lbl: LANG==='zh'?'臨床研究專案 (Projects)':'BioProjects', sub: `mNGS: ${m.projSeq.mNGS} · 16S: ${m.projSeq['16S']}` },
    { icon: '🧬', bg: '#bbf7d0', num: m.totalRecords.toLocaleString(), lbl: LANG==='zh'?'LEfSe 標誌紀錄':'LEfSe Marker Records', sub: `${m.vsHealthRecords.toLocaleString()} vs Health · ${m.vsDiseaseRecords.toLocaleString()} vs Dis` },
    { icon: '🦠', bg: '#fecdd3', num: m.uniqueTaxa.toLocaleString(), lbl: LANG==='zh'?'獨特標誌菌群 (Taxa)':'Unique Marker Taxa', sub: `${DATA.gTaxa.length} 屬 Genus · ${DATA.sTaxa.length} 種 Species` },
  ];
  document.getElementById('kpi-grid').innerHTML = items.map(it => `
    <div class="kpi-card">
      <div class="kpi-icon" style="background:${it.bg}">${it.icon}</div>
      <div>
        <div class="kpi-num">${it.num}</div>
        <div class="kpi-lbl">${it.lbl}</div>
        <div class="kpi-sub">${it.sub}</div>
      </div>
    </div>
  `).join('');
}

// ============================================================
// NAVIGATION
// ============================================================
let CURRENT_TAB = 'diseases';
function switchTab(tab) {
  CURRENT_TAB = tab;
  document.querySelectorAll('.tab-view').forEach(el => el.classList.remove('active'));
  document.getElementById('tab-' + tab).classList.add('active');
  document.querySelectorAll('.nav-tab').forEach(el => {
    el.classList.toggle('active', el.getAttribute('data-tab') === tab);
  });
  if (tab === 'microbes') { renderHallOfFame(); renderBubbleChart(); renderTaxonDossier(); }
  if (tab === 'heatmap') renderHeatmap();
  if (tab === 'arena') renderArena();
  if (tab === 'insights') renderInsightsCharts();
}

// ============================================================
// TAB 1: DISEASE EXPLORER
// ============================================================
let DIS_RANK = 'genus';
let DIS_CAT = 'All';
let SELECTED_DIS_IDX = 0; // Colorectal Neoplasms
let DIS_SHOW_LIMIT = 24;
let DIS_TABLE_DIR = 'all';
let DIS_TABLE_SEQ = 'all';
let DIS_TABLE_MIN = 1;
let DIS_TABLE_SEARCH = '';

function setDisRank(rank) {
  DIS_RANK = rank;
  document.getElementById('dis-rank-genus').classList.toggle('active', rank === 'genus');
  document.getElementById('dis-rank-species').classList.toggle('active', rank === 'species');
  // If selected disease has 0 species markers, keep it but notify cleanly
  renderTopDiseasesChart();
  renderDiseaseDossier();
  renderDiseaseGrid();
}

function renderCatPills() {
  const counts = { All: DATA.diseases.length };
  DATA.diseases.forEach(d => { counts[d[3]] = (counts[d[3]] || 0) + 1; });
  document.getElementById('cat-pills').innerHTML = Object.keys(CATS).map(k => {
    const c = CATS[k];
    const lbl = LANG === 'zh' ? c.zh : c.en;
    return `<button class="cat-pill ${DIS_CAT===k?'active':''}" style="${DIS_CAT===k?`background:${c.color}`:''}" onclick="selectCat('${k}')">${c.icon} ${lbl} (${counts[k]||0})</button>`;
  }).join('');
}

function selectCat(cat) {
  DIS_CAT = cat;
  DIS_SHOW_LIMIT = 24;
  renderCatPills();
  renderTopDiseasesChart();
  renderDiseaseGrid();
}

function getFilteredDiseases() {
  const q = (document.getElementById('dis-search')?.value || '').trim().toLowerCase();
  const sort = document.getElementById('dis-sort')?.value || 'projects';
  let list = DATA.diseases.map((d, idx) => ({ d, idx }));
  if (DIS_CAT !== 'All') list = list.filter(x => x.d[3] === DIS_CAT);
  if (DIS_RANK === 'species') list = list.filter(x => x.d[8] > 0);
  if (q) {
    list = list.filter(x =>
      x.d[0].toLowerCase().includes(q) ||
      x.d[1].toLowerCase().includes(q) ||
      x.d[2].toLowerCase().includes(q)
    );
  }
  const gIdx = DIS_RANK === 'genus' ? 5 : 8;
  const uIdx = DIS_RANK === 'genus' ? 6 : 9;
  const dIdx = DIS_RANK === 'genus' ? 7 : 10;
  list.sort((a, b) => {
    if (sort === 'projects') return b.d[4] - a.d[4] || b.d[gIdx] - a.d[gIdx];
    if (sort === 'markers') return b.d[gIdx] - a.d[gIdx];
    if (sort === 'up') return b.d[uIdx] - a.d[uIdx];
    if (sort === 'dn') return b.d[dIdx] - a.d[dIdx];
    return a.d[0].localeCompare(b.d[0]);
  });
  return list;
}

function renderTopDiseasesChart() {
  const list = getFilteredDiseases().slice(0, 15);
  const el = document.getElementById('top-diseases-chart');
  if (!list.length) { el.innerHTML = '<p style="text-align:center;color:#64748b;">無符合條件的疾病</p>'; return; }
  const isG = DIS_RANK === 'genus';
  const maxTot = Math.max(...list.map(x => isG ? x.d[5] : x.d[8]), 1);
  const rowH = 30, leftW = 240, rightW = 70, barMax = 580;
  const W = leftW + barMax + rightW, H = list.length * rowH + 24;

  const bars = list.map((x, i) => {
    const d = x.d;
    const tot = isG ? d[5] : d[8];
    const up = isG ? d[6] : d[9];
    const dn = isG ? d[7] : d[10];
    const mix = Math.max(0, tot - up - dn);
    const wUp = (up / maxTot) * barMax;
    const wMix = (mix / maxTot) * barMax;
    const wDn = (dn / maxTot) * barMax;
    const y = i * rowH + 10;
    const sel = x.idx === SELECTED_DIS_IDX;
    const label = disShort(d[0]);
    const trunc = label.length > 26 ? label.slice(0, 25) + '…' : label;
    return `
      <g style="cursor:pointer" onclick="selectDisease(${x.idx}, true)"
         onmousemove="showTip(event, '<b>${esc(disDisplay(d[0]))}</b><br/>專案數 Projects: <b>${d[4]}</b><br/>↑ 疾病富集: <b style=color:#be123c>${up}</b> · ↓ 下降: <b style=color:#047857>${dn}</b> · 不一致: <b>${mix}</b>')"
         onmouseleave="hideTip()">
        <rect x="0" y="${y-2}" width="${W}" height="${rowH-4}" rx="8" fill="${sel ? '#fef9c3' : 'transparent'}" stroke="${sel ? '#1e293b' : 'none'}" stroke-width="2"/>
        <text x="${leftW-10}" y="${y+16}" text-anchor="end" font-size="12.5" font-weight="${sel?'900':'700'}" fill="#1e293b">${esc(trunc)}</text>
        <rect x="${leftW}" y="${y+3}" width="${Math.max(wUp,0)}" height="18" rx="4" fill="#ff5a5f" stroke="#1e293b" stroke-width="2"/>
        ${mix>0 ? `<rect x="${leftW+wUp}" y="${y+3}" width="${wMix}" height="18" rx="2" fill="#fbbf24" stroke="#1e293b" stroke-width="2"/>` : ''}
        <rect x="${leftW+wUp+wMix}" y="${y+3}" width="${Math.max(wDn,0)}" height="18" rx="4" fill="#10b981" stroke="#1e293b" stroke-width="2"/>
        <text x="${leftW+wUp+wMix+wDn+8}" y="${y+16}" font-size="11.5" font-weight="800" fill="#334155">${tot} (${d[4]}p)</text>
      </g>
    `;
  }).join('');

  el.innerHTML = `<svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}">${bars}</svg>`;
}

function renderDiseaseGrid() {
  const list = getFilteredDiseases();
  document.getElementById('dis-count-badge').textContent = `${list.length} ${LANG==='zh'?'種疾病':'diseases'}`;
  const isG = DIS_RANK === 'genus';
  const slice = list.slice(0, DIS_SHOW_LIMIT);
  document.getElementById('disease-grid').innerHTML = slice.map(({ d, idx }) => {
    const tot = isG ? d[5] : d[8];
    const up = isG ? d[6] : d[9];
    const dn = isG ? d[7] : d[10];
    const mix = Math.max(0, tot - up - dn);
    const pUp = tot ? (up / tot * 100) : 0;
    const pMix = tot ? (mix / tot * 100) : 0;
    const pDn = tot ? (dn / tot * 100) : 0;
    const cat = CATS[d[3]] || CATS.All;
    return `
      <div class="dis-card ${idx===SELECTED_DIS_IDX?'selected':''}" onclick="selectDisease(${idx}, true)">
        <div class="dis-card-top">
          <div>
            <div class="dis-title-zh">${esc(disShort(d[0]))}</div>
            ${d[2] && LANG==='zh' ? `<div class="dis-title-en">${esc(d[0])}</div>` : `<div class="dis-title-en">${esc(d[1])}</div>`}
          </div>
          <span class="badge" style="background:${cat.color}">${cat.icon} ${d[4]} 研究</span>
        </div>
        <div class="tug-bar">
          <div class="tug-up" style="width:${pUp}%"></div>
          <div class="tug-mix" style="width:${pMix}%"></div>
          <div class="tug-dn" style="width:${pDn}%"></div>
        </div>
        <div style="display:flex;justify-content:space-between;font-size:0.78rem;font-weight:800;">
          <span style="color:#be123c;">↑ ${up}</span>
          <span style="color:#475569;">${tot} ${isG?'屬':'種'}</span>
          <span style="color:#047857;">↓ ${dn}</span>
        </div>
      </div>
    `;
  }).join('');

  const moreWrap = document.getElementById('dis-more-wrap');
  if (list.length > DIS_SHOW_LIMIT) {
    moreWrap.innerHTML = `<button class="comic-btn primary" onclick="DIS_SHOW_LIMIT += 60; renderDiseaseGrid();">展開更多疾病（剩餘 ${list.length - DIS_SHOW_LIMIT} 種）👇</button>`;
  } else {
    moreWrap.innerHTML = '';
  }
}

function selectDisease(idx, scroll = false) {
  SELECTED_DIS_IDX = idx;
  DIS_TABLE_DIR = 'all';
  DIS_TABLE_SEQ = 'all';
  DIS_TABLE_MIN = 1;
  DIS_TABLE_SEARCH = '';
  renderDiseaseDossier();
  renderTopDiseasesChart();
  renderDiseaseGrid();
  if (scroll) document.getElementById('disease-dossier').scrollIntoView({ behavior: 'smooth', block: 'start' });
}

function renderDiseaseDossier() {
  const d = DATA.diseases[SELECTED_DIS_IDX];
  const rows = DIS_ROWS[DIS_RANK][SELECTED_DIS_IDX] || [];
  const taxa = DIS_RANK === 'genus' ? DATA.gTaxa : DATA.sTaxa;
  const projs = DIS_RANK === 'genus' ? DATA.gProjs : DATA.sProjs;
  const cat = CATS[d[3]] || CATS.All;
  const isG = DIS_RANK === 'genus';
  const tot = isG ? d[5] : d[8];
  const up = isG ? d[6] : d[9];
  const dn = isG ? d[7] : d[10];
  const mix = Math.max(0, tot - up - dn);

  // Top up & down for diverging lollipop chart
  const upList = rows.filter(r => r[2] > r[3]).sort((a, b) => (b[2]-b[3]) - (a[2]-a[3]) || (b[4]||0) - (a[4]||0)).slice(0, 10);
  const dnList = rows.filter(r => r[3] > r[2]).sort((a, b) => (b[3]-b[2]) - (a[3]-a[2]) || Math.abs(b[5]||0) - Math.abs(a[5]||0)).slice(0, 10);

  let lollipopHTML = '';
  if (rows.length === 0) {
    lollipopHTML = `<div style="text-align:center;padding:24px;font-weight:700;color:#64748b;">
      此疾病目前僅有<b>菌屬 (Genus)</b> 層級的標誌紀錄（尚無種層級 Species 資料）。
      <button class="comic-btn sm primary" style="margin-left:8px;" onclick="setDisRank('genus')">切換回屬 Genus</button>
    </div>`;
  } else {
    const nRows = Math.max(upList.length, dnList.length, 1);
    const maxSt = Math.max(...upList.map(r => r[2]), ...dnList.map(r => r[3]), 1);
    const W = 940, mid = W / 2, rowH = 34, H = nRows * rowH + 46, maxSpan = 210;
    let svgBody = `
      <text x="${mid - 16}" y="20" text-anchor="end" font-size="13" font-weight="900" fill="#047857">🛡️ 健康富集 / 疾病下降 ↓ (Studies)</text>
      <text x="${mid + 16}" y="20" text-anchor="start" font-size="13" font-weight="900" fill="#be123c">😈 疾病富集上升 ↑ (Studies)</text>
      <line x1="${mid}" y1="28" x2="${mid}" y2="${H-8}" stroke="#1e293b" stroke-width="3" stroke-dasharray="6,4"/>
    `;
    for (let i = 0; i < nRows; i++) {
      const y = 48 + i * rowH;
      if (dnList[i]) {
        const r = dnList[i];
        const tName = taxa[r[1]][0];
        const len = Math.max(24, (r[3] / maxSt) * maxSpan);
        const xEnd = mid - len;
        const shortN = tName.length > 26 ? tName.slice(0, 25) + '…' : tName;
        svgBody += `
          <g style="cursor:pointer" onclick="inspectTaxon('${DIS_RANK}', '${esc(tName).replace(/'/g,"\\'")}')"
             onmousemove="showTip(event, '<b>${esc(tName)}</b><br/>↓ 疾病下降: <b>${r[3]}</b> 研究 (↑${r[2]})<br/>Mean LDA (↓): <b>${r[5]??'-'}</b><br/>點擊查看跨疾病檔案！')"
             onmouseleave="hideTip()">
            <line x1="${mid}" y1="${y}" x2="${xEnd}" y2="${y}" stroke="#10b981" stroke-width="6" stroke-linecap="round"/>
            <circle cx="${xEnd}" cy="${y}" r="11" fill="#34d399" stroke="#1e293b" stroke-width="2.5"/>
            <text x="${xEnd}" y="${y+4}" text-anchor="middle" font-size="10.5" font-weight="900" fill="#1e293b">${r[3]}</text>
            <text x="${xEnd-16}" y="${y+4}" text-anchor="end" font-size="11.5" font-weight="800" fill="#1e293b">${esc(shortN)}</text>
          </g>
        `;
      }
      if (upList[i]) {
        const r = upList[i];
        const tName = taxa[r[1]][0];
        const len = Math.max(24, (r[2] / maxSt) * maxSpan);
        const xEnd = mid + len;
        const shortN = tName.length > 26 ? tName.slice(0, 25) + '…' : tName;
        svgBody += `
          <g style="cursor:pointer" onclick="inspectTaxon('${DIS_RANK}', '${esc(tName).replace(/'/g,"\\'")}')"
             onmousemove="showTip(event, '<b>${esc(tName)}</b><br/>↑ 疾病上升: <b>${r[2]}</b> 研究 (↓${r[3]})<br/>Mean LDA (↑): <b>${r[4]??'-'}</b><br/>點擊查看跨疾病檔案！')"
             onmouseleave="hideTip()">
            <line x1="${mid}" y1="${y}" x2="${xEnd}" y2="${y}" stroke="#ff5a5f" stroke-width="6" stroke-linecap="round"/>
            <circle cx="${xEnd}" cy="${y}" r="11" fill="#ff6b6b" stroke="#1e293b" stroke-width="2.5"/>
            <text x="${xEnd}" y="${y+4}" text-anchor="middle" font-size="10.5" font-weight="900" fill="#fff">${r[2]}</text>
            <text x="${xEnd+16}" y="${y+4}" text-anchor="start" font-size="11.5" font-weight="800" fill="#1e293b">${esc(shortN)}</text>
          </g>
        `;
      }
    }
    lollipopHTML = `<svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}">${svgBody}</svg>`;
  }

  const pUp = tot ? (up / tot * 100).toFixed(1) : 0;
  const pDn = tot ? (dn / tot * 100).toFixed(1) : 0;
  const pMix = tot ? (mix / tot * 100).toFixed(1) : 0;

  document.getElementById('disease-dossier').innerHTML = `
    <div class="dossier-head">
      <div>
        <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:6px;">
          <span class="badge" style="background:${cat.color}">${cat.icon} ${LANG==='zh'?cat.zh:cat.en}</span>
          <a class="badge" href="https://meshb.nlm.nih.gov/record/ui?ui=${d[1]}" target="_blank" rel="noopener">MeSH: ${d[1]} ↗</a>
          <span class="badge sky">🧪 ${d[4]} 研究專案</span>
        </div>
        <h2 style="margin:0;font-size:1.65rem;font-weight:900;">${esc(disDisplay(d[0]))}</h2>
      </div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <span class="badge up" style="font-size:0.9rem;padding:5px 12px;">↑ 疾病富集：${up}</span>
        <span class="badge dn" style="font-size:0.9rem;padding:5px 12px;">↓ 健康富集：${dn}</span>
        ${mix>0 ? `<span class="badge mix" style="font-size:0.9rem;padding:5px 12px;">⇄ 不一致：${mix}</span>` : ''}
      </div>
    </div>

    <!-- Tug of war bar -->
    <div style="margin-bottom:16px;">
      <div style="display:flex;justify-content:space-between;font-size:0.82rem;font-weight:800;margin-bottom:4px;">
        <span style="color:#be123c;">😈 搗蛋菌比例 ${pUp}%</span>
        <span>${isG ? '屬 Genus' : '種 Species'} 標誌總數：${tot}</span>
        <span style="color:#047857;">🛡️ 守護菌比例 ${pDn}%</span>
      </div>
      <div class="tug-bar" style="height:20px;">
        <div class="tug-up" style="width:${pUp}%"></div>
        <div class="tug-mix" style="width:${pMix}%"></div>
        <div class="tug-dn" style="width:${pDn}%"></div>
      </div>
    </div>

    <div class="chart-box" style="margin-bottom:16px;">
      <div style="font-weight:900;font-size:0.95rem;margin-bottom:6px;">🍭 最具代表性標誌菌棒棒糖圖（點擊任一菌名查看跨疾病檔案！）</div>
      ${lollipopHTML}
    </div>

    <!-- Disease Marker Table Controls -->
    <div class="filter-bar" style="margin-bottom:10px;">
      <input type="text" class="input-comic" id="dis-tbl-q" placeholder="搜尋此疾病的標誌菌..." value="${esc(DIS_TABLE_SEARCH)}" oninput="DIS_TABLE_SEARCH=this.value; renderDiseaseMarkerTable();" style="flex:1;min-width:190px;" />
      <select class="select-comic" onchange="DIS_TABLE_DIR=this.value; renderDiseaseMarkerTable();">
        <option value="all" ${DIS_TABLE_DIR==='all'?'selected':''}>全部方向</option>
        <option value="up" ${DIS_TABLE_DIR==='up'?'selected':''}>僅看 ↑ 疾病富集</option>
        <option value="dn" ${DIS_TABLE_DIR==='dn'?'selected':''}>僅看 ↓ 疾病下降</option>
        <option value="mix" ${DIS_TABLE_DIR==='mix'?'selected':''}>僅看 ⇄ 不一致</option>
      </select>
      <select class="select-comic" onchange="DIS_TABLE_SEQ=this.value; renderDiseaseMarkerTable();">
        <option value="all" ${DIS_TABLE_SEQ==='all'?'selected':''}>全部測序</option>
        <option value="1" ${DIS_TABLE_SEQ==='1'?'selected':''}>16S</option>
        <option value="2" ${DIS_TABLE_SEQ==='2'?'selected':''}>mNGS</option>
        <option value="3" ${DIS_TABLE_SEQ==='3'?'selected':''}>16S + mNGS</option>
      </select>
      <select class="select-comic" onchange="DIS_TABLE_MIN=Number(this.value); renderDiseaseMarkerTable();">
        <option value="1" ${DIS_TABLE_MIN===1?'selected':''}>研究數 ≥ 1</option>
        <option value="2" ${DIS_TABLE_MIN===2?'selected':''}>研究數 ≥ 2</option>
        <option value="3" ${DIS_TABLE_MIN===3?'selected':''}>研究數 ≥ 3</option>
        <option value="5" ${DIS_TABLE_MIN===5?'selected':''}>研究數 ≥ 5</option>
      </select>
      <button class="comic-btn sm mint" onclick="exportDiseaseCSV()">📥 匯出 CSV</button>
    </div>
    <div class="table-wrap" id="dis-marker-table"></div>
  `;
  renderDiseaseMarkerTable();
}

function getFilteredDiseaseRows() {
  const rows = DIS_ROWS[DIS_RANK][SELECTED_DIS_IDX] || [];
  const taxa = DIS_RANK === 'genus' ? DATA.gTaxa : DATA.sTaxa;
  const q = DIS_TABLE_SEARCH.trim().toLowerCase();
  return rows.filter(r => {
    const dir = dirFromCounts(r[2], r[3]);
    if (DIS_TABLE_DIR !== 'all' && dir !== DIS_TABLE_DIR) return false;
    if (DIS_TABLE_SEQ !== 'all' && String(r[6]) !== DIS_TABLE_SEQ) return false;
    if ((r[2] + r[3]) < DIS_TABLE_MIN) return false;
    if (q && !taxa[r[1]][0].toLowerCase().includes(q)) return false;
    return true;
  }).sort((a, b) => (b[2] + b[3]) - (a[2] + a[3]) || Math.abs(b[2] - b[3]) - Math.abs(a[2] - a[3]));
}

function renderDiseaseMarkerTable() {
  const rows = getFilteredDiseaseRows();
  const taxa = DIS_RANK === 'genus' ? DATA.gTaxa : DATA.sTaxa;
  const projs = DIS_RANK === 'genus' ? DATA.gProjs : DATA.sProjs;
  const wrap = document.getElementById('dis-marker-table');
  if (!rows.length) {
    wrap.innerHTML = '<div style="padding:18px;text-align:center;color:#64748b;font-weight:700;">查無符合篩選條件的標誌菌</div>';
    return;
  }
  const show = rows.slice(0, 120);
  wrap.innerHTML = `
    <table class="comic-table">
      <thead>
        <tr>
          <th>標誌菌 (${DIS_RANK === 'genus' ? 'Genus' : 'Species'})</th>
          <th>方向 Direction</th>
          <th>↑ 研究</th>
          <th>↓ 研究</th>
          <th>Mean LDA (↑)</th>
          <th>Mean LDA (↓)</th>
          <th>測序</th>
          <th>BioProjects</th>
        </tr>
      </thead>
      <tbody>
        ${show.map(r => {
          const [tName, ncbi] = taxa[r[1]];
          const dir = dirFromCounts(r[2], r[3]);
          const role = dir === 'up' ? 'troublemaker' : dir === 'dn' ? 'guardian' : 'mixed';
          const dirBadge = dir === 'up' ? '<span class="badge up">↑ Increased</span>'
            : dir === 'dn' ? '<span class="badge dn">↓ Decreased</span>'
            : '<span class="badge mix">⇄ Inconsistent</span>';
          const pLinks = r[7].slice(0, 4).map(pi => `<a href="https://www.ncbi.nlm.nih.gov/bioproject/${projs[pi]}" target="_blank" rel="noopener">${projs[pi]}</a>`).join(', ')
            + (r[7].length > 4 ? ` +${r[7].length - 4}` : '');
          return `
            <tr>
              <td>
                <span class="taxon-link" onclick="inspectTaxon('${DIS_RANK}', '${esc(tName).replace(/'/g,"\\'")}')">
                  ${renderMicrobeSVG(tName, role, 26)} <span>${esc(tName)}</span>
                </span>
                <a href="https://www.ncbi.nlm.nih.gov/Taxonomy/Browser/wwwtax.cgi?id=${ncbi}" target="_blank" rel="noopener" style="font-size:0.72rem;margin-left:4px;color:#64748b;">[${ncbi}]</a>
              </td>
              <td>${dirBadge}</td>
              <td style="font-weight:800;color:#be123c;">${r[2]}</td>
              <td style="font-weight:800;color:#047857;">${r[3]}</td>
              <td>${r[4] !== null ? '+' + r[4] : '-'}</td>
              <td>${r[5] !== null ? r[5] : '-'}</td>
              <td>${seqBadge(r[6])}</td>
              <td style="font-size:0.78rem;">${pLinks}</td>
            </tr>
          `;
        }).join('')}
      </tbody>
    </table>
    ${rows.length > 120 ? `<div style="padding:10px;text-align:center;font-size:0.82rem;font-weight:700;background:#fefce8;">顯示前 120 / ${rows.length} 筆，可使用搜尋篩選或點擊「匯出 CSV」下載完整清單！</div>` : ''}
  `;
}

function exportDiseaseCSV() {
  const d = DATA.diseases[SELECTED_DIS_IDX];
  const rows = getFilteredDiseaseRows();
  const taxa = DIS_RANK === 'genus' ? DATA.gTaxa : DATA.sTaxa;
  const projs = DIS_RANK === 'genus' ? DATA.gProjs : DATA.sProjs;
  const seqStr = { 1: '16S', 2: 'mNGS', 3: '16S, mNGS' };
  downloadCSV(
    `GMrepo_${d[0].replace(/[^a-zA-Z0-9]+/g,'_')}_${DIS_RANK}.csv`,
    ['Disease', 'MeSH', 'Rank', 'Taxon', 'NCBI_ID', 'Studies_Up', 'Studies_Down', 'Direction', 'Mean_LDA_Up', 'Mean_LDA_Down', 'Sequencing', 'Projects'],
    rows.map(r => [
      d[0], d[1], DIS_RANK, taxa[r[1]][0], taxa[r[1]][1], r[2], r[3],
      dirFromCounts(r[2], r[3]), r[4] ?? '', r[5] ?? '', seqStr[r[6]] || '',
      r[7].map(pi => projs[pi]).join('; ')
    ])
  );
}

// ============================================================
// TAB 2: MICROBE HALL OF FAME & TAXON DEEP DIVE
// ============================================================
let MIC_RANK = 'genus';
let SELECTED_TAXON_NAME = 'Faecalibacterium';

function setMicRank(rank) {
  MIC_RANK = rank;
  document.getElementById('mic-rank-genus').classList.toggle('active', rank === 'genus');
  document.getElementById('mic-rank-species').classList.toggle('active', rank === 'species');
  // pick default top taxon for that rank if current not present
  const exists = TAXON_STATS[rank].some(t => t.name === SELECTED_TAXON_NAME);
  if (!exists) {
    SELECTED_TAXON_NAME = rank === 'genus' ? 'Faecalibacterium' : 'Fusicatenibacter saccharivorans';
  }
  populateTaxonDatalist();
  renderHallOfFame();
  renderBubbleChart();
  renderTaxonDossier();
}

function populateTaxonDatalist() {
  const list = TAXON_STATS[MIC_RANK];
  document.getElementById('taxon-datalist').innerHTML = list.map(t => `<option value="${esc(t.name)}">`).join('');
  const quick = MIC_RANK === 'genus'
    ? ['Faecalibacterium', 'Fusicatenibacter', 'Roseburia', 'Lachnospira', 'Enterococcus', 'Fusobacterium', 'Akkermansia', 'Bifidobacterium', 'Parvimonas', 'Escherichia']
    : ['Fusicatenibacter saccharivorans', 'Roseburia faecis', 'Agathobacter rectalis', 'Enterocloster bolteae', 'Escherichia coli', 'Bacteroides fragilis', 'Akkermansia muciniphila', 'Mediterraneibacter gnavus'];
  document.getElementById('taxon-quick-chips').innerHTML =
    '<span style="font-size:0.8rem;font-weight:800;align-self:center;">熱門快選：</span>' +
    quick.map(n => `<button class="comic-btn sm" onclick="inspectTaxon('${MIC_RANK}','${esc(n).replace(/'/g,"\\'")}')">${esc(n)}</button>`).join('');
}

function onTaxonSearchInput() {
  const v = document.getElementById('taxon-search').value.trim();
  const match = TAXON_STATS[MIC_RANK].find(t => t.name.toLowerCase() === v.toLowerCase());
  if (match) {
    SELECTED_TAXON_NAME = match.name;
    renderTaxonDossier();
  }
}

function pickSearchedTaxon() {
  const v = document.getElementById('taxon-search').value.trim().toLowerCase();
  if (!v) return;
  const match = TAXON_STATS[MIC_RANK].find(t => t.name.toLowerCase() === v)
    || TAXON_STATS[MIC_RANK].find(t => t.name.toLowerCase().includes(v));
  if (match) {
    SELECTED_TAXON_NAME = match.name;
    document.getElementById('taxon-search').value = match.name;
    renderTaxonDossier();
    document.getElementById('taxon-dossier').scrollIntoView({ behavior: 'smooth' });
  }
}

function inspectTaxon(rank, name) {
  MIC_RANK = rank;
  SELECTED_TAXON_NAME = name;
  document.getElementById('mic-rank-genus').classList.toggle('active', rank === 'genus');
  document.getElementById('mic-rank-species').classList.toggle('active', rank === 'species');
  populateTaxonDatalist();
  document.getElementById('taxon-search').value = name;
  switchTab('microbes');
  document.getElementById('taxon-dossier').scrollIntoView({ behavior: 'smooth', block: 'start' });
}

function renderHallOfFame() {
  const stats = TAXON_STATS[MIC_RANK];
  const guardians = [...stats].sort((a, b) => (b.dnDis - b.upDis) - (a.dnDis - a.upDis) || b.dnSt - a.dnSt).slice(0, 8);
  const troublemakers = [...stats].sort((a, b) => (b.upDis - b.dnDis) - (a.upDis - a.dnDis) || b.upSt - a.upSt).slice(0, 8);

  document.getElementById('guardians-cards').innerHTML = guardians.map((t, i) => `
    <div class="microbe-card guardian" onclick="inspectTaxon('${MIC_RANK}','${esc(t.name).replace(/'/g,"\\'")}')">
      <span class="badge dn">#${i+1} 守護力 ${t.dnDis - t.upDis}</span>
      ${renderMicrobeSVG(t.name, 'guardian', 62)}
      <div class="mc-name">${esc(t.name)}</div>
      <div class="mc-stat" style="color:#047857;">↓ ${t.dnDis} 疾病 (${t.dnSt} 研究)</div>
      <div style="font-size:0.72rem;color:#64748b;font-weight:700;">↑ ${t.upDis} · ⇄ ${t.mixDis}</div>
    </div>
  `).join('');

  document.getElementById('troublemakers-cards').innerHTML = troublemakers.map((t, i) => `
    <div class="microbe-card troublemaker" onclick="inspectTaxon('${MIC_RANK}','${esc(t.name).replace(/'/g,"\\'")}')">
      <span class="badge up">#${i+1} 搗蛋力 ${t.upDis - t.dnDis}</span>
      ${renderMicrobeSVG(t.name, 'troublemaker', 62)}
      <div class="mc-name">${esc(t.name)}</div>
      <div class="mc-stat" style="color:#be123c;">↑ ${t.upDis} 疾病 (${t.upSt} 研究)</div>
      <div style="font-size:0.72rem;color:#64748b;font-weight:700;">↓ ${t.dnDis} · ⇄ ${t.mixDis}</div>
    </div>
  `).join('');
}

function renderBubbleChart() {
  const stats = TAXON_STATS[MIC_RANK].filter(t => (t.upDis + t.dnDis + t.mixDis) >= (MIC_RANK === 'genus' ? 6 : 4));
  const maxX = Math.max(...stats.map(t => t.upDis), 10) + 3;
  const maxY = Math.max(...stats.map(t => t.dnDis), 10) + 3;
  const maxSt = Math.max(...stats.map(t => t.totSt), 1);
  const W = 920, H = 430, padL = 62, padR = 30, padT = 26, padB = 50;
  const plotW = W - padL - padR, plotH = H - padT - padB;
  const sx = v => padL + (v / maxX) * plotW;
  const sy = v => padT + plotH - (v / maxY) * plotH;

  // Shaded zones
  const diagEnd = Math.min(maxX, maxY);
  let svg = `
    <polygon points="${padL},${padT} ${sx(diagEnd)},${sy(diagEnd)} ${padL},${sy(0)}" fill="#ecfdf5" opacity="0.8"/>
    <polygon points="${sx(0)},${sy(0)} ${sx(diagEnd)},${sy(diagEnd)} ${W-padR},${padT} ${W-padR},${sy(0)}" fill="#fff1f2" opacity="0.8"/>
    <line x1="${sx(0)}" y1="${sy(0)}" x2="${sx(diagEnd)}" y2="${sy(diagEnd)}" stroke="#94a3b8" stroke-width="2.5" stroke-dasharray="7,5"/>
    <rect x="${padL}" y="${padT}" width="${plotW}" height="${plotH}" fill="none" stroke="#1e293b" stroke-width="3" rx="10"/>
    <text x="${padL+16}" y="${padT+26}" font-size="13" font-weight="900" fill="#047857">🛡️ 腸道守護神區（多數疾病 ↓）</text>
    <text x="${W-padR-16}" y="${sy(0)-14}" text-anchor="end" font-size="13" font-weight="900" fill="#be123c">😈 搗蛋菌區（多數疾病 ↑）</text>
    <text x="${padL+plotW/2}" y="${H-10}" text-anchor="middle" font-size="12.5" font-weight="800" fill="#1e293b">疾病中 ↑ 上升的疾病數 (Diseases Increased)</text>
    <text x="18" y="${padT+plotH/2}" text-anchor="middle" font-size="12.5" font-weight="800" fill="#1e293b" transform="rotate(-90 18 ${padT+plotH/2})">疾病中 ↓ 下降的疾病數 (Diseases Decreased)</text>
  `;

  // Axis ticks
  for (let i = 0; i <= 5; i++) {
    const xv = Math.round(maxX * i / 5);
    const yv = Math.round(maxY * i / 5);
    svg += `<text x="${sx(xv)}" y="${H-30}" text-anchor="middle" font-size="11" font-weight="700" fill="#475569">${xv}</text>`;
    svg += `<text x="${padL-10}" y="${sy(yv)+4}" text-anchor="end" font-size="11" font-weight="700" fill="#475569">${yv}</text>`;
  }

  // Sort smallest on top so big bubbles don't block clicks
  const sorted = [...stats].sort((a, b) => b.totSt - a.totSt);

  // Render bubbles first
  sorted.forEach(t => {
    const cx = sx(t.upDis), cy = sy(t.dnDis);
    const r = 5 + Math.sqrt(t.totSt / maxSt) * 18;
    const fill = t.dnDis > t.upDis ? '#34d399' : t.upDis > t.dnDis ? '#ff6b6b' : '#fbbf24';
    const isSel = t.name === SELECTED_TAXON_NAME;
    svg += `
      <g style="cursor:pointer" onclick="inspectTaxon('${MIC_RANK}','${esc(t.name).replace(/'/g,"\\'")}')"
         onmousemove="showTip(event, '<b>${esc(t.name)}</b><br/>↓ 下降疾病數: <b style=color:#047857>${t.dnDis}</b> (${t.dnSt} 研究)<br/>↑ 上升疾病數: <b style=color:#be123c>${t.upDis}</b> (${t.upSt} 研究)<br/>⇄ 不一致: <b>${t.mixDis}</b>')"
         onmouseleave="hideTip()">
        <circle cx="${cx}" cy="${cy}" r="${r}" fill="${fill}" fill-opacity="0.82" stroke="${isSel?'#0284c7':'#1e293b'}" stroke-width="${isSel?4:2.2}"/>
      </g>
    `;
  });

  // Collision-free label placement for top guardians & troublemakers
  const candidates = [
    ...[...stats].sort((a,b)=>(b.dnDis-b.upDis)-(a.dnDis-a.upDis) || b.dnSt-a.dnSt).slice(0,8),
    ...[...stats].sort((a,b)=>(b.upDis-b.dnDis)-(a.upDis-a.dnDis) || b.upSt-a.upSt).slice(0,8),
  ];
  const seenC = new Set();
  const placedBoxes = [
    // Reserve corner zone headers so labels never collide with them
    { x1: padL + 8, y1: padT + 8, x2: padL + 235, y2: padT + 38 },
    { x1: W - padR - 230, y1: sy(0) - 36, x2: W - padR - 6, y2: sy(0) - 4 },
  ];
  const overlaps = (b) => placedBoxes.some(p => !(b.x2 < p.x1 || b.x1 > p.x2 || b.y2 < p.y1 || b.y1 > p.y2));

  candidates.forEach(t => {
    if (seenC.has(t.name)) return;
    seenC.add(t.name);
    const cx = sx(t.upDis), cy = sy(t.dnDis);
    const r = 5 + Math.sqrt(t.totSt / maxSt) * 18;
    const lbl = t.name.split(' ')[0];
    const lw = lbl.length * 6.8 + 10;
    const lh = 16;
    const offsets = [
      [0, -(r + 6), 'middle'],
      [r + 6, 4, 'start'],
      [-(r + 6), 4, 'end'],
      [0, r + 15, 'middle'],
      [r + 14, -(r + 4), 'start'],
      [-(r + 14), -(r + 4), 'end'],
      [r + 16, r + 12, 'start'],
      [0, -(r + 22), 'middle'],
    ];
    for (const [dx, dy, anchor] of offsets) {
      const tx = cx + dx, ty = cy + dy;
      const x1 = anchor === 'middle' ? tx - lw/2 : anchor === 'start' ? tx : tx - lw;
      const box = { x1, y1: ty - lh + 3, x2: x1 + lw, y2: ty + 4 };
      if (box.x1 < padL + 2 || box.x2 > W - padR - 2 || box.y1 < padT + 2 || box.y2 > padT + plotH - 2) continue;
      if (!overlaps(box)) {
        placedBoxes.push(box);
        const needLine = Math.hypot(dx, dy) > r + 16;
        if (needLine) {
          svg += `<line x1="${cx}" y1="${cy}" x2="${tx}" y2="${ty-4}" stroke="#475569" stroke-width="1.2" stroke-dasharray="2,2" pointer-events="none"/>`;
        }
        svg += `<text x="${tx}" y="${ty}" text-anchor="${anchor}" font-size="11" font-weight="900" fill="#1e293b" stroke="#ffffff" stroke-width="3.5" paint-order="stroke" pointer-events="none">${esc(lbl)}</text>`;
        break;
      }
    }
  });

  document.getElementById('pan-bubble-chart').innerHTML = `<svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}">${svg}</svg>`;
}

function renderTaxonDossier() {
  const t = TAXON_STATS[MIC_RANK].find(x => x.name === SELECTED_TAXON_NAME) || TAXON_STATS[MIC_RANK][0];
  if (!t) return;
  const role = t.dnDis > t.upDis ? 'guardian' : t.upDis > t.dnDis ? 'troublemaker' : 'mixed';
  const roleTitle = role === 'guardian' ? '🛡️ 腸道守護神型 (Pan-Disease Depleted)'
    : role === 'troublemaker' ? '😈 搗蛋上升型 (Pan-Disease Enriched)'
    : '🌀 雙面變色龍型 (Context-Dependent)';
  const projs = MIC_RANK === 'genus' ? DATA.gProjs : DATA.sProjs;

  // Diverging bar chart of top 16 diseases for this taxon
  const sortedRows = [...t.rows].sort((a, b) => Math.abs(b[2]-b[3]) - Math.abs(a[2]-a[3]) || (b[2]+b[3]) - (a[2]+a[3]));
  const topRows = sortedRows.slice(0, 16);
  const maxAbs = Math.max(...topRows.map(r => Math.max(r[2], r[3])), 1);
  const W = 900, mid = 490, rowH = 28, H = topRows.length * rowH + 36, span = 180;
  let barSvg = `
    <text x="${mid-12}" y="18" text-anchor="end" font-size="12" font-weight="900" fill="#047857">← ↓ 該菌在疾病中減少 (研究數)</text>
    <text x="${mid+12}" y="18" text-anchor="start" font-size="12" font-weight="900" fill="#be123c">該菌在疾病中增加 ↑ (研究數) →</text>
    <line x1="${mid}" y1="24" x2="${mid}" y2="${H-6}" stroke="#1e293b" stroke-width="2.5"/>
  `;
  topRows.forEach((r, i) => {
    const d = DATA.diseases[r[0]];
    const y = 32 + i * rowH;
    const wDn = (r[3] / maxAbs) * span;
    const wUp = (r[2] / maxAbs) * span;
    const lbl = disShort(d[0]);
    const trunc = lbl.length > 26 ? lbl.slice(0, 25) + '…' : lbl;
    barSvg += `
      <g style="cursor:pointer" onclick="switchTab('diseases'); selectDisease(${r[0]}, true);"
         onmousemove="showTip(event, '<b>${esc(disDisplay(d[0]))}</b><br/>↑ 上升: <b>${r[2]}</b> 研究 (LDA: ${r[4]??'-'})<br/>↓ 下降: <b>${r[3]}</b> 研究 (LDA: ${r[5]??'-'})<br/>點擊跳轉至該疾病圖鑑！')"
         onmouseleave="hideTip()">
        <text x="10" y="${y+16}" font-size="12" font-weight="800" fill="#1e293b">${esc(trunc)}</text>
        ${wDn>0 ? `<rect x="${mid-wDn}" y="${y+4}" width="${wDn}" height="16" rx="4" fill="#10b981" stroke="#1e293b" stroke-width="2"/>
                   <text x="${mid-wDn-6}" y="${y+16}" text-anchor="end" font-size="11" font-weight="900" fill="#047857">-${r[3]}</text>` : ''}
        ${wUp>0 ? `<rect x="${mid}" y="${y+4}" width="${wUp}" height="16" rx="4" fill="#ff5a5f" stroke="#1e293b" stroke-width="2"/>
                   <text x="${mid+wUp+6}" y="${y+16}" text-anchor="start" font-size="11" font-weight="900" fill="#be123c">+${r[2]}</text>` : ''}
      </g>
    `;
  });

  document.getElementById('taxon-dossier').innerHTML = `
    <div class="dossier-head">
      <div style="display:flex;align-items:center;gap:16px;flex-wrap:wrap;">
        <div style="background:${role==='guardian'?'#d1fae5':role==='troublemaker'?'#ffe4e6':'#fef3c7'};border:3.5px solid #1e293b;border-radius:22px;padding:8px;box-shadow:4px 4px 0 #1e293b;">
          ${renderMicrobeSVG(t.name, role, 78)}
        </div>
        <div>
          <div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:6px;">
            <span class="badge ${role==='guardian'?'dn':role==='troublemaker'?'up':'mix'}">${roleTitle}</span>
            <span class="badge">${MIC_RANK === 'genus' ? '屬 Genus' : '種 Species'}</span>
            <a class="badge" href="https://www.ncbi.nlm.nih.gov/Taxonomy/Browser/wwwtax.cgi?id=${t.ncbi}" target="_blank" rel="noopener">NCBI TaxID: ${t.ncbi} ↗</a>
          </div>
          <h2 style="margin:0;font-size:1.7rem;font-weight:900;font-style:italic;">${esc(t.name)}</h2>
          <div style="font-size:0.88rem;font-weight:700;color:#475569;margin-top:4px;">
            共出現在 <b>${t.rows.length}</b> 種疾病中（↓ ${t.dnDis} 種下降 · ↑ ${t.upDis} 種上升 · ⇄ ${t.mixDis} 種不一致；累計 <b>${t.totSt}</b> 筆研究紀錄）
          </div>
        </div>
      </div>
      <button class="comic-btn sm mint" onclick="exportTaxonCSV()">📥 匯出此菌 CSV</button>
    </div>

    <div class="chart-box" style="margin-bottom:16px;">
      <div style="font-weight:900;font-size:0.95rem;margin-bottom:6px;">📊 跨疾病影響力排行（點擊任一疾病可直接跳轉！）</div>
      <svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}">${barSvg}</svg>
    </div>

    <div class="table-wrap">
      <table class="comic-table">
        <thead>
          <tr><th>疾病 Disease</th><th>方向</th><th>↑ 研究</th><th>↓ 研究</th><th>Mean LDA (↑)</th><th>Mean LDA (↓)</th><th>測序</th><th>BioProjects</th></tr>
        </thead>
        <tbody>
          ${sortedRows.map(r => {
            const d = DATA.diseases[r[0]];
            const dir = dirFromCounts(r[2], r[3]);
            const dirBadge = dir === 'up' ? '<span class="badge up">↑ Increased</span>'
              : dir === 'dn' ? '<span class="badge dn">↓ Decreased</span>'
              : '<span class="badge mix">⇄ Inconsistent</span>';
            const pLinks = r[7].slice(0, 3).map(pi => `<a href="https://www.ncbi.nlm.nih.gov/bioproject/${projs[pi]}" target="_blank" rel="noopener">${projs[pi]}</a>`).join(', ')
              + (r[7].length > 3 ? ` +${r[7].length - 3}` : '');
            return `
              <tr>
                <td><span class="taxon-link" onclick="switchTab('diseases'); selectDisease(${r[0]}, true);">${esc(disDisplay(d[0]))}</span></td>
                <td>${dirBadge}</td>
                <td style="font-weight:800;color:#be123c;">${r[2]}</td>
                <td style="font-weight:800;color:#047857;">${r[3]}</td>
                <td>${r[4] !== null ? '+' + r[4] : '-'}</td>
                <td>${r[5] !== null ? r[5] : '-'}</td>
                <td>${seqBadge(r[6])}</td>
                <td style="font-size:0.78rem;">${pLinks}</td>
              </tr>
            `;
          }).join('')}
        </tbody>
      </table>
    </div>
  `;
}

function exportTaxonCSV() {
  const t = TAXON_STATS[MIC_RANK].find(x => x.name === SELECTED_TAXON_NAME);
  if (!t) return;
  const projs = MIC_RANK === 'genus' ? DATA.gProjs : DATA.sProjs;
  const seqStr = { 1: '16S', 2: 'mNGS', 3: '16S, mNGS' };
  downloadCSV(
    `GMrepo_taxon_${t.name.replace(/[^a-zA-Z0-9]+/g,'_')}.csv`,
    ['Taxon', 'NCBI_ID', 'Rank', 'Disease', 'MeSH', 'Studies_Up', 'Studies_Down', 'Direction', 'Mean_LDA_Up', 'Mean_LDA_Down', 'Sequencing', 'Projects'],
    t.rows.map(r => {
      const d = DATA.diseases[r[0]];
      return [t.name, t.ncbi, MIC_RANK, d[0], d[1], r[2], r[3], dirFromCounts(r[2], r[3]), r[4]??'', r[5]??'', seqStr[r[6]]||'', r[7].map(pi=>projs[pi]).join('; ')];
    })
  );
}

// ============================================================
// TAB 3: PAN-DISEASE HEATMAP
// ============================================================
function renderHeatmap() {
  const rank = document.getElementById('hm-rank').value;
  const group = document.getElementById('hm-group').value;
  const mode = document.getElementById('hm-taxa-mode').value;
  const isG = rank === 'genus';

  let disList = DATA.diseases.map((d, idx) => ({ d, idx })).filter(x => (isG ? x.d[5] : x.d[8]) > 0);
  if (group !== 'top18') disList = disList.filter(x => x.d[3] === group);
  disList.sort((a, b) => b.d[4] - a.d[4] || (isG ? b.d[5]-a.d[5] : b.d[8]-a.d[8]));
  disList = disList.slice(0, 18);

  const stats = TAXON_STATS[rank];
  let selTaxa = [];
  if (mode === 'guardians') {
    selTaxa = [...stats].sort((a, b) => (b.dnDis - b.upDis) - (a.dnDis - a.upDis) || b.dnSt - a.dnSt).slice(0, 24);
  } else if (mode === 'troublemakers') {
    selTaxa = [...stats].sort((a, b) => (b.upDis - b.dnDis) - (a.upDis - a.dnDis) || b.upSt - a.upSt).slice(0, 24);
  } else {
    const g12 = [...stats].sort((a, b) => (b.dnDis - b.upDis) - (a.dnDis - a.upDis) || b.dnSt - a.dnSt).slice(0, 12);
    const t12 = [...stats].sort((a, b) => (b.upDis - b.dnDis) - (a.upDis - a.dnDis) || b.upSt - a.upSt).slice(0, 12);
    selTaxa = [...g12, ...t12];
  }

  // Build quick lookup map (disIdx + '_' + taxIdx) -> row
  const lookup = new Map();
  (isG ? DATA.gRows : DATA.sRows).forEach(r => lookup.set(r[0] + '_' + r[1], r));

  let html = `<table class="hm-table"><thead><tr><th></th>`;
  selTaxa.forEach(t => {
    const shortN = t.name.length > 24 ? t.name.slice(0, 23) + '…' : t.name;
    html += `<th class="hm-col" onclick="inspectTaxon('${rank}','${esc(t.name).replace(/'/g,"\\'")}')">${esc(shortN)}</th>`;
  });
  html += `</tr></thead><tbody>`;

  disList.forEach(({ d, idx }) => {
    const dLbl = disShort(d[0]);
    html += `<tr><th class="hm-row" onclick="switchTab('diseases'); selectDisease(${idx}, true);">${esc(dLbl)} <span style="color:#64748b;font-size:0.7rem;">(${d[4]}p)</span></th>`;
    selTaxa.forEach(t => {
      const r = lookup.get(idx + '_' + t.idx);
      if (!r) {
        html += `<td class="hm-cell empty"></td>`;
      } else {
        const dir = dirFromCounts(r[2], r[3]);
        const net = r[2] - r[3];
        let bg = '#fde68a', fg = '#92400e', txt = '⇄';
        if (dir === 'up') {
          const a = Math.min(1, 0.3 + r[2] * 0.14);
          bg = `rgba(255, 90, 95, ${a.toFixed(2)})`;
          fg = r[2] >= 4 ? '#fff' : '#7f1d1d';
          txt = '+' + r[2];
        } else if (dir === 'dn') {
          const a = Math.min(1, 0.3 + r[3] * 0.14);
          bg = `rgba(16, 185, 129, ${a.toFixed(2)})`;
          fg = r[3] >= 4 ? '#fff' : '#064e3b';
          txt = '-' + r[3];
        } else {
          txt = `${r[2]}/${r[3]}`;
        }
        const tip = `<b>${esc(disDisplay(d[0]))}</b><br/><i>${esc(t.name)}</i><br/>↑ 疾病富集: <b>${r[2]}</b> (LDA: ${r[4]??'-'})<br/>↓ 健康富集: <b>${r[3]}</b> (LDA: ${r[5]??'-'})`;
        html += `<td class="hm-cell" style="background:${bg};color:${fg};border-color:#1e293b;"
          onclick="inspectTaxon('${rank}','${esc(t.name).replace(/'/g,"\\'")}')"
          onmousemove="showTip(event, '${tip.replace(/'/g,"\\'")}')"
          onmouseleave="hideTip()">${txt}</td>`;
      }
    });
    html += `</tr>`;
  });
  html += `</tbody></table>`;
  document.getElementById('heatmap-container').innerHTML = html;
}

// ============================================================
// TAB 4: DISEASE VS DISEASE ARENA
// ============================================================
function initArenaSelect() {
  const sel = document.getElementById('arena-pair');
  sel.innerHTML = DD_PAIRS.map((p, i) => `
    <option value="${i}">${disShort(p.p1)}  VS  ${disShort(p.p2)} (${p.rows.length} 筆標誌)</option>
  `).join('');
}

function getArenaRows() {
  const idx = Number(document.getElementById('arena-pair').value || 0);
  const rankF = document.getElementById('arena-rank').value;
  const q = (document.getElementById('arena-search').value || '').trim().toLowerCase();
  const pair = DD_PAIRS[idx];
  return pair.rows.filter(r => {
    if (rankF === 'genus' && r[0] !== 0) return false;
    if (rankF === 'species' && r[0] !== 1) return false;
    if (q && !r[1].toLowerCase().includes(q) && !r[3].toLowerCase().includes(q)) return false;
    return true;
  }).sort((a, b) => Math.abs(b[8]) - Math.abs(a[8]));
}

function renderArena() {
  const idx = Number(document.getElementById('arena-pair').value || 0);
  const pair = DD_PAIRS[idx];
  const rows = getArenaRows();
  const p1Rows = rows.filter(r => r[7] === 1);
  const p2Rows = rows.filter(r => r[7] === 2);

  document.getElementById('arena-banner').innerHTML = `
    <div class="vs-banner">
      <div class="vs-side">
        <div style="display:flex;justify-content:center;margin-bottom:6px;">${renderMicrobeSVG(pair.p1, 'guardian', 58)}</div>
        <h3>${esc(disShort(pair.p1))}</h3>
        <div style="font-size:0.8rem;color:#475569;font-weight:700;">${esc(pair.p1)}</div>
        <div style="margin-top:8px;"><span class="badge sky" style="font-size:0.95rem;padding:4px 14px;">富集標誌：${p1Rows.length} 筆</span></div>
      </div>
      <div class="vs-circle">VS</div>
      <div class="vs-side">
        <div style="display:flex;justify-content:center;margin-bottom:6px;">${renderMicrobeSVG(pair.p2, 'troublemaker', 58)}</div>
        <h3>${esc(disShort(pair.p2))}</h3>
        <div style="font-size:0.8rem;color:#475569;font-weight:700;">${esc(pair.p2)}</div>
        <div style="margin-top:8px;"><span class="badge coral" style="font-size:0.95rem;padding:4px 14px;">富集標誌：${p2Rows.length} 筆</span></div>
      </div>
    </div>
  `;

  // Deduplicate top markers per side by taxon max |LDA|
  function topUnique(arr) {
    const m = new Map();
    arr.forEach(r => {
      const k = r[1] + '_' + r[0];
      if (!m.has(k) || Math.abs(r[8]) > Math.abs(m.get(k)[8])) m.set(k, r);
    });
    return Array.from(m.values()).sort((a, b) => Math.abs(b[8]) - Math.abs(a[8])).slice(0, 10);
  }
  const leftTop = topUnique(p1Rows);
  const rightTop = topUnique(p2Rows);
  const nRows = Math.max(leftTop.length, rightTop.length, 1);
  const maxLDA = Math.max(...leftTop.map(r => Math.abs(r[8])), ...rightTop.map(r => Math.abs(r[8])), 4);
  const W = 940, mid = W / 2, rowH = 32, H = nRows * rowH + 44, span = 200;
  let svg = `
    <text x="${mid-16}" y="20" text-anchor="end" font-size="12.5" font-weight="900" fill="#0369a1">🥊 富集於 ${esc(disShort(pair.p1))} (|LDA|)</text>
    <text x="${mid+16}" y="20" text-anchor="start" font-size="12.5" font-weight="900" fill="#be123c">🥊 富集於 ${esc(disShort(pair.p2))} (|LDA|)</text>
    <line x1="${mid}" y1="28" x2="${mid}" y2="${H-8}" stroke="#1e293b" stroke-width="3" stroke-dasharray="6,4"/>
  `;
  for (let i = 0; i < nRows; i++) {
    const y = 40 + i * rowH;
    if (leftTop[i]) {
      const r = leftTop[i];
      const len = (Math.abs(r[8]) / maxLDA) * span;
      const lbl = r[1].length > 26 ? r[1].slice(0, 25) + '…' : r[1];
      svg += `
        <g onmousemove="showTip(event, '<b>${esc(r[1])}</b> (${r[0]===0?'Genus':'Species'})<br/>富集於: <b>${esc(disShort(pair.p1))}</b><br/>LDA: <b>${r[8]}</b> · p = ${r[9]}<br/>專案: ${r[3]}')" onmouseleave="hideTip()">
          <rect x="${mid-len}" y="${y}" width="${len}" height="20" rx="6" fill="#38bdf8" stroke="#1e293b" stroke-width="2"/>
          <text x="${mid-len-8}" y="${y+14}" text-anchor="end" font-size="11.5" font-weight="800" fill="#1e293b">${esc(lbl)} (${Math.abs(r[8]).toFixed(2)})</text>
        </g>`;
    }
    if (rightTop[i]) {
      const r = rightTop[i];
      const len = (Math.abs(r[8]) / maxLDA) * span;
      const lbl = r[1].length > 26 ? r[1].slice(0, 25) + '…' : r[1];
      svg += `
        <g onmousemove="showTip(event, '<b>${esc(r[1])}</b> (${r[0]===0?'Genus':'Species'})<br/>富集於: <b>${esc(disShort(pair.p2))}</b><br/>LDA: <b>${r[8]}</b> · p = ${r[9]}<br/>專案: ${r[3]}')" onmouseleave="hideTip()">
          <rect x="${mid}" y="${y}" width="${len}" height="20" rx="6" fill="#fb7185" stroke="#1e293b" stroke-width="2"/>
          <text x="${mid+len+8}" y="${y+14}" text-anchor="start" font-size="11.5" font-weight="800" fill="#1e293b">${esc(lbl)} (${Math.abs(r[8]).toFixed(2)})</text>
        </g>`;
    }
  }
  document.getElementById('arena-chart').innerHTML = `<svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}">${svg}</svg>`;
  renderArenaTable();
}

function renderArenaTable() {
  const idx = Number(document.getElementById('arena-pair').value || 0);
  const pair = DD_PAIRS[idx];
  const rows = getArenaRows();
  const show = rows.slice(0, 150);
  document.getElementById('arena-table-wrap').innerHTML = `
    <table class="comic-table">
      <thead><tr><th>層級</th><th>標誌菌 Taxon</th><th>富集於 Enriched In</th><th>LDA</th><th>p-value</th><th>測序</th><th>專案 Project</th></tr></thead>
      <tbody>
        ${show.map(r => `
          <tr>
            <td><span class="badge">${r[0]===0?'Genus':'Species'}</span></td>
            <td style="font-weight:800;font-style:italic;">${esc(r[1])}</td>
            <td><span class="badge ${r[7]===1?'seq16s':'up'}">${esc(disShort(r[7]===1?pair.p1:pair.p2))}</span></td>
            <td style="font-weight:800;">${r[8]}</td>
            <td>${r[9]}</td>
            <td>${seqBadge(r[4])}</td>
            <td><a href="https://www.ncbi.nlm.nih.gov/bioproject/${r[3]}" target="_blank" rel="noopener">${r[3]}</a></td>
          </tr>
        `).join('')}
      </tbody>
    </table>
    ${rows.length > 150 ? `<div style="padding:10px;text-align:center;font-weight:700;background:#fefce8;">顯示前 150 / ${rows.length} 筆，可點擊「匯出 CSV」下載完整對決紀錄！</div>` : ''}
  `;
}

function exportArenaCSV() {
  const idx = Number(document.getElementById('arena-pair').value || 0);
  const pair = DD_PAIRS[idx];
  const rows = getArenaRows();
  downloadCSV(
    `GMrepo_VS_${pair.p1.replace(/[^a-zA-Z0-9]+/g,'_')}_vs_${pair.p2.replace(/[^a-zA-Z0-9]+/g,'_')}.csv`,
    ['Rank', 'Taxon', 'NCBI_ID', 'Phenotype_1', 'Phenotype_2', 'Enriched_In', 'LDA', 'p_value', 'Sequencing', 'Project'],
    rows.map(r => [r[0]===0?'genus':'species', r[1], r[2], pair.p1, pair.p2, r[7]===1?pair.p1:pair.p2, r[8], r[9], r[4]===1?'16S':'mNGS', r[3]])
  );
}

// ============================================================
// TAB 5: INSIGHTS CHARTS & INTERACTIVE CARTOON QUIZ
// ============================================================
function renderInsightsCharts() {
  const m = DATA.meta;
  // 1. Sequencing chart
  const rs = m.rankSeq;
  const seqItems = [
    { lbl: '屬 Genus (16S)', val: rs.genus_16S, col: '#60a5fa' },
    { lbl: '屬 Genus (mNGS)', val: rs.genus_mNGS, col: '#a78bfa' },
    { lbl: '種 Species (16S)', val: rs.species_16S, col: '#38bdf8' },
    { lbl: '種 Species (mNGS)', val: rs.species_mNGS, col: '#8b5cf6' },
  ];
  const maxS = Math.max(...seqItems.map(x => x.val));
  document.getElementById('seq-chart').innerHTML = `<svg viewBox="0 0 540 190" width="540" height="190">
    ${seqItems.map((it, i) => {
      const y = 18 + i * 42;
      const w = (it.val / maxS) * 280;
      return `
        <text x="160" y="${y+19}" text-anchor="end" font-size="12.5" font-weight="800" fill="#1e293b">${it.lbl}</text>
        <rect x="172" y="${y+2}" width="${w}" height="24" rx="8" fill="${it.col}" stroke="#1e293b" stroke-width="2.5"/>
        <text x="${180+w}" y="${y+19}" font-size="12.5" font-weight="900" fill="#1e293b">${it.val.toLocaleString()}</text>
      `;
    }).join('')}
  </svg>`;

  // 2. Category breakdown
  const catCnt = {};
  DATA.diseases.forEach(d => { catCnt[d[3]] = (catCnt[d[3]] || 0) + 1; });
  const catArr = Object.entries(catCnt).sort((a, b) => b[1] - a[1]);
  const maxC = Math.max(...catArr.map(x => x[1]));
  document.getElementById('cat-chart').innerHTML = `<svg viewBox="0 0 540 ${catArr.length*32+18}" width="540" height="${catArr.length*32+18}">
    ${catArr.map(([k, v], i) => {
      const c = CATS[k] || CATS.All;
      const y = 10 + i * 32;
      const w = (v / maxC) * 260;
      return `
        <g style="cursor:pointer" onclick="switchTab('diseases'); selectCat('${k}');">
          <text x="165" y="${y+18}" text-anchor="end" font-size="12.5" font-weight="800" fill="#1e293b">${c.icon} ${c.zh}</text>
          <rect x="176" y="${y+2}" width="${w}" height="22" rx="7" fill="${c.color}" stroke="#1e293b" stroke-width="2.2"/>
          <text x="${184+w}" y="${y+18}" font-size="12" font-weight="900" fill="#1e293b">${v} 種疾病</text>
        </g>
      `;
    }).join('')}
  </svg>`;

  // 3. Replication pyramid
  const buckets = ['1', '2', '3-4', '5+'];
  const lbls = { '1': '1 個研究', '2': '2 個研究', '3-4': '3–4 個研究', '5+': '≥ 5 個研究 (高度重複!)' };
  const maxR = Math.max(...buckets.map(b => Math.max(m.repGenus[b], m.repSpecies[b])));
  document.getElementById('rep-chart').innerHTML = `<svg viewBox="0 0 540 210" width="540" height="210">
    <text x="180" y="16" font-size="11.5" font-weight="900" fill="#047857">■ 屬 Genus</text>
    <text x="275" y="16" font-size="11.5" font-weight="900" fill="#be123c">■ 種 Species</text>
    ${buckets.map((b, i) => {
      const y = 30 + i * 44;
      const wg = Math.max(8, (m.repGenus[b] / maxR) * 260);
      const ws = Math.max(8, (m.repSpecies[b] / maxR) * 260);
      return `
        <text x="168" y="${y+22}" text-anchor="end" font-size="12" font-weight="800" fill="#1e293b">${lbls[b]}</text>
        <rect x="178" y="${y}" width="${wg}" height="15" rx="5" fill="#34d399" stroke="#1e293b" stroke-width="2"/>
        <text x="${184+wg}" y="${y+12}" font-size="11" font-weight="800">${m.repGenus[b].toLocaleString()}</text>
        <rect x="178" y="${y+18}" width="${ws}" height="15" rx="5" fill="#fb7185" stroke="#1e293b" stroke-width="2"/>
        <text x="${184+ws}" y="${y+30}" font-size="11" font-weight="800">${m.repSpecies[b].toLocaleString()}</text>
      `;
    }).join('')}
  </svg>`;

  // 4. Top 10 projects
  const topP = m.topProjects.slice(0, 10);
  const maxP = Math.max(...topP.map(x => x[1]));
  document.getElementById('proj-chart').innerHTML = `<svg viewBox="0 0 540 ${topP.length*28+14}" width="540" height="${topP.length*28+14}">
    ${topP.map(([pid, cnt, seq], i) => {
      const y = 8 + i * 28;
      const w = (cnt / maxP) * 260;
      const col = seq === 'mNGS' ? '#c4b5fd' : '#93c5fd';
      return `
        <a href="https://www.ncbi.nlm.nih.gov/bioproject/${pid}" target="_blank" rel="noopener">
          <text x="130" y="${y+16}" text-anchor="end" font-size="12" font-weight="800" fill="#0284c7">${pid}</text>
          <rect x="140" y="${y+2}" width="${w}" height="19" rx="6" fill="${col}" stroke="#1e293b" stroke-width="2"/>
          <text x="${148+w}" y="${y+16}" font-size="11.5" font-weight="900" fill="#1e293b">${cnt} 筆 (${seq})</text>
        </a>
      `;
    }).join('')}
  </svg>`;
}

// ============================================================
// INTERACTIVE CARTOON QUIZ (6 DATA-GROUNDED QUESTIONS)
// ============================================================
const QUIZ = [
  {
    q: '在 GMrepo v3 收錄的 159 種疾病中，哪一種疾病擁有最多獨立研究專案（29 項專案）？',
    opts: ['大腸直腸癌 (Colorectal Neoplasms)', '克隆氏症 (Crohn Disease)', '巴金森氏症 (Parkinson Disease)', '新冠肺炎 (COVID-19)'],
    ans: 0,
    exp: '大腸直腸癌 (Colorectal Neoplasms) 共有 29 個專案、219 個標誌屬與 441 個標誌種，是 GMrepo 中研究最密集的疾病！'
  },
  {
    q: '在大腸直腸癌 (Colorectal Neoplasms) 中，重複出現在高達 22 個研究中都顯著上升 (↑) 的「頭號搗蛋菌屬」是誰？',
    opts: ['Faecalibacterium', 'Parvimonas', 'Roseburia', 'Bifidobacterium'],
    ans: 1,
    exp: 'Parvimonas（22 研究 ↑）與 Peptostreptococcus（21 研究 ↑）都是源自口腔的厭氧菌，在大腸癌腫瘤微環境中反覆被檢出上升！'
  },
  {
    q: '下列哪一種「腸道守護神」菌屬在最多種疾病（高達 52 種疾病！）中顯著下降 (↓)？',
    opts: ['Enterococcus', 'Fusobacterium', 'Lachnospira', 'Escherichia'],
    ans: 2,
    exp: 'Lachnospira（↓52 疾病）、Fusicatenibacter（↓49 疾病）與 Faecalibacterium（↓46 疾病）皆為經典的短鏈脂肪酸/丁酸產生菌，生病時最容易流失！'
  },
  {
    q: '在菌種 (Species) 層級的 6,004 筆疾病-健康標誌中，哪種定序平台貢獻了絕大多數（近 89%）的紀錄？',
    opts: ['16S rRNA 擴增子定序', 'mNGS 宏基因體鳥槍法測序', '兩者各佔 50%', 'Sanger 定序'],
    ans: 1,
    exp: 'mNGS（Metagenomic Next-Generation Sequencing）能解析到物種甚至菌株層級，因此在 Species 標誌紀錄中佔比高達近 89%！'
  },
  {
    q: '在「疾病對決競技場 (Disease vs Disease)」中，哪一組疾病的標誌菌紀錄最多（高達 615 筆）？',
    opts: ['第一型糖尿病 vs 第二型糖尿病', '潰瘍性結腸炎 vs 克隆氏症', '肝細胞癌 vs 膽管癌', '腸道息肉 vs 大腸直腸癌'],
    ans: 1,
    exp: '同屬發炎性腸道疾病 (IBD) 的「潰瘍性結腸炎 (UC) vs 克隆氏症 (CD)」共有 615 筆差異標誌菌紀錄，是臨床鑑別診斷的研究熱點！'
  },
  {
    q: '在 GMrepo 的 LEfSe 分析中，如果某個菌的 LDA 分數是「負值（例如 -3.8）」，代表什麼意思？',
    opts: ['該菌在疾病組大幅上升', '統計結果沒有顯著性', '該菌在健康組較豐富（也就是在疾病組下降 ↓）', '定序失敗的錯誤碼'],
    ans: 2,
    exp: '答對了！在 GMrepo 疾病 vs 健康的比較中，負的 LDA 表示該菌在 Health 健康組富集，亦即在疾病組顯著減少 (↓)！'
  }
];

let quizIdx = 0, quizScore = 0, quizAnswered = false;
function renderQuiz() {
  document.getElementById('quiz-score-badge').textContent = `分數：${quizScore} / ${QUIZ.length}`;
  const box = document.getElementById('quiz-content');
  if (quizIdx >= QUIZ.length) {
    const emoji = quizScore >= 5 ? '🏆🎉' : quizScore >= 3 ? '🌟😊' : '💪🦠';
    box.innerHTML = `
      <div style="text-align:center;padding:18px;">
        <div style="display:flex;justify-content:center;gap:12px;margin-bottom:10px;">
          ${renderMicrobeSVG('Faecalibacterium','guardian',72)}
          ${renderMicrobeSVG('Roseburia','guardian',72)}
        </div>
        <h3 style="margin:0 0 6px;font-size:1.5rem;font-weight:900;">${emoji} 挑戰完成！你拿到 ${quizScore} / ${QUIZ.length} 分！</h3>
        <p style="font-weight:700;color:#475569;">${quizScore===6 ? '太神啦！你是認證的腸道菌相大師！' : '很棒喔！歡迎回到上方圖鑑繼續探索更多菌株秘密！'}</p>
        <button class="comic-btn primary" onclick="quizIdx=0; quizScore=0; quizAnswered=false; renderQuiz();">🔄 再玩一次</button>
      </div>
    `;
    return;
  }
  const cur = QUIZ[quizIdx];
  box.innerHTML = `
    <div style="font-size:0.84rem;font-weight:800;color:#92400e;margin-bottom:6px;">第 ${quizIdx+1} 題 / 共 ${QUIZ.length} 題</div>
    <div style="font-size:1.12rem;font-weight:900;margin-bottom:14px;">${cur.q}</div>
    <div id="quiz-opts">
      ${cur.opts.map((o, i) => `<button class="quiz-opt" id="qopt-${i}" onclick="answerQuiz(${i})">${String.fromCharCode(65+i)}. ${o}</button>`).join('')}
    </div>
    <div id="quiz-feedback"></div>
  `;
}

function answerQuiz(choice) {
  if (quizAnswered) return;
  quizAnswered = true;
  const cur = QUIZ[quizIdx];
  const ok = choice === cur.ans;
  if (ok) quizScore++;
  document.getElementById('quiz-score-badge').textContent = `分數：${quizScore} / ${QUIZ.length}`;
  cur.opts.forEach((_, i) => {
    const b = document.getElementById('qopt-' + i);
    b.disabled = true;
    if (i === cur.ans) b.classList.add('correct');
    else if (i === choice) b.classList.add('wrong');
  });
  document.getElementById('quiz-feedback').innerHTML = `
    <div class="speech-bubble" style="margin-top:12px;background:${ok?'#ecfdf5':'#fff1f2'};">
      <div>
        <b>${ok ? '🎉 答對了！' : '💡 差一點點！'}</b> ${cur.exp}
      </div>
      <button class="comic-btn sm primary" onclick="quizIdx++; quizAnswered=false; renderQuiz();">${quizIdx+1<QUIZ.length?'下一題 →':'看總分 🏆'}</button>
    </div>
  `;
}

// ============================================================
// INIT
// ============================================================
function init() {
  renderHeroMascots();
  renderKPIs();
  renderCatPills();
  renderTopDiseasesChart();
  renderDiseaseDossier();
  renderDiseaseGrid();
  populateTaxonDatalist();
  initArenaSelect();
  renderQuiz();
}
init();
</script>
</body>
</html>
"""


def main():
    print(f"Reading {XLSX_PATH} ...")
    dataset = extract_dataset()
    data_json = json.dumps(dataset, separators=(",", ":"), ensure_ascii=False)
    # Prevent accidental </script> breaking HTML if ever present
    data_json = data_json.replace("</", "<\\/")
    html = HTML_TEMPLATE.replace("__DATA_JSON__", data_json)
    OUT_HTML.write_text(html, encoding="utf-8")
    print(f"Wrote {OUT_HTML} ({OUT_HTML.stat().st_size:,} bytes / {OUT_HTML.stat().st_size/1024:.1f} KB)")
    print("Meta summary:", json.dumps(dataset["meta"], ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
