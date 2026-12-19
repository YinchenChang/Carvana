"""Carvana（CVNA）個股閱讀頁 v1.1（2026-12-19；v1.0 為 2026-12-18）。
版面與品質比照 company-models 的 NVIDIA 個股閱讀頁 v2.1（markets/stock_pages/src/nvidia.py）：先講結論，再看估值、敏感度、
反向 DCF、損益、驅動因子、Carvana 專屬模組（收支與信用）、對帳、資料狀態。
資料：model/dist 的 Carvana 個股模型活頁簿（計算程式輸出）與 model/data/rowmap_current.json（建置時的列號對照）。
頁上每個數字都由程式讀出或換算（reg() 登錄來源格），沒有手寫數字；標「本頁計算」者為讀出後的加減乘除或反解。
用法：python3 tools/reading_page/carvana.py 輸出.html 清單.json"""
import json, os, sys
from openpyxl.utils import get_column_letter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import lib  # noqa: E402
from stocklib import *  # noqa: E402,F401,F403

P = "Carvana"
wb = WB(P, "model/dist/*Carvana個股模型_v*.xlsx")
N, S = wb.n, wb.s
RM = json.load(open(os.path.join(REPO, "model/data/rowmap_current.json"), encoding="utf-8"))
R, PR, CR = RM["R"], RM["P"], RM["C"]
IN = RM["ROWMAP"]["In"]; QR = RM["ROWMAP"]["Q"]; K = RM["ROWMAP"]["Credit"]["K"]; CS = RM["ROWMAP"]["Credit"]
VR = RM["ROWMAP"]["Val"]["VR"]; VS = RM["ROWMAP"]["Val"]["VS"]; RCR = RM["ROWMAP"]["Recon"]; SEN = RM["ROWMAP"]["Sens"]
SC = ["A", "B", "C"]
SCN = {"A": "樂觀（A）", "B": "基準（B）", "C": "信用壓力（C）"}
SCOL = {"A": C[2], "B": C[0], "C": C[7]}
yc = lambda y: get_column_letter(3 + y - 2025)            # Thesis／PL／CF／Credit：C＝FY2025 … M＝FY2035
vc = lambda y: get_column_letter(3 + y - 2027)            # Val DCF：C＝FY2027 … K＝FY2035


def inp(k, fig="輸入", lab=None):
    return N(fig, lab or k, "In", f"E{IN[k]}")


def U(v):
    return v / px - 1


def yrow(fig, label, sheet, row, years):
    return [N(fig, f"{label} FY{y}", sheet, f"{yc(y)}{row}") for y in years]


def pcalc(fig, label, v, how):
    return reg(P, fig, label, v, "本頁計算：" + how)


# ───────── 基本數字 ─────────
px = N("橫幅", "現價", "Val", f"C{VR['px']}")
px_label = S("橫幅", "現價標籤", "Val", f"A{VR['px']}")      # 現價（2026-12-17 收盤）
px_date = px_label.split("（")[1].split(" ")[0]
tp = N("橫幅", "加權目標價", "Val", f"C{VR['tp']}")
up = N("橫幅", "上檔空間", "Val", f"C{VR['up']}")
rate = S("橫幅", "投資建議", "Val", f"C{VR['rec']}")
assert rate == rating(up), (rate, up)
dcf_w = N("估值", "加權每股價值：DCF", "Val", f"C{VR['dcf_w']}")
mult_w = N("估值", "加權每股價值：倍數法", "Val", f"C{VR['mult_w']}")
an_tgt = N("估值", "分析師平均目標價", "Val", f"C{VR['an']}")
wacc = N("估值", "WACC", "Val", f"C{VR['wacc']}")
ke = N("估值", "股權成本", "Val", f"C{VR['ke']}")
peer = N("估值", "同業 EV/EBITDA 中位數", "Val", f"C{VR['peer']}")
mult = N("估值", "適用倍數", "Val", f"C{VR['mult']}")
mkt_ev = N("估值", "市場隱含 EV", "Val", f"C{VR['mkt_ev']}")
mkt_mult = N("估值", "市場 EV ÷ TTM EBITDA", "Val", f"C{VR['mkt_mult']}")
nd = N("估值", "淨債務", "Val", f"C{VR['nd']}")
tra = N("估值", "TRA 負債", "Val", f"C{VR['tra']}")
irr_w = N("估值", "機率加權市場隱含報酬率", "Val", f"C{VR['irr_w']}")
w_dcf = inp("w_dcf", "估值", "DCF 權重")
prob = {s: inp(f"p_{s}", "估值", f"情境 {s} 機率") for s in SC}
sh = inp("sh_fx", "估值", "完全轉換股數")
g_tv = inp("g_tv", "估值", "永續成長率")
prem = inp("prem", "估值", "成長溢價倍數")
rf = inp("rf", "估值", "無風險利率"); erp = inp("erp", "估值", "股權風險溢酬")
beta = inp("beta", "估值", "Beta（產業 β 依 Carvana 槓桿加回）"); beta_raw = inp("beta_raw", "估值", "原始 Beta（只對照）")
beta_ind = inp("beta_ind", "估值", "產業無槓桿 β"); beta_u = inp("beta_u", "估值", "無槓桿 β（Blume）"); beta_de = inp("beta_de", "估值", "債務 ÷ 股權市值")
t_val = inp("t_val", "估值", "估值用稅率")
E_v = N("估值", "股權市值", "Val", f"C{VR['E']}"); D_v = N("估值", "債務", "Val", f"C{VR['D']}")
kd = inp("kd", "估值", "稅前債務成本")
ps = {s: {k: N("估值", f"{SCN[s]} {k}", "Val", f"C{VS[s][k]}") for k in ("ps_dcf", "ps_mult", "tp", "ev", "tv", "tvsh", "tvm", "irr")} for s in SC}
build_ver = S("資料狀態", "模型標題", "README", "A1")                 # Carvana（CVNA）個股模型 v0.4.0（2026-12-18）— …
ver = build_ver.split(" v")[1].split("（")[0]
assert rate == "中立", rate          # 本版文字依「中立」撰寫；評等改變時要重寫第 1、4、9 章與橫幅
flip_dn = pcalc("橫幅", "評等降到放空的目標價門檻：現價 × 0.75", px * 0.75, f"Val!C{VR['px']} × 0.75")
flip_up = pcalc("橫幅", "評等升到買進的目標價門檻：現價 × 1.25", px * 1.25, f"Val!C{VR['px']} × 1.25")

# DCF 重算（本頁）：與模型 Val 頁同一公式，用來反解「現價隱含的折現率」
ufcf = {s: [wb.n("反向DCF", f"{SCN[s]} UFCF FY{y}", "Val", f"{vc(y)}{VS[s]['ufcf']}") for y in range(2027, 2036)] for s in SC}
ebitda27 = {s: N("反向DCF", f"{SCN[s]} 2027 年調整後 EBITDA", "PL", f"{yc(2027)}{PR[s]['ebitda']}") for s in SC}


def dcf_ps(s, w):
    ev = sum(f / (1 + w) ** (i + 1) for i, f in enumerate(ufcf[s])) + ufcf[s][-1] * (1 + g_tv) / (w - g_tv) / (1 + w) ** 9
    return (ev - nd - tra) / sh


def dcf_wt(w):
    return sum(prob[s] * dcf_ps(s, w) for s in SC)


for s in SC:      # 本頁公式與模型逐情境相同（防止反解用錯公式）
    assert abs(dcf_ps(s, wacc) / ps[s]["ps_dcf"] - 1) < 1e-9, s
assert abs(dcf_wt(wacc) / dcf_w - 1) < 1e-9


def solve(f, target, lo=0.031, hi=0.6):
    for _ in range(200):
        m = (lo + hi) / 2
        if (f(m) - target) * (f(lo) - target) > 0:
            lo = m
        else:
            hi = m
    return (lo + hi) / 2


w_px = pcalc("反向DCF", "現價隱含 WACC（DCF 加權每股＝現價）", solve(dcf_wt, px), "以 Val 頁三情境無槓桿自由現金流與永續公式，反解 Σ 機率 × DCF 每股＝現價")
w_dn = pcalc("反向DCF", "評等降到放空的 WACC（倍數法不變）", solve(lambda w: w_dcf * dcf_wt(w) + (1 - w_dcf) * mult_w, flip_dn), "反解 w_dcf × DCF(WACC)＋（1 − w_dcf）× 倍數法＝現價 × 0.75")
w_up = pcalc("反向DCF", "評等升到買進需要的 WACC（倍數法不變）", solve(lambda w: w_dcf * dcf_wt(w) + (1 - w_dcf) * mult_w, flip_up), "反解 … ＝現價 × 1.25")
assert wacc < w_dn and w_up < wacc
# 放空門檻對應的產業 β：WACC → ke → 加槓桿 β → 無槓桿 β → 去掉 Blume
ke_dn = (w_dn * (E_v + D_v) - kd * (1 - t_val) * D_v) / E_v
bind_dn = pcalc("反向DCF", "評等降到放空的產業無槓桿 β", ((ke_dn - rf) / erp / (1 + (1 - t_val) * beta_de) - 0.33) / 0.67, "由上列 WACC 反推：ke＝（WACC ×（E＋D）− kd ×（1−t）× D）÷ E；β＝（ke − rf）÷ ERP；÷（1＋（1−t）× D/E）；再反 Blume")
# 沿用 v0.4.0 的做法（原始 β 的 Blume 調整）時的目標價：同一份現金流，只換折現率
beta_old = pcalc("反向DCF", "v0.4.0 做法的 β（0.67 × 原始＋0.33）", 0.67 * beta_raw + 0.33, f"0.67 × In!E{IN['beta_raw']}＋0.33")
ke_old = rf + beta_old * erp
wacc_old = pcalc("反向DCF", "v0.4.0 做法的 WACC", (ke_old * E_v + kd * (1 - t_val) * D_v) / (E_v + D_v), "（ke × E＋kd ×（1−t）× D）÷（E＋D），ke＝rf＋β × ERP")
tp_old = pcalc("反向DCF", "v0.4.0 做法的加權目標價", w_dcf * dcf_wt(wacc_old) + (1 - w_dcf) * mult_w, "w_dcf × DCF（上列 WACC）＋（1 − w_dcf）× 倍數法")
assert abs(w_dcf * dcf_wt(wacc) + (1 - w_dcf) * mult_w - tp) / tp < 1e-9
e27w = sum(prob[s] * ebitda27[s] for s in SC)
m_px = pcalc("反向DCF", "現價隱含 2027 年 EV/EBITDA 倍數", (px * sh + nd + tra) / e27w, "（現價 × 股數＋淨債務＋TRA）÷ Σ 機率 × 2027 年調整後 EBITDA")
prem_px = pcalc("反向DCF", "現價隱含成長溢價（相對同業中位數）", m_px / peer, "上列 ÷ Val!C11")

# ───────── 1 命題與核心問題 ─────────
ways0 = [(f"DCF：{SCN[s]}", ps[s]["ps_dcf"]) for s in SC] + [(f"倍數法：{SCN[s]}", ps[s]["ps_mult"]) for s in SC] + \
        [("DCF（情境加權）", dcf_w), ("倍數法（情境加權）", mult_w), ("模型目標價（兩法各半）", tp), ("分析師平均目標價（只對照）", an_tgt)]
n_above = sum(1 for _, v in ways0[:6] if v > px)
c0 = card("c0", "圖 1｜本頁最重要的一張", f"「{rate}」靠的是什麼：業務假設，還是 β 的做法？",
          f"<b>β 的做法決定一半結論。</b>本版改用產業 β：汽車零售業無槓桿 β {fmt(beta_ind, 2)}（Blume 後 {fmt(beta_u, 2)}），依 Carvana 債務／股權市值 {pct(beta_de, 1)} 加回為 <b>{fmt(beta, 2)}</b>，WACC <b>{pct(wacc, 1)}</b>，與現價隱含的 {pct(w_px, 1)} 只差 {fmt((wacc - w_px) * 100, 1)} 個百分點。六個情境價值（三情境 × 兩種方法）有 {n_above} 個高於現價 {fmt(px, 2)} 美元；加權後 DCF {fmt(dcf_w, 2)}、倍數法 {fmt(mult_w, 2)}，目標價 {fmt(tp, 2)} 美元。若沿用 v0.4.0 的原始 β {fmt(beta_raw, 2)}（Blume 後 {fmt(beta_old, 2)}），同一份現金流的目標價只有 {fmt(tp_old, 2)} 美元（{rating(U(tp_old))}）。賣方平均 {fmt(an_tgt, 2)} 美元，只對照。",
          hbar_chart(ways0, "美元", colors=[RCOL[rating(U(v))] for _, v in ways0], ref=(px, f"現價 {fmt(px, 2)}"), ml=260),
          f"DCF＝FY2027–FY2035 無槓桿自由現金流＋永續價值，以 2026 年底為基準點、WACC {pct(wacc, 1)} 折現，扣淨債務 {fmt(nd, 0)} 與 TRA 負債 {fmt(tra, 0)} 百萬美元後除以完全轉換股數 {fmt(sh, 0)} 百萬股。倍數法＝2027 年調整後 EBITDA × 同業 EV/EBITDA 中位數 {fmt(peer, 2)} 倍 × 成長溢價 {fmt(prem, 1)}。情境權重 {pct(prob['A'])}／{pct(prob['B'])}／{pct(prob['C'])}（Assumed）。長條顏色＝該數字對現價的評等。v0.4.0 做法的目標價為本頁計算：只把 WACC 換成 {pct(wacc_old, 1)}，現金流與倍數法不變。",
          f"Val!C{VS['A']['ps_dcf']}:C{VS['C']['ps_mult']}（各情境）、C{VR['dcf_w']}、C{VR['mult_w']}、C{VR['tp']}、C{VR['an']}、C{VR['wacc']}、C{VR['E']}:C{VR['D']}；In!E{IN['beta_ind']}:E{IN['beta']}、E{IN['beta_raw']}。")

sens = {}
for r in range(SEN["first"], SEN["last"] + 1):
    k = wb.raw("Sens", f"B{r}")
    sens[k] = dict(name=wb.raw("Sens", f"A{r}"), lo=wb.raw("Sens", f"C{r}"), hi=wb.raw("Sens", f"D{r}"),
                   tlo=reg(P, "敏感度", f"{k} 低值目標價變化", wb.raw("Sens", f"F{r}"), f"Sens!F{r}"),
                   thi=reg(P, "敏感度", f"{k} 高值目標價變化", wb.raw("Sens", f"G{r}"), f"Sens!G{r}"),
                   llo=wb.raw("Sens", f"H{r}"), lhi=wb.raw("Sens", f"I{r}"), glo=wb.raw("Sens", f"J{r}"), ghi=wb.raw("Sens", f"K{r}"), row=r)
def stp(k, side):
    lab = {"lo": "低值", "hi": "高值"}[side]
    return pcalc("圖1b", f"{k} 取{lab}的加權目標價", tp * (1 + sens[k]["t" + side]), f"Val!C{VR['tp']} ×（1＋Sens!{'F' if side == 'lo' else 'G'}{sens[k]['row']}）")


cases = [("模型基準", tp),
         (f"產業 β 取低值 {fmt(sens['beta_ind']['lo'], 2)}（自算經銷商）", stp("beta_ind", "lo")),
         (f"產業 β 取高值 {fmt(sens['beta_ind']['hi'], 2)}（車廠）", stp("beta_ind", "hi")),
         (f"沿用 v0.4.0 的原始 β（Blume {fmt(beta_old, 2)}）", tp_old),
         (f"成長溢價 {fmt(sens['prem']['hi'], 0)} 倍（基準 {fmt(prem, 1)}）", stp("prem", "hi")),
         (f"成長溢價 {fmt(sens['prem']['lo'], 0)} 倍（與同業同價）", stp("prem", "lo")),
         (f"永續成長率 {pct(sens['g_tv']['lo'], 0)}（基準 {pct(g_tv, 0)}）", stp("g_tv", "lo")),
         ("只看倍數法", mult_w), ("只看 DCF", dcf_w), ("樂觀情境機率 100%", ps["A"]["tp"])]
c1_rates = [rating(U(v)) for _, v in cases]
c1_rows = [[esc(nm), fmt(v, 2), spct(pcalc("圖1b", f"{nm} 上檔", U(v), "目標價 ÷ 現價 − 1")), f'<span style="color:{RCOL[r]};font-weight:650">{r}</span>'] for (nm, v), r in zip(cases, c1_rates)]
one = [i for i in range(1, 7) if i != 3]                   # 一次動一個輸入的案例（第 3 列「沿用原始 β」另述）
down = [cases[i][0] for i in one if c1_rates[i] != rate]
keep = [cases[i][0] for i in one if c1_rates[i] == rate]
down_r = "、".join(sorted(set(c1_rates[i] for i in one if c1_rates[i] != rate)))
gap_dn = pcalc("圖1b", "目標價高於放空門檻的幅度", tp / flip_dn - 1, "Val 目標價 ÷（現價 × 0.75）− 1")
c1 = card("c1", "圖 1b", "哪一項假設換掉，評等會變？",
          f"目標價 {fmt(tp, 2)} 美元落在「{rate}」區間（{fmt(flip_dn, 2)}～{fmt(flip_up, 2)} 美元）的<b>下緣</b>，只比放空門檻高 {pct(gap_dn, 1)}。一次只動一項時，<b>{'、'.join(down)}</b>，各自都會讓評等變成「{down_r}」；{'、'.join(keep)}仍是{rate}；沿用 v0.4.0 的原始 β 則是{c1_rates[3]}。倍數法不變時，WACC 高於 <b>{pct(w_dn, 1)}</b> 就是放空；要到買進，WACC 得降到 {pct(w_up, 1)}。",
          hbar_chart([(nm, v) for nm, v in cases], "美元", colors=[RCOL[r] for r in c1_rates], ref=(px, f"現價 {fmt(px, 2)}"), ml=320) +
          fold(table(["讀法", "目標價（美元）", "相對現價", "照評等規則"], c1_rows), "展開各讀法的目標價與評等"),
          f"β、成長溢價、永續成長率各列是模型敏感度頁「把該輸入換成低值或高值後整本重算」的結果。「沿用 v0.4.0 的原始 β」為本頁計算（只換 WACC 為 {pct(wacc_old, 1)}）。「樂觀情境機率 100%」＝Val 頁情境 A 的目標價。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。",
          f"Sens!F{sens['beta_ind']['row']}:G{sens['beta_ind']['row']}、F{sens['prem']['row']}:G{sens['prem']['row']}、F{sens['g_tv']['row']}；Val!C{VR['tp']}、C{VR['dcf_w']}、C{VR['mult_w']}、C{VS['A']['tp']}；現價 Val!C{VR['px']}。")

gosE = {s: N("命題", f"{SCN[s]} 2027 出售利得 ÷ EBITDA", "PL", f"{yc(2027)}{PR[s]['gos_sh']}") for s in SC}
levC27 = N("命題", "情境 C 2027 債務／EBITDA", "Credit", f"{yc(2027)}{K['C']['lev']}")
levxgC27 = N("命題", "情境 C 2027 債務／扣除出售利得 EBITDA", "Credit", f"{yc(2027)}{K['C']['lev_xg']}")
gateB = N("命題", "情境 B 收支關卡 FY27–31", "CF", "D4"); gateC = N("命題", "情境 C 收支關卡 FY27–31", "CF", "E4")
needC = N("命題", "情境 C 新增外部融資", "CF", "E5"); mincashC = N("命題", "情境 C 期間最低現金", "CF", "E6")
runway = N("命題", "資金斷點：全部停止可撐月數", "Credit", f"C{CS['S3']['runway']}")
runway2 = N("命題", "資金斷點：Ally 照常可撐月數", "Credit", f"D{CS['S3']['runway']}")
moody_lev = inp("moody_lev", "命題", "Moody's 升評門檻"); sp_lev = inp("sp_lev", "命題", "S&P 再升評門檻")
req_u = N("命題", "市場隱含 2030 年零售台數", "Val", f"C{VR['req_u']}")
uB30 = N("命題", "情境 B 2030 年零售台數", "Thesis", f"{yc(2030)}{R['B']['u']}")
uA30 = N("命題", "情境 A 2030 年零售台數", "Thesis", f"{yc(2030)}{R['A']['u']}")
unit_cap = inp("unit_cap", "命題", "公司 300 萬台用地上限")
thesis_txt = S("命題", "命題原文", "README", "A2")
question_txt = S("命題", "核心問題原文", "README", "A3")
props = table(["命題（模型建立時設定）", "模型現在的答案", "判讀"], num_from=9, rows=[
    ["調整後 EBITDA 約一半來自「把車貸賣掉的利得」", f"2027 年出售利得占調整後 EBITDA：樂觀 {pct(gosE['A'])}、基準 {pct(gosE['B'])}、信用壓力 {pct(gosE['C'])}", "成立：三個情境都在四成五上下，獲利對車貸二級市場的依賴不會因成長而下降"],
    ["信用循環轉向時，利得、放款與台數會同時被壓縮", f"情境 C 2027 年利得率 {pct(N('命題', '情境 C 2027 利得率', 'Thesis', f'{yc(2027)}{R["C"]["gos_m"]}'), 1)}（基準 {pct(N('命題', '情境 B 2027 利得率', 'Thesis', f'{yc(2027)}{R["B"]["gos_m"]}'), 1)}）、台數 {spct(N('命題', '情境 C 2027 台數年增', 'Thesis', f'{yc(2027)}{R["C"]["g"]}'), 0)}；調整後 EBITDA {fmt(ebitda27['C'], 0)} 對基準 {fmt(ebitda27['B'], 0)} 百萬美元", f"成立：EBITDA 少 {pct(1 - ebitda27['C'] / ebitda27['B'])}，比台數跌幅大得多（槓桿效果）"],
    ["不靠新股與新債能否維持收支平衡（核心問題一）", f"FY2027–FY2031 收支關卡合計：基準 {fmt(gateB, 0)}、信用壓力 {fmt(gateC, 0)} 百萬美元；情境 C 新增外部融資 {fmt(needC, 0)}，期間最低現金 {fmt(mincashC, 0)}", "能：三情境都不需要新增外部融資；但這是在「二級市場仍承接車貸」的前提下"],
    ["債務／EBITDA 會不會越過評等門檻（核心問題二）", f"情境 C 2027 年 {fmt(levC27, 2)} 倍（扣除出售利得後 {fmt(levxgC27, 2)} 倍）；Moody's 升評門檻 {fmt(moody_lev, 1)} 倍、S&P 再升評門檻 {fmt(sp_lev, 1)} 倍、S&P 降評壓力 3 倍", f"情境 C 2027 年超過 S&P 的 3 倍降評線（{fmt(levC27, 2)} 倍），未超過 Moody's 4 倍；扣除出售利得後兩條都超過"],
    ["若車貸買方與 ABS 同時停止承接，現金能撐多久", f"不減少放款下：全部停止 {fmt(runway, 1)} 個月；Ally 照常承購 {fmt(runway2, 1)} 個月", "很短：真正的風險不是帳面槓桿，而是二級市場斷流時必須立即縮減放款"],
])
sec1 = sec("s1", "1　命題與核心問題", f"{esc(thesis_txt)}<br><b>{esc(question_txt)}</b>會計年度＝曆年；金額單位百萬美元（另註者除外）。") + c0 + c1 + \
    tcard("t1", "表 1", "模型建立時的命題，現在各自的答案是什麼？", f"收支與債信兩個核心問題，模型答案都是「撐得住」；估值上目標價比現價低 {pct(-up)}，<b>落在{rate}區間的下緣</b>，結論對 β 的做法與成長溢價很敏感（見圖 1b 與第 4 章）。", props,
          "出售利得占比＝PL 頁「貸款出售利得 ÷ 調整後 EBITDA」。收支關卡＝自由現金流 − TRA 付款 − 代非控制權益繳稅 − 排定到期本金 − 贖回溢價。資金斷點＝Credit 頁第 4 節：每月發放 ÷ 倉儲額度與可動用現金。",
          f"PL!{yc(2027)}{PR['A']['gos_sh']}、{yc(2027)}{PR['B']['gos_sh']}、{yc(2027)}{PR['C']['gos_sh']}；Thesis!{yc(2027)}{R['C']['gos_m']}、{yc(2027)}{R['C']['g']}；CF!D4:E6；Credit!{yc(2027)}{K['C']['lev']}、{yc(2027)}{K['C']['lev_xg']}、C{CS['S3']['runway']}:D{CS['S3']['runway']}；README!A2:A3。")

# ───────── 2 估值 ─────────
four = [("① DCF（情境加權）", dcf_w), ("② 倍數法（情境加權）", mult_w), ("③ 加權目標價（評等依此）", tp), ("④ 分析師平均目標價", an_tgt)]
a_dcf = pcalc("圖2", "上檔歸因：DCF", w_dcf * (dcf_w - px) / px, "In!w_dcf ×（DCF − 現價）÷ 現價")
a_mul = pcalc("圖2", "上檔歸因：倍數法", (1 - w_dcf) * (mult_w - px) / px, "（1 − w_dcf）×（倍數法 − 現價）÷ 現價")
assert abs(a_dcf + a_mul - up) < 1e-9
c2 = card("c2", "圖 2", "四個目標價各是多少，離現價多遠？",
          f"加權目標價 {fmt(tp, 2)} 美元＝DCF {fmt(dcf_w, 2)} 與倍數法 {fmt(mult_w, 2)} 各半。下檔 {spct(up)} 之中，DCF 貢獻 {spct(a_dcf)}、倍數法貢獻 {spct(a_mul)}。兩法都低於現價，差別只在多少。",
          hbar_chart(four, "美元", colors=[C[0], C[1], "#191919", C[6]], ref=(px, f"現價 {fmt(px, 2)}（{px_date}）"), ml=260),
          f"① 三情境 DCF 每股價值以 {pct(prob['A'])}／{pct(prob['B'])}／{pct(prob['C'])} 加權。② 2027 年調整後 EBITDA × {fmt(mult, 2)} 倍（同業中位數 {fmt(peer, 2)} × 成長溢價 {fmt(prem, 1)}），扣淨債務與 TRA。③＝① × {pct(w_dcf)}＋② × {pct(1 - w_dcf)}。④ 為賣方平均（Interested-party，只對照）。",
          f"Val!C{VR['dcf_w']}、C{VR['mult_w']}、C{VR['tp']}、C{VR['an']}、C{VR['peer']}、C{VR['mult']}；In!E{IN['w_dcf']}、E{IN['p_A']}:E{IN['p_C']}。")
scn = [SCN[s] for s in SC]
dcf_rows = []
for lab, k, d in [("EV（DCF，百萬美元）", "ev", 0), ("永續價值現值（百萬美元）", "tv", 0), ("永續價值占 EV", "tvsh", None), ("永續價值隱含 2035 年 EV/EBITDA（倍）", "tvm", 1),
                  ("每股價值：DCF（美元）", "ps_dcf", 2), ("每股價值：倍數法（美元）", "ps_mult", 2), ("情境目標價（美元）", "tp", 2), ("以現價買入、持有到 2035 年的 IRR", "irr", None)]:
    dcf_rows.append([lab] + [pct(ps[s][k], 1) if d is None else fmt(ps[s][k], d) for s in SC])
t2 = tcard("t2", "表 2", f"DCF 怎麼算出 {fmt(dcf_w, 2)} 美元？",
           f"折現率（WACC）<b>{pct(wacc, 1)}</b>：股權成本 {pct(ke, 1)}＝無風險利率 {pct(rf, 2)}＋β {fmt(beta, 2)} × 風險溢酬 {pct(erp, 1)}（β＝汽車零售產業無槓桿 β {fmt(beta_ind, 2)}，Blume 調整為 {fmt(beta_u, 2)}，再依 Carvana 債務／股權市值 {pct(beta_de, 1)} 加回）；稅前債務成本 {pct(kd, 1)}，債務只占市值權重的一小部分。<b>永續價值隱含的 2035 年 EV/EBITDA 只有 {fmt(ps['B']['tvm'], 1)} 倍</b>（基準），遠低於倍數法用的 {fmt(mult, 1)} 倍：兩種方法對「十年後值多少」的看法本身就不一致。",
           table(["項目"] + scn, dcf_rows),
           f"無槓桿自由現金流＝營業利益 − 現金稅 ＋ 折舊攤銷與 SBC − 資本支出 − 營運資金與風險自留；FY2027–FY2035；永續成長率 {pct(g_tv, 1)}。IRR 列：2026 年底以市場 EV {fmt(mkt_ev, 0)} 百萬美元買入，收 FY2027–FY2035 自由現金流，2035 年以 {fmt(mult, 1)} 倍出場。",
           f"Val!C{VR['ke']}、C{VR['wacc']}、各情境 C{VS['A']['ev']}…C{VS['C']['irr']}；In!E{IN['rf']}、E{IN['beta_ind']}:E{IN['beta']}、E{IN['erp']}、E{IN['kd']}、E{IN['g_tv']}。")
peers = [["Lithia（LAD）", fmt(inp("peer_lad", "表3", "LAD EV/EBITDA"), 2), esc(S("表3", "LAD 來源", "In", f"H{IN['peer_lad']}")), tag("Verified")],
         ["AutoNation（AN）", fmt(inp("peer_an", "表3", "AN EV/EBITDA"), 2), esc(S("表3", "AN 來源", "In", f"H{IN['peer_an']}")), tag("Verified")],
         ["<b>中位數</b>", f"<b>{fmt(peer, 2)}</b>", "", ""],
         [f"× 成長溢價 {fmt(prem, 1)}（模型採用）", fmt(mult, 2), "判斷：Carvana 台數成長為同業數倍", tag("Assumed")],
         ["Carvana 現價隱含（市場 EV ÷ 近四季調整後 EBITDA）", fmt(mkt_mult, 2), px_date, tag("Derived")]]
t3 = tcard("t3", "表 3", "倍數法用了哪些同業、倍數多少？",
           f"同業中位數 {fmt(peer, 2)} 倍；模型給 Carvana {fmt(prem, 1)} 倍溢價成 {fmt(mult, 2)} 倍，市場現在給的是近四季的 <b>{fmt(mkt_mult, 1)} 倍</b>。兩者用的 EBITDA 期間不同（模型用 2027 年、市場現值用近四季），口徑見表下說明。",
           table(["公司", "EV/EBITDA（倍）", "來源", "標記"], peers, num_from=1),
           "CarMax 不採用：其 EV 含自營車貸（CarMax Auto Finance）的無追索權債務，口徑不同。同業倍數為 GuruFocus 12 月的近四季值（v0.4.1 起；v0.4.0 為 stockanalysis 10 月下旬值）。",
           f"In!E{IN['peer_lad']}、E{IN['peer_an']}、E{IN['prem']}；Val!C{VR['peer']}、C{VR['mult']}、C{VR['mkt_mult']}。")
sec2 = sec("s2", "2　估值") + c2 + t2 + t3

# ───────── 3 敏感度 ─────────
VALK = {"beta_ind", "g_tv", "prem"}
biz = [(v["name"], v["tlo"], v["thi"]) for k, v in sens.items() if k not in VALK]
par = [(v["name"], v["tlo"], v["thi"]) for k, v in sens.items() if k in VALK]
mag = lambda t: max(abs(x) for x in t[1:] if x is not None)
biz_top = sorted(biz, key=mag, reverse=True)[:10]
par_s = sorted(par, key=mag, reverse=True)
n_small = sum(1 for t in biz if mag(t) < 0.02)
n_bflip = sum(1 for t in biz if min(x for x in t[1:] if x is not None) < flip_dn / tp - 1)
assert mag(biz_top[0]) < min(mag(t) for t in par_s[:2])      # 表 8 文字：影響最大的兩項是估值參數
c3 = card("c3", "圖 3", "哪些業務假設最能撼動目標價？",
          f"業務假設的影響都在 ±{pct(mag(biz_top[0]), 0)} 以內：最大的是「{esc(biz_top[0][0])}」（{spct(biz_top[0][1])}／{spct(biz_top[0][2])}）。{len(biz)} 項業務假設裡有 {n_small} 項影響不到 2%。但目標價離放空門檻只有 {pct(gap_dn, 1)}：<b>{n_bflip} 項業務假設取低值或高值時，評等會降為放空</b>。",
          tornado(biz_top),
          "每一項都是把該輸入換成低值或高值後整本重算的加權目標價，除以基準。只列影響最大的 10 項；「低案／高案」指輸入的低值與高值，不是目標價的高低（例如固定 SG&A 低案使目標價上升）。",
          f"Sens!A{SEN['first']}:G{SEN['last']}。")
c4 = card("c4", "圖 4", "估值參數影響多大？",
          f"<b>成長溢價倍數</b>（1～2 倍）影響 {spct(sens['prem']['tlo'])}／{spct(sens['prem']['thi'])}；<b>產業 β</b> 取低值 {fmt(sens['beta_ind']['lo'], 2)} 時 {spct(sens['beta_ind']['tlo'])}、取高值 {fmt(sens['beta_ind']['hi'], 2)} 時 {spct(sens['beta_ind']['thi'])}（不對稱：折現率越低，遠期現金流的權重越大）。這兩項各自都比任何業務假設大。",
          tornado(par_s),
          "一次只動一個參數。產業 β 的低值為自算經銷商中位數（Lithia、AutoNation、Sonic，分母含存貨融資，偏低），高值為 Damodaran 的車廠（Auto & Truck）產業 β。",
          f"Sens!F{sens['beta_ind']['row']}:G{sens['beta_ind']['row']}、F{sens['g_tv']['row']}:G{sens['g_tv']['row']}、F{sens['prem']['row']}:G{sens['prem']['row']}。")
lev_rows, gate_rows = [], []
levB0 = N("表4", "基準 情境 B 2027 債務／EBITDA", "Sens", f"C{SEN['last'] + 3}")
gateC0 = N("表4", "基準 情境 C 收支關卡", "Sens", f"C{SEN['last'] + 4}")
for k in sorted(sens, key=lambda k: -max(abs((sens[k]["glo"] or gateC0) - gateC0), abs((sens[k]["ghi"] or gateC0) - gateC0)))[:8]:
    v = sens[k]
    gate_rows.append([esc(v["name"]), fmt(reg(P, "表4", f"{k} 低值 C 收支關卡", v["glo"], f"Sens!J{v['row']}"), 0), fmt(reg(P, "表4", f"{k} 高值 C 收支關卡", v["ghi"], f"Sens!K{v['row']}"), 0),
                      fmt(reg(P, "表4", f"{k} 低值 B 2027 槓桿", v["llo"], f"Sens!H{v['row']}"), 2), fmt(reg(P, "表4", f"{k} 高值 B 2027 槓桿", v["lhi"], f"Sens!I{v['row']}"), 2)])
t4 = tcard("t4", "表 4", "假設變動時，收支與槓桿會不會出問題？",
           f"基準：情境 C 的 FY2027–FY2031 收支關卡合計 {fmt(gateC0, 0)} 百萬美元、情境 B 2027 年債務／EBITDA {fmt(levB0, 2)} 倍。<b>一次動一項時，收支關卡最低仍有 {fmt(pcalc('表4', '各案 C 收支關卡最低', min(min(v['glo'], v['ghi']) for v in sens.values()), 'Sens!J:K 最小值'), 0)} 百萬美元，槓桿最高 {fmt(pcalc('表4', '各案 B 2027 槓桿最高', max(max(v['llo'], v['lhi']) for v in sens.values()), 'Sens!H:I 最大值'), 2)} 倍</b>：單項假設不會讓收支或債信翻轉。",
           table(["案例（一次動一項）", "C 收支關卡：低值", "C 收支關卡：高值", "B 2027 槓桿：低值", "B 2027 槓桿：高值"], gate_rows),
           "只列對情境 C 收支關卡影響最大的 8 項。收支關卡為正＝自由現金流足以支付 TRA 與到期本金，不需新增外部融資。",
           f"Sens!H{SEN['first']}:K{SEN['last']}、C{SEN['last'] + 3}:C{SEN['last'] + 4}。")
sec3 = sec("s3", "3　敏感度") + c3 + c4 + t4

# ───────── 4 反向 DCF ─────────
req30 = N("表5", "市場隱含 2030 年調整後 EBITDA", "Val", f"C{VR['req30']}")
b30 = N("表5", "情境 B 2030 年調整後 EBITDA", "Val", f"C{VR['b30']}")
a30 = N("表5", "情境 A 2030 年調整後 EBITDA", "PL", f"{yc(2030)}{PR['A']['ebitda']}")
rv = [
    ["DCF 的折現率（現金流不變，三情境加權每股＝現價）", pct(w_px, 1), pct(wacc, 1), f"只差 {fmt((wacc - w_px) * 100, 1)} 個百分點"],
    ["2030 年調整後 EBITDA（市場 EV 以 WACC 滾到 2030 年 ÷ 適用倍數）", fmt(req30, 0), fmt(b30, 0), f"是基準的 {fmt(req30 / b30, 2)} 倍；樂觀情境 {fmt(a30, 0)}"],
    ["2030 年零售台數（以基準每台 EBITDA 換算）", fmt(req_u, 0), fmt(uB30, 0), f"樂觀情境 {fmt(uA30, 0)}；公司用地上限 {fmt(unit_cap, 0)}"],
    ["2027 年 EV/EBITDA 倍數（只看倍數法，情境加權 EBITDA）", fmt(m_px, 1), fmt(mult, 1), f"等於同業中位數的 {fmt(prem_px, 2)} 倍（模型 {fmt(prem, 1)}）"],
    ["以現價買入、持有到 2035 年的報酬率（三情境機率加權 IRR）", pct(irr_w, 1), pct(wacc, 1), f"市場隱含報酬率{'高於' if irr_w > wacc else '低於'}模型折現率"],
    ["評等降到放空的 WACC（倍數法不變）", pct(w_dn, 1), pct(wacc, 1), f"對應產業無槓桿 β 約 {fmt(bind_dn, 2)}（本版 {fmt(beta_ind, 2)}）"],
    ["評等升到買進需要的 WACC（倍數法不變）", pct(w_up, 1), pct(wacc, 1), f"要降 {fmt((wacc - w_up) * 100, 1)} 個百分點"],
]
sec4 = sec("s4", "4　反向 DCF：現價隱含什麼") + tcard("t5", "表 5", "要讓現價合理，哪些數字必須成立？",
    f"<b>DCF 這一半已經和現價對得上</b>：現價隱含的折現率 {pct(w_px, 1)}，模型 {pct(wacc, 1)}；換成量，市場隱含 2030 年約 {fmt(req_u / 10000, 0)} 萬台零售量，{'高於' if req_u > uB30 else '低於'}基準的 {fmt(uB30 / 10000, 0)} 萬台、{'超過' if req_u > uA30 else '低於'}樂觀情境的 {fmt(uA30 / 10000, 0)} 萬台。<b>對不上的是倍數法</b>：現價隱含 2027 年 EV/EBITDA {fmt(m_px, 1)} 倍，等於同業中位數的 {fmt(prem_px, 2)} 倍，模型只給 {fmt(prem, 1)} 倍。",
    table(["一次只動一項", "現價隱含", "模型", "差距"], rv),
    f"第 1、6 列是本頁用 Val 頁三情境同一公式反解（先驗證本頁公式在模型 WACC 下與 Val 頁逐情境相同）。第 2、3 列取自模型 Val 頁。第 4 列＝（現價 × 股數＋淨債務＋TRA）÷ 情境加權 2027 年調整後 EBITDA。第 5 列為 Val 頁 IRR 的情境加權。",
    f"Val!C{VR['req30']}:C{VR['req_u']}、C{VR['irr_w']}、C{VR['wacc']}、各情境 C{VS['A']['ufcf']}:K{VS['C']['ufcf']}；PL!{yc(2027)}{PR['A']['ebitda']} 等；Thesis!{yc(2030)}{R['A']['u']}、{yc(2030)}{R['B']['u']}。")

# ───────── 5 損益 ─────────
YS = list(range(2025, 2036))
ysl = [f"FY{y}{'A' if y == 2025 else 'E'}" for y in YS]
rev = {s: [v / 1000 for v in yrow("圖5", f"營收 {s}", "PL", PR[s]["rev"], YS)] for s in SC}
eps = {s: yrow("圖6", f"EPS {s}", "PL", PR[s]["eps"], YS[1:]) for s in SC}
ebm = {s: yrow("圖5", f"EBITDA 率 {s}", "PL", PR[s]["ebitda_m"], YS) for s in SC}
c5 = card("c5", "圖 5", "三個情境的營收差在哪裡？",
          f"FY2026E 三情境相同（{fmt(rev['B'][1], 1)} 十億美元，前三季實績＋第四季模型）。<b>差距從 FY2027 一開始就拉開</b>：信用壓力情境 2027 年營收 {fmt(rev['C'][2], 1)}、基準 {fmt(rev['B'][2], 1)}、樂觀 {fmt(rev['A'][2], 1)} 十億美元；到 FY2035 樂觀是基準的 {fmt(rev['A'][-1] / rev['B'][-1], 2)} 倍、信用壓力只有基準的 {pct(rev['C'][-1] / rev['B'][-1])}。",
          line_chart(ysl, [{"name": SCN[s], "y": rev[s], "color": SCOL[s], "label_pts": [1, 2, 5, 10] if s == "B" else []} for s in SC], "十億美元", split=1),
          "營收＝零售台數 × 每台售價＋批發＋其他（貸款出售利得、VSC 與 GAP 佣金等）。樂觀情境約 2033 年觸及 300 萬台用地上限後營收持平。數值為模型百萬美元 ÷ 1,000。",
          f"PL!C{PR['A']['rev']}:M{PR['A']['rev']}、C{PR['B']['rev']}:M{PR['B']['rev']}、C{PR['C']['rev']}:M{PR['C']['rev']}。")
c6 = card("c6", "圖 6", "每股盈餘會走到哪裡？",
          f"基準情境 EPS 從 FY2026 的 {fmt(eps['B'][0], 2)} 美元升到 FY2030 的 {fmt(eps['B'][4], 2)}、FY2035 的 {fmt(eps['B'][-1], 2)} 美元；樂觀情境 FY2035 為 {fmt(eps['A'][-1], 2)}。信用壓力情境 2027 年跌到 {fmt(eps['C'][1], 2)} 美元。以現價計，基準情境 FY2030 的本益比是 {fmt(pcalc('圖6', '現價 ÷ 基準 FY2030 EPS', px / eps['B'][4], 'Val!C86 ÷ PL 基準 FY2030 EPS'), 1)} 倍。",
          line_chart(ysl[1:], [{"name": SCN[s], "y": eps[s], "color": SCOL[s], "label_pts": [0, 1, 4, 9] if s == "B" else ([1] if s == "C" else [])} for s in SC], "美元／股", split=0),
          "EPS＝合併淨利（含非控制權益）÷ 完全轉換股數（LLC 單位全數交換）。FY2025 含評價備抵釋放的稅務利益，不列。",
          f"PL!D{PR['A']['eps']}:M{PR['A']['eps']}、D{PR['B']['eps']}:M{PR['B']['eps']}、D{PR['C']['eps']}:M{PR['C']['eps']}。")
ISY = list(range(2025, 2032))
is_rows = []
for lab, k, unit, kind in [("零售車輛銷售", "rev_ret", "百萬美元", 1), ("批發銷售與營收", "rev_whs", "百萬美元", 1), ("其他銷售與營收", "rev_oth", "百萬美元", 1), ("　其中：貸款出售利得", "sub_gos", "百萬美元", 1),
                           ("合併營收", "rev", "百萬美元", 1), ("營收年增", "rev_g", "%", 0), ("毛利合計", "gp", "百萬美元", 1), ("SG&A", "sga", "百萬美元", 1), ("營業利益", "oi", "百萬美元", 1),
                           ("營業利益率", "oi_m", "%", 0), ("利息費用（淨）", "int", "百萬美元", 1), ("其他費用（收益）", "oth", "百萬美元", 1), ("稅前淨利", "pti", "百萬美元", 1), ("所得稅", "tax", "百萬美元", 1),
                           ("淨利（合併）", "ni", "百萬美元", 1), ("每股盈餘", "eps", "美元", 2), ("調整後 EBITDA", "ebitda", "百萬美元", 1), ("調整後 EBITDA 率", "ebitda_m", "%", 0)]:
    vals = []
    for y in ISY:
        v = wb.raw("PL", f"{yc(y)}{PR['B'][k]}")
        vals.append("—" if not isinstance(v, float) else (pct(reg(P, "表6", f"{lab} FY{y}", v, f"PL!{yc(y)}{PR['B'][k]}"), 1) if kind == 0 else fmt(reg(P, "表6", f"{lab} FY{y}", v, f"PL!{yc(y)}{PR['B'][k]}"), 0 if kind == 1 else 2)))
    is_rows.append([f"{lab}（{unit}）"] + vals)
t6 = tcard("t6", "表 6", "標準損益表（基準情境；FY2025 實績＋六年預估）",
           f"營收 FY2025 {fmt(rev['B'][0], 1)} → FY2031 {fmt(rev['B'][6], 1)} 十億美元；調整後 EBITDA 率維持約 {pct(ebm['B'][3], 0)}，<b>營業利益率約 {pct(N('表6', '基準 FY2030 營業利益率', 'PL', f'{yc(2030)}{PR["B"]["oi_m"]}'), 1)}，低於公司中期目標 12.5%</b>（公司目標對應 300 萬台）。",
           table(["項目"] + [f"FY{y}{'A' if y == 2025 else 'E'}" for y in ISY], is_rows),
           "FY2025 含第四季釋放評價備抵的稅務利益與 TRA 重估等其他費用，淨利不可與預估年直接比。FY2026E＝前三季實績＋第四季模型。",
           f"PL!C{PR['B']['rev_ret']}:I{PR['B']['ebitda_m']}（基準情境區塊）。")
sec5 = sec("s5", "5　損益") + c5 + c6 + t6

# ───────── 6 驅動因子 ─────────
DY = list(range(2025, 2031))
gpu_parts = {}
for lab, k in [("零售毛利／台", "gpr"), ("批發毛利／零售台", "gpw")]:
    gpu_parts[lab] = yrow("圖7", lab, "Thesis", R["B"][k], DY)
opu = yrow("圖7", "每台貸款發放額", "Thesis", R["B"]["opu"], DY); gm = yrow("圖7", "出售利得率", "Thesis", R["B"]["gos_m"], DY)
gpu_parts["貸款出售利得／台"] = [pcalc("圖7", f"貸款出售利得／台 FY{y}", o * g, f"Thesis!{yc(y)}{R['B']['opu']} × {yc(y)}{R['B']['gos_m']}") for y, o, g in zip(DY, opu, gm)]
gpu_parts["非貸款其他毛利／台"] = yrow("圖7", "非貸款其他毛利／台", "Thesis", R["B"]["othpu"], DY)
gpu_tot = yrow("圖7", "總毛利／台", "Thesis", R["B"]["gpu"], DY)
for i in range(len(DY)):
    assert abs(sum(v[i] for v in gpu_parts.values()) / gpu_tot[i] - 1) < 1e-6, (DY[i], sum(v[i] for v in gpu_parts.values()), gpu_tot[i])
sgapu = yrow("圖7", "SG&A／台", "Thesis", R["B"]["sga_pu"], DY)
gos_share27 = pcalc("圖7", "2027 年出售利得占每台毛利", gpu_parts["貸款出售利得／台"][2] / gpu_tot[2], "上列 ÷ 總毛利／台")
c7 = card("c7", "圖 7", "每賣一台車賺多少？錢從哪裡來？（基準情境）",
          f"2027 年每台總毛利 {fmt(gpu_tot[2], 0)} 美元裡，<b>貸款出售利得約 {fmt(gpu_parts['貸款出售利得／台'][2], 0)} 美元（{pct(gos_share27)}）</b>，與零售毛利 {fmt(gpu_parts['零售毛利／台'][2], 0)} 美元相當；扣掉每台 SG&A {fmt(sgapu[2], 0)} 美元後才是營業利益。出售利得率從 FY2025 的 {pct(gm[0], 1)} 降到 2027 年的 {pct(gm[2], 1)}，是基準情境每台毛利沒有成長的主因。",
          bar_chart([f"FY{y}{'A' if y == 2025 else 'E'}" for y in DY], [{"name": k, "y": v} for k, v in gpu_parts.items()], "美元／台", stacked=True, line={"name": "SG&A／台", "y": sgapu}, split=1),
          "貸款出售利得／台＝每台貸款發放額 × 出售利得率（本頁相乘；與模型「其他毛利」拆分一致，四項加總等於模型總毛利／台）。批發毛利以零售台數為分母。",
          f"Thesis!C{R['B']['gpr']}:H{R['B']['gpr']}、C{R['B']['gpw']}:H{R['B']['gpw']}、C{R['B']['opu']}:H{R['B']['gos_m']}、C{R['B']['othpu']}:H{R['B']['othpu']}、C{R['B']['gpu']}:H{R['B']['gpu']}、C{R['B']['sga_pu']}:H{R['B']['sga_pu']}。")
TH = RM["ROWMAP"]["Thesis"]
drv = []
for r in list(range(TH["hdr"] + 1, TH["in_end"] + 1)) + list(range(TH["der_start"], TH["end"] + 1)):
    lab = wb.raw("Thesis", f"A{r}"); unit = wb.raw("Thesis", f"B{r}")
    vals = [wb.raw("Thesis", f"{c}{r}") for c in "CDE"]
    if not isinstance(vals[0], float):
        continue
    f_ = (lambda v: pct(v, 1)) if unit == "%" else (lambda v: fmt(v, 0))
    drv.append([esc(lab)] + [f_(reg(P, "表7", f"{lab} {s}", v, f"Thesis!{c}{r}")) for s, v, c in zip(SC, vals, "CDE")] + [tag(str(wb.raw("Thesis", f"F{r}")).split("；")[0])])
t7 = tcard("t7", "表 7", "三個情境的假設差在哪裡？",
           f"三情境的分界在 2027 年：樂觀情境台數年增 {pct(N('表7', '樂觀 2027 台數年增', 'Thesis', f'C{TH["hdr"] + 1}'))}、基準 {pct(N('表7', '基準 2027 台數年增', 'Thesis', f'D{TH["hdr"] + 1}'))}、信用壓力 {spct(N('表7', '信用壓力 2027 台數年增', 'Thesis', f'E{TH["hdr"] + 1}'), 0)}。<b>所有情境假設都是 Assumed</b>（沒有實證，只有歷史對照），所以本頁把每個情境的推導量並列。",
           table(["項目", SCN["A"], SCN["B"], SCN["C"], "標記"], drv),
           "上半部為輸入（In 頁藍字），下半部為模型推導量。利得率在信用壓力情境為推得：基準 2027 年利得率 − 損失傳導 × 終身損失增幅 − 存續期間 × 利差擴大（Credit 頁第 3 節）。",
           f"Thesis!A{TH['hdr'] + 1}:F{TH['end']}。")
drv_keys = [("g27_B", "情境 B 2027 年台數年增"), ("gpr27_B", "情境 B 2027 年零售 GPU"), ("gos27_B", "情境 B 2027 年貸款出售利得率"), ("sga_fix", "SG&A 固定部分（每季）"),
            ("sga_var", "SG&A 變動部分／台"), ("beta_ind", "產業無槓桿 β"), ("prem", "成長溢價倍數")]
tags_rows = []
for k, nm in drv_keys:
    lo = N("表8", f"{k} 低", "In", f"D{IN[k]}"); base = N("表8", f"{k} 基準", "In", f"E{IN[k]}"); hi = N("表8", f"{k} 高", "In", f"F{IN[k]}"); unit = wb.raw("In", f"C{IN[k]}")
    f_ = (lambda v: pct(v, 1)) if unit == "%" else (lambda v: fmt(v, 2 if abs(v) < 10 else 0))
    tags_rows.append([nm, f"{f_(lo)}～{f_(hi)}（基準 {f_(base)}）", spct(sens[k]["tlo"]) + "／" + spct(sens[k]["thi"]), tag(S("表8", f"{k} 標記", "In", f"G{IN[k]}")), esc(S("表8", f"{k} 來源", "In", f"H{IN[k]}"))])
t8 = tcard("t8", "表 8", "主要驅動因子的來源等級與影響", "七個主要假設裡，業務面的四項都有歷史實績可對照，但未來值都是 Assumed 或推得；<b>影響最大的兩項（產業 β、成長溢價）是估值參數，不是業務事實</b>。",
           table(["驅動因子", "區間", "對加權目標價（低／高）", "標記", "依據"], tags_rows),
           "區間取 In 頁低值與高值；影響取模型敏感度頁。",
           "In!C:H（各列）；Sens!F:G。")
sec6 = sec("s6", "6　驅動因子", "營收＝零售台數 × 每台售價＋批發＋其他；獲利＝台數 ×（零售毛利＋批發毛利＋貸款出售利得＋非貸款其他毛利 − SG&A）／台。以下圖 7 只列基準情境。") + c7 + t7 + t8

# ───────── 7 Carvana 專屬模組：收支與信用 ─────────
GY = list(range(2027, 2032))
gate = {s: yrow("圖8", f"收支關卡 {s}", "CF", CR[s]["gate"], GY) for s in SC}
c8 = card("c8", "圖 8", "不靠新股新債，每年的錢夠不夠？",
          f"收支關卡＝自由現金流扣掉 TRA 付款、代非控制權益繳稅、到期本金與贖回溢價。<b>三個情境每年都是正數</b>：信用壓力情境最差的 2027 年仍有 {fmt(gate['C'][0], 0)} 百萬美元，期間最低現金 {fmt(mincashC, 0)} 百萬美元，不需要新增外部融資（{fmt(needC, 0)}）。",
          bar_chart([f"FY{y}E" for y in GY], [{"name": SCN[s], "y": gate[s], "color": SCOL[s]} for s in SC], "百萬美元"),
          "期末現金低於最低營運現金時，模型以新增外部融資補足（利率 SOFR＋5%）；高於現金上限的部分視為回饋股東或提前還債、不再計息。2028 年的贖回溢價為情境 A、B 提前再融資 2031 年票據。",
          f"CF!{yc(2027)}{CR['A']['gate']}:{yc(2031)}{CR['C']['gate']}、E5:E6。")
LY = list(range(2026, 2032))
lev = {s: yrow("圖9", f"債務／EBITDA {s}", "Credit", K[s]["lev"], LY) for s in SC}
levxg = {s: yrow("圖9", f"債務／扣除出售利得 EBITDA {s}", "Credit", K[s]["lev_xg"], LY) for s in SC}
c9 = card("c9", "圖 9", "債務／EBITDA 會不會越過評等門檻？",
          f"基準與樂觀情境一路下降（2027 年 {fmt(lev['B'][1], 2)}、{fmt(lev['A'][1], 2)} 倍）。<b>信用壓力情境 2027 年跳到 {fmt(lev['C'][1], 2)} 倍</b>，超過 S&P 說的 3 倍降評壓力線（但 S&P 用自己的 EBITDA 口徑，數字比本模型的公司口徑高，所以照 S&P 口徑會更早越線，推論），2029 年才回到 {fmt(lev['C'][3], 2)} 倍；若扣掉貸款出售利得（假設二級市場完全不給價），2027 年是 {fmt(levxg['C'][1], 2)} 倍。S&P 2026-12-04 才把 Carvana 升到 BB，再升一級要債務／EBITDA 趨近 {fmt(sp_lev, 1)} 倍且自由現金流／債務持續高於 25%：基準情境 2027 年就符合。",
          line_chart([f"FY{y}E" for y in LY], [{"name": SCN[s], "y": lev[s], "color": SCOL[s], "label_pts": [1, 3] if s == "C" else ([1] if s == "B" else [])} for s in SC] +
                     [{"name": "信用壓力：扣除出售利得", "y": levxg["C"], "color": C[7], "dash": True, "label_pts": [1]}], "倍", ref=(3.0, "S&P 降評壓力 3 倍")),
          f"債務含融資租賃與資產擔保融資；EBITDA 為公司口徑的調整後 EBITDA。Moody's 升評門檻 {fmt(moody_lev, 1)} 倍（2025-10 升 B2 時的說法；2026 年動作未找到）。S&P 門檻讀自 2026-12-04 升 BB 的報導（Interested-party）。",
          f"Credit!{yc(2026)}{K['A']['lev']}:{yc(2031)}{K['C']['lev']}、{yc(2026)}{K['C']['lev_xg']}:{yc(2031)}{K['C']['lev_xg']}；In!E{IN['moody_lev']}、E{IN['sp_lev']}。")
S1 = CS["S1"]
cyrs = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025", "2025H1", "2026H1"]
crow = []
for lab, k, kind in [("期末本金餘額（全部，百萬美元）", "bal", 1), ("年化淨沖銷率（全部）", "ncor", 0), ("年化淨沖銷率（Prime）", "ncorp", 0), ("年化淨沖銷率（非 Prime，推得）", "ncorn", 0),
                     ("落後 12 個月淨沖銷率", "lag", 0), ("61 天以上逾期率（期末）", "dq", 0), ("管理組合餘額年增", "g", 0)]:
    vals = []
    for c, yl in zip("CDEFGHI", cyrs):
        v = wb.raw("Credit", f"{c}{S1[k]}")
        vals.append("—" if not isinstance(v, float) else (pct(reg(P, "表9", f"{lab} {yl}", v, f"Credit!{c}{S1[k]}"), 2) if kind == 0 else fmt(reg(P, "表9", f"{lab} {yl}", v, f"Credit!{c}{S1[k]}"), 0)))
    crow.append([lab] + vals)
nco24 = N("表9", "淨沖銷率 FY2024", "Credit", f"F{S1['ncor']}"); nco26 = N("表9", "淨沖銷率 2026H1", "Credit", f"I{S1['ncor']}")
nco21 = N("表9", "淨沖銷率 FY2021", "Credit", f"C{S1['ncor']}")
t9 = tcard("t9", "表 9", "Carvana 放出去的車貸，借款人還得怎麼樣？",
           f"管理組合（含已出售）的年化淨沖銷率從 FY2021 的 {pct(nco21, 2)} 升到 FY2024 的 {pct(nco24, 2)}，2026 上半年回落到 {pct(nco26, 2)}。<b>但分母成長很快</b>（餘額年增四成）：改用一年前餘額計的落後淨沖銷率是 {pct(N('表9', '落後淨沖銷率 2026H1', 'Credit', f'I{S1["lag"]}'), 2)}。情境 C 假設的「終身損失增幅」就是用這段 2021→2024 的上升幅度作對照。",
           table(["項目"] + cyrs, crow),
           "來源：Carvana Auto Receivables Trust 2026-P3 公開說明書的 Historical Performance（Bridgecrest 服務的管理組合，Interested-party）。非 Prime＝全部 − Prime 推得（非 Prime 證券化為 144A，靜態池未公開）。2025-12 起承銷改用 VantageScore 與自有評分，不再使用 FICO。",
           f"Credit!C{S1['bal']}:I{S1['g']}。")
S3 = CS["S3"]
gos_ttm = N("表10", "出售利得＋關係人 ÷ EBITDA（TTM）", "Q", f"C{QR['ttm_gosrp']}")
lev_xg_ttm = N("表10", "債務／扣除出售利得 EBITDA（TTM）", "Q", f"C{QR['ttm_lev_xg']}")
liq_rows = [
    ["每月貸款發放（Q3 2026 ÷ 3）", fmt(N("表10", "每月發放", "Credit", f"C{S3['o']}"), 0), "百萬美元"],
    ["可動用現金（現金 − 最低營運現金）", fmt(N("表10", "可動用現金", "Credit", f"C{S3['avail']}"), 0), "百萬美元"],
    ["倉儲額度可容納的貸款", fmt(N("表10", "倉儲可容納", "Credit", f"C{S3['whl']}"), 0), "百萬美元"],
    ["資金斷點：所有買方與 ABS 停止", fmt(runway, 1), "個月"],
    ["資金斷點：Ally 照常承購", fmt(runway2, 1), "個月"],
    ["（出售利得＋關係人其他營收）÷ 調整後 EBITDA（近四季）", pct(gos_ttm, 1), "放空方 Gotham 主張約 75%"],
    ["債務／扣除出售利得的 EBITDA（近四季）", fmt(lev_xg_ttm, 2), "倍"],
]
t10 = tcard("t10", "表 10", "如果車貸賣不掉，會發生什麼？",
            f"Carvana 每月放出約 {fmt(N('表10', '每月發放（重點句）', 'Credit', f'C{S3["o"]}'), 0)} 百萬美元車貸，靠 Ally、整批買方與 ABS 承接。<b>若全部同時停止，不減少放款的話現金與倉儲額度只撐 {fmt(runway, 1)} 個月</b>；這是模型裡最短的時間軸。近四季調整後 EBITDA 有 {pct(gos_ttm)} 來自出售利得與關係人（DriveTime 等）的其他營收。",
            table(["項目", "值", "單位或對照"], liq_rows),
            "撐不過即須減少自營放款（改由第三方放款或現金買車），零售台數與其他毛利同步下降。倉儲額度到期日分布 2026-10 至 2027-11，Ally 承購承諾每年續約一次（至 2027-07-26）。",
            f"Credit!C{S3['o']}:D{S3['runway']}；Q!C{QR['ttm_gosrp']}、C{QR['ttm_lev_xg']}。")
sec7 = sec("s7", "7　Carvana 專屬模組：收支、債信與車貸", "Carvana 與一般車商不同：它自己放車貸、再把車貸賣掉賺利得。所以要另外看三件事：收支能否自給、債信會不會越線、車貸賣不掉時能撐多久。") + c8 + c9 + t9 + t10

# ───────── 8 對帳 ─────────
rec_rows = []
for i in sorted(RCR, key=int):
    r = RCR[i]
    lab = wb.raw("Recon", f"A{r}"); unit = wb.raw("Recon", f"B{r}")
    f_ = (lambda v: pct(v, 1)) if unit == "%" else (lambda v: fmt(v, 2 if unit == "x" or (unit == "US$" and abs(v) < 1000) else 0))
    m = N("表11", f"{lab} 模型", "Recon", f"C{r}"); e = N("表11", f"{lab} 外部", "Recon", f"D{r}")
    rec_rows.append([esc(lab), f_(m), f_(e), esc(S("表11", f"{lab} 來源", "Recon", f"F{r}")), tag(S("表11", f"{lab} 標記", "Recon", f"G{r}"))])
r_guide = RCR["0"]
t11 = tcard("t11", "表 11", "模型與公司指引、市場共識、評等機構、放空方對得上嗎？",
            f"2026 年調整後 EBITDA 模型 {fmt(N('表11', '2026 EBITDA 模型（重點句）', 'Recon', f'C{r_guide}'), 0)} 百萬美元，與公司指引高端與市場共識（約 {fmt(N('表11', '2026 EBITDA 共識（重點句）', 'Recon', f'D{RCR["1"]}'), 0)}）幾乎相同；<b>差最大的是估值</b>：模型加權目標價 {fmt(tp, 2)} 美元，賣方平均 {fmt(an_tgt, 2)} 美元；市場 EV 是近四季 EBITDA 的 {fmt(mkt_mult, 1)} 倍，同業中位數 {fmt(peer, 1)} 倍。",
            table(["項目", "模型（基準）／實績", "外部值", "外部來源", "標記"], rec_rows, num_from=1),
            "對帳只比較、不校準：模型的假設沒有為了對上外部數字而調整。Q3 2026 各列為實績對共識（財報前）。",
            f"Recon!A{min(RCR.values())}:G{max(RCR.values())}。")
sec8 = sec("s8", "8　對帳") + t11

# ───────── 9 資料狀態 ─────────
st_rows = []
for k, nm in [("px", "現價"), ("sofr", "SOFR"), ("rf", "無風險利率（10 年期公債）"), ("an_tgt", "分析師平均目標價"), ("sp_lev", "S&P 再升評門檻"),
              ("beta_ind", "產業無槓桿 β"), ("cash_y", "現金收益率"), ("beta_raw", "原始 Beta（只對照）"), ("peer_lad", "同業倍數 LAD"), ("peer_an", "同業倍數 AN"), ("moody_lev", "Moody's 升評門檻"), ("tlb", "債務結構（定期貸款 B 等）")]:
    st_rows.append([nm, esc(S("表12", f"{k} 項目", "In", f"B{IN[k]}")), esc(S("表12", f"{k} 來源", "In", f"H{IN[k]}"))[:120], tag(S("表12", f"{k} 標記", "In", f"G{IN[k]}"))])
t12 = tcard("t12", "表 12", "本頁的資料停在哪一天？",
            f"v0.4.0 把<b>現價、SOFR、10 年期公債、分析師目標價、S&P 門檻</b>換到 12 月；本版（{ver}）再把<b>同業倍數</b>換到 12 月、<b>β 改用產業 β</b>（Damodaran 2026-01 資料）、<b>現金收益率改跟 SOFR</b>。<b>實績仍停在 2026 年第三季</b>（下一份是 2027 年 2 月的第四季財報）；2026 年 EBITDA 共識仍是 10 月中的值，12 月沒找到更新。",
            table(["輸入", "模型項目", "來源", "標記"], st_rows, num_from=9),
            "完整輸入表見 Carvana repo 的 model/data/inputs/in.csv（一列一個輸入，含低、高、來源與第二來源）。",
            "In!B:H（各列）。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>β 的做法</b>：本版用汽車零售產業 β；Carvana 自身股價的 5 年原始 β 是 {fmt(beta_raw, 2)}，遠高於經銷商。改回自身 β，目標價 {fmt(tp_old, 2)} 美元（{rating(U(tp_old))}）；產業無槓桿 β 只要高於約 {fmt(bind_dn, 2)}（本版 {fmt(beta_ind, 2)}），評等就降為放空。這是方法判斷，不是新資訊。",
    f"<b>量</b>：2027 年 2 月的第四季財報與 2027 年台數。基準情境 2027 年 {fmt(N('失效', '基準 2027 台數', 'Thesis', f'{yc(2027)}{R["B"]["u"]}'), 0)} 輛（年增 {pct(N('失效', '基準 2027 年增', 'Thesis', f'{yc(2027)}{R["B"]["g"]}'))}）。台數若走樂觀情境（2027 年 {fmt(N('失效', '樂觀 2027 台數', 'Thesis', f'{yc(2027)}{R["A"]["u"]}'), 0)} 輛），情境目標價 {fmt(ps['A']['tp'], 2)} 美元（{rating(U(ps['A']['tp']))}）；走信用壓力情境則只有 {fmt(ps['C']['tp'], 2)} 美元。",
    f"<b>出售利得率</b>：Q3 2026 為 {pct(N('失效', 'Q3 2026 利得率', 'Q', f'J{QR["gos_m"]}'), 2)}；回到 2025 年的 {pct(N('失效', 'FY2025 利得率', 'Q', f'M{QR["gos_m"]}'), 1)} 以上，基準情境的每台毛利會明顯上修。",
    f"<b>反方向</b>：次級車貸 ABS 利差擴大、Ally 承購承諾（2027-07-26 到期）未續約或縮小、管理組合淨沖銷率重回 2024 年的 {pct(nco24, 1)} 以上，都是情境 C 開始成真的訊號。",
])
pend = box("仍待判斷的地方（β 與現金收益率已依 Andy 12-19 的決定改版；以下先列出，尚未決定）", [
    f"<b>產業 β 能不能代表 Carvana。</b>本版用 Damodaran 汽車零售業（以經銷商為主）的無槓桿 β {fmt(beta_ind, 2)}，標記 Analogy。Carvana 的成長、車貸出售與營運槓桿都高於經銷商，所以區間放寬到 {fmt(sens['beta_ind']['lo'], 2)}～{fmt(sens['beta_ind']['hi'], 2)}（目標價 {spct(sens['beta_ind']['thi'])}～{spct(sens['beta_ind']['tlo'])}）。預設：維持 {fmt(beta_ind, 2)}；第四季財報改版時再看是否改用含高成長線上零售的同業組。",
    f"<b>現金收益率改為 SOFR 減 {pct(inp('cash_sp', '待決定', '現金收益率差距'), 2)}</b>，現為 {pct(inp('cash_y', '待決定', '現金收益率'), 2)}。差距沿用 v0.3.2 的判斷（Assumed）；對目標價沒有影響，只影響收支關卡。",
    "<b>2026 年 EBITDA 共識停在 10 月中。</b>預設：第四季財報（2027 年 2 月）改版時更新。",
    f"<b>無風險利率與 company-models 不同步。</b>本模型用 12-11 的 {pct(rf, 2)}；company-models 的 Oracle、Amazon 等仍用 10-26 的值。Carvana 不在 AI 供應鏈，跨模型一致的要求較低。預設：維持本版。",
], cls="pend")
risk = box("沒有進目標價的風險（模型已知限制）", [
    "關係人：VSC 由 DriveTime（Garcia 家族控制）承保與管理、Bridgecrest（同一家族）服務車貸；放空報告的主張無法以公開資料驗證，只列對照。",
    "非 Prime（144A）證券化的靜態池損失未公開，非 Prime 淨沖銷率為推得。",
    "TRA（應收稅款協議）以平均攤付處理，未隨課稅所得與未來 LLC 單位交換變動；新增交換會再增加 TRA 負債。",
    "產能建置成本、維護資本支出、利得率對損失與利差的傳導係數皆為 Assumed；估值基準點為 2026 年底，未計 2026 年第四季現金流。",
])
sec9 = sec("s9", "9　資料狀態") + t12 + inval + pend + risk

# ───────── 橫幅、重點觀察 ─────────
banner = f"<p>加權目標價 <b>{fmt(tp, 2)} 美元</b>，比 {px_date} 收盤 {fmt(px, 2)} 美元低 {pct(-up)}，評等{rate}，但只比放空門檻高 {pct(gap_dn, 0)}。β 改用產業 β 後，DCF 折現率 {pct(wacc, 1)} 與現價隱含的 {pct(w_px, 1)} 幾乎一致，差距在倍數法；沿用自身 β，目標價只有 {fmt(tp_old, 0)} 美元。</p>"
assert textlen(banner) <= 200, textlen(banner)
obs = [
    f"<b>評等：{rate}（{spct(up, 0)}），貼近放空門檻。</b>{'、'.join(down)}，任一項都會降為{down_r}。",
    f"<b>β 的做法決定一半結論。</b>產業 β {fmt(beta, 2)}（WACC {pct(wacc, 1)}）目標價 {fmt(tp, 0)} 美元；自身 β 的 Blume 值 {fmt(beta_old, 2)}（WACC {pct(wacc_old, 1)}）目標價 {fmt(tp_old, 0)} 美元，{rating(U(tp_old))}。",
    f"<b>DCF 對得上現價，倍數法對不上。</b>DCF 加權 {fmt(dcf_w, 0)}、倍數法 {fmt(mult_w, 0)} 美元；現價隱含 2027 年 {fmt(m_px, 1)} 倍 EV/EBITDA，模型 {fmt(mult, 1)} 倍。",
    f"<b>獲利有四成五來自賣車貸。</b>2027 年出售利得占調整後 EBITDA {pct(gosE['B'])}（基準）；信用壓力情境 EBITDA 比基準少 {pct(1 - ebitda27['C'] / ebitda27['B'])}，債務／EBITDA 跳到 {fmt(levC27, 2)} 倍。",
    f"<b>收支撐得住；最需要觀察：</b>2027 年 2 月第四季財報的台數與出售利得率、Ally 承購承諾（2027-07 到期）續約。若所有車貸買方與 ABS 同時停止，不減少放款只能撐 {fmt(runway, 1)} 個月。",
]
assert len(obs) <= 5 and sum(textlen(x) for x in obs) <= 750, sum(textlen(x) for x in obs)

tiles = [
    ("現價", fmt(px, 2), "美元", f"{px_date} 收盤"),
    ("加權目標價", fmt(tp, 2), "美元", f"上檔 {spct(up, 0)}"),
    ("DCF（情境加權）", fmt(dcf_w, 2), "美元", f"WACC {pct(wacc, 1)}"),
    ("倍數法（情境加權）", fmt(mult_w, 2), "美元", f"{fmt(mult, 1)} 倍 × 2027 EBITDA"),
    ("現價隱含 WACC", pct(w_px, 1), "", f"模型 {pct(wacc, 1)}"),
    ("分析師平均目標價", fmt(an_tgt, 2), "美元", "賣方平均，只對照"),
]
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 收支與信用"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
sub = f"個股閱讀頁 v1.1（版面比照 AI 供應鏈個股閱讀頁）｜模型 v{ver}｜現價日 {px_date}｜實績至 2026 年第三季｜金額單位：百萬美元（另註者除外）；每股：美元"
foot = (f"資料：Carvana repo {wb.rel}（個股模型計算程式的輸出；輸入 model/data/inputs/in.csv、事實總帳 model/data/facts/*.csv）。"
        "本頁所有數字由程式自上述活頁簿讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除或反解（清單見 model/data/reading_page_ledger.json）。本頁沒有改動模型的任何輸入。"
        "目標價與評等是模型在所列假設下的計算結果，不含借券、流通量與時點的判斷。")
out = page("Carvana（CVNA）個股閱讀頁", sub, rate, banner, tiles, obs, navs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, foot)
open(sys.argv[1], "w").write(out)
lib.write_ledger(sys.argv[2])
print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))
