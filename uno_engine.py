"""
LibreOffice UNO 重算引擎
負責：開啟商品範本 xlsx -> 寫入客戶輸入 -> calculateAll() -> 讀出結果表 -> (可選)匯出 PDF
"""
import math
import os
import shutil
import tempfile
import time
import uno
from com.sun.star.beans import PropertyValue

UNO_HOST = os.environ.get("UNO_HOST", "localhost")
UNO_PORT = os.environ.get("UNO_PORT", "2002")

TEMPLATE_DIR = os.path.join(os.path.dirname(__file__), "templates")

# 各商品代碼對應的範本檔案（PFA3/PFA6 共用同一份範本，用繳費年期欄位區分）
PRODUCT_TEMPLATE = {
    "PFA3": "PFA.xlsx",
    "PFA6": "PFA.xlsx",
    "PFJ6": "PFJ.xlsx",
    "PFD": "PFD.xlsx",
    "FPG": "FPG.xlsx",
    "PFW": "PFW.xlsx",
    "PFN": "PFN.xlsx",
    "PF5": "PF5.xlsx",
    "PFV": "PFV.xlsx",
    "PFZ": "PFZ.xlsx",
    "PFK1": "PFK.xlsx",
    "PFK2": "PFK.xlsx",
    "FPE1": "FPE.xlsx",
    "FPE2": "FPE.xlsx",
    "FBM": "FBM.xlsx",
    "FBO": "FBO.xlsx",
    "FBX": "FBX.xlsx",
    "FBV": "FBV.xlsx",
    "CLZ": "CLZ.xlsx",
    "CLX": "CLX.xlsx",
    "LTS": "LTS.xlsx",
    "LTQ": "LTQ.xlsx",
    "LTT": "LTT.xlsx",
    "LTP": "LTP.xlsx",
    "SDG": "SDG.xlsx",
    "SDH": "SDH.xlsx",
    "SDJ": "SDJ.xlsx",
    "SDN": "SDN.xlsx",
    "SDP": "SDP.xlsx",
    "SDKA": "SDKA.xlsx",
    "CIA": "CIA.xlsx",
    "CIB": "CIB.xlsx",
    "PFC": "PFC.xlsx",
    "PFE": "PFE.xlsx",
    "PFI": "PFI.xlsx",
    "PFO": "PFO.xlsx",
    "FPD": "FPD.xlsx",
    "FPI": "FPI.xlsx",
    "PFU": "PFU.xlsx",
}

# 商品家族：決定要用哪一套計算邏輯（輸入欄位對照、輸出表格結構都不同）
PRODUCT_FAMILY = {
    "PFA3": "PFA",
    "PFA6": "PFA",
    "PFJ6": "PFA",
    "PFD": "PFA",
    "FPG": "PFA",
    "PFW": "PFA",
    "PFN": "PFA",
    "PF5": "PFA",
    "PFV": "PFA",
    "PFZ": "PFA",
    "PFK1": "PFA",
    "PFK2": "PFA",
    "FPE1": "PFA",
    "FPE2": "PFA",
    "FBM": "UL",
    "FBO": "UL",
    "FBX": "UL",
    "FBV": "UL",
    "CLZ": "CANCER",
    "CLX": "CANCER",
    "LTS": "LTS",
    "LTQ": "LTQT",
    "LTT": "LTQT",
    "LTP": "LTQT",
    "SDG": "SD",
    "SDH": "SD",
    "SDJ": "SD",
    "SDN": "SD",
    "SDP": "SD",
    "SDKA": "SDK",
    "CIA": "CI",
    "CIB": "CI",
    "PFC": "PFA",
    "PFE": "PFA",
    "PFI": "PFA",
    "PFO": "PFA",
    "FPD": "PFA",
    "FPI": "PFA",
    "PFU": "PFA",
}

# 注意：三個情境表格的代號雖是 H/M/L，但不是「紅利由高到低」的意思，
# 而是台灣保險局要求分紅保單揭露的三種法定情境（依 OP!B173:B175 定義）：
#   H (總表_分紅_H) = 假設分紅金額可能為零（最保守揭露情境，早年通常為0）
#   M (總表_分紅_M) = 最可能紅利（業務員一般引用的主情境）
#   L (總表_分紅_L) = 較低紅利
# 三張表一律會同時算出，跟 輸入頁!E23（計算預估紅利）的選擇無關；
# E23 只決定「列印頁」PDF 上要標示/主打哪一個情境。
RESULT_SHEETS = {
    "zero_possible": {"sheet": "總表_分紅_H", "label": "假設分紅金額可能為零"},
    "most_likely": {"sheet": "總表_分紅_M", "label": "最可能紅利"},
    "lower": {"sheet": "總表_分紅_L", "label": "較低紅利"},
}

# 總表_分紅_x 的欄位對照（依實際 xlsx 表頭確認）
COLUMN_MAP = [
    ("policy_year", "B"),      # 保單年度
    ("age", "C"),               # 保險年齡
    ("annual_premium", "D"),    # 年度實繳保費(已扣除年度保單紅利)
    ("cum_premium", "E"),       # 累計實繳保費
    ("survival_benefit", "F"),  # 生存保險金
    ("cum_survival_benefit", "G"),  # 累計已領生存保險金
    ("death_benefit", "H"),     # 年度末 身故/完全失能保障
    ("cash_value", "I"),        # 年度末 解約金
    ("reduced_paid_up", "J"),   # 年度末 減額繳清保險金額
    ("annual_dividend", "K"),   # 年度末 年度保單紅利
    ("paid_up_amount", "M"),    # 年度末 繳清保險金額
    ("total_amount", "N"),      # 年度末 保險金額
    ("total_death_benefit", "W"),  # 年度末身故/完全失能時可領總金額（含紅利增加保額）
    ("total_cash_value", "X"),     # 年度末解約時可領總金額（含紅利增加保額之解約金）
    ("survival_total", "S"),       # 當年度可領生存保險金（含紅利增加保額部分，F+O）
    ("cum_survival_total", "T"),   # 累計已領生存保險金（含紅利增加保額部分）
]

DATA_ROW_START = 5
DATA_ROW_END = 115  # 對應 named range TOV_BONU_M!B5:AG115


def _mkprop(name, value):
    p = PropertyValue()
    p.Name = name
    p.Value = value
    return p


def _connect(retries=10, delay=1.0):
    local_ctx = uno.getComponentContext()
    resolver = local_ctx.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local_ctx)
    last_err = None
    for _ in range(retries):
        try:
            ctx = resolver.resolve(
                f"uno:socket,host={UNO_HOST},port={UNO_PORT};urp;StarOffice.ComponentContext")
            smgr = ctx.ServiceManager
            desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
            return desktop
        except Exception as e:
            last_err = e
            time.sleep(delay)
    raise RuntimeError(f"無法連線 LibreOffice UNO ({UNO_HOST}:{UNO_PORT}): {last_err}")


def _roc_birth_int(birth_year, birth_month, birth_day):
    """把民國生日組成輸入頁!E8 需要的整數格式，例如 110年01月01日 -> 1100101"""
    return int(f"{birth_year}{birth_month:02d}{birth_day:02d}")


def _read_error(cell):
    try:
        return cell.getError()
    except Exception:
        return 0


class CalcError(Exception):
    pass


PAYMENT_FREQS = ["年繳", "半年繳", "季繳", "月繳"]


def _premiums_by_freq(doc, ip, op, freq_cell, current_freq):
    """依序把繳別切成年繳／半年繳／季繳／月繳各重算一次，回傳各繳別每期保費，
    最後把繳別改回使用者選的值並重算，讓後續讀取的年度明細與 PDF 不受影響。
    gross = 依該繳別換算的每期應繳保費（折扣前，OP!C35）；
    first / renewal = 首期／續期每期實繳保費（折扣後，OP!C48 / C49）。"""
    out = {}
    for f in PAYMENT_FREQS:
        ip.getCellRangeByName(freq_cell).setString(f)
        doc.calculateAll()
        out[f] = {
            "gross": op.getCellRangeByName("C35").getValue(),
            "first": op.getCellRangeByName("C48").getValue(),
            "renewal": op.getCellRangeByName("C49").getValue(),
        }
    ip.getCellRangeByName(freq_cell).setString(current_freq)
    doc.calculateAll()
    return out


# LibreOffice（單一 soffice 程序）不能同時處理兩份文件的載入／重算：
# gunicorn 2 個 worker 同時送試算時，soffice 會卡死且不會自行恢復，之後所有試算都失敗。
# 這裡用跨程序的檔案鎖讓所有試算依序使用 LibreOffice（同一時間只有一筆），
# 其他請求排隊等待；單筆試算約 1～10 秒，排隊時間遠小於 gunicorn timeout。
_UNO_LOCK_PATH = os.environ.get("UNO_LOCK_PATH", "/tmp/uno_engine.lock")


def calculate(product_code: str, inputs: dict, want_pdf: bool = False):
    """依商品家族分派到對應的計算函式（全程持有 LibreOffice 鎖）。"""
    import fcntl
    with open(_UNO_LOCK_PATH, "w") as lock_file:
        fcntl.flock(lock_file, fcntl.LOCK_EX)
        try:
            return _calculate_unlocked(product_code, inputs, want_pdf)
        finally:
            fcntl.flock(lock_file, fcntl.LOCK_UN)


def _calculate_unlocked(product_code: str, inputs: dict, want_pdf: bool = False):
    family = PRODUCT_FAMILY.get(product_code.upper())
    if family == "CANCER":
        return calculate_cancer(product_code, inputs, want_pdf=want_pdf)
    if family == "LTS":
        return calculate_lts(product_code, inputs, want_pdf=want_pdf)
    if family == "LTQT":
        return calculate_ltqt(product_code, inputs, want_pdf=want_pdf)
    if family == "SD":
        return calculate_sd(product_code, inputs, want_pdf=want_pdf)
    if family == "SDK":
        return calculate_sdk(product_code, inputs, want_pdf=want_pdf)
    if family == "CI":
        return calculate_ci(product_code, inputs, want_pdf=want_pdf)
    if family == "UL":
        return calculate_ul(product_code, inputs, want_pdf=want_pdf)
    return calculate_pfa(product_code, inputs, want_pdf=want_pdf)


# 保額型分紅商品：四份範本的「總表_分紅_H/M/L」欄位完全相同，共用 calculate_pfa，
# 只有「輸入頁」格位依範本版面不同：
#   版面 A（PFA、PFK）：生日 E8、檢核訊息 E9、建議書標示紅利等級 E23、
#                       指定保險金分期比例 G28 以小數（0~1）輸入
#   版面 B（PFJ、FPE）：生日 N5、檢核訊息 E6、沒有紅利等級選項、
#                       指定保險金分期比例 G28 以百分比（0~100）輸入
# 「依保費換算保額」的保費輸入格（OP!C61 參照的格子）各範本不同：PFA/PFK E55、PFJ E53、FPE E56。
# 繳費年期：PFA3/PFA6/PFJ6 寫入 E37；PFK、FPE 的 E37 是公式（躉繳=1 年，其餘=2 年），
# 不寫入，改由繳別決定——PFK1/FPE1 固定躉繳，PFK2/FPE2 由使用者選年繳/半年繳/季繳/月繳。
PFA_LAYOUTS = {
    "A": {"birth": "E8", "check": "E9", "scenario": "E23", "pct_scale": 0.01},
    "B": {"birth": "N5", "check": "E6", "scenario": None, "pct_scale": 1},
}
PFA_PRODUCTS = {
    "PFA3": {"layout": "A", "term": 3, "premium_cell": "E55"},
    "PFA6": {"layout": "A", "term": 6, "premium_cell": "E55"},
    "PFJ6": {"layout": "B", "term": 6, "premium_cell": "E53"},
    # PFD 紅富美好：繳費年期 10／20 年由使用者選，寫入 E37
    "PFD": {"layout": "A", "term": None, "terms": [10, 20], "premium_cell": "E53"},
    # FPG 紅運心傳：繳費年期 3／5 年，版型同 PFJ（生日 N5、無分紅情境選項），保費換算保額輸入 E56
    "FPG": {"layout": "B", "term": None, "terms": [3, 5], "premium_cell": "E56"},
    # 退休規劃（分紅終身保險，約定年齡起每年領生存保險金）：險種代號 E39 決定開始領取年齡
    "PFW": {"layout": "A", "term": 6, "premium_cell": "E53",
            "plans": {50: "PFWA", 55: "PFWB", 60: "PFWC", 65: "PFWD", 70: "PFWE", 75: "PFWF"}},
    "PFN": {"layout": "A", "term": None, "terms": [10, 20], "premium_cell": "E53",
            "plans": {55: "55@PFNA", 60: "60@PFNB", 65: "65@PFNC"}},
    "PF5": {"layout": "A", "term": None, "terms": [3, 6], "premium_cell": "E53",
            "plans": {55: "PF55", 60: "PF60", 65: "PF65"}},
    # 歲滿期（依約定年齡起每年領生存保險金）
    "PFV": {"layout": "A", "term": None, "terms": [2, 6], "premium_cell": "E53",
            "plans": {18: "PFVA", 25: "PFVB", 30: "PFVC", 35: "PFVD"}},
    "PFZ": {"layout": "A", "term": 6, "premium_cell": "E53",
            "plans": {40: "PFZA", 45: "PFZB"}},
    "PFK1": {"layout": "A", "term": None, "fixed_freq": "躉繳", "premium_cell": "E55"},
    "PFK2": {"layout": "A", "term": None, "premium_cell": "E55"},
    "FPE1": {"layout": "B", "term": None, "fixed_freq": "躉繳", "premium_cell": "E56"},
    "FPE2": {"layout": "B", "term": None, "premium_cell": "E56"},
    # 生存金（邊存邊領）新商品：PFC/PFE/PFI/PFO 版型同 PFA（輸入頁生日 E8、檢核 E9、分紅情境 E23），
    # 繳費年期依商品代碼各有不同的下拉選項（PFE 固定 2 年期，無下拉）；保費換算保額輸入格皆為 E53。
    # PFC/PFE/PFI 的「年度保單紅利給付方式」(E19) 開放選擇現金給付／儲存生息；PFO 範本該欄另有其他固定選項，不開放。
    "PFC": {"layout": "A", "term": None, "terms": [3, 6], "premium_cell": "E53", "dividend_payout": True},
    "PFE": {"layout": "A", "term": 2, "premium_cell": "E53", "dividend_payout": True},
    "PFI": {"layout": "A", "term": None, "terms": [10, 20], "premium_cell": "E53", "dividend_payout": True},
    "PFO": {"layout": "A", "term": None, "terms": [6, 10, 20], "premium_cell": "E53"},
    # FPD 版型同 PFJ/FPE（生日 N5、檢核 E6、無分紅情境選項、身故保險金比例以 0~100 輸入），
    # 範本內建「被保險人2」欄位但 OP!B2 寫死常數 1，比照 LTQ/LTT/LTP 僅支援單一被保險人。
    "FPD": {"layout": "B", "term": None, "terms": [3, 6], "premium_cell": "E56"},
    # FPI 美富紅盛：版型同 FPE（生日 N5、檢核 E6、無分紅情境選項），繳費年期固定 8 年（輸入頁 E37 無下拉），
    # 保費換算保額輸入格 E56；保額限制 2～30 萬、投保年齡 0～76 歲（依範本 OP!C26/C27/C15/C16 動態驗證）。
    "FPI": {"layout": "B", "term": 8, "premium_cell": "E56"},
    # PFU 美滿長紅：版型同 PFA（生日 E8、檢核 E9、分紅情境 E23），保費換算保額輸入格 E55。
    # 繳費年期 E37 是公式（躉繳=1 年，其餘=2 年），躉繳與 2 年期共用同一代碼，由繳別決定；
    # 年度保單紅利給付方式（E19）開放現金給付／儲存生息。
    "PFU": {"layout": "A", "term": None, "mixed_single": True, "premium_cell": "E55", "dividend_payout": True},
}


def _solve_face_for_net_premium(doc, ip, op, inputs, start_face):
    """以「折扣後」實繳保費反推保額。

    官方試算表的保費換算保額（OP!C62）是用折扣前保費計算；這裡改以折扣後的實繳保費為目標：
    找出實繳保費「不低於」目標金額的最小保額，讓實繳保費盡量接近、但不少於客戶輸入的金額
    （保額最小單位依 OP!E28 小數位數）。
      inputs["premium_target"] = "annual"（首年實繳保費）或 "total"（總繳實繳保費）
      目標金額：annual 用 premium_amount，total 用 premium_total_amount（美元）
    若已到最高保額仍不足目標，就用最高保額。
    """
    kind = inputs.get("premium_target", "annual")
    target = float(inputs["premium_total_amount"] if kind == "total" else inputs["premium_amount"])
    digits = int(op.getCellRangeByName("E28").getValue() or 0)
    step = 10 ** -digits
    face_min = op.getCellRangeByName("C26").getValue()
    face_max = op.getCellRangeByName("C27").getValue()
    cache = {}

    def paid(face):
        face = round(face, digits)
        if face not in cache:
            ip.getCellRangeByName("J39").setValue(face)
            doc.calculateAll()
            first = op.getCellRangeByName("C51").getValue()
            renew = op.getCellRangeByName("C52").getValue()
            term = int(op.getCellRangeByName("C24").getValue() or 1)
            cache[face] = first + renew * (term - 1) if kind == "total" else first
        return cache[face]

    def ceil(x):
        return round(math.ceil(x / step - 1e-9) * step, digits)

    def clamp(x):
        return round(max(face_min, min(face_max, x)), digits)

    face = clamp(ceil(start_face))
    for _ in range(6):                      # 依比例逼近
        v = paid(face)
        if v <= 0:
            break
        nxt = clamp(ceil(face * target / v))
        if abs(nxt - face) < step / 2:
            break
        face = nxt
    for _ in range(40):                     # 不足目標就往上加
        if paid(face) >= target or face + step > face_max + 1e-9:
            break
        face = round(face + step, digits)
    for _ in range(40):                     # 少一級仍達標就往下調，取最接近目標的保額
        down = round(face - step, digits)
        if down < face_min - 1e-9 or paid(down) < target:
            break
        face = down
    return round(face, digits)


def calculate_pfa(product_code: str, inputs: dict, want_pdf: bool = False):
    """
    inputs 需包含：
      name (str)
      gender ("男"/"女")
      birth_year / birth_month / birth_day  (民國年/月/日)
      payment_term (3 或 6)
      payment_freq ("年繳"/"半年繳"/"季繳"/"月繳")
      dividend_scenario ("高分紅"/"中分紅"/"低分紅")
      input_mode ("face_amount" 或 "premium")
      face_amount_wan (input_mode=face_amount 時必填，單位：萬元)
      premium_amount (input_mode=premium 時必填，單位：元)
      death_benefit_pct (0~100，預設0)
      installment_period (10 或 20，預設20)
      relationship (預設 "同被保險人")
      discount (預設 "無")
    """
    template_name = PRODUCT_TEMPLATE.get(product_code)
    if not template_name:
        raise CalcError(f"未支援的商品代碼: {product_code}")

    src_path = os.path.join(TEMPLATE_DIR, template_name)
    if not os.path.exists(src_path):
        raise CalcError(f"找不到範本檔案: {template_name}")

    fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", dir="/tmp")
    os.close(fd)
    shutil.copyfile(src_path, tmp_path)

    desktop = _connect()
    url = "file://" + tmp_path
    props = [_mkprop("Hidden", True)]
    doc = desktop.loadComponentFromURL(url, "_blank", 0, tuple(props))

    try:
        sheets = doc.getSheets()
        ip = sheets.getByName("輸入頁")
        op = sheets.getByName("OP")

        conf = PFA_PRODUCTS.get(product_code, {"layout": "A", "term": None, "premium_cell": "E55"})
        lay = PFA_LAYOUTS[conf["layout"]]
        freq = conf.get("fixed_freq") or inputs.get("payment_freq", "年繳")
        term = conf["term"]
        if conf.get("terms"):
            term = int(inputs.get("payment_term") or conf["terms"][0])
            if term not in conf["terms"]:
                raise CalcError(f"繳費年期限 {'/'.join(map(str, conf['terms']))} 年")
        if term is None and not conf.get("fixed_freq") and not conf.get("mixed_single") and freq == "躉繳":
            raise CalcError("此商品為 2 年期，繳別請選年繳／半年繳／季繳／月繳")
        if conf.get("terms") and freq == "躉繳":
            raise CalcError("此商品為分期繳費，繳別請選年繳／半年繳／季繳／月繳")

        ip.getCellRangeByName("E5").setString(inputs.get("name", "客戶"))
        ip.getCellRangeByName("K5").setString(inputs["gender"])
        ip.getCellRangeByName(lay["birth"]).setValue(
            _roc_birth_int(int(inputs["birth_year"]), int(inputs["birth_month"]), int(inputs["birth_day"]))
        )
        if term is not None:
            ip.getCellRangeByName("E37").setValue(term)
        if conf.get("plans"):
            ages = sorted(conf["plans"])
            retire_age = int(inputs.get("retire_age") or ages[0])
            if retire_age not in conf["plans"]:
                raise CalcError(f"開始領取年齡限 {'／'.join(map(str, ages))} 歲")
            ip.getCellRangeByName("E39").setString(conf["plans"][retire_age])
        ip.getCellRangeByName("E17").setString(freq)
        if lay["scenario"]:
            ip.getCellRangeByName(lay["scenario"]).setString(inputs.get("dividend_scenario", "中分紅"))
        if conf.get("dividend_payout"):
            # 年度保單紅利給付方式：現金給付（當年領走）／儲存生息（留存保單裡增值），僅部分商品開放
            ip.getCellRangeByName("E19").setString(inputs.get("dividend_payout_method", "現金給付"))
        ip.getCellRangeByName("E12").setString(inputs.get("relationship", "同被保險人"))
        ip.getCellRangeByName("E21").setString(inputs.get("discount", "無"))

        death_pct = float(inputs.get("death_benefit_pct", 0) or 0)
        ip.getCellRangeByName("G28").setValue(death_pct * lay["pct_scale"])
        if death_pct > 0:
            ip.getCellRangeByName("G32").setValue(int(inputs.get("installment_period", 20)))

        input_mode = inputs.get("input_mode", "face_amount")
        if input_mode == "premium":
            # 第一輪：用保費試算換算保額（OP!C62），再用換算後的保額做正式試算
            premium = float(inputs["premium_amount"])
            ip.getCellRangeByName(conf["premium_cell"]).setValue(premium)
            # 先給一個暫定保額讓公式鏈不報錯，再重算讀出換算值
            ip.getCellRangeByName("J39").setValue(30)
            doc.calculateAll()
            converted = op.getCellRangeByName("C62").getValue()
            if not converted or converted <= 0:
                raise CalcError("保費換算保額失敗，請確認輸入的保費金額")
            face_min = op.getCellRangeByName("C26").getValue()
            face_max = op.getCellRangeByName("C27").getValue()
            if not (face_min <= converted <= face_max):
                raise CalcError(
                    f"此保費換算保額約 {converted:g} 萬，超出本商品保額範圍 {face_min:g}～{face_max:g} 萬，請調整保費"
                )
            if inputs.get("premium_net"):
                converted = _solve_face_for_net_premium(doc, ip, op, inputs, converted)
            ip.getCellRangeByName("J39").setValue(converted)
        else:
            face_amount = float(inputs["face_amount_wan"])
            ip.getCellRangeByName("J39").setValue(face_amount)

        doc.calculateAll()

        # 檢核錯誤
        err_cell = ip.getCellRangeByName(lay["check"])
        check_text = err_cell.getString()

        premiums = {
            "first_period_premium": op.getCellRangeByName("C48").getValue(),
            "renewal_period_premium": op.getCellRangeByName("C49").getValue(),
            "first_year_premium": op.getCellRangeByName("C51").getValue(),
            "renewal_year_premium": op.getCellRangeByName("C52").getValue(),
            "final_face_amount_wan": op.getCellRangeByName("C28").getValue(),
            "annual_premium_gross": op.getCellRangeByName("C35").getValue(),
            "payment_term": op.getCellRangeByName("C24").getValue(),
            "payment_freq": freq,
        }
        if premiums["annual_premium_gross"] <= 0:
            age = op.getCellRangeByName("D5").getValue()
            age_min = op.getCellRangeByName("C16").getValue()
            age_max = op.getCellRangeByName("C15").getValue()
            if not (age_min <= age <= age_max):
                raise CalcError(f"投保年齡超出範圍：本商品限保險年齡 {age_min:g}～{age_max:g} 歲（目前 {age:g} 歲）")
            face_min = op.getCellRangeByName("C26").getValue()
            face_max = op.getCellRangeByName("C27").getValue()
            face = op.getCellRangeByName("C28").getValue()
            if not (face_min <= face <= face_max):
                raise CalcError(f"保額超出範圍：此年齡限 {face_min:g}～{face_max:g} 萬（目前 {face:g} 萬）")
            msg = check_text.strip()
            raise CalcError(msg if msg else "輸入條件超出本商品承保範圍，請確認後再試")

        tables = {}
        for key, meta in RESULT_SHEETS.items():
            sheet_name = meta["sheet"]
            sheet = sheets.getByName(sheet_name)
            rows = []
            for r in range(DATA_ROW_START, DATA_ROW_END + 1):
                b_val = sheet.getCellRangeByName(f"B{r}").getString()
                if b_val == "":
                    break
                row = {}
                for field, col in COLUMN_MAP:
                    c = sheet.getCellRangeByName(f"{col}{r}")
                    # 公式回傳 "" 時 LibreOffice 會顯示成空白（含格式空格），錯誤值（#N/A 等）
                    # 的 getValue() 預設為 0，兩者都視為「無資料」回傳 None，前端顯示「—」。
                    row[field] = c.getValue() if c.getString().strip() != "" and _read_error(c) == 0 else None
                rows.append(row)
            tables[key] = {"label": meta["label"], "rows": rows}

        pdf_path = None
        if want_pdf:
            fd2, pdf_path = tempfile.mkstemp(suffix=".pdf", dir="/tmp")
            os.close(fd2)
            controller = doc.getCurrentController()
            print_sheet = sheets.getByName("列印頁")
            controller.setActiveSheet(print_sheet)
            # 跳過第1頁（封面/基本資料摘要頁），PDF 直接從分紅保單利益彙總表開始
            filter_data = uno.Any(
                "[]com.sun.star.beans.PropertyValue",
                (_mkprop("PageRange", "2-"),),
            )
            export_props = [
                _mkprop("FilterName", "calc_pdf_Export"),
                _mkprop("SelectionOnly", False),
                _mkprop("FilterData", filter_data),
            ]
            doc.storeToURL("file://" + pdf_path, tuple(export_props))

        return {
            "check_message": check_text,
            "premiums": premiums,
            "tables": tables,
        }, pdf_path
    finally:
        doc.close(False)
        try:
            os.remove(tmp_path)
        except OSError:
            pass


# ============================================================
# CLZ / CLX 防癌險（無分紅，單純定期還本型健康險）
# ============================================================

# 列印頁的保單年度明細表分成左右兩個並排區塊（省版面用的排版方式）：
# 左區塊 B:I 從第1年開始，滿58列後接續右區塊 L:S 到保障期滿為止。
# 兩區塊要依序串接，才是完整、連續的保單年度明細。
CANCER_COLUMN_MAP_LEFT = [
    ("policy_year", "B"),
    ("age", "C"),
    ("annual_premium", "D"),
    ("cum_premium", "F"),
    ("death_benefit", "I"),
]
CANCER_COLUMN_MAP_RIGHT = [
    ("policy_year", "L"),
    ("age", "M"),
    ("annual_premium", "N"),
    ("cum_premium", "P"),
    ("death_benefit", "S"),
]
CANCER_TABLE_ROW_START = 49


def calculate_cancer(product_code: str, inputs: dict, want_pdf: bool = False):
    """
    inputs 需包含：
      name (str)
      birth_year / birth_month / birth_day（民國年/月/日）
      relationship（預設 "同被保險人"，選項：同被保險人/與被保險人不同）
      payment_freq（預設 "年繳"，選項：年繳/半年繳/季繳/月繳）
      first_payment_method（預設 "金融機構轉帳"，選項：匯款/金融機構轉帳/一般信用卡/富邦信用卡）
      renewal_payment_method（預設 "金融機構轉帳"，選項：金融機構轉帳/一般信用卡/富邦信用卡/自行繳費）
      discount（預設 "無"，選項：無/員工轉帳件）
      payment_term（10 或 20）
      face_amount_wan（保額，單位：萬元）

    注意：性別（K5）由範本本身固定（CLZ=男 / CLX=女），不開放輸入。
    """
    template_name = PRODUCT_TEMPLATE.get(product_code)
    if not template_name:
        raise CalcError(f"未支援的商品代碼: {product_code}")

    src_path = os.path.join(TEMPLATE_DIR, template_name)
    if not os.path.exists(src_path):
        raise CalcError(f"找不到範本檔案: {template_name}")

    fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", dir="/tmp")
    os.close(fd)
    shutil.copyfile(src_path, tmp_path)

    desktop = _connect()
    url = "file://" + tmp_path
    props = [_mkprop("Hidden", True)]
    doc = desktop.loadComponentFromURL(url, "_blank", 0, tuple(props))

    try:
        sheets = doc.getSheets()
        ip = sheets.getByName("輸入頁")
        op = sheets.getByName("OP")

        ip.getCellRangeByName("E5").setString(inputs.get("name", "客戶"))
        ip.getCellRangeByName("E7").setValue(
            _roc_birth_int(int(inputs["birth_year"]), int(inputs["birth_month"]), int(inputs["birth_day"]))
        )
        ip.getCellRangeByName("E12").setString(inputs.get("relationship", "同被保險人"))
        ip.getCellRangeByName("E16").setString(inputs.get("payment_freq", "年繳"))
        ip.getCellRangeByName("Q16").setString(inputs.get("first_payment_method", "金融機構轉帳"))
        ip.getCellRangeByName("Q18").setString(inputs.get("renewal_payment_method", "金融機構轉帳"))
        ip.getCellRangeByName("E19").setString(inputs.get("discount", "無"))
        ip.getCellRangeByName("D22").setValue(int(inputs["payment_term"]))
        ip.getCellRangeByName("J24").setValue(float(inputs["face_amount_wan"]))

        doc.calculateAll()

        premiums = {
            "first_period_premium": op.getCellRangeByName("C48").getValue(),
            "renewal_period_premium": op.getCellRangeByName("C49").getValue(),
            "first_year_premium": op.getCellRangeByName("C51").getValue(),
            "renewal_year_premium": op.getCellRangeByName("C52").getValue(),
            "final_face_amount_wan": op.getCellRangeByName("C28").getValue(),
            # 折扣前的應繳保費（依所選繳別換算，年繳時即為年繳保費），對應官方 PDF 上方
            # 「＿繳應繳保費/元」欄位，與已扣除折扣的 first_period_premium 不同。
            "annual_premium_gross": op.getCellRangeByName("C35").getValue(),
        }

        if inputs.get("include_freq_table"):
            premiums["by_freq"] = _premiums_by_freq(doc, ip, op, "E16", inputs.get("payment_freq", "年繳"))

        print_sheet = sheets.getByName("列印頁")

        def is_data_cell(cell):
            # 資料列的儲存格可能是純數字（VALUE）或公式算出數字（FORMULA），
            # 表格結束後接的是文字註腳（TEXT，非公式）或真正空白（EMPTY）、
            # 或是公式算出空字串（FORMULA 但字串為空）——這幾種都視為「結束」。
            # 但有些頁尾免責聲明文字也是「公式算出字串」（型別顯示為 FORMULA 而非
            # TEXT，例如"本建議書僅供參考..."），字串非空所以會被誤判成資料列，
            # 讀出來的 getValue() 又預設回傳 0，導致表格中間混入一列全部是 0 的
            # 假資料。修正：資料列的顯示字串必須能還原成與 getValue() 相符的數字，
            # 否則視為非資料列。
            s = cell.getString().strip()
            if s == "" or cell.getType().value == "TEXT":
                return False
            try:
                # 容許顯示四捨五入與浮點誤差（如 109390.00000000001 顯示為 109,390）
                return abs(float(s.replace(",", "")) - cell.getValue()) < 1
            except ValueError:
                return False

        def read_block(column_map, first_col):
            block_rows = []
            r = CANCER_TABLE_ROW_START
            while True:
                first_cell = print_sheet.getCellRangeByName(f"{first_col}{r}")
                if not is_data_cell(first_cell):
                    break
                row = {}
                for field, col in column_map:
                    c = print_sheet.getCellRangeByName(f"{col}{r}")
                    row[field] = c.getValue() if is_data_cell(c) else None
                block_rows.append(row)
                r += 1
                if r > CANCER_TABLE_ROW_START + 100:  # 安全上限，避免異常時無窮迴圈
                    break
            return block_rows

        rows = read_block(CANCER_COLUMN_MAP_LEFT, "B") + read_block(CANCER_COLUMN_MAP_RIGHT, "L")

        pdf_path = None
        if want_pdf:
            fd2, pdf_path = tempfile.mkstemp(suffix=".pdf", dir="/tmp")
            os.close(fd2)
            controller = doc.getCurrentController()
            controller.setActiveSheet(print_sheet)
            # 原始模板在 100% 縮放下欄位寬度超出單頁可印範圍，導致最右側欄位（如「說明」）
            # 文字被裁切、內容卡到旁邊的頁面。改為「縮放至頁寬 1 頁」，高度不限頁數，
            # 讓整張表自動等比縮小以完整印在一頁寬度內。
            style_name = print_sheet.PageStyle
            page_style = doc.getStyleFamilies().getByName("PageStyles").getByName(style_name)
            page_style.ScaleToPagesX = 1
            page_style.ScaleToPagesY = 0
            # 跳過第1頁（封面/基本資料摘要頁），PDF 直接從投保利益表開始
            filter_data = uno.Any(
                "[]com.sun.star.beans.PropertyValue",
                (_mkprop("PageRange", "2-"),),
            )
            export_props = [
                _mkprop("FilterName", "calc_pdf_Export"),
                _mkprop("SelectionOnly", False),
                _mkprop("FilterData", filter_data),
            ]
            doc.storeToURL("file://" + pdf_path, tuple(export_props))

        return {
            "premiums": premiums,
            "tables": {"main": {"label": "保單年度明細", "rows": rows}},
        }, pdf_path
    finally:
        doc.close(False)
        try:
            os.remove(tmp_path)
        except OSError:
            pass


# ============================================================
# LTS（詠馨久久長期照顧終身壽險）— 單一被保險人、終身（保險年齡屆滿99歲）、
# 無分紅，年度表含解約金／減額繳清欄位。
# ============================================================
LTS_COLUMN_MAP = [
    ("policy_year", "B"),
    ("age", "C"),
    ("annual_premium", "D"),
    ("cum_premium", "G"),
    ("death_benefit", "K"),
    ("cash_value", "O"),          # 年度末解約金
    ("reduced_paid_up", "S"),     # 年度末減額繳清保險金額
]
LTS_TABLE_ROW_START = 56
LTS_TERMINAL_AGE = 99  # 保障至保險年齡屆滿99歲（終身）


def calculate_lts(product_code: str, inputs: dict, want_pdf: bool = False):
    """
    inputs 需包含：
      name (str)
      gender（"男"/"女"）
      birth_year / birth_month / birth_day（民國年/月/日）
      relationship（預設 "同被保險人"，選項：同被保險人/與被保險人不同）
      payment_freq（預設 "年繳"，選項：年繳/半年繳/季繳/月繳）
      first_payment_method / renewal_payment_method（預設 "金融機構轉帳"）
      discount（預設 "無"）
      payment_term（10 / 20 / 30）
      face_amount_wan（保額，單位：萬元，範圍依投保年齡約 0.5~5 萬）

    列印頁的年度明細表為單一連續表格（非左右兩欄），但每印表頁會重複表頭列
    （文字列，非資料列），所以用「已讀到的有效資料列數 == 99 - 保險年齡 + 1」
    作為停止條件，而不是「遇到非資料列就停止」，否則會被表頭重複列誤判為表尾。
    """
    template_name = PRODUCT_TEMPLATE.get(product_code)
    if not template_name:
        raise CalcError(f"未支援的商品代碼: {product_code}")

    src_path = os.path.join(TEMPLATE_DIR, template_name)
    if not os.path.exists(src_path):
        raise CalcError(f"找不到範本檔案: {template_name}")

    fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", dir="/tmp")
    os.close(fd)
    shutil.copyfile(src_path, tmp_path)

    desktop = _connect()
    url = "file://" + tmp_path
    props = [_mkprop("Hidden", True)]
    doc = desktop.loadComponentFromURL(url, "_blank", 0, tuple(props))

    try:
        sheets = doc.getSheets()
        ip = sheets.getByName("輸入頁")
        op = sheets.getByName("OP")

        ip.getCellRangeByName("E5").setString(inputs.get("name", "客戶"))
        ip.getCellRangeByName("K5").setString(inputs.get("gender", "女"))
        ip.getCellRangeByName("E7").setValue(
            _roc_birth_int(int(inputs["birth_year"]), int(inputs["birth_month"]), int(inputs["birth_day"]))
        )
        ip.getCellRangeByName("E12").setString(inputs.get("relationship", "同被保險人"))
        ip.getCellRangeByName("E16").setString(inputs.get("payment_freq", "年繳"))
        ip.getCellRangeByName("Q16").setString(inputs.get("first_payment_method", "金融機構轉帳"))
        ip.getCellRangeByName("Q18").setString(inputs.get("renewal_payment_method", "金融機構轉帳"))
        ip.getCellRangeByName("E19").setString(inputs.get("discount", "無"))
        ip.getCellRangeByName("D22").setValue(int(inputs["payment_term"]))
        ip.getCellRangeByName("J24").setValue(float(inputs["face_amount_wan"]))

        doc.calculateAll()

        insurance_age = op.getCellRangeByName("D5").getValue()

        premiums = {
            "first_period_premium": op.getCellRangeByName("C48").getValue(),
            "renewal_period_premium": op.getCellRangeByName("C49").getValue(),
            "first_year_premium": op.getCellRangeByName("C51").getValue(),
            "renewal_year_premium": op.getCellRangeByName("C52").getValue(),
            "final_face_amount_wan": op.getCellRangeByName("C28").getValue(),
            "annual_premium_gross": op.getCellRangeByName("C35").getValue(),
            "insurance_age": insurance_age,
        }

        print_sheet = sheets.getByName("列印頁")

        def is_data_cell(cell):
            # 同 CANCER：排除「型別顯示為 FORMULA、但實際算出的是文字（如頁尾
            # 免責聲明）」的儲存格，避免被誤判成數值資料列（見上方註解）。
            s = cell.getString().strip()
            if s == "" or cell.getType().value == "TEXT":
                return False
            try:
                # 容許顯示四捨五入與浮點誤差（如 109390.00000000001 顯示為 109,390）
                return abs(float(s.replace(",", "")) - cell.getValue()) < 1
            except ValueError:
                return False

        rows = []
        if insurance_age and insurance_age > 0:
            expected_years = int(LTS_TERMINAL_AGE - insurance_age + 1)
            r = LTS_TABLE_ROW_START
            scanned = 0
            # 安全上限：正常情況不會超過約 (99-最低承保年齡+1) 列，多留一倍緩衝
            while len(rows) < expected_years and scanned < 400:
                first_cell = print_sheet.getCellRangeByName(f"B{r}")
                if is_data_cell(first_cell):
                    row = {}
                    for field, col in LTS_COLUMN_MAP:
                        c = print_sheet.getCellRangeByName(f"{col}{r}")
                        row[field] = c.getValue() if is_data_cell(c) else None
                    rows.append(row)
                r += 1
                scanned += 1

        pdf_path = None
        if want_pdf:
            fd2, pdf_path = tempfile.mkstemp(suffix=".pdf", dir="/tmp")
            os.close(fd2)
            controller = doc.getCurrentController()
            controller.setActiveSheet(print_sheet)
            # 同 CLZ/CLX：原始模板欄寬在 100% 縮放下會超出單頁可印範圍，改為縮放至頁寬 1 頁
            style_name = print_sheet.PageStyle
            page_style = doc.getStyleFamilies().getByName("PageStyles").getByName(style_name)
            page_style.ScaleToPagesX = 1
            page_style.ScaleToPagesY = 0
            # 跳過第1頁（封面/基本資料摘要頁），PDF 直接從投保利益表開始
            filter_data = uno.Any(
                "[]com.sun.star.beans.PropertyValue",
                (_mkprop("PageRange", "2-"),),
            )
            export_props = [
                _mkprop("FilterName", "calc_pdf_Export"),
                _mkprop("SelectionOnly", False),
                _mkprop("FilterData", filter_data),
            ]
            doc.storeToURL("file://" + pdf_path, tuple(export_props))

        return {
            "premiums": premiums,
            "tables": {"main": {"label": "保單年度明細", "rows": rows}},
        }, pdf_path
    finally:
        doc.close(False)
        try:
            os.remove(tmp_path)
        except OSError:
            pass


# ---------------------------------------------------------------------------
# LTQ（連馨久久）/ LTT（順馨久久）長期照顧終身健康保險 —— 分紅保單
# ---------------------------------------------------------------------------
# 結構特點（與 LTS 不同）：
#   - 輸入頁多了「年度保單紅利給付方式」(E19：儲存生息/現金給付) 與「身故保障
#     分期給付」進階選項 (G26 指定比例、G30 分期年期)，兩者皆非必填，預設為
#     現金給付 / 比例0%（=完全一次給付，不啟用分期）。
#   - 範本內建「雙被保險人」欄位與 OP!B2 二人共保開關，但 OP!B2 是寫死的常數
#     1（單一被保險人），並未被 輸入頁 任何欄位連動改寫，因此本工具沿用與
#     LTS/CLZ 相同的「僅支援單一被保險人」範圍，不處理被保險人2 欄位。
#   - 年度明細表改讀「總表」工作表（非 列印頁），因為 列印頁 在這個商品是
#     很長的「保單條款式」給付說明頁（老年住院醫療/完全失能/長期照顧/意外
#     /重大疾病等多組小表格交錯），並非單一連續的年度數字表；「總表」才是
#     單一、連續、對應 named range TOV（總表!B3:AI114）的年度數字來源，
#     且欄位固定不含表頭重複列問題，所以只需從第4列開始逐列讀到出現空列
#     （B欄公式在超過保障年齡後回傳空字串）即可停止，不需要 LTS 那套
#     「算出預期列數」的技巧。
# 注意：LTQ/LTT 的 列印頁 明確聲明「本保險因費率計算已考慮脫退率，故本保險
# 無解約金」，故「總表」I欄(解約金)/J欄(減額繳清保險金額)在此二商品實際上
# 永遠是 #N/A（無對應之精算資料表），不是計算錯誤，是商品設計本身無此項目。
# LTP（憶心相守）則相反：其揭露文字是「健康險部分無解約金」，代表主約仍有
# 解約金，PDATA 的 CV 對照表也確實有完整資料，故 I/J 欄對 LTP 是有意義的
# 真實數字。三商品共用同一份 COLUMN_MAP，交給 cell_value_or_none() 判斷
# ——查無資料的商品會自然回傳 None（前端顯示「—」），不需要為每個商品另外
# 寫一份欄位對照表。
LTQT_COLUMN_MAP = [
    ("policy_year", "B"),   # 保單年度
    ("age", "C"),           # 保險年齡
    ("annual_premium", "D"),  # 年度實繳保費
    ("cum_premium", "E"),     # 累計實繳保費
    ("death_benefit", "H"),   # 年度末 身故/完全失能保障
    ("cash_value", "I"),      # 年度末 解約金
    ("reduced_paid_up", "J"),  # 年度末 減額繳清保險金額
]
LTQT_TABLE_ROW_START = 4
LTQT_TABLE_ROW_END = 114  # 總表 named range TOV 上限 (總表!B3:AI114)


def calculate_ltqt(product_code: str, inputs: dict, want_pdf: bool = False):
    return _calculate_ltqt_layout(product_code, inputs, want_pdf, LTQT_COLUMN_MAP)


def _calculate_ltqt_layout(product_code: str, inputs: dict, want_pdf: bool, column_map,
                           fixed_gender=None, validate_range=False):
    """
    LTQ/LTT/LTP 與 CIA/CIB 共用的試算流程（兩者「輸入頁」格位配置相同）。
    column_map：要從「總表」擷取的欄位對照；fixed_gender：範本限定性別時傳入，
    會忽略 inputs["gender"]；validate_range：超出承保範圍（範本會默默算出保費 0）
    時改為回報明確錯誤。

    inputs 需包含：
      name (str)
      gender（"男"/"女"）
      birth_year / birth_month / birth_day（民國年/月/日）
      relationship（預設 "同被保險人"）
      payment_freq（預設 "年繳"，選項：年繳/半年繳/季繳/月繳）
      first_payment_method / renewal_payment_method（預設 "金融機構轉帳"）
      dividend_payout_method（預設 "現金給付"，選項：儲存生息/現金給付）
      discount（預設 "無"）
      payment_term（10 / 20 / 30）
      face_amount_wan（保額，單位：萬元）
      installment_ratio（選填，預設 0，指定保險金分期給付比例 0~100）
      installment_period（選填，預設 10，分期給付期間，選項 10/20）
    """
    template_name = PRODUCT_TEMPLATE.get(product_code)
    if not template_name:
        raise CalcError(f"未支援的商品代碼: {product_code}")

    src_path = os.path.join(TEMPLATE_DIR, template_name)
    if not os.path.exists(src_path):
        raise CalcError(f"找不到範本檔案: {template_name}")

    fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", dir="/tmp")
    os.close(fd)
    shutil.copyfile(src_path, tmp_path)

    desktop = _connect()
    url = "file://" + tmp_path
    props = [_mkprop("Hidden", True)]
    doc = desktop.loadComponentFromURL(url, "_blank", 0, tuple(props))

    try:
        sheets = doc.getSheets()
        ip = sheets.getByName("輸入頁")
        op = sheets.getByName("OP")

        ip.getCellRangeByName("E5").setString(inputs.get("name", "客戶"))
        ip.getCellRangeByName("K5").setString(fixed_gender or inputs.get("gender", "女"))
        ip.getCellRangeByName("N5").setValue(
            _roc_birth_int(int(inputs["birth_year"]), int(inputs["birth_month"]), int(inputs["birth_day"]))
        )
        ip.getCellRangeByName("E12").setString(inputs.get("relationship", "同被保險人"))
        ip.getCellRangeByName("E17").setString(inputs.get("payment_freq", "年繳"))
        ip.getCellRangeByName("Q17").setString(inputs.get("first_payment_method", "金融機構轉帳"))
        ip.getCellRangeByName("Q19").setString(inputs.get("renewal_payment_method", "金融機構轉帳"))
        ip.getCellRangeByName("E19").setString(inputs.get("dividend_payout_method", "現金給付"))
        ip.getCellRangeByName("E21").setString(inputs.get("discount", "無"))
        ip.getCellRangeByName("E37").setValue(int(inputs["payment_term"]))
        ip.getCellRangeByName("J39").setValue(float(inputs["face_amount_wan"]))

        installment_ratio = inputs.get("installment_ratio")
        ip.getCellRangeByName("G26").setValue(float(installment_ratio) if installment_ratio not in (None, "") else 0)
        installment_period = inputs.get("installment_period")
        ip.getCellRangeByName("G30").setValue(int(installment_period) if installment_period not in (None, "") else 10)

        doc.calculateAll()

        insurance_age = op.getCellRangeByName("D5").getValue()

        premiums = {
            "first_period_premium": op.getCellRangeByName("C48").getValue(),
            "renewal_period_premium": op.getCellRangeByName("C49").getValue(),
            "first_year_premium": op.getCellRangeByName("C51").getValue(),
            "renewal_year_premium": op.getCellRangeByName("C52").getValue(),
            "final_face_amount_wan": op.getCellRangeByName("C28").getValue(),
            "annual_premium_gross": op.getCellRangeByName("C35").getValue(),
            "insurance_age": insurance_age,
        }

        if validate_range and premiums["annual_premium_gross"] <= 0:
            age_min = op.getCellRangeByName("C16").getValue()
            age_max = op.getCellRangeByName("C15").getValue()
            face_min = op.getCellRangeByName("C26").getValue()
            face_max = op.getCellRangeByName("C27").getValue()
            face = float(inputs["face_amount_wan"])
            term = int(inputs["payment_term"])
            if not (age_min <= insurance_age <= age_max):
                raise CalcError(
                    f"投保年齡超出範圍：繳費 {term} 年期限保險年齡 {age_min:g}～{age_max:g} 歲"
                    f"（目前保險年齡 {insurance_age:g} 歲）"
                )
            if not (face_min <= face <= face_max):
                raise CalcError(f"保額超出範圍：限 {face_min:g}～{face_max:g} 萬元")
            raise CalcError("輸入內容超出本商品承保條件，無法試算，請確認各欄位")

        if inputs.get("include_freq_table"):
            premiums["by_freq"] = _premiums_by_freq(doc, ip, op, "E17", inputs.get("payment_freq", "年繳"))

        tov_sheet = sheets.getByName("總表")

        def is_data_cell(cell):
            # 同 CANCER：排除「型別顯示為 FORMULA、但實際算出的是文字（如頁尾
            # 免責聲明）」的儲存格，避免被誤判成數值資料列（見上方註解）。
            s = cell.getString().strip()
            if s == "" or cell.getType().value == "TEXT":
                return False
            try:
                # 容許顯示四捨五入與浮點誤差（如 109390.00000000001 顯示為 109,390）
                return abs(float(s.replace(",", "")) - cell.getValue()) < 1
            except ValueError:
                return False

        def cell_value_or_none(cell):
            # 有些欄位（如解約金/減額繳清）在此商品設計上永遠是 #N/A（無此項目），
            # getValue() 對錯誤儲存格預設回傳 0，會誤導成「金額為0」，故明確排除。
            if _read_error(cell) != 0:
                return None
            return cell.getValue() if is_data_cell(cell) else None

        rows = []
        for r in range(LTQT_TABLE_ROW_START, LTQT_TABLE_ROW_END + 1):
            first_cell = tov_sheet.getCellRangeByName(f"B{r}")
            if not is_data_cell(first_cell):
                break
            row = {}
            for field, col in column_map:
                c = tov_sheet.getCellRangeByName(f"{col}{r}")
                row[field] = cell_value_or_none(c)
            rows.append(row)

        pdf_path = None
        if want_pdf:
            fd2, pdf_path = tempfile.mkstemp(suffix=".pdf", dir="/tmp")
            os.close(fd2)
            print_sheet = sheets.getByName("列印頁")
            controller = doc.getCurrentController()
            controller.setActiveSheet(print_sheet)
            # 同 CLZ/CLX/LTS：原始模板欄寬在 100% 縮放下會超出單頁可印範圍
            style_name = print_sheet.PageStyle
            page_style = doc.getStyleFamilies().getByName("PageStyles").getByName(style_name)
            page_style.ScaleToPagesX = 1
            page_style.ScaleToPagesY = 0
            # 跳過第1頁（封面/基本資料摘要頁）
            filter_data = uno.Any(
                "[]com.sun.star.beans.PropertyValue",
                (_mkprop("PageRange", "2-"),),
            )
            export_props = [
                _mkprop("FilterName", "calc_pdf_Export"),
                _mkprop("SelectionOnly", False),
                _mkprop("FilterData", filter_data),
            ]
            doc.storeToURL("file://" + pdf_path, tuple(export_props))

        return {
            "premiums": premiums,
            "tables": {"main": {"label": "保單年度明細", "rows": rows}},
        }, pdf_path
    finally:
        doc.close(False)
        try:
            os.remove(tmp_path)
        except OSError:
            pass


# ============================================================
# CIA（豪愛守護防癌終身健康保險，限男性）/ CIB（真馨守護防癌終身健康保險，限女性）
#
# 「輸入頁」格位配置與 LTQ/LTT/LTP 完全相同（E5 姓名、K5 性別、N5 生日、
# E17 繳別、E37 繳費年期 10/20/30、J39 保額…），因此共用 _calculate_ltqt_layout。
# 性別由範本限定（En_Sex：CIA=OP!S3「男」、CIB=OP!S4「女」），不開放輸入。
# 年度明細改擷取防癌險自己的欄位，對應「列印頁」投保利益表
# （列印頁 VLOOKUP TOV 的欄序：2/26/27/28/29/30/7 → 總表 C/AA/AB/AC/AD/AE/H）。
# 本商品無解約金、不分紅。
# ============================================================
CI_FIXED_GENDER = {"CIA": "男", "CIB": "女"}
CI_COLUMN_MAP = [
    ("policy_year", "B"),       # 保單年度
    ("age", "C"),               # 保險年齡
    ("annual_premium", "AA"),   # 年度實繳保費
    ("cum_premium", "AB"),      # 累計實繳保費
    ("cancer_early", "AC"),     # 首次罹患癌症(初期)或癌症(輕度)保險金
    ("cancer_severe", "AD"),    # 首次罹患癌症(重度)保險金
    ("cancer_specific", "AE"),  # 首次罹患特定癌症(重度)保險金
    ("death_benefit", "H"),     # 年度末身故保障
]


def calculate_ci(product_code: str, inputs: dict, want_pdf: bool = False):
    code = product_code.upper()
    return _calculate_ltqt_layout(code, inputs, want_pdf, CI_COLUMN_MAP,
                                  fixed_gender=CI_FIXED_GENDER[code], validate_range=True)


# ============================================================
# SDG（醫保安心）/ SDH（金卡安心）/ SDJ（優卡安心）/ SDN（金卡順心）
# 重大傷病／特定傷病終身健康保險 —— 四商品共用同一份範本家族結構，
# 但「輸入頁」欄位位置、表頭列位置、終止年齡參照儲存格、以及「列印頁」
# 是否含「滿期保險金」欄位皆略有差異，故用 SD_CONFIGS 依商品代碼分流。
#
# 結構重點：
#   - 「列印頁」的年度明細表是單一連續表格，但跟 LTS 一樣，每印表頁會
#     重複表頭列（見 SD_CONFIGS 的 header_row），所以沿用 LTS 的作法：
#     用「保險年齡 -> 終止年齡」推算出預期列數 expected_years，逐列掃描、
#     只收「is_data_cell 判定為真」的資料列，掃過表頭/子表頭/頁尾文字列
#     不中斷，直到收滿 expected_years 列或超過安全上限為止。
#   - 終止年齡的參照儲存格因商品而異：SDG/SDH/SDN 是 OP!C57（會動態依
#     選定的繳費年期換算），SDJ 是 OP!F57（本商品固定只保至84歲，是
#     寫死的常數，C57 在 SDJ 裡實際上是「剩餘年數」不是終止年齡，不可誤用）。
#   - SDG 沒有「滿期保險金」欄位（列印頁只到解約金/減額繳清），
#     SDH/SDJ/SDN 三者的列印頁在身故保障之後多一欄「滿期保險金」
#     （對應 EXP 精算表），因此欄位對照要分兩種版本。
#   - 「分期定期保險金給付」(指定比例/給付期間) 欄位只影響列印頁另一張
#     不在本工具擷取範圍內的小表格，不影響身故保障／解約金等已擷取欄位，
#     故不開放此進階選項輸入，維持範本預設值即可（比照 LTQT 略過雙被保
#     險人欄位的原則：不使用的功能不需要特地串接）。
#   - 被保險人身高/體重（僅 SDG 輸入頁才有的欄位）只用於同頁 BMI 顯示，
#     未接到任何精算表查找，不影響試算結果，故也不需要當作輸入欄位。
# ============================================================
SD_COLUMN_MAP_NO_MATURITY = [
    ("policy_year", "B"),
    ("age", "C"),
    ("annual_premium", "D"),
    ("cum_premium", "F"),
    ("death_benefit", "H"),                    # 身故/完全失能保障
    ("critical_illness_mental", "J"),          # 重大傷病保險金-慢性精神病
    ("critical_illness_other", "L"),           # 重大傷病保險金-除慢性精神病以外
    ("specific_critical_illness", "N"),        # 特定重大傷病保險金(含除慢性精神病以外之重大傷病保險金)
    ("specific_disease_benefit", "P"),         # 特定重大疾病保險金或特定傷病保險金
    ("cash_value", "R"),                       # 年度末解約金
    ("reduced_paid_up", "T"),                  # 年度末減額繳清保險金額
]

SD_COLUMN_MAP_WITH_MATURITY = [
    ("policy_year", "B"),
    ("age", "C"),
    ("annual_premium", "D"),
    ("cum_premium", "F"),
    ("death_benefit", "H"),
    ("critical_illness_mental", "J"),
    ("critical_illness_other", "L"),
    ("specific_critical_illness", "N"),
    ("specific_disease_benefit", "P"),
    ("maturity_benefit", "R"),                 # 滿期保險金
    ("cash_value", "T"),
    ("reduced_paid_up", "V"),
]

SD_CONFIGS = {
    "SDG": {
        "name_cell": "E4", "gender_cell": "K4", "birth_cell": "E6",
        "relationship_cell": "E12", "payment_freq_cell": "E17",
        "first_payment_cell": "Q17", "renewal_payment_cell": "Q19",
        "discount_cell": "E19",
        "payment_term_cell": "D38", "face_amount_cell": "J36",
        "header_row": 22, "terminal_age_cell": "C57",
        "column_map": SD_COLUMN_MAP_NO_MATURITY,
    },
    "SDH": {
        "name_cell": "E5", "gender_cell": "K5", "birth_cell": "E7",
        "relationship_cell": "E12", "payment_freq_cell": "E17",
        "first_payment_cell": "Q17", "renewal_payment_cell": "Q19",
        "discount_cell": "E20",
        "payment_term_cell": "D33", "face_amount_cell": "J35",
        "header_row": 22, "terminal_age_cell": "C57",
        "column_map": SD_COLUMN_MAP_WITH_MATURITY,
    },
    "SDJ": {
        "name_cell": "E5", "gender_cell": "K5", "birth_cell": "E7",
        "relationship_cell": "E12", "payment_freq_cell": "E17",
        "first_payment_cell": "Q17", "renewal_payment_cell": "Q19",
        "discount_cell": "E20",
        "payment_term_cell": "D33", "face_amount_cell": "J35",
        "header_row": 21, "terminal_age_cell": "F57",
        "column_map": SD_COLUMN_MAP_WITH_MATURITY,
    },
    "SDN": {
        "name_cell": "E5", "gender_cell": "K5", "birth_cell": "E7",
        "relationship_cell": "E12", "payment_freq_cell": "E17",
        "first_payment_cell": "Q17", "renewal_payment_cell": "Q19",
        "discount_cell": "E20",
        "payment_term_cell": "D33", "face_amount_cell": "J35",
        "header_row": 22, "terminal_age_cell": "C57",
        "column_map": SD_COLUMN_MAP_WITH_MATURITY,
    },
    # SDP 溢卡呵護重大傷病保險：版型同 SDN；R 欄為「生存保險金」（沿用 maturity_benefit 欄位）
    # 繳費 10/15/20/30 年，保險期間＝繳費年期＋35 年
    "SDP": {
        "name_cell": "E5", "gender_cell": "K5", "birth_cell": "E7",
        "relationship_cell": "E12", "payment_freq_cell": "E17",
        "first_payment_cell": "Q17", "renewal_payment_cell": "Q19",
        "discount_cell": "E20",
        "payment_term_cell": "D33", "face_amount_cell": "J35",
        "header_row": 22, "terminal_age_cell": "C57",
        "column_map": SD_COLUMN_MAP_WITH_MATURITY,
    },
}


def calculate_sd(product_code: str, inputs: dict, want_pdf: bool = False):
    """
    inputs 需包含：
      name (str)
      gender（"男"/"女"）
      birth_year / birth_month / birth_day（民國年/月/日）
      relationship（預設 "同被保險人"）
      payment_freq（預設 "年繳"，選項：年繳/半年繳/季繳/月繳）
      first_payment_method / renewal_payment_method（預設 "金融機構轉帳"）
      discount（預設 "無"）
      payment_term（依商品而定：SDG/SDJ 僅 20；SDH/SDN 為 10/15/20/30）
      face_amount_wan（保額，單位：萬元）
    """
    config = SD_CONFIGS.get(product_code.upper())
    if not config:
        raise CalcError(f"未支援的商品代碼: {product_code}")

    template_name = PRODUCT_TEMPLATE.get(product_code.upper())
    if not template_name:
        raise CalcError(f"未支援的商品代碼: {product_code}")

    src_path = os.path.join(TEMPLATE_DIR, template_name)
    if not os.path.exists(src_path):
        raise CalcError(f"找不到範本檔案: {template_name}")

    fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", dir="/tmp")
    os.close(fd)
    shutil.copyfile(src_path, tmp_path)

    desktop = _connect()
    url = "file://" + tmp_path
    props = [_mkprop("Hidden", True)]
    doc = desktop.loadComponentFromURL(url, "_blank", 0, tuple(props))

    try:
        sheets = doc.getSheets()
        ip = sheets.getByName("輸入頁")
        op = sheets.getByName("OP")

        ip.getCellRangeByName(config["name_cell"]).setString(inputs.get("name", "客戶"))
        ip.getCellRangeByName(config["gender_cell"]).setString(inputs.get("gender", "女"))
        ip.getCellRangeByName(config["birth_cell"]).setValue(
            _roc_birth_int(int(inputs["birth_year"]), int(inputs["birth_month"]), int(inputs["birth_day"]))
        )
        ip.getCellRangeByName(config["relationship_cell"]).setString(inputs.get("relationship", "同被保險人"))
        ip.getCellRangeByName(config["payment_freq_cell"]).setString(inputs.get("payment_freq", "年繳"))
        ip.getCellRangeByName(config["first_payment_cell"]).setString(inputs.get("first_payment_method", "金融機構轉帳"))
        ip.getCellRangeByName(config["renewal_payment_cell"]).setString(inputs.get("renewal_payment_method", "金融機構轉帳"))
        ip.getCellRangeByName(config["discount_cell"]).setString(inputs.get("discount", "無"))
        ip.getCellRangeByName(config["payment_term_cell"]).setValue(int(inputs["payment_term"]))
        ip.getCellRangeByName(config["face_amount_cell"]).setValue(float(inputs["face_amount_wan"]))

        doc.calculateAll()

        insurance_age = op.getCellRangeByName("D5").getValue()
        terminal_age = op.getCellRangeByName(config["terminal_age_cell"]).getValue()

        premiums = {
            "first_period_premium": op.getCellRangeByName("C48").getValue(),
            "renewal_period_premium": op.getCellRangeByName("C49").getValue(),
            "first_year_premium": op.getCellRangeByName("C51").getValue(),
            "renewal_year_premium": op.getCellRangeByName("C52").getValue(),
            "final_face_amount_wan": op.getCellRangeByName("C28").getValue(),
            "annual_premium_gross": op.getCellRangeByName("C35").getValue(),
            "insurance_age": insurance_age,
        }

        if premiums["annual_premium_gross"] <= 0:
            # 超出承保範圍時官方試算表保費為 0，改回傳明確的錯誤訊息
            age_min = op.getCellRangeByName("C16").getValue()
            age_max = op.getCellRangeByName("C15").getValue()
            if not (age_min <= insurance_age <= age_max):
                raise CalcError(f"投保年齡超出範圍：此繳費年期限保險年齡 {age_min:g}～{age_max:g} 歲（目前 {insurance_age:g} 歲）")
            face_min = op.getCellRangeByName("C26").getValue()
            face_max = op.getCellRangeByName("C27").getValue()
            face = op.getCellRangeByName("C28").getValue()
            if not (face_min <= face <= face_max):
                raise CalcError(f"保額超出範圍：此年齡限 {face_min:g}～{face_max:g} 萬（目前 {face:g} 萬）")
            raise CalcError("輸入條件超出本商品承保範圍，請確認後再試")

        print_sheet = sheets.getByName("列印頁")

        def is_data_cell(cell):
            # 同 CANCER/LTS：排除「型別顯示為 FORMULA、但實際算出的是文字
            # （如頁尾免責聲明）」的儲存格，避免誤判成數值資料列。
            s = cell.getString().strip()
            if s == "" or cell.getType().value == "TEXT":
                return False
            try:
                # 容許顯示四捨五入與浮點誤差（如 109390.00000000001 顯示為 109,390）
                return abs(float(s.replace(",", "")) - cell.getValue()) < 1
            except ValueError:
                return False

        def cell_value_or_none(cell):
            if _read_error(cell) != 0:
                return None
            return cell.getValue() if is_data_cell(cell) else None

        rows = []
        # 0 歲（未滿 1 歲）也是合法的保險年齡，不能用 insurance_age > 0 判斷
        if insurance_age is not None and insurance_age >= 0 and terminal_age and terminal_age > 0:
            expected_years = int(terminal_age - insurance_age + 1)
            r = config["header_row"] + 2  # 跳過表頭列＋子表頭列，資料從此列開始
            scanned = 0
            # 安全上限：多留一倍緩衝，避免異常時無窮迴圈
            while len(rows) < expected_years and scanned < 600:
                first_cell = print_sheet.getCellRangeByName(f"B{r}")
                if is_data_cell(first_cell):
                    row = {}
                    for field, col in config["column_map"]:
                        c = print_sheet.getCellRangeByName(f"{col}{r}")
                        row[field] = cell_value_or_none(c)
                    rows.append(row)
                r += 1
                scanned += 1

        pdf_path = None
        if want_pdf:
            fd2, pdf_path = tempfile.mkstemp(suffix=".pdf", dir="/tmp")
            os.close(fd2)
            controller = doc.getCurrentController()
            controller.setActiveSheet(print_sheet)
            style_name = print_sheet.PageStyle
            page_style = doc.getStyleFamilies().getByName("PageStyles").getByName(style_name)
            page_style.ScaleToPagesX = 1
            page_style.ScaleToPagesY = 0
            # 跳過第1頁（封面/基本資料摘要頁）
            filter_data = uno.Any(
                "[]com.sun.star.beans.PropertyValue",
                (_mkprop("PageRange", "2-"),),
            )
            export_props = [
                _mkprop("FilterName", "calc_pdf_Export"),
                _mkprop("SelectionOnly", False),
                _mkprop("FilterData", filter_data),
            ]
            doc.storeToURL("file://" + pdf_path, tuple(export_props))

        return {
            "premiums": premiums,
            "tables": {"main": {"label": "保單年度明細", "rows": rows}},
        }, pdf_path
    finally:
        doc.close(False)
        try:
            os.remove(tmp_path)
        except OSError:
            pass



# ============================================================
# SDKA 醫靠安心重大傷病定期健康保險（新臺幣，10 年期定期，每 10 年保證續保）
#
# 官方檔為「十在好漾專案組合試算表」：同一份輸入頁上有 AIJ（安心好漾定期壽險，OP）
# 與 SDKA（OP1）兩張主約。本工具只試算 SDKA：AIJ 保額（J21）維持空白＝不投保，
# SDKA 的輸入在第 30～34 列（繳別 D30、首期/續期繳費方式 Q30/Q32、險種 D34、保額 J34）。
# 年度明細取自「Total」：B 年度、C 年齡、E SDKA 年度保費、U 身故/完全失能保險金、
# V 特定重大疾病保險金、W 解約金；保費取 OP1。
# 滿期無理賠回饋保險金＝Total!I12（OP1!C31，等於一年的應繳保費）。
# ============================================================
def calculate_sdk(product_code: str, inputs: dict, want_pdf: bool = False):
    code = product_code.upper()
    term = int(inputs.get("payment_term") or 10)
    if term != 10:
        raise CalcError("繳費年期限 10 年")
    src_path = os.path.join(TEMPLATE_DIR, PRODUCT_TEMPLATE[code])
    if not os.path.exists(src_path):
        raise CalcError(f"找不到範本檔案: {PRODUCT_TEMPLATE[code]}")
    fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", dir="/tmp")
    os.close(fd)
    shutil.copyfile(src_path, tmp_path)

    desktop = _connect()
    doc = desktop.loadComponentFromURL("file://" + tmp_path, "_blank", 0, (_mkprop("Hidden", True),))
    try:
        sheets = doc.getSheets()
        ip = sheets.getByName("輸入頁")
        op1 = sheets.getByName("OP1")
        total = sheets.getByName("Total")

        ip.getCellRangeByName("E5").setString(inputs.get("name", "客戶"))
        ip.getCellRangeByName("K5").setString(inputs.get("gender", "女"))
        ip.getCellRangeByName("E7").setValue(
            _roc_birth_int(int(inputs["birth_year"]), int(inputs["birth_month"]), int(inputs["birth_day"]))
        )
        ip.getCellRangeByName("E12").setString(inputs.get("relationship", "同被保險人"))
        ip.getCellRangeByName("J21").setString("")          # AIJ 不投保
        freq = inputs.get("payment_freq", "年繳")
        ip.getCellRangeByName("D17").setString(freq)
        ip.getCellRangeByName("D30").setString(freq)
        ip.getCellRangeByName("Q30").setString(inputs.get("first_payment_method", "匯款"))
        ip.getCellRangeByName("Q32").setString(inputs.get("renewal_payment_method", "金融機構轉帳"))
        ip.getCellRangeByName("D34").setString(f"{term}{code}")
        ip.getCellRangeByName("J34").setValue(float(inputs["face_amount_wan"]))
        doc.calculateAll()

        age = op1.getCellRangeByName("D5").getValue()
        age_min = op1.getCellRangeByName("C16").getValue()
        age_max = op1.getCellRangeByName("C15").getValue()
        if not (age_min <= age <= age_max):
            raise CalcError(f"投保年齡超出範圍：本商品限保險年齡 {age_min:g}～{age_max:g} 歲（目前 {age:g} 歲）")
        face_min = op1.getCellRangeByName("C26").getValue()
        face_max = op1.getCellRangeByName("C27").getValue()
        face = op1.getCellRangeByName("C28").getValue()
        if not (face_min <= face <= face_max):
            raise CalcError(f"保額超出範圍：本商品限 {face_min:g}～{face_max:g} 萬（目前 {face:g} 萬）")

        premiums = {
            "first_period_premium": op1.getCellRangeByName("C48").getValue(),
            "renewal_period_premium": op1.getCellRangeByName("C49").getValue(),
            "first_year_premium": op1.getCellRangeByName("C51").getValue(),
            "renewal_year_premium": op1.getCellRangeByName("C52").getValue(),
            "final_face_amount_wan": face,
            "annual_premium_gross": op1.getCellRangeByName("C35").getValue(),
            "insurance_age": age,
            "no_claim_benefit": total.getCellRangeByName("I12").getValue(),
        }
        if premiums["annual_premium_gross"] <= 0:
            raise CalcError("輸入條件超出本商品承保範圍，請確認後再試")

        rows, cum = [], 0
        for r in range(21, 21 + term):
            prem = total.getCellRangeByName(f"E{r}").getValue()
            cum += prem
            rows.append({
                "policy_year": total.getCellRangeByName(f"B{r}").getValue(),
                "age": total.getCellRangeByName(f"C{r}").getValue(),
                "annual_premium": prem,
                "cum_premium": cum,
                "death_benefit": total.getCellRangeByName(f"U{r}").getValue(),
                "specific_disease_benefit": total.getCellRangeByName(f"V{r}").getValue(),
                "cash_value": total.getCellRangeByName(f"W{r}").getValue(),
            })

        pdf_path = None
        if want_pdf:
            fd2, pdf_path = tempfile.mkstemp(suffix=".pdf", dir="/tmp")
            os.close(fd2)
            print_sheet = sheets.getByName("列印頁")
            doc.getCurrentController().setActiveSheet(print_sheet)
            page_style = doc.getStyleFamilies().getByName("PageStyles").getByName(print_sheet.PageStyle)
            page_style.ScaleToPagesX = 1
            page_style.ScaleToPagesY = 0
            # 第 1 頁是輸入頁，從第 2 頁起才是建議書（列印頁）
            filter_data = uno.Any("[]com.sun.star.beans.PropertyValue", (_mkprop("PageRange", "2-"),))
            doc.storeToURL("file://" + pdf_path, (
                _mkprop("FilterName", "calc_pdf_Export"),
                _mkprop("SelectionOnly", False),
                _mkprop("FilterData", filter_data),
            ))

        return {"premiums": premiums, "tables": {"main": {"label": "保單年度明細", "rows": rows}}}, pdf_path
    finally:
        doc.close(False)
        try:
            os.remove(tmp_path)
        except OSError:
            pass

# ============================================================
# 利變型保單（外幣利率變動型終身壽險）：FBM / FBO / FBX / FBV
#
# 與保額型分紅不同處：
#   - 沒有三種分紅情境，只依「目前宣告利率」試算（總表；範本內建，如 4.35%，FBM 為 4.15%），
#     與正式建議書（列印頁）一致。範本另有「總表_1」（宣告利率 −1%），只供華銀試算參考頁使用，
#     不屬於正式建議書內容，故不回傳。宣告利率數值讀 計算!G3 作為標題。
#   - 年度明細欄位（總表）：D 年度實繳保費、E 累計實繳保費、H 保證身故、I 保證解約金、
#     K 增值回饋分享金(預估)、N 年度末保險金額(預估)、U 身故時可領總金額、V 解約時可領總金額。
#   - 輸入格（輸入頁）：FBM/FBO/FBX 生日 E8、檢核 E9、分期比例 G28 以小數輸入；
#     FBV 生日 N5、檢核 E6、G28 以百分比輸入。保費換算保額的保費輸入格為 OP!C61 所參照的格子
#     （FBM/FBO E53、FBX E55、FBV E60）。
#   - 繳費年期：FBM（6/10/20）、FBO（2/6/8）由 E37 輸入；FBX 的 E37 為公式（躉繳=1、其餘=2），
#     由繳別決定；FBV 只有躉繳。
# ============================================================
UL_PRODUCTS = {
    "FBM": {"template": "FBM.xlsx", "birth": "E8", "check": "E9", "premium_cell": "E53",
            "pct_scale": 0.01, "terms": [6, 10, 20], "start_row": 4},
    "FBO": {"template": "FBO.xlsx", "birth": "E8", "check": "E9", "premium_cell": "E53",
            "pct_scale": 0.01, "terms": [2, 6, 8], "start_row": 4},
    "FBX": {"template": "FBX.xlsx", "birth": "E8", "check": "E9", "premium_cell": "E55",
            "pct_scale": 0.01, "terms": None, "start_row": 4},
    "FBV": {"template": "FBV.xlsx", "birth": "N5", "check": "E6", "premium_cell": "E60",
            "pct_scale": 1, "terms": None, "fixed_freq": "躉繳", "start_row": 6},
}
UL_SCENARIOS = [("declared", "總表", "計算")]
UL_COLUMN_MAP = [
    ("policy_year", "B"),
    ("age", "C"),
    ("annual_premium", "D"),        # 年度實繳保費
    ("cum_premium", "E"),           # 累計實繳保費
    ("death_benefit", "H"),         # 年度末身故/完全失能保障（保證）
    ("cash_value", "I"),            # 年度末解約金（保證）
    ("annual_dividend", "K"),       # 年度末增值回饋分享金（預估）
    ("total_amount", "N"),          # 年度末保險金額（預估，含增額繳清）
    ("total_death_benefit", "U"),   # 年度末身故時可領總金額（預估）
    ("total_cash_value", "V"),      # 年度末解約時可領總金額（預估）
]


def _rate_label(cell):
    s = cell.getString().strip()
    if s.endswith("%"):
        return s
    v = cell.getValue()
    return f"{v * 100:.2f}%" if v else s


def calculate_ul(product_code: str, inputs: dict, want_pdf: bool = False):
    code = product_code.upper()
    conf = UL_PRODUCTS.get(code)
    if not conf:
        raise CalcError(f"未支援的商品代碼: {product_code}")
    src_path = os.path.join(TEMPLATE_DIR, conf["template"])
    if not os.path.exists(src_path):
        raise CalcError(f"找不到範本檔案: {conf['template']}")

    freq = conf.get("fixed_freq") or inputs.get("payment_freq", "年繳")
    if conf["terms"]:
        term = int(inputs.get("payment_term") or conf["terms"][0])
        if term not in conf["terms"]:
            raise CalcError(f"繳費年期限 {'/'.join(map(str, conf['terms']))} 年")
        if freq == "躉繳":
            raise CalcError("此商品為分期繳費，繳別請選年繳／半年繳／季繳／月繳")

    fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", dir="/tmp")
    os.close(fd)
    shutil.copyfile(src_path, tmp_path)

    desktop = _connect()
    doc = desktop.loadComponentFromURL("file://" + tmp_path, "_blank", 0, (_mkprop("Hidden", True),))
    try:
        sheets = doc.getSheets()
        ip = sheets.getByName("輸入頁")
        op = sheets.getByName("OP")

        ip.getCellRangeByName("E5").setString(inputs.get("name", "客戶"))
        ip.getCellRangeByName("K5").setString(inputs["gender"])
        ip.getCellRangeByName(conf["birth"]).setValue(
            _roc_birth_int(int(inputs["birth_year"]), int(inputs["birth_month"]), int(inputs["birth_day"]))
        )
        if conf["terms"]:
            ip.getCellRangeByName("E37").setValue(term)
        ip.getCellRangeByName("E17").setString(freq)
        ip.getCellRangeByName("E12").setString(inputs.get("relationship", "同被保險人"))
        ip.getCellRangeByName("E21").setString(inputs.get("discount", "無"))
        if inputs.get("bonus_method"):
            ip.getCellRangeByName("E19").setString(inputs["bonus_method"])

        death_pct = float(inputs.get("death_benefit_pct", 0) or 0)
        ip.getCellRangeByName("G28").setValue(death_pct * conf["pct_scale"])
        if death_pct > 0:
            ip.getCellRangeByName("G32").setValue(int(inputs.get("installment_period", 20)))

        if inputs.get("input_mode") == "premium":
            ip.getCellRangeByName(conf["premium_cell"]).setValue(float(inputs["premium_amount"]))
            ip.getCellRangeByName("J39").setValue(10)
            doc.calculateAll()
            converted = op.getCellRangeByName("C62").getValue()
            if not converted or converted <= 0:
                raise CalcError("保費換算保額失敗，請確認輸入的保費金額")
            face_min = op.getCellRangeByName("C26").getValue()
            face_max = op.getCellRangeByName("C27").getValue()
            if not (face_min <= converted <= face_max):
                raise CalcError(
                    f"此保費換算保額約 {converted:g} 萬，超出本商品保額範圍 {face_min:g}～{face_max:g} 萬，請調整保費"
                )
            if inputs.get("premium_net"):
                converted = _solve_face_for_net_premium(doc, ip, op, inputs, converted)
            ip.getCellRangeByName("J39").setValue(converted)
        else:
            ip.getCellRangeByName("J39").setValue(float(inputs["face_amount_wan"]))

        doc.calculateAll()
        check_text = ip.getCellRangeByName(conf["check"]).getString()

        premiums = {
            "first_period_premium": op.getCellRangeByName("C48").getValue(),
            "renewal_period_premium": op.getCellRangeByName("C49").getValue(),
            "first_year_premium": op.getCellRangeByName("C51").getValue(),
            "renewal_year_premium": op.getCellRangeByName("C52").getValue(),
            "final_face_amount_wan": op.getCellRangeByName("C28").getValue(),
            "annual_premium_gross": op.getCellRangeByName("C35").getValue(),
            "payment_term": op.getCellRangeByName("C24").getValue(),
            "payment_freq": freq,
        }
        if premiums["annual_premium_gross"] <= 0:
            age = op.getCellRangeByName("D5").getValue()
            age_min = op.getCellRangeByName("C16").getValue()
            age_max = op.getCellRangeByName("C15").getValue()
            if not (age_min <= age <= age_max):
                raise CalcError(f"投保年齡超出範圍：此繳費年期限保險年齡 {age_min:g}～{age_max:g} 歲（目前 {age:g} 歲）")
            face_min = op.getCellRangeByName("C26").getValue()
            face_max = op.getCellRangeByName("C27").getValue()
            face = op.getCellRangeByName("C28").getValue()
            if not (face_min <= face <= face_max):
                raise CalcError(f"保額超出範圍：此年齡限 {face_min:g}～{face_max:g} 萬（目前 {face:g} 萬）")
            msg = check_text.strip()
            raise CalcError(msg if msg else "輸入條件超出本商品承保範圍，請確認後再試")

        def num(cell):
            s = cell.getString().strip()
            if s == "" or _read_error(cell) != 0:
                return None
            try:
                float(s.replace(",", "").replace("%", ""))
            except ValueError:
                return None
            return cell.getValue()

        tables = {}
        names = [sheets.getByIndex(i).getName() for i in range(sheets.getCount())]
        for key, sheet_name, calc_name in UL_SCENARIOS:
            if sheet_name not in names:
                continue
            sh = sheets.getByName(sheet_name)
            rows = []
            r = conf["start_row"]
            while r < conf["start_row"] + 130:
                if num(sh.getCellRangeByName(f"B{r}")) is None:
                    break
                rows.append({f: num(sh.getCellRangeByName(f"{c}{r}")) for f, c in UL_COLUMN_MAP})
                r += 1
            rate = _rate_label(sheets.getByName(calc_name).getCellRangeByName("G3")) if calc_name in names else ""
            label = f"宣告利率 {rate}"
            tables[key] = {"label": label, "rate": rate, "rows": rows}

        pdf_path = None
        if want_pdf:
            fd2, pdf_path = tempfile.mkstemp(suffix=".pdf", dir="/tmp")
            os.close(fd2)
            print_sheet = sheets.getByName("列印頁")
            doc.getCurrentController().setActiveSheet(print_sheet)
            # 部分範本（如 FBX）欄寬超出單頁，縮放至頁寬 1 頁、高度不限，避免表格被切到其他頁
            page_style = doc.getStyleFamilies().getByName("PageStyles").getByName(print_sheet.PageStyle)
            page_style.ScaleToPagesX = 1
            page_style.ScaleToPagesY = 0
            filter_data = uno.Any("[]com.sun.star.beans.PropertyValue", (_mkprop("PageRange", "2-"),))
            doc.storeToURL("file://" + pdf_path, (
                _mkprop("FilterName", "calc_pdf_Export"),
                _mkprop("SelectionOnly", False),
                _mkprop("FilterData", filter_data),
            ))

        return {"check_message": check_text, "premiums": premiums, "tables": tables}, pdf_path
    finally:
        doc.close(False)
        try:
            os.remove(tmp_path)
        except OSError:
            pass
