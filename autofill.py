import re
import sys
import pandas as pd
from datetime import datetime
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeoutError

# ======================
# 你需要改的配置
# ======================
# EXCEL_PATH = r"C:\Users\kkk\Desktop\0208-【各家填写】准备材料目录（课题3final）(1).xlsx"
EXCEL_PATH = r"C:\Users\kkk\Desktop\课题五.xlsx"

SHEET_NAME = 0                    # 或 "Sheet1"
TARGET_URL = "https://service2.most.gov.cn/ZDZXClient/?sessionId=A1B77C612D560BF411B8BDA6C6AF412Eky0813A1C2FC8D080AFBD46B549595F268B592&ADDR=1829021888.8080&jdguid=DE65BB3D52C9F2644EB1B5C8ABAFEFC6BD35D4621AF02BBC5EA61F148C61E9C39F1BB9E33DE13CC76ECBD1F57B93F372&step=6&type"  # 能看到“新增”按钮、能弹出“人员信息”弹窗的页面
HEADLESS = False                  # 首次建议 False 观察
START_INDEX = 0                   # 从第几条开始填（0=第一条）

# ======================
# Code -> 中文 映射
# ======================
MAP_PRO_TITLE = {
    "A": "正高级",
    "B": "副高级",
    "C": "中级",
    "D": "初级",
    "E": "其他",
}

MAP_SALARY_INCOME = {
    "Y": "是",
    "N": "否",
}

MAP_ROLE = {
    "A": "项目负责人",
    "B": "任务（课题）负责人",
    "C": "项目/课题骨干",
    "D": "其他研究人员",
}

# ======================
# 字段映射：Excel列名 -> 页面策略
# 说明：
# - placeholder：用于文本输入
# - select_label：用于 el-select 下拉（按 label 锚点）
# - date_placeholder：用于日期输入（placeholder=选择日期，直接输入 YYYY-MM-DD）
# ======================
FIELD_MAP = [
    {"excel_col": "姓名", "strategy": "placeholder", "locator": "请输入姓名", "value_type": "text"},
    {"excel_col": "证件号码", "strategy": "placeholder", "locator": "请输入证件号码", "value_type": "text"},

    # 你截图确认：性别/是否有工资收入/是否在校学生 都是 el-select（placeholder=请选择）
    {"excel_col": "性别", "strategy": "select_label", "locator": "性别", "value_type": "select"},
    {"excel_col": "出生日期", "strategy": "date_placeholder", "locator": "选择日期", "value_type": "date"},

    {"excel_col": "专业技术职称", "strategy": "select_label", "locator": "专业技术职称", "value_type": "select"},
    {"excel_col": "大洲", "strategy": "select_label", "locator": "大洲", "value_type": "select"},
    {"excel_col": "国家或地区", "strategy": "select_label", "locator": "国家或地区", "value_type": "select"},
    {"excel_col": "证件类型", "strategy": "select_label", "locator": "证件类型", "value_type": "select"},

    {"excel_col": "学历", "strategy": "select_label", "locator": "学历", "value_type": "select"},
    {"excel_col": "最高学位", "strategy": "select_label", "locator": "最高学位", "value_type": "select"},
    # {"excel_col": "证件类型", "strategy": "select_label", "locator": "证件类型", "value_type": "select"},

    {"excel_col": "是否有工资收入", "strategy": "select_label", "locator": "是否有工资收入", "value_type": "select"},
    {"excel_col": "是否在校学生", "strategy": "select_label", "locator": "是否在校学生", "value_type": "select"},

    {"excel_col": "顺序号", "strategy": "select_label", "locator": "顺序号", "value_type": "select"},

    # 你截图确认：所在单位是标准 el-select，placeholder=请选择单位
    {"excel_col": "所在单位", "strategy": "select_label", "locator": "所在单位", "value_type": "select"},

    {"excel_col": "所在院系", "strategy": "placeholder", "locator": "请输入所在院系", "value_type": "text"},
    {"excel_col": "在项目/课题中分担的任务", "strategy": "placeholder", "locator": "请输入任务", "value_type": "text"},
    {"excel_col": "专业", "strategy": "placeholder", "locator": "请输入专业", "value_type": "text"},

    # ⚠️ placeholder=请输入 可能重复，如果你遇到填错，我可以改成 label 锚点文本输入版（最稳）
    {"excel_col": "投入本项目的全时工作时间(人/月)",
    "strategy": "text_label",
    "locator": "投入本项目的全时工作时间", 
    "value_type": "text"}
    ,
    {"excel_col": "职务", "strategy": "placeholder", "locator": "请输入职务", "value_type": "text"},
    {"excel_col": "在项目/课题中的角色", "strategy": "select_label", "locator": "在项目/课题中的角色", "value_type": "select"},

    {"excel_col": "固定电话", "strategy": "placeholder", "locator": "请输入固定电话", "value_type": "text"},
    {"excel_col": "传真", "strategy": "placeholder", "locator": "请输入传真", "value_type": "text"},
    {"excel_col": "移动电话", "strategy": "placeholder", "locator": "请输入移动电话", "value_type": "text"},
    {"excel_col": "电子邮箱", "strategy": "placeholder", "locator": "请输入电子邮箱", "value_type": "text"},
    {"excel_col": "通信地址", "strategy": "placeholder", "locator": "请输入地址", "value_type": "text"},
    {"excel_col": "邮政编码", "strategy": "placeholder", "locator": "请输入邮政编码", "value_type": "text"},
]

# ======================
# Excel 读取（按你的结构）
# ======================
def load_excel(path: str, sheet=SHEET_NAME) -> pd.DataFrame:
    df = pd.read_excel(
        path,
        sheet_name=sheet,
        header=7,          # 第8行表头
        # skiprows=[8],      # 跳过第9行示例
        dtype=str          # 防止科学计数法
    )
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all").fillna("")
    def clean_cell(x):
        if x is None:
            return ""
        s = str(x)
        s = re.sub(r"[\r\n\t]+", " ", s)
        s = re.sub(r"\s+", " ", s).strip()
        return s

    df = df.applymap(clean_cell)
    return df

def normalize_date(val: str) -> str:
    """
    支持：
      - 1992-04-16
      - 1992/04/16
      - 19920416
      - 1992.04.16
      - Excel 读出来的 datetime / '1992-04-16 00:00:00'
    输出：YYYY-MM-DD
    """
    if val is None:
        return ""

    s = str(val).strip()
    if not s:
        return ""

    # 去掉 Excel 常见尾巴
    s = re.sub(r"\s+00:00:00$", "", s)

    # 1) 纯8位数字：19920416
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s)
    if m:
        y, mo, d = m.group(1), m.group(2), m.group(3)
        return f"{y}-{mo}-{d}"

    # 2) 常见分隔符：1992-04-16 / 1992/04/16 / 1992.04.16
    s2 = re.sub(r"[./]", "-", s)

    # 3) 尝试严格解析（避免 04-16-1992 这类歧义）
    try:
        dt = datetime.strptime(s2, "%Y-%m-%d")
        return dt.strftime("%Y-%m-%d")
    except Exception:
        pass

    # 4) 最后兜底：交给 pandas（能处理 datetime、Timestamp、部分字符串）
    try:
        dt = pd.to_datetime(s, errors="raise")
        return dt.strftime("%Y-%m-%d")
    except Exception:
        # 兜底失败就原样返回（也可以改成抛错）
        return RuntimeError(f"出生日期格式无法解析: {val}")
# ======================
# ElementUI 定位/填写
# ======================
def fill_text_by_placeholder(page, placeholder: str, value: str):
    sel = f'input[placeholder="{placeholder}"], textarea[placeholder="{placeholder}"]'
    el = page.locator(sel).first
    el.wait_for(state="visible", timeout=10000)
    el.click()
    el.fill("")
    el.type(value, delay=10)

def form_item_by_label(page, label_text: str):
    return page.locator(
        f'xpath=//div[contains(@class,"el-form-item")][.//label[contains(normalize-space(.),"{label_text}")]]'
    ).first


def select_by_label(page, label_text: str, option_text: str,
                    retry: int = 2, wait_items_ms: int = 5000,
                    type_to_search: bool = False,
                    strict: bool = False):  


    item = form_item_by_label(page, label_text)
    item.wait_for(state="visible")

    inp = item.locator("input.el-input__inner").first
    target = re.sub(r"\s+", "", option_text)

    def norm(s: str) -> str:
        return re.sub(r"\s+", "", s or "")

    for _ in range(retry + 1):
        # 1) 打开下拉
        inp.click(force=True)
        page.wait_for_timeout(120)

        dropdown = page.locator(".el-select-dropdown:visible").last
        # =========================
        #  顺序号专用：严格匹配模式
        # =========================
        if strict:
            items = dropdown.locator(".el-select-dropdown__item")
            texts = [t.strip() for t in items.all_inner_texts()]

            for idx, t in enumerate(texts):
                if t == option_text:   # 只允许完全相等
                    items.nth(idx).click(force=True)
                    return

            # 没找到 → 直接失败（不再 contains）
            raise RuntimeError(f"顺序号不存在或已被占用: {option_text}")

        # 远程搜索型：输入触发
        if type_to_search:
            inp.fill(option_text)
            page.wait_for_timeout(300)

        # 2) 等待当前 dropdown 有 item
        try:
            dropdown.locator(".el-select-dropdown__item").first.wait_for(state="visible", timeout=wait_items_ms)
        except PWTimeoutError:
            page.wait_for_timeout(300)
            continue

        # 3) 按“优先级”直接定位点击（不遍历 inner_text）
        # 3.1 精确匹配（文本完全等于）
        exact = dropdown.locator(
            f'.el-select-dropdown__item >> text="{option_text}"'
        )
        if exact.count() > 0:
            exact.first.click(force=True)
        else:
            # 3.2 前缀匹配：用 has-text 先圈中候选，再用 JS 精确判断前缀
            # （避免 has-text 误命中）
            candidates = dropdown.locator(f'.el-select-dropdown__item:has-text("{option_text}")')
            if candidates.count() == 0:
                # 3.3 最后兜底：用 target（去空格）做 contains 候选
                candidates = dropdown.locator(f'.el-select-dropdown__item:has-text("{target}")')

            if candidates.count() == 0:
                page.wait_for_timeout(300)
                continue

            # 只点击“最符合”的那一个：优先 clean==target，再 clean.startswith(target)，否则第一个
            picked = None
            for i in range(candidates.count()):
                t = candidates.nth(i).inner_text().strip()
                c = norm(t)
                if c == target:
                    picked = candidates.nth(i)
                    break
            if picked is None:
                for i in range(candidates.count()):
                    t = candidates.nth(i).inner_text().strip()
                    c = norm(t)
                    if c.startswith(target):
                        picked = candidates.nth(i)
                        break
            if picked is None:
                picked = candidates.first

            picked.click(force=True)

        # 4) ✅ 校验：确认 input 的值真的变成了目标（否则重试）
        page.wait_for_timeout(80)
        got = inp.input_value().strip()
        if norm(got) == target or norm(got).startswith(target):
            return

        # 没生效：给一次重试机会
        page.wait_for_timeout(250)

    raise RuntimeError(f"未找到选项或未生效: {label_text} -> {option_text}")

def fill_text_by_label(page, label_text: str, value: str):
    """
    专门用于：同一页面有多个 placeholder 相同的输入框
    通过 label → el-form-item → 找真正可输入的 input（非 readonly）
    """
    item = form_item_by_label(page, label_text)
    item.wait_for(state="visible", timeout=10000)

    # 只选“不是 readonly”的 input / textarea
    inp = item.locator('input:not([readonly]), textarea').first
    inp.wait_for(state="visible", timeout=10000)

    inp.scroll_into_view_if_needed()
    inp.click(force=True)
    inp.fill("")          # 清空
    inp.type(value, delay=20)

def fill_date_by_placeholder(page, placeholder: str, yyyy_mm_dd: str):
    sel = f'input[placeholder="{placeholder}"]'
    el = page.locator(sel).first
    el.wait_for(state="visible", timeout=10000)
    el.click()
    el.fill("")
    el.type(yyyy_mm_dd, delay=10)
    el.press("Enter")  # blur/触发校验

# ======================
# 值预处理：编码映射 + 日期格式
# ======================
def map_code_or_text(val, mapping):
    clean = re.sub(r"\s+", "", str(val)).upper()

    if clean in mapping:
        return mapping[clean]

    m = re.match(r"^[A-Z]", clean)
    if m and m.group() in mapping:
        return mapping[m.group()]

    return val

def preprocess_value(excel_col: str, raw_val: str) -> str:
    if raw_val is None:
        return ""
    val = str(raw_val).strip()
    if not val:
        return ""

    # 三项 code -> 中文（你的填表说明）
    if excel_col == "专业技术职称":
       return map_code_or_text(val, MAP_PRO_TITLE)

    if excel_col == "是否有工资收入":
        return map_code_or_text(val, MAP_SALARY_INCOME)

    if excel_col == "在项目/课题中的角色":
        return map_code_or_text(val, MAP_ROLE)


    return val

def apply_field(page, cfg: dict, row: dict):
    col = cfg["excel_col"]
    raw = row.get(col, "")
    val = preprocess_value(col, raw)

    if cfg["value_type"] == "date":
        val = normalize_date(val)

    # 空值跳过，避免覆盖默认值
    if val == "":
        return

    strategy = cfg["strategy"]
    locator = cfg["locator"]

    if strategy == "placeholder":
        fill_text_by_placeholder(page, locator, val)
    elif strategy == "select_label":
        # 1) 顺序号：必须严格匹配（没有就报错，不能点成 14/40）
        if col == "顺序号":
            select_by_label(page, locator, val, strict=True)

        # 2) 国家/证件类型：联动异步加载，重试+等待更久
        elif col in ("国家或地区", "证件类型"):
            select_by_label(
                page, locator, val,
                retry=3,
                wait_items_ms=8000,
                type_to_search=(col == "国家或地区")
            )

        # 3) 其他普通下拉
        else:
            select_by_label(page, locator, val)


    elif strategy == "text_label":
        fill_text_by_label(page, locator, val)
    elif strategy == "date_placeholder":
        fill_date_by_placeholder(page, locator, val)
    else:
        raise ValueError(f"Unknown strategy: {strategy}")
    if col in ("大洲", "国家或地区"):
        page.wait_for_selector(".el-form-item", timeout=5000)
        page.wait_for_timeout(300)


# ======================
# 主流程：单步模式
# ======================
def main():
    df = load_excel(EXCEL_PATH, SHEET_NAME)
    print(f"[OK] Loaded rows={len(df)}")
    print(f"[OK] Columns={list(df.columns)}")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS)
        context = browser.new_context()
        page = context.new_page()
        page.goto(TARGET_URL, wait_until="domcontentloaded")

        input("请先在浏览器里登录并进入【新增/编辑人员】表单页面，然后按回车开始填第一人...")

        for i in range(START_INDEX, len(df)):
        # for i in range(START_INDEX, min(START_INDEX + 1, len(df))):

            row = df.iloc[i].to_dict()
            print(f"\n===== Filling person #{i+1}/{len(df)} =====")

            for cfg in FIELD_MAP:
                try:
                    apply_field(page, cfg, row)
                except Exception as e:
                    print(f"[WARN] {cfg['excel_col']} 失败 -> {e}")

            print("已填完当前人员。请你手动点击【保存/下一步】。")
            input("保存完成后按回车继续下一人（Ctrl+C 结束）...")

        print("\n[DONE] 全部人员处理完毕。")
        context.close()
        browser.close()

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n[STOP] 用户终止。")
        sys.exit(0)
