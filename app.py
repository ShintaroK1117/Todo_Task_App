import streamlit as st
import pandas as pd
import plotly.express as px
from datetime import datetime, date
from pathlib import Path

# =========================================================
# DB（Excel）
# =========================================================
DB_PATH = Path(__file__).parent / "todo_db.xlsx"

# =========================================================
# 定数
# =========================================================
TASK_STATUS = ["未開始", "実行中", "完了"]
PROC_STATUS = ["未開始", "実行中", "停止中", "完了"]
CATEGORIES = ["モデリング", "図面作成", "机上検討", "資料作成", "打合せ", "テスト", "評価"]
ESTIMATE_OPTIONS = [0.25, 0.5, 1.0, 1.5, 2.0, 3.0]

# =========================================================
# 共通関数
# =========================================================

def now_ts() -> float:
    return datetime.now().timestamp()


def round_q(h: float) -> float:
    # 0.25h単位に丸め（四捨五入）
    return round(float(h) * 4) / 4


# =========================================================
# DB Load / Save
# =========================================================

def _normalize_tasks_schema():
    """既存DB（古い列構成）でも動くようにタスクの列を補完する"""
    today = date.today()
    for t in st.session_state.tasks:
        # 旧版は deadline のみだったので start/due を補完
        if "start" not in t or not t.get("start"):
            t["start"] = str(today)
        if "due" not in t or not t.get("due"):
            # due がなければ deadline を流用（なければ今日）
            t["due"] = str(t.get("deadline", today))
        if "deadline" not in t or not t.get("deadline"):
            t["deadline"] = str(t.get("due", today))
        # status が無い場合
        if "status" not in t or not t.get("status"):
            t["status"] = "未開始"
        # ★追加：owner_id（誰のタスクか）
        if "owner_id" not in t:
            t["owner_id"] = None


def _normalize_processes_schema():
    """既存DBでも動くようにプロセス列を補完する"""
    for p in st.session_state.processes:
        if "order" not in p:
            p["order"] = int(p.get("process_id", 0))
        if "start_ts" not in p:
            p["start_ts"] = None
        if "assignee" not in p:
            p["assignee"] = None
        if "actual" not in p or p.get("actual") is None:
            p["actual"] = 0.0
        if "estimate" not in p or p.get("estimate") is None:
            p["estimate"] = 0.0
        if "status" not in p or not p.get("status"):
            p["status"] = "未開始"


def load_db():
    if not DB_PATH.exists():
        st.session_state.tasks = []
        st.session_state.processes = []
        st.session_state.members = []
        save_db()
        return

    xls = pd.ExcelFile(DB_PATH)

    # tasks
    try:
        st.session_state.tasks = pd.read_excel(xls, "tasks").to_dict("records")
    except Exception:
        st.session_state.tasks = []

    # processes
    try:
        st.session_state.processes = pd.read_excel(xls, "processes").to_dict("records")
    except Exception:
        st.session_state.processes = []

    # members
    try:
        st.session_state.members = pd.read_excel(xls, "members").to_dict("records")
    except Exception:
        st.session_state.members = []

    _normalize_tasks_schema()
    _normalize_processes_schema()


def save_db():
    with pd.ExcelWriter(DB_PATH, engine="openpyxl", mode="w") as w:
        pd.DataFrame(st.session_state.tasks).to_excel(w, "tasks", index=False)
        pd.DataFrame(st.session_state.processes).to_excel(w, "processes", index=False)
        pd.DataFrame(st.session_state.members).to_excel(w, "members", index=False)


# =========================================================
# セッション初期化
# =========================================================
def init_state():
    defaults = {
        "tasks": [],
        "processes": [],
        "members": [],
        "task_open": {},            # {task_id: bool}
        "proc_add_open": {},        # {task_id: bool}
        "show_task_add": False,
        "task_owner_filter": None,  # member_id
        "edit_task_id": None,       # task_id
        "edit_process": None,       # (task_id, process_id)
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


# =========================================================
# メンバー関連（既存のまま）
# =========================================================
def active_members():
    return [m for m in st.session_state.members if m.get("active") == "active"]

def all_members():
    """有効/無効を含めて全メンバーを返す（一覧表示用）"""
    return list(st.session_state.members)

def member_display(m):
    return "自分" if m["its_me"] == "自分" else m["member_name"]


def current_member():
    return next((m for m in active_members() if m.get("its_me") == "自分"), None)


def member_by_id(mid):
    return next((m for m in st.session_state.members if m.get("member_id") == mid), None)

def delete_member(mid: int):
    """メンバーを物理削除し、参照しているデータ（タスク/プロセス）を安全に掃除する"""
    st.session_state.members = [m for m in st.session_state.members if int(m.get("member_id")) != int(mid)]

    for p in st.session_state.processes:
            a = p.get("assignee")
            if pd.isna(a):
                a = 0
            if int(a or 0) == int(mid):
                p["assignee"] = None

    for t in st.session_state.tasks:
        oid = t.get("owner_id")
        if pd.isna(oid):
            oid = 0
        if int(oid or 0) == int(mid):
            t["owner_id"] = None

    if st.session_state.get("task_owner_filter") == mid:
        st.session_state.task_owner_filter = None

    save_db()

# =========================================================
# タスク集計ロジック（既存のまま）
# =========================================================

def calc_task_hours(tid):
    procs = [p for p in st.session_state.processes if p["task_id"] == tid]
    est = sum(float(p.get("estimate", 0.0)) for p in procs)
    act = sum(float(p.get("actual", 0.0)) for p in procs)
    return round_q(est), round_q(act)


def update_task_status(tid):
    procs = [p for p in st.session_state.processes if p["task_id"] == tid]
    if not procs:
        status = "未開始"
    elif all(p["status"] == "完了" for p in procs):
        status = "完了"
    elif any(p["status"] == "実行中" for p in procs):
        status = "実行中"
    else:
        # 停止中が含まれる場合でも、完了でも実行中でもないなら未開始扱い
        status = "未開始"

    for t in st.session_state.tasks:
        if t["task_id"] == tid:
            t["status"] = status
            break


# =========================================================
# CRUD（タスク：要件① / プロセス：要件②〜③）
# =========================================================

def add_task(title, start, due, deadline, owner_id):
    tid = max([t["task_id"] for t in st.session_state.tasks], default=0) + 1
    st.session_state.tasks.append({
        "task_id": tid,
        "title": title,
        "start": str(start),
        "due": str(due),
        "deadline": str(deadline),
        "status": "未開始",
        "owner_id": owner_id,
    })
    save_db()

def update_task(tid: int, title: str, start: date, due: date, deadline: date):
    for t in st.session_state.tasks:
        if t["task_id"] == tid:
            t["title"] = title.strip()
            t["start"] = str(start)
            t["due"] = str(due)
            t["deadline"] = str(deadline)
            break
    save_db()

def delete_task_and_children(tid: int):
    st.session_state.tasks = [t for t in st.session_state.tasks if t["task_id"] != tid]
    st.session_state.processes = [p for p in st.session_state.processes if p["task_id"] != tid]
    if tid in st.session_state.task_open:
        del st.session_state.task_open[tid]
    if tid in st.session_state.proc_add_open:
        del st.session_state.proc_add_open[tid]
    save_db()

# =========================================================
# CRUD: Processes
# =========================================================

def ensure_process_fields(tid: int):
    """既存データに order / start_ts / assignee を補完"""
    procs = [p for p in st.session_state.processes if p["task_id"] == tid]
    max_order = 0
    for p in procs:
        if "order" in p:
            max_order = max(max_order, int(p.get("order", 0)))
    for p in procs:
        if "order" not in p:
            max_order += 1
            p["order"] = max_order
        if "start_ts" not in p:
            p["start_ts"] = None
        if "assignee" not in p:
            p["assignee"] = None
        if "actual" not in p or p.get("actual") is None:
            p["actual"] = 0.0
        if "status" not in p or not p.get("status"):
            p["status"] = "未開始"


def add_process(tid: int, title: str, category: str, assignee_id, estimate: float):
    ensure_process_fields(tid)
    max_pid = max([p["process_id"] for p in st.session_state.processes], default=0) + 1
    max_order = max([int(p.get("order", 0)) for p in st.session_state.processes if p["task_id"] == tid], default=0)
    st.session_state.processes.append({
        "process_id": max_pid,
        "task_id": tid,
        "title": title,
        "category": category,
        "assignee": assignee_id,
        "estimate": float(estimate),
        "actual": 0.0,
        "status": "未開始",
        "order": max_order + 1,
        "start_ts": None,
    })
    save_db()
    update_task_status(tid)

def update_process(tid: int, pid: int, title: str, category: str, assignee_id, estimate: float):
    for p in st.session_state.processes:
        if p["task_id"] == tid and int(p["process_id"]) == int(pid):
            p["title"] = title.strip()
            p["category"] = category
            p["assignee"] = assignee_id
            p["estimate"] = float(estimate)
            break
    save_db()

def delete_process(tid: int, pid: int):
    st.session_state.processes = [
        p for p in st.session_state.processes
        if not (p["task_id"] == tid and p["process_id"] == pid)
    ]
    if st.session_state.edit_process == (tid, int(pid)):
        st.session_state.edit_process = None
    save_db()
    update_task_status(tid)


def move_process(tid: int, pid: int, direction: int):
    """direction=-1:up / +1:down  orderを入れ替え"""
    ensure_process_fields(tid)
    procs = [p for p in st.session_state.processes if p["task_id"] == tid]
    procs_sorted = sorted(procs, key=lambda x: (int(x.get("order", 0)), int(x["process_id"])))
    idx = next((i for i, p in enumerate(procs_sorted) if int(p["process_id"]) == pid), None)
    if idx is None:
        return
    j = idx + direction
    if j < 0 or j >= len(procs_sorted):
        return
    a = procs_sorted[idx]
    b = procs_sorted[j]
    a["order"], b["order"] = b["order"], a["order"]
    save_db()


def _proc_pause(p: dict):
    if p.get("start_ts") is not None:
        elapsed = (now_ts() - float(p["start_ts"])) / 3600.0
        p["actual"] = round_q(float(p.get("actual", 0.0)) + elapsed)
    p["start_ts"] = None
    p["status"] = "停止中"


def toggle_start_pause(tid: int, pid: int):
    """開始/停止トグル"""
    ensure_process_fields(tid)
    for p in st.session_state.processes:
        if p["task_id"] == tid and int(p["process_id"]) == pid:
            if p["status"] == "完了":
                return
            if p["status"] == "実行中":
                _proc_pause(p)
            else:
                p["status"] = "実行中"
                p["start_ts"] = now_ts()
            save_db()
            update_task_status(tid)
            return


def complete_process(tid: int, pid: int):
    """完了（実行中なら差分加算して完了）"""
    ensure_process_fields(tid)
    for p in st.session_state.processes:
        if p["task_id"] == tid and int(p["process_id"]) == pid:
            if p["status"] == "完了":
                return
            if p["status"] == "実行中":
                _proc_pause(p)
            p["status"] = "完了"
            p["start_ts"] = None
            save_db()
            update_task_status(tid)
            return


# =========================================================
# UI
# =========================================================

st.set_page_config(page_title="Todo Task App", layout="wide")

# Mattermost風（軽め）
st.markdown(
    """
<style>
.block-container{padding-top:1.5rem;padding-bottom:2rem;}
h1,h2,h3{font-weight:600;}
[data-testid="stExpander"], .proc-panel{border:1px solid #E5E7EB;border-radius:8px;background:#FFFFFF;}
button[data-baseweb="tab"]{font-weight:600;}

/* task link */
div[class*="st-key-tasklink_"] button,
div[class*="st-key-proclink_"] button{
  background:transparent !important;border:none !important;padding:0 !important;margin:0 !important;
  color:#3D7EFF !important;text-decoration:underline !important;font-weight:600 !important;
  text-align:left !important;justify-content:flex-start !important;width:100% !important;
  min-height:1.9rem !important;line-height:1.9rem !important;
}
div[class*="st-key-tasklink_"] button:hover,
div[class*="st-key-proclink_"] button:hover{color:#2F6FE6 !important;}

/* icon-ish buttons */
div[class*="st-key-tasktoggle_"] button,
div[class*="st-key-procadd_"] button,
div[class*="st-key-procdel_"] button{
  background:transparent !important;border:none !important;padding:0 !important;margin:0 !important;
  min-height:1.9rem !important;line-height:1.9rem !important;
}
</style>
    """,
    unsafe_allow_html=True,
)

init_state()
load_db()

st.title("Todo Task App")

tabs = st.tabs(["タスク管理", "工数分析", "メンバー編集"])

# =========================================================
# タスク管理（要件①：誰のタスクかを表示）
# =========================================================
with tabs[0]:
    st.subheader("タスク管理")

    me = current_member()
    me_id = me["member_id"] if me else None

    # 初回：フィルタ未設定なら「自分」をデフォルト
    if st.session_state.task_owner_filter is None:
        st.session_state.task_owner_filter = me_id

    # -------------------------
    # タスク一覧タイトル + 右側に「誰のタスクか」表示 + 「＋」
    # -------------------------
    c_title, c_owner, c_add = st.columns([0.62, 0.28, 0.10], vertical_alignment="center")
    c_title.markdown("### タスク一覧")

    # # フィルタ選択（誰のタスクを見ているか）
    # members = active_members()
    # owner_options = [(m["member_id"], member_display(m)) for m in members]

    # # selectboxに渡す表示ラベル
    # labels = [f"{name}" for _, name in owner_options]
    # ids = [mid for mid, _ in owner_options]

    # # indexを決める
    # try:
    #     idx = ids.index(st.session_state.task_owner_filter)
    # except Exception:
    #     idx = 0 if ids else 0
    #     st.session_state.task_owner_filter = ids[idx] if ids else None

    # if ids:
    #     selected_label = c_owner.selectbox(
    #         "",
    #         labels,
    #         index=idx,
    #         key="owner_filter_select",
    #         label_visibility="collapsed",
    #     )
    #     # 選択反映
    #     st.session_state.task_owner_filter = ids[labels.index(selected_label)]
    #     c_owner.markdown(f"**{selected_label}のタスク**")
    # else:
    #     c_owner.markdown("**メンバー未登録**")

    def _toggle_task_add():
        st.session_state.show_task_add = not st.session_state.show_task_add

    c_add.button("➕", key="task_add_toggle", type="tertiary", on_click=_toggle_task_add, help="タスク追加")

    # -------------------------
    # タスク追加フォーム（選択中のメンバーに紐づけ）
    # -------------------------
    if st.session_state.show_task_add:
        with st.form("form_task_add", clear_on_submit=True):
            t_title = st.text_input("タスクタイトル（必須）", "")
            t_start = st.date_input("タスク開始予定日", value=date.today())
            t_due = st.date_input("タスク完了予定日", value=date.today())
            t_deadline = st.date_input("タスク締切日", value=t_due)

            b1, b2 = st.columns([0.2, 0.8], vertical_alignment="center")
            submitted = b1.form_submit_button("追加")
            cancelled = b2.form_submit_button("キャンセル")

            if cancelled:
                st.session_state.show_task_add = False
                st.rerun()

            if submitted:
                if not t_title.strip():
                    st.error("タスクタイトルは必須です")
                else:
                    add_task(
                        t_title.strip(),
                        t_start,
                        t_due,
                        t_deadline,
                        st.session_state.task_owner_filter,
                    )
                    st.session_state.show_task_add = False
                    st.success("タスクを追加しました")
                    st.rerun()

        st.divider()

    # -------------------------
    # タスクがない場合
    # -------------------------
    tasks_all = st.session_state.tasks

    # 旧データ（owner_id None）は「自分」に寄せる（メンバー設定があれば）
    if me_id is not None:
        migrated = False
        for t in tasks_all:
            if t.get("owner_id") is None:
                t["owner_id"] = me_id
                migrated = True
        if migrated:
            save_db()

    # # 表示対象に絞る
    # tasks_view = [t for t in tasks_all if t.get("owner_id") == st.session_state.task_owner_filter]
    tasks_view = tasks_all
    if not tasks_view:
        st.info("タスクはまだありません")
    else:
        # 表示用にソート（完了は下、完了予定日昇順）
        def _sort_key(t):
            sort_done = 1 if t.get("status") == "完了" else 0
            try:
                due_dt = datetime.fromisoformat(t.get("due", t.get("deadline", str(date.today()))))
            except Exception:
                due_dt = datetime.now()
            return (sort_done, due_dt)

        tasks_sorted = sorted(tasks_view, key=_sort_key)

        # ヘッダ
        h = st.columns(
            [0.05, 0.25, 0.12, 0.12, 0.12, 0.12, 0.10, 0.10, 0.06],
            gap="small",
            vertical_alignment="center",
        )
        h[0].markdown("** **")
        h[1].markdown("**タスク名**")
        h[2].markdown("**着手状況**")
        h[3].markdown("**開始予定日**")
        h[4].markdown("**完了予定日**")
        h[5].markdown("**締切日**")
        h[6].markdown("**予定工数**")
        h[7].markdown("**実働工数**")
        h[8].markdown("**削除**")

        # レコード
        for t in tasks_sorted:
            tid = t["task_id"]
            est, act = calc_task_hours(tid)
            is_open = st.session_state.task_open.get(tid, False)

            def _toggle_open(task_id=tid):
                st.session_state.task_open[task_id] = not st.session_state.task_open.get(task_id, False)

            row = st.columns(
                [0.05, 0.25, 0.12, 0.12, 0.12, 0.12, 0.10, 0.10, 0.06],
                gap="small",
                vertical_alignment="center",
            )

            # トグル
            row[0].button("▼" if is_open else "▶", key=f"tg_{tid}", type="tertiary", on_click=_toggle_open)
             # タスク名クリック -> 編集
            def _toggle_task_edit(task_id=tid):
                st.session_state.edit_task_id = None if st.session_state.edit_task_id == task_id else task_id

            row[1].button(t.get("title", ""), key=f"tasklink_{tid}", type="tertiary", use_container_width=True, on_click=_toggle_task_edit)
            # 着手状況
            row[2].write(t.get("status", "未開始"))
            # 日付群
            row[3].write(t.get("start", ""))
            row[4].write(t.get("due", ""))
            row[5].write(t.get("deadline", ""))
            # 工数
            row[6].write(est)
            row[7].write(act)
            # 削除
            if row[8].button("🗑️", key=f"del_task_{tid}", type="tertiary", help="タスクと関連プロセスを削除"):
                delete_task_and_children(tid)
                st.success("削除しました（関連プロセスも削除）")
                st.rerun()
            
            # --- タスク編集フォーム ---
            if st.session_state.edit_task_id == tid:
                init_start = pd.to_datetime(t.get("start", str(date.today()))).date()
                init_due = pd.to_datetime(t.get("due", str(date.today()))).date()
                init_deadline = pd.to_datetime(t.get("deadline", str(init_due))).date()

                with st.form(f"form_edit_task_{tid}"):
                    e_title = st.text_input("タスク名（必須）", value=t.get("title", ""))
                    e_start = st.date_input("開始予定日", value=init_start)
                    e_due = st.date_input("完了予定日", value=init_due)
                    e_deadline = st.date_input("締切日", value=init_deadline)
                    b1, b2 = st.columns([0.2, 0.8], vertical_alignment="center")
                    save_btn = b1.form_submit_button("保存")
                    cancel_btn = b2.form_submit_button("キャンセル")

                    if cancel_btn:
                        st.session_state.edit_task_id = None
                        st.rerun()

                    if save_btn:
                        if not e_title.strip():
                            st.error("タスク名は必須です")
                        else:
                            update_task(tid, e_title, e_start, e_due, e_deadline)
                            st.session_state.edit_task_id = None
                            st.success("タスクを更新しました")
                            st.rerun()

                st.divider()

            # -------------------------
            # トグル展開：プロセス
            # 要件②③：追加フォーム＋担当者＋一覧列
            # -------------------------
            if st.session_state.task_open.get(tid, False):
                st.markdown("##### プロセス")
                ensure_process_fields(tid)
                procs = [p for p in st.session_state.processes if p["task_id"] == tid]
                procs_sorted = sorted(procs, key=lambda x: (int(x.get("order", 0)), int(x["process_id"])))

                # ヘッダ：▲▼ / プロセス名 / カテゴリ / 担当者 / 見込 / 推進状況 / 実働 / 開始停止 / 完了 / 削除 / ＋
                ph = st.columns(
                    [0.04, 0.04, 0.20, 0.12, 0.12, 0.08, 0.10, 0.08, 0.10, 0.08, 0.06],
                    vertical_alignment="center",
                    gap="small",
                )
                ph[0].markdown("**▲**")
                ph[1].markdown("**▼**")
                ph[2].markdown("**プロセス名**")
                ph[3].markdown("**カテゴリ**")
                ph[4].markdown("**担当者**")
                ph[5].markdown("**見込(h)**")
                ph[6].markdown("**推進状況**")
                ph[7].markdown("**実働(h)**")
                ph[8].markdown("**開始/停止**")
                ph[9].markdown("**完了**")

                def _toggle_proc_add(task_id=tid):
                    st.session_state.proc_add_open[task_id] = not st.session_state.proc_add_open.get(task_id, False)

                ph[10].button("➕", key=f"proc_add_{tid}", type="tertiary", on_click=_toggle_proc_add, help="プロセス追加")

                # 一覧
                if not procs_sorted:
                    st.info("このタスクのプロセスはまだありません")
                else:
                    for idx, p in enumerate(procs_sorted):
                        pid = int(p["process_id"])
                        status = p.get("status", "未開始")
                        actual = round_q(float(p.get("actual", 0.0)))
                        estimate = float(p.get("estimate", 0.0))
                        assignee = member_by_id(p.get("assignee"))

                        pc = st.columns(
                            [0.04, 0.04, 0.20, 0.12, 0.12, 0.08, 0.10, 0.08, 0.10, 0.08, 0.06],
                            vertical_alignment="center",
                            gap="small",
                        )

                        # ▲▼
                        if pc[0].button("▲", key=f"up_{tid}_{pid}", type="tertiary", disabled=(idx == 0)):
                            move_process(tid, pid, -1)
                            st.rerun()

                        if pc[1].button("▼", key=f"down_{tid}_{pid}", type="tertiary", disabled=(idx == len(procs_sorted) - 1)):
                            move_process(tid, pid, +1)
                            st.rerun()

                        # プロセス名クリック -> 編集
                        def _toggle_proc_edit(task_id=tid, process_id=pid):
                            key = (task_id, process_id)
                            st.session_state.edit_process = None if st.session_state.edit_process == key else key

                        pc[2].button(p.get("title", ""), key=f"proclink_{tid}_{pid}", type="tertiary", use_container_width=True,
                                     on_click=_toggle_proc_edit)
                        
                        pc[3].write(p.get("category", ""))
                        pc[4].write(member_display(assignee) if assignee else "-")
                        pc[5].write(f"{estimate:.2f}")
                        pc[6].write(status)
                        pc[7].write(f"{actual:.2f}")

                        # 開始/停止
                        if status == "実行中":
                            if pc[8].button("⏸ 停止", key=f"pause_{tid}_{pid}", type="secondary"):
                                toggle_start_pause(tid, pid)
                                st.rerun()
                        else:
                            if pc[8].button("▶ 開始", key=f"start_{tid}_{pid}", type="primary", disabled=(status == "完了")):
                                toggle_start_pause(tid, pid)
                                st.rerun()

                        # 完了
                        if pc[9].button("✅", key=f"done_{tid}_{pid}", type="secondary", disabled=(status == "完了")):
                            complete_process(tid, pid)
                            st.rerun()

                        # 削除
                        if pc[10].button("🗑️", key=f"delp_{tid}_{pid}", type="tertiary"):
                            delete_process(tid, pid)
                            update_task_status(tid)
                            st.success("プロセスを削除しました")
                            st.rerun()
                        
                        # --- プロセス編集フォーム ---
                        if st.session_state.edit_process == (tid, pid):
                            members3 = active_members()
                            labels3 = [member_display(m) for m in members3]
                            ids3 = [m.get("member_id") for m in members3]

                            cur_assignee = p.get("assignee")
                            try:
                                aidx = ids3.index(cur_assignee) if cur_assignee in ids3 else (ids3.index(me_id) if me_id in ids3 else 0)
                            except Exception:
                                aidx = 0

                            with st.form(f"form_edit_proc_{tid}_{pid}"):
                                e_title = st.text_input("プロセス名（必須）", value=p.get("title", ""))
                                e_cat = st.selectbox("カテゴリ", CATEGORIES, index=CATEGORIES.index(p.get("category")) if p.get("category") in CATEGORIES else 0)
                                if ids3:
                                    who2 = st.selectbox("担当者", labels3, index=aidx)
                                    e_assignee = ids3[labels3.index(who2)]
                                else:
                                    st.info("担当者を選ぶにはメンバーを登録してください")
                                    e_assignee = None

                                e_est = st.selectbox("見込み工数(h)", ESTIMATE_OPTIONS, index=ESTIMATE_OPTIONS.index(float(p.get("estimate", 0.5))) if float(p.get("estimate", 0.5)) in ESTIMATE_OPTIONS else 1)

                                b1, b2 = st.columns([0.2, 0.8], vertical_alignment="center")
                                save_btn = b1.form_submit_button("保存")
                                cancel_btn = b2.form_submit_button("キャンセル")

                                if cancel_btn:
                                    st.session_state.edit_process = None
                                    st.rerun()

                                if save_btn:
                                    if not e_title.strip():
                                        st.error("プロセス名は必須です")
                                    else:
                                        update_process(tid, pid, e_title, e_cat, e_assignee, float(e_est))
                                        st.session_state.edit_process = None
                                        st.success("プロセスを更新しました")
                                        st.rerun()

                st.divider()

                # 追加フォーム（トグル式）
                if st.session_state.proc_add_open.get(tid, False):
                    members2 = active_members()
                    assignee_labels = [member_display(m) for m in members2]
                    assignee_ids = [m["member_id"] for m in members2]

                    with st.form(f"form_add_proc_{tid}", clear_on_submit=True):
                        p_title = st.text_input("プロセス名（必須）", "")
                        p_cat = st.selectbox("カテゴリー", CATEGORIES, index=0)
                        if assignee_ids:
                            a_idx = 0
                            # 自分がいればデフォルト
                            if me_id in assignee_ids:
                                a_idx = assignee_ids.index(me_id)
                            p_assignee_label = st.selectbox("担当者", assignee_labels, index=a_idx)
                            p_assignee = assignee_ids[assignee_labels.index(p_assignee_label)]
                        else:
                            st.info("担当者を選ぶにはメンバーを登録してください")
                            p_assignee = None
                        p_est = st.selectbox("見込み工数", ESTIMATE_OPTIONS, index=1)

                        b1, b2 = st.columns([0.2, 0.8], vertical_alignment="center")
                        add_btn = b1.form_submit_button("追加")
                        cancel_btn = b2.form_submit_button("キャンセル")

                        if cancel_btn:
                            st.session_state.proc_add_open[tid] = False
                            st.rerun()

                        if add_btn:
                            if not p_title.strip():
                                st.error("プロセス名は必須です")
                            else:
                                add_process(tid, p_title.strip(), p_cat, p_assignee, float(p_est))
                                st.session_state.proc_add_open[tid] = False
                                st.success("プロセスを追加しました")
                                update_task_status(tid)
                                st.rerun()

                    st.divider()

# =========================================================
# 工数分析（機能追加）
# =========================================================
with tabs[1]:
    st.subheader("工数分析")

    if not st.session_state.processes:
        st.info("データがありません")
    else:
        # --- データ整形 ---
        dfp = pd.DataFrame(st.session_state.processes).copy()

        # 数値列の安全化（Excel由来のNaN/文字混入に強くする）
        for col in ["actual", "estimate", "task_id", "process_id", "assignee"]:
            if col in dfp.columns:
                dfp[col] = pd.to_numeric(dfp[col], errors="coerce")
        dfp["actual"] = dfp.get("actual", 0).fillna(0.0)
        dfp["estimate"] = dfp.get("estimate", 0).fillna(0.0)

        # タスク名を付与（プロセスのラベル用）
        task_map = {}
        if st.session_state.tasks:
            dftasks = pd.DataFrame(st.session_state.tasks).copy()
            if "task_id" in dftasks.columns and "title" in dftasks.columns:
                dftasks["task_id"] = pd.to_numeric(dftasks["task_id"], errors="coerce")
                task_map = {
                    int(tid): title for tid, title in zip(dftasks["task_id"].fillna(-1), dftasks["title"])
                    if pd.notna(tid)
                }

        def _task_title(tid):
            if pd.isna(tid):
                return "(不明タスク)"
            try:
                return task_map.get(int(tid), f"(不明タスクID:{int(tid)})")
            except Exception:
                return "(不明タスク)"

        dfp["task_title"] = dfp["task_id"].apply(_task_title)

        # 担当者名を付与（削除済/未割当/無効も分かるように）
        def _assignee_name(x):
            if x is None or pd.isna(x):
                return "未割当"
            try:
                mid = int(x)
            except Exception:
                return "未割当"

            m = member_by_id(mid)
            if m is None:
                return f"ID:{mid}(削除済)"
            name = member_display(m)
            if m.get("active") != "active":
                name = f"{name}(無効)"
            return name

        dfp["assignee_name"] = dfp["assignee"].apply(_assignee_name)

        # =========================================================
        # （既存）カテゴリ別見積工数（全プロセス）円グラフ
        # =========================================================
        fig0 = px.pie(
            dfp,
            names="category",
            values="estimate",
            title="カテゴリ別見積工数（全プロセス）"
        )
        st.plotly_chart(fig0, use_container_width=True)

        st.divider()

        # =========================================================
        # ① タスク選択 → プロセス別 実働割合（円グラフ）
        # =========================================================
        st.markdown("### ① タスク内：プロセス別 実働工数割合")

        if not st.session_state.tasks:
            st.info("タスクがありません（先にタスクを追加してください）")
        else:
            task_opts = [
                f'{t.get("title","(無題)")} (ID:{t.get("task_id")})'
                for t in st.session_state.tasks
            ]
            task_ids = [t.get("task_id") for t in st.session_state.tasks]

            sel_label = st.selectbox(
                "タスクを選択",
                task_opts,
                index=0,
                key="ana_task_select"
            )
            sel_tid = task_ids[task_opts.index(sel_label)]

            dft = dfp[dfp["task_id"].fillna(-1).astype(int) == int(sel_tid)].copy()

            if dft.empty or float(dft["actual"].sum()) <= 0:
                st.info("選択したタスクの実働データがありません（actual=0 またはプロセスなし）")
            else:
                fig1 = px.pie(
                    dft,
                    names="title",
                    values="actual",
                    title="プロセス別 実働工数割合（選択タスク）"
                )
                st.plotly_chart(fig1, use_container_width=True)

        st.divider()

        # =========================================================
        # ② プロセスごとの実働（棒）カテゴリで色分け、合計しない
        # =========================================================
        st.markdown("### ② プロセスごとの実働工数（カテゴリ色分け・合計なし）")

        dfp2 = dfp.copy()
        # プロセス名が被っても見分けられるように「タスク名 + 改行 + プロセス名」
        dfp2["process_label"] = dfp2.apply(
            lambda r: f'{r.get("task_title","")}\n{r.get("title","")}',
            axis=1
        )
        dfp2 = dfp2.sort_values("actual", ascending=False)

        fig2 = px.bar(
            dfp2,
            x="process_label",
            y="actual",
            color="category",
            title="プロセス別 実働工数（1プロセス=1本）",
            labels={"process_label": "プロセス（タスク/プロセス）", "actual": "実働(h)", "category": "カテゴリ"},
        )
        fig2.update_layout(xaxis_tickangle=-30)
        st.plotly_chart(fig2, use_container_width=True)

        st.divider()

        # =========================================================
        # ③ カテゴリ×担当者 実働（棒）＋平均表示 ＋右側に条件＆実行ボタン
        # =========================================================
        st.markdown("### ③ 担当者別 実働工数（カテゴリ指定）")

        left, right = st.columns([0.72, 0.28], vertical_alignment="top")

        with right:
            # カテゴリ候補（データにあるもの優先）
            cat_list = sorted([c for c in dfp["category"].dropna().unique().tolist()])
            if not cat_list:
                cat_list = CATEGORIES  # 念のため

            sel_cat = st.selectbox("カテゴリ", cat_list, key="ana_cat_sel")

            person_list = ["（全員）"] + sorted([p for p in dfp["assignee_name"].dropna().unique().tolist()])
            sel_person = st.selectbox("担当者", person_list, key="ana_person_sel")

            run = st.button("実行", key="ana_run")

            # 実行ボタンを押した時点の条件で固定（押してない初回は現選択を採用）
            if run or "ana_run_cat" not in st.session_state:
                st.session_state["ana_run_cat"] = sel_cat
                st.session_state["ana_run_person"] = sel_person

        cat = st.session_state.get("ana_run_cat", sel_cat)
        person = st.session_state.get("ana_run_person", sel_person)

        dff = dfp[dfp["category"] == cat].copy()
        if person != "（全員）":
            dff = dff[dff["assignee_name"] == person]

        if dff.empty or float(dff["actual"].sum()) <= 0:
            left.info("選択条件の実働データがありません")
        else:
            grp = (
                dff.groupby("assignee_name", as_index=False)["actual"]
                .sum()
                .sort_values("actual", ascending=False)
            )

            fig3 = px.bar(
                grp,
                x="assignee_name",
                y="actual",
                color="assignee_name",
                title=f"担当者別 実働工数（カテゴリ: {cat}）",
                labels={"assignee_name": "担当者", "actual": "実働(h)"},
            )
            fig3.update_layout(showlegend=False)
            left.plotly_chart(fig3, use_container_width=True)

            # 平均作業時間：対象（カテゴリ＆担当フィルタ後）の「1プロセスあたり平均実働」
            avg = float(dff["actual"].mean())
            left.caption(f"平均作業時間（1プロセスあたり）: {avg:.2f} h　※対象プロセス数={len(dff)}")

# =========================================================
# メンバー編集（既存のまま）
# =========================================================
with tabs[2]: 
        # st.subheader("メンバー編集")
    with st.form("add_member", clear_on_submit=True):
        name = st.text_input("メンバー名", "")
        submitted = st.form_submit_button("追加")
        if submitted:
            if not name.strip():
                st.error("メンバー名は必須です")
            else:
                mid = max([m["member_id"] for m in st.session_state.members], default=0) + 1
                st.session_state.members.append({
                    "member_id": mid,
                    "member_name": name.strip(),
                    "its_me": "-",      # "自分" or "-"
                    "active": "active", # "active" / "deactive"
                })
                save_db()
                st.success("メンバーを追加しました")
                st.rerun()

    st.divider()

    # # --- メンバー一覧（ヘッダー付き）---
    # members = active_members()
    # if not members:
    #     st.info("メンバーが未登録です。上のフォームから追加してください。")
    # else:
    #     # ヘッダー行
    #     h = st.columns([0.45, 0.20, 0.15, 0.20], vertical_alignment="center")
    #     h[0].markdown("**メンバー名**")
    #     h[1].markdown("**自分**")
    #     h[2].markdown("**状態**")
    #     h[3].markdown("**操作**")

    #     # 各行
    #     for m in members:
    #         c = st.columns([0.45, 0.20, 0.15, 0.20], vertical_alignment="center")
    #         c[0].write(m["member_name"])
    #         c[2].write("有効" if m.get("active") == "active" else "無効")

    #         # 「自分」トグル（自分は常に1人）
    #         if c[1].button("自分" if m.get("its_me") == "-" else "解除", key=f"me_{m['member_id']}"):
    #             for mm in st.session_state.members:
    #                 mm["its_me"] = "-"
    #             m["its_me"] = "自分"
    #             save_db()
    #             st.rerun()

    #         # 削除（論理削除：deactive）
    #         if c[3].button("削除", key=f"delm_{m['member_id']}"):
    #             m["active"] = "deactive"
    #             # 自分に設定されていた場合は解除
    #             if m.get("its_me") == "自分":
    #                 m["its_me"] = "-"
    #             save_db()
    #             st.rerun()

    # --- メンバー一覧（ヘッダー付き）---
    members = all_members()  # 有効/無効の両方を表示したい要件のため
    if not members:
        st.info("メンバーが未登録です。上のフォームから追加してください。")
    else:
        h = st.columns([0.45, 0.20, 0.15, 0.20], vertical_alignment="center")
        h[0].markdown("**メンバー名**")
        h[1].markdown("**自分orメンバー**")
        h[2].markdown("**状態**")
        h[3].markdown("**削除**")

        for m in members:
            mid = m["member_id"]
            c = st.columns([0.45, 0.20, 0.15, 0.20], vertical_alignment="center")

            c[0].write(m["member_name"])

            # 「自分」トグル（自分は常に1人）
            if c[1].button("メンバー" if m.get("its_me") == "-" else "自分", key=f"me_{mid}"):
                for mm in st.session_state.members:
                    mm["its_me"] = "-"
                m["its_me"] = "自分"
                save_db()
                st.rerun()

            # 状態プルダウン（有効/無効）
            status_labels = ["有効", "無効"]
            current_label = "有効" if m.get("active") == "active" else "無効"
            sel = c[2].selectbox(
                "状態",
                options=status_labels,
                index=status_labels.index(current_label),
                key=f"member_status_{mid}",
                label_visibility="collapsed",
            )
            new_active = "active" if sel == "有効" else "deactive"
            if m.get("active") != new_active:
                m["active"] = new_active
                # 無効化したら「自分」は解除（整合性）
                if new_active == "deactive" and m.get("its_me") == "自分":
                    m["its_me"] = "-"
                save_db()
                st.rerun()

            # 削除（物理削除）
            if c[3].button("🗑️", key=f"delm_{mid}"):
                delete_member(mid)
                st.success("メンバーを削除しました（担当/オーナー参照は解除済み）")
                st.rerun()