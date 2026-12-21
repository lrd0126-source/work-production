# -*- coding: utf-8 -*-
"""
ERP(Edge) 자동화 도우미 - 창 크기와 상관없이 메뉴/체크박스/저장 버튼을 찾고 누르기

핵심 원칙
  1. 요소를 찾을 때 "화면에 보이는 것만" 조건을 쓰지 않는다 (숨김/화면 밖 요소도 찾는다).
  2. 누를 때는 좌표 클릭 대신 Invoke(링크 직접 실행)를 먼저 쓰고,
     안 되면 ScrollIntoView(그 위치까지 스크롤) 후 클릭한다.
  3. 체크박스는 id=CHK 가 전부 같으므로 "같은 줄 글자(S2, S7)"로 찾는다.

필요 패키지: pip install uiautomation
"""
import time
import ctypes
import uiautomation as auto

auto.SetGlobalSearchTimeout(2)


# ---------------------------------------------------------------- 창
def get_erp_window(title_part="에스엘전자 ERP", timeout=10):
    """ERP가 열린 Edge 창을 찾아 최대화하고 앞으로 가져온다."""
    win = auto.WindowControl(searchDepth=1, SubName=title_part, ClassName="Chrome_WidgetWin_1")
    if not win.Exists(timeout, 0.5):
        raise RuntimeError(f"'{title_part}' 창을 찾지 못했습니다. Edge에서 ERP를 먼저 열어주세요.")
    maximize(win)
    return win


def maximize(win):
    """창 최대화. uiautomation 방식이 안 되면 Win32 API로 한 번 더 시도."""
    try:
        win.SetActive()
        win.Maximize()
    except Exception:
        pass
    try:
        ctypes.windll.user32.ShowWindow(win.NativeWindowHandle, 3)  # 3 = SW_MAXIMIZE
    except Exception:
        pass
    time.sleep(0.5)


# ---------------------------------------------------------------- 찾기
def walk(root, max_depth=40):
    """root 아래 모든 요소를 숨김 여부와 상관없이 돌려준다."""
    for ctrl, _depth in auto.WalkControl(root, includeTop=False, maxDepth=max_depth):
        yield ctrl


def find(root, control_type, name=None, name_contains=None, timeout=8):
    """
    control_type 예: 'HyperlinkControl', 'CheckBoxControl', 'DataItemControl', 'DocumentControl'
    화면 밖(숨김)에 있어도 찾는다. 페이지가 늦게 뜰 수 있어 timeout 동안 반복해서 찾는다.
    """
    end = time.time() + timeout
    while True:
        for c in walk(root):
            if c.ControlTypeName != control_type:
                continue
            if name is not None and c.Name != name:
                continue
            if name_contains is not None and name_contains not in (c.Name or ""):
                continue
            return c
        if time.time() > end:
            return None
        time.sleep(0.5)


def find_document(root, doc_name, timeout=8):
    """프레임(Document)을 이름으로 찾는다. 예: 'leftmenu', 'Line_Plan_Left'"""
    return find(root, "DocumentControl", name=doc_name, timeout=timeout)


def link_href(ctrl):
    """하이퍼링크 주소(href). Edge는 Value 패턴으로 주소를 내준다."""
    for getter in ("GetValuePattern", "GetLegacyIAccessiblePattern"):
        try:
            v = getattr(ctrl, getter)().Value
            if v:
                return v
        except Exception:
            pass
    return ""


def find_link_by_href(root, href_part, timeout=8):
    """이름이 불안정한 링크(예: 이미지 버튼)를 주소 일부로 찾는다."""
    end = time.time() + timeout
    while True:
        for c in walk(root):
            if c.ControlTypeName == "HyperlinkControl" and href_part in link_href(c):
                return c
        if time.time() > end:
            return None
        time.sleep(0.5)


# ---------------------------------------------------------------- 누르기
def press(ctrl, wait=1.0):
    """
    1순위 Invoke(화면 밖이어도 동작), 2순위 스크롤 후 클릭.
    성공하면 True.
    """
    if ctrl is None:
        return False
    try:
        pat = ctrl.GetInvokePattern()
        if pat:
            pat.Invoke()
            time.sleep(wait)
            return True
    except Exception:
        pass
    try:
        sp = ctrl.GetScrollItemPattern()
        if sp:
            sp.ScrollIntoView()
            time.sleep(0.3)
    except Exception:
        pass
    try:
        ctrl.Click(simulateMove=False)
        time.sleep(wait)
        return True
    except Exception:
        return False


def open_menu(win, menu_name, timeout=8):
    """왼쪽 메뉴 항목을 이름으로 찾아 연다. 메뉴가 접혀 있으면 펼친 뒤 다시 찾는다."""
    link = find(win, "HyperlinkControl", name=menu_name, timeout=timeout)
    if link is None:
        arrow = None  # 왼쪽 메뉴 펼치기 버튼 (id=arrowbutton)
        for c in walk(win):
            if c.ControlTypeName == "GroupControl" and c.AutomationId == "arrowbutton":
                arrow = c
                break
        press(arrow)
        link = find(win, "HyperlinkControl", name=menu_name, timeout=timeout)
    if not press(link):
        raise RuntimeError(f"ERP 메뉴 '{menu_name}'을(를) 찾거나 누르지 못했습니다.")


# ---------------------------------------------------------------- 체크박스
def row_checkbox(root, row_text, timeout=8):
    """같은 줄 글자가 row_text(예: 'S2')인 줄의 체크박스. id=CHK 중복 문제 해결용."""
    cell = find(root, "DataItemControl", name=row_text, timeout=timeout)
    if cell is None:
        return None
    row = cell.GetParentControl()
    for c in walk(row, max_depth=4):
        if c.ControlTypeName == "CheckBoxControl":
            return c
    return None


def set_checked(cb, checked=True):
    """체크 상태를 원하는 값으로 맞춘다 (이미 맞으면 그대로)."""
    if cb is None:
        return False
    try:
        tp = cb.GetTogglePattern()
        is_on = tp.ToggleState == auto.ToggleState.On
        if is_on != checked:
            try:
                sp = cb.GetScrollItemPattern()
                if sp:
                    sp.ScrollIntoView()
            except Exception:
                pass
            tp.Toggle()
            time.sleep(0.2)
        return True
    except Exception:
        return press(cb, wait=0.2)


def only_check(root, keep_rows, all_rows_doc=None):
    """keep_rows(예: ['S2','S7'])만 체크하고 나머지는 해제."""
    scope = all_rows_doc or root
    for c in walk(scope):
        if c.ControlTypeName == "CheckBoxControl":
            row = c.GetParentControl().GetParentControl()
            texts = [x.Name for x in walk(row, max_depth=3) if x.ControlTypeName == "DataItemControl"]
            set_checked(c, any(t in keep_rows for t in texts))


# ---------------------------------------------------------------- 사용 예
if __name__ == "__main__":
    win = get_erp_window()
    press(find(win, "HyperlinkControl", name="PRODUCTION"))
    open_menu(win, "라인별생산계획(NEW)")

    # S2, S7만 체크
    only_check(win, ["S2", "S7"])

    # 저장 버튼: 이름 대신 주소 일부로 찾기 (실제 주소는 화면 구조 기록에서 확인 후 바꾸세요)
    save = find_link_by_href(win, "Excel")
    press(save)
