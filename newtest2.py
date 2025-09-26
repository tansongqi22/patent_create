import win32com.client

def duplicate_connect_and_label(spacing=3, copies=2, include_empty_textboxes=False):
    """
    先复制矩形 → 添加箭头连接 → 最后修改文本为 S1, S2, ...
    
    spacing: 复制时，每份向下移动的英寸间距
    copies: 每个原始形状复制的份数（不包含原形状本身）
    include_empty_textboxes: 是否对空文本形状也编号
    """
    visio = win32com.client.Dispatch("Visio.Application")
    page = visio.ActivePage
    if not page:
        print("请先打开一个页面。")
        return

    # 记录原始 shape ID（避免处理新复制出来的 shape）
    orig_shape_ids = [shp.ID for shp in page.Shapes]

    # ----------- 1. 复制 ----------
    for sid in orig_shape_ids:
        shp = page.Shapes.ItemFromID(sid)
        orig_pin_x = shp.CellsU("PinX").ResultIU
        orig_pin_y = shp.CellsU("PinY").ResultIU
        for j in range(1, copies + 1):
            new_shp = shp.Duplicate()
            new_shp.CellsU("PinX").ResultIU = orig_pin_x
            new_shp.CellsU("PinY").ResultIU = orig_pin_y - j * spacing

    # ----------- 2. 画箭头 ----------
    rects = []
    for shp in page.Shapes:
        if "Rectangle" in shp.NameU or "矩形" in shp.Name:
            rects.append(shp)

    if len(rects) >= 2:
        rects.sort(key=lambda s: s.CellsU("PinY").ResultIU, reverse=True)
        for i in range(len(rects) - 1):
            shp1 = rects[i]
            shp2 = rects[i + 1]
            beginX = shp1.CellsU("PinX").ResultIU
            beginY = shp1.CellsU("PinY").ResultIU - shp1.CellsU("Height").ResultIU / 2
            endX = shp2.CellsU("PinX").ResultIU
            endY = shp2.CellsU("PinY").ResultIU + shp2.CellsU("Height").ResultIU / 2
            conn = page.DrawLine(beginX, beginY, endX, endY)
            conn.CellsU("EndArrow").FormulaU = "13"

    # ----------- 3. 改文本 ----------
    counter = 1
    for shp in page.Shapes:
        try:
            text = shp.Text
            if not isinstance(text, str):
                text = str(text)
        except Exception:
            text = ""

        if include_empty_textboxes or text.strip() != "":
            try:
                shp.Text = f"S{counter}"
                counter += 1
            except Exception as e:
                print(f"无法写入文本到形状 ID {getattr(shp, 'ID', 'unknown')}: {e}")

    print("完成：复制+箭头+文本修改(S1,S2,...) 已完成。")


if __name__ == "__main__":
    duplicate_connect_and_label(spacing=3, copies=2, include_empty_textboxes=False)
