"""收尾：分节页码、奇偶页页眉、目录更新、对称页边距、清理多余分页。

这些是 apply/check 的预设语言里没有的版式项（分节、页眉文字、目录域、镜像边距），
所以单列一个 finish 步骤，在 apply + check 之后执行。配置写在预设的 finish 段里。
"""
from __future__ import annotations

import os
import re
import zipfile

from . import spec as S
from .apply import ALIGN, Log
from .extract import extract as _extract
from .office import frozen, wait_ready

FIELD_PAGE = 33              # wdFieldPage
SECTION_BREAK_NEXT_PAGE = 2  # wdSectionBreakNextPage
BORDER_BOTTOM = -3           # wdBorderBottom
LINE_SINGLE = 1              # wdLineStyleSingle
PAGE_STYLES = {"decimal": 0, "upperRoman": 1, "lowerRoman": 2, "upperLetter": 3, "lowerLetter": 4}
LINE_WIDTHS = {0.25: 2, 0.5: 4, 0.75: 6, 1.0: 8, 1.5: 12, 2.25: 18, 3.0: 24, 4.5: 36, 6.0: 48}


def _line_width(pt):
    d = float(pt or 0.5)
    best = min(LINE_WIDTHS, key=lambda x: abs(x - d))
    return LINE_WIDTHS[best]


def _fresh(doc):
    return {p["i"]: p for p in _extract(doc, light=True)}


def _match_paras(paras, spec):
    """按 match 条件找段落：role / contains / nth（该角色第几个，1 起）。返回段列表。"""
    role = spec.get("role")
    contains = spec.get("contains")
    cands = [p for p in paras if not p.get("deleted") and (not role or p["role"] == role)
             and (not contains or contains in p["text"])]
    cands.sort(key=lambda p: p["i"])
    nth = int(spec.get("nth", 0) or 0)
    if nth > 0:
        return cands[nth - 1:nth] if nth <= len(cands) else []
    return cands[:1]


def _pbb_roles(preset):
    out = set()
    for r in (preset.get("roles") or {}):
        fmt = S.role_format(preset, r)
        if fmt and fmt.get("page_break_before"):
            out.add(r)
    return out


def _collect_breaks(paras, fin, preset):
    """收集需要清掉分页符的空段号（分节起始段之前、以及带段前分页标题之前的连续空段）。"""
    by_i = {p["i"]: p for p in paras}
    starts = []
    for sec in fin.get("sections") or []:
        ps = _match_paras(paras, sec.get("match") or {})
        if ps:
            starts.append(ps[0]["i"])
    pbb = _pbb_roles(preset)
    # 所有带段前分页的标题都算目标（含 chapter）
    for p in paras:
        if not p.get("deleted") and p["role"] in pbb:
            starts.append(p["i"])
    clear = set()
    for i in sorted(set(starts)):
        j = i - 1
        while j >= 1:
            q = by_i.get(j)
            if not q or q.get("in_toc"):
                break
            if q.get("has_image"):
                break
            if q["role"] != "blank" and q["text"].strip() not in ("", "\x0c", "\x0b"):
                break
            if "\x0c" in (q["text"] or "") or "\x0b" in (q["text"] or ""):
                clear.add(j)
            j -= 1
    return clear


def _set_para_border(rng, pt):
    try:
        b = rng.ParagraphFormat.Borders(BORDER_BOTTOM)
        b.LineStyle = LINE_SINGLE
        b.LineWidth = _line_width(pt)
    except Exception:
        pass


def _fmt_header(h, cfg, warnings):
    try:
        r = h.Range
        f = r.Font
        f.NameFarEast = cfg.get("font_cn", "宋体")
        f.NameAscii = cfg.get("font_en", "Times New Roman")
        f.Size = S.size_pt(cfg.get("size", "小五"))
        f.Bold = bool(cfg.get("bold", False))
        f.Italic = False
        pf = r.ParagraphFormat
        pf.Alignment = ALIGN.get(cfg.get("align", "center"), 1)
        try:
            pf.SpaceBefore = 0
            pf.SpaceAfter = 0
        except Exception:
            pass
        if cfg.get("border_bottom_pt"):
            _set_para_border(r, cfg["border_bottom_pt"])
    except Exception as e:
        warnings.append(f"页眉格式设置失败：{e}")


def _set_footer(sec, cfg, warnings):
    for idx in (1, 3):
        try:
            ft = sec.Footers(idx)
            ft.LinkToPrevious = False
            ft.Range.Text = ""
            r = ft.Range.Paragraphs(ft.Range.Paragraphs.Count).Range
            r.SetRange(r.Start, r.Start)
            ft.Range.Fields.Add(r, FIELD_PAGE)
            rng = ft.Range
            f = rng.Font
            f.NameFarEast = cfg.get("font_cn", "宋体")
            f.NameAscii = cfg.get("font_en", "Times New Roman")
            f.Size = S.size_pt(cfg.get("size", "小五"))
            f.Bold = bool(cfg.get("bold", True))
            pf = rng.ParagraphFormat
            pf.Alignment = ALIGN.get(cfg.get("align", "center"), 1)
            try:
                pf.SpaceBefore = 0
                pf.SpaceAfter = 0
            except Exception:
                pass
        except Exception as e:
            warnings.append(f"页脚设置失败：{e}")


def _set_numbering(sec, style, start, warnings):
    code = PAGE_STYLES.get(style or "decimal", 0)
    for idx in (1, 3):
        try:
            pn = sec.Footers(idx).PageNumbers
            pn.NumberStyle = code
            if start is not None:
                pn.StartingNumber = int(start)
                pn.RestartNumberingAtSection = True
            else:
                pn.RestartNumberingAtSection = False
            try:
                pn.ShowFirstPageNumber = True
            except Exception:
                pass
        except Exception as e:
            warnings.append(f"页码设置失败：{e}")


def _set_toc_style(doc, level, st, warnings):
    for nm in (f"目录 {level}", f"TOC {level}", f"TOC{level}"):
        try:
            s = doc.Styles(nm)
            f = s.Font
            if st.get("font_cn"):
                f.NameFarEast = st["font_cn"]
            if st.get("font_en"):
                f.NameAscii = st["font_en"]
            if st.get("size") is not None:
                f.Size = S.size_pt(st["size"])
            if st.get("bold") is not None:
                f.Bold = bool(st["bold"])
            return nm
        except Exception:
            continue
    warnings.append(f"找不到目录 {level} 样式")
    return None


def run(doc, paras, preset, app=None, log=None):
    fin = preset.get("finish")
    if not fin:
        raise ValueError("预设里没有 finish 配置")
    warnings = []
    log = log or Log(app)
    wait_ready(app or doc.Application)
    if doc.Revisions.Count:
        raise RuntimeError("文档还有未接受的修订，请先接受/拒绝全部修订后再 finish")
    if doc.TrackRevisions:
        doc.TrackRevisions = False

    a = app or doc.Application
    result = {"cleared_page_breaks": [], "sections": [], "warnings": warnings}
    with frozen(a):
        # 1) 清掉紧挨分节/段前分页标题的手动分页符（避免多出空白页）
        clear = _collect_breaks(paras, fin, preset)
        if clear:
            fresh = _fresh(doc)
            for j in sorted(clear, reverse=True):
                q = fresh.get(j)
                if not q:
                    continue
                try:
                    r = doc.Range(q["start"], q["end"] - 1)
                    t = r.Text or ""
                    if "\x0c" in t or "\x0b" in t:
                        r.Text = t.replace("\x0c", "").replace("\x0b", " ")
                        result["cleared_page_breaks"].append(j)
                except Exception as e:
                    warnings.append(f"清分页符 段{j} 失败：{e}")

        # 2) 在指定位置插分节符（从后往前插，前面的位置不受影响）
        starts = []
        for sec_cfg in fin.get("sections") or []:
            ps = _match_paras(paras, sec_cfg.get("match") or {})
            if not ps:
                warnings.append(f"找不到分节起始段：{sec_cfg.get('match')}")
                continue
            starts.append((ps[0], sec_cfg))
        starts.sort(key=lambda x: x[0]["i"], reverse=True)
        for p, sec_cfg in starts:
            fresh = _fresh(doc)
            q = fresh.get(p["i"])
            if not q:
                warnings.append(f"分节起始段 {p['i']} 位置丢失")
                continue
            pos = q["start"]
            try:
                para = doc.Range(pos, pos).Paragraphs(1)
                para.Format.PageBreakBefore = False
                doc.Range(pos, pos).InsertBreak(SECTION_BREAK_NEXT_PAGE)
            except Exception as e:
                warnings.append(f"插分节符（段{p['i']}）失败：{e}")
        if doc.Sections.Count != 1 + len(starts):
            warnings.append(f"节数 {doc.Sections.Count}≠预期 {1 + len(starts)}")

        # 3) 重新定位每节，配置页眉 / 页脚 / 页码
        try:
            doc.PageSetup.OddAndEvenPagesHeaderFooter = True
        except Exception:
            for s in doc.Sections:
                try:
                    s.PageSetup.OddAndEvenPagesHeaderFooter = True
                except Exception:
                    pass
        # 先全部取消链接，再写内容（取消链接会复制上一节的页眉页脚）
        for si in range(2, doc.Sections.Count + 1):
            sec = doc.Sections(si)
            for idx in (1, 3):
                try:
                    sec.Headers(idx).LinkToPrevious = False
                except Exception:
                    pass
                try:
                    sec.Footers(idx).LinkToPrevious = False
                except Exception:
                    pass
        # 封面节（第 1 节）：清空页眉页脚
        try:
            cover = doc.Sections(1)
            for idx in (1, 2, 3):
                try:
                    cover.Headers(idx).Range.Text = ""
                except Exception:
                    pass
                try:
                    cover.Footers(idx).Range.Text = ""
                except Exception:
                    pass
        except Exception as e:
            warnings.append(f"封面节清理失败：{e}")

        # 按文档顺序的节配置（第 2 节起）
        sec_cfgs = [cfg for _, cfg in sorted(starts, key=lambda x: x[0]["i"])]
        hcfg = fin.get("header") or {}
        fcfg = fin.get("footer") or {}
        even_text = fin.get("header_even") or ""
        cur_style = "decimal"
        for k, sec_cfg in enumerate(sec_cfgs):
            si = k + 2
            if si > doc.Sections.Count:
                break
            sec = doc.Sections(si)
            # 匹配到的段文字：用于 $text
            m = _match_paras(paras, sec_cfg.get("match") or {})
            src_text = m[0]["text"].strip() if m else ""
            odd = sec_cfg.get("header_odd", "$text")
            if odd == "$text":
                odd = src_text
            # 页眉：奇数页
            try:
                h = sec.Headers(1)
                h.LinkToPrevious = False
                h.Range.Text = odd
                _fmt_header(h, hcfg, warnings)
                h_even = sec.Headers(3)
                h_even.LinkToPrevious = False
                h_even.Range.Text = even_text
                _fmt_header(h_even, hcfg, warnings)
            except Exception as e:
                warnings.append(f"第{si}节页眉设置失败：{e}")
            # 页脚：奇偶页都放页码
            _set_footer(sec, fcfg, warnings)
            # 页码格式与重新起始
            num = sec_cfg.get("numbering") or {}
            if num:
                cur_style = num.get("style", cur_style)
                start = num.get("start")
                _set_numbering(sec, cur_style, start, warnings)
            else:
                _set_numbering(sec, cur_style, None, warnings)
            result["sections"].append({"index": si, "start": src_text, "odd_header": odd})

        # 4) 对称页边距（正反面左右边距互换）
        if fin.get("mirror_margins"):
            try:
                doc.PageSetup.MirrorMargins = True
            except Exception as e:
                warnings.append(f"对称页边距设置失败：{e}")

        # 5) 更新目录域 + 目录样式
        toc_cfg = fin.get("toc") or {}
        if toc_cfg:
            if toc_cfg.get("update") and doc.TablesOfContents.Count:
                try:
                    doc.TablesOfContents(1).Update()
                    result["toc_updated"] = True
                except Exception as e:
                    warnings.append(f"目录更新失败：{e}")
            for lvl, st in (toc_cfg.get("styles") or {}).items():
                if _set_toc_style(doc, lvl, st or {}, warnings):
                    result.setdefault("toc_styles", []).append(str(lvl))

        # 6) 左右边距：镜像边距下 LeftMargin=内侧 RightMargin=外侧，保留 apply 设好的值
        result["sections_count"] = doc.Sections.Count
        try:
            doc.Repaginate()
            result["pages"] = doc.ComputeStatistics(2)
        except Exception:
            pass
    result["warnings"] = list(dict.fromkeys(warnings + log.warnings))
    return result


def patch_docx_grid(path, finish_cfg):
    """保存后改 docx 里的 docGrid：只指定行网格 + linePitch（磅）。WPS 的 COM 不支持 LinesPage。"""
    g = (finish_cfg or {}).get("grid") or {}
    pitch = g.get("line_pitch_pt")
    if not pitch:
        return False
    line_pitch = int(round(float(pitch) * 20))
    tmp = path + ".tmp-grid"
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                xml = data.decode("utf-8")

                def repl(m):
                    tag = m.group(0)
                    if "w:docGrid" not in tag:
                        return tag
                    if "w:linePitch" in tag:
                        tag = re.sub(r'w:linePitch="\d+"', f'w:linePitch="{line_pitch}"', tag)
                    else:
                        tag = tag[:-2] + f' w:linePitch="{line_pitch}"/>' if tag.endswith("/>") else tag
                    if "w:type" in tag:
                        tag = re.sub(r'w:type="[^"]*"', 'w:type="lines"', tag)
                    else:
                        tag = tag.replace("<w:docGrid", '<w:docGrid w:type="lines"', 1)
                    return tag

                xml = re.sub(r"<w:docGrid\b[^>]*/>", repl, xml)
                data = xml.encode("utf-8")
            zout.writestr(item, data)
    os.replace(tmp, path)
    return True
