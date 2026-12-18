# MTG Downloader — 万智牌卡图下载与淘宝 Excel 生成程序

一个 Windows GUI 程序，从 mtgch.com 下载万智牌卡图、为闪卡添加美印/日印区分水印、并生成符合淘宝/1688 格式的 Excel 商品清单。

---

## 快速开始

```bash
python -m pip install -r requirements.txt
python main.py              # 启动 GUI
# 或打包成 exe:
python -m PyInstaller --clean --noconfirm main.spec
```

## 外部依赖

| API | 用途 |
|---|---|
| `mtgch.com/api/v1/set/{SET}/cards/` | 拉系列卡牌列表 |
| `mtgch.com/api/v1/card/{SET}/{NUM}/` | 单卡详情（JSON 里的 `zhs_language` 字段判断是否有**官方简中**版本） |
| `images.mtgch.com/...` | 卡图 CDN |

---

## 一、项目架构

全部逻辑集中在 `main.py` 一个文件里，共 41 个函数/方法。类结构如下：

```
MTGCardProcessor  (核心业务类，单文件)
├── 数据获取
│   ├── get_cards_data()            # 拉整系列卡牌列表（优先 mtgch，回退 scryfall）
│   ├── filter_cards_by_rarity()    # 按罕贵度过滤
│   ├── get_card_detail()           # 拉单卡详情（含 zhs_language 判断）
│   ├── get_card_names()            # 取中文名/英文名，双面牌只取正面
│   └── get_card_images()           # 取卡图 URL（仅当 zhs_language 非空才返回简中图）
│
├── 图片处理
│   ├── download_image()            # 下载图片
│   ├── process_image()             # 裁切/缩放
│   ├── add_watermark()             # 闪卡加水印（美印/日印版位置不同）
│   └── save_image()
│
├── 系列规则（★ 所有系列定制逻辑集中在这 6 个函数）
│   ├── get_style_info()            # 按系列+编号+闪/平返回样式名/样式/系列名
│   ├── _get_languages()            # 系列默认语言，支持 card_detail 动态过滤
│   ├── _distinguishes_foil_print() # 闪卡是否区分美印日印（可细化到编号级）
│   ├── _is_non_distinguish_foil_style()  # 强制不区分的闪卡样式名集合
│   ├── _get_foil_style_variants()  # 闪卡样式变体列表（当前仅 MH2 #381~441 返回 2 个）
│   └── get_finish_suffix()         # 判断卡是 nonfoil / foil / etch（走 finish 列表）
│
├── Excel 生成
│   ├── _get_sku_configs()          # 根据语言+美印日印区分+样式 生成 SKU 槽位列表
│   ├── _create_excel_record()      # 构建一行 Excel 记录（含标题/图片/SKU/自定义属性）
│   ├── process_card()              # 单卡完整流水线：拉详情 → 下载 → 构建 Excel 记录
│   ├── generate_excel()            # 写 Excel 文件（TRC 特例双文件导出）
│   └── _write_excel_file()
│
└── 辅助
    ├── _parse_collector_number()   # 从 "381z" / "5p" 中提取数字部分
    ├── _collector_number_from_record()
    ├── clean_filename()
    ├── run()                       # 入口：遍历每张卡 → process_card → generate_excel
    └── _excel_headers()

WatermarkApp  (GUI，tkinter，非核心业务)
```

---

## 二、核心流水线（单卡）

```
run()
  ├── get_cards_data()           # 拉系列所有卡
  ├── for each card:
  │     process_card()
  │       ├── get_card_detail()  # mtgch /api/v1/card/{SET}/{NUM}/
  │       ├── get_card_names()   # 中文名（双面牌 → 只取正面，" // " 分割）
  │       ├── get_card_images()  # 简中仅当 zhs_language 非空才返回
  │       ├── get_finish_suffix()→ "re"(平+闪) / "NFonly"(仅平) / "Fonly"(仅闪)
  │       ├── [系列特殊规则: process_card 内部按 set_code 改写 suffix]
  │       ├── download_image() × 简中平/闪 + 英文平/闪  (4 次，按需跳过)
  │       ├── add_watermark() × 闪卡图（美印/日印版本位置不同）
  │       └── 构建 Excel 记录:
  │             if suffix == '_re':
  │               平卡: _create_excel_record(is_foil=False)  → 1 行
  │               闪卡: for v in _get_foil_style_variants():
  │                       _create_excel_record(...)          → 1~N 行
  │             elif suffix == '_NFonly': 平卡 1 行
  │             elif suffix == '_Fonly':   闪卡 variants 展开
  └── generate_excel()
```

**关键设计**：
- Excel 记录**不按语言/美印日印拆分**——所有 SKU 槽位都塞在一行的「自定义属性值」字段里
- 闪卡水印分两份：美印版水印位置偏左，日印版偏右（由 `_distinguishes_foil_print` 控制是否生成两份）
- 同一张卡的平卡和闪卡各占一行，不管有几个样式变体

---

## 三、SKU 槽位规则

### 槽位编号

| 模式 | EN | JA | SC |
|---|---|---|---|
| **区分美印日印**（闪卡） | 1001 美印 / 1002 日印 | 1003 美印 / 1004 日印 | 1005 美印 / 1006 日印 |
| **不区分**（平卡 / PMH3 / M3C 大部分闪卡 / H2R / MH2 特定编号） | 1001 | 1002 | 1003 |

如果某卡没有官方简中版本，SC 槽位自动消失（`_get_languages` 动态过滤）。

### 自定义属性值格式

区分美印日印的闪卡：
```
1627207:-1001:MH3英文异画美印闪;1627207:-1002:MH3英文异画日印闪;1627207:-1003:MH3日文异画美印闪;...
```
不区分的闪卡/平卡：
```
1627207:-1001:PMH3英文闪;1627207:-1002:PMH3日文闪;1627207:-1003:PMH3简中闪;
```

语言标签（英文/日文/简中）和样式名之间**无空格**，闪卡后缀直接接样式。

---

## 四、宝贝标题格式

```
"【恺】万智牌" + 卡名 + 样式名 + "闪"(仅闪卡) + 编号 + 系列代号 + 系列名
```

每个 `+` 表示一个空格分隔。双面牌卡名只取正面。

| 场景 | 标题示例 |
|---|---|
| MH3 #123 闪卡 异画 区分美印 | `【恺】万智牌 闪电击 异画 闪 123 MH3 摩登新篇3` |
| MH3 #456 平卡 无样式 | `【恺】万智牌 闪电击 456 MH3 摩登新篇3` |
| MH2 #400 闪卡 老框 蚀刻 | `【恺】万智牌 卡名 老框 蚀刻 闪 400 MH2 摩登新篇2` |
| MH2 #400 闪卡 老框（另一条记录） | `【恺】万智牌 卡名 老框 闪 400 MH2 摩登新篇2` |
| 双面卡 MH3 #245 | `【恺】万智牌 马可夫家族的索霖 245 MH3 摩登新篇3` |

**注意**：标题格式已从旧版 `【恺】万智牌 MTG 卡名 样式 日印 闪` 简化。改动：去掉 `MTG`、去掉 `日印` 固定文字、`闪` 紧跟样式名之后。

---

## 五、系列规则总表

### 规则层次

每个系列可定义 4 种规则：

1. **语言** — `_get_languages(set_code, cn, card_detail)` 返回 `["EN","JA","SC"]` 的子集。默认 `EN+JA`。**动态**：如果 card_detail 的 `zhs_language` 非空，即使系列不在白名单也自动追加 SC；反之移除。
2. **美印日印区分** — `_distinguishes_foil_print(set_code, cn, is_foil)`。默认 `True`。可细化到编号级。
3. **样式** — `get_style_info(set_code, cn, is_foil)` 返回 `(样式名, 样式, 系列名)`。系列名不写默认值也行，最后 fallback 到空字符串。
4. **闪/平限制** — `process_card` 里按 set_code 把 `_re`（平+闪）改写为 `_Fonly`（仅闪）或 `_NFonly`（仅平）。
5. **闪卡多样式** — `_get_foil_style_variants(set_code, cn)` 返回变体列表。默认单元素。MH2 #381~441 闪卡返回 2 个（老框 + 老框蚀刻）。
6. **强制不区分的样式名** — `_is_non_distinguish_foil_style()`，任何系列只要样式名在这里就强制不区分美印日印。当前集合：`{"蚀刻", "异画 质感", "扩画", "肥包", "盒闪 老框", "编号 概念 异画"}`。

### 系列列表（按代码顺序）

| 系列代号 | 系列名 | 默认语言 | 美印日印区分 | 特殊规则 |
|---|---|---|---|---|
| **MSC** | 魔戒指挥官 | EN+JA | 区分 | — |
| **HOC** | 迎新霍比特人 | EN+JA | 区分 | #53~92 仅闪；#161~212 仅平 |
| **HOB** | 霍比特人 | EN+JA | 区分 | #199~213 异画场景连画；#249~284 仅闪 |
| **FRA** | 现实裂界 | EN+JA | 区分 | #291~461 多种异画/编号/和风/肥包 |
| **FRC** | 现实裂界 | EN+JA | 区分 | #3~103 仅平 |
| **TRK** | 星际迷航 | EN+JA | 区分 | #332~558 多种异画/潮涌/扩画；#482~558 仅闪；#1701~1706 仅闪 |
| **TRC** | 星际迷航指挥官 | EN+JA | 区分 | #5~8 仅闪；#9~130/132~201/212~417/418~577 仅平；**双 Excel 导出** |
| **SDS** | 星际迷航星历重现 | EN+JA | 区分 | #1~30 异画 |
| **MH3** | 摩登新篇3 | EN+JA+SC | 区分（但 6 种样式强制不区分） | #320~496 多种异画/老框/扩画/蚀刻等；#381z/382z/383z 仅闪；#468~496 仅闪 |
| **PMH3** | 摩登新篇3（促销） | **p后缀:EN, s后缀:EN+SC, 普通:EN+JA** | **不区分** | p后缀：带标赠卡（样式取决于平/闪）；s后缀：现开纪念（仅闪） |
| **MH2** | 摩登新篇2 | EN+JA+SC | **默认区分，#442~480/491/492 闪卡不区分** | 见下方详细表 |
| **M3C** | 摩登新篇3指挥官 | EN+JA+SC | **不区分（但 #9~16 闪卡区分）** | 见下方详细表 |
| **H2R** | 摩登新篇2复古框重印 | EN+JA+SC | **不区分** | #1~16 老框；其余空样式 |

### MH2 详细规则

| 编号 | 平卡样式名 | 闪卡样式名 | 美印日印区分 | 闪/平限制 |
|---|---|---|---|---|
| #304~326 | 异画 | 异画 | 区分 | 平+闪 |
| #327~380 | 素描 | 素描 | 区分 | 平+闪 |
| #381~441 | 老框 | **老框 + 老框 蚀刻（双记录）** | 老框区分 / 老框蚀刻不区分 | 平+闪 |
| #442~480 | 扩画 | 扩画 | **不区分** | 平+闪 |
| #491 | — | 老框 盒闪 | **不区分** | **仅闪** |
| #492 | — | 肥包 赠卡 | **不区分** | **仅闪** |
| 其他 | 空 | 空 | 区分 | 平+闪 |

### M3C 详细规则

| 编号 | 平卡样式名 | 闪卡样式名 | 美印日印区分 | 闪/平限制 |
|---|---|---|---|---|
| #9~16 | 异画 | 异画 | **闪卡区分，平卡不区分** | 平+闪 |
| #17~24 | — | 蚀刻 | 不区分 | **仅闪** |
| #25~83 | 扩画 | 见下方拆分 | 不区分 | 平+闪 |
| #84~91 | 空 | 空 | 不区分 | 平+闪（用户未指定样式） |
| #92~135 | 空 | — | — | **仅平** |
| #136~143 | — | 涟漪 | 不区分 | **仅闪** |
| #144~147 | — | 厚卡 | 不区分 | **仅闪** |
| #148~151 | — | 涟漪 厚卡 | 不区分 | **仅闪** |
| #152~411 | 空 | 涟漪 | 不区分 | — |
| 其他 | 空 | 空 | 不区分 | — |

**M3C #25~83 闪卡再拆分**：
- **扩画 涟漪**：#25~31, 40~45, 47~50, 52, 54~56, 58~62, 64~83
- **单独涟漪**（无扩画）：#32~39, 46, 51, 53, 57, 63

---

## 六、语言动态过滤机制（重要）

### 判断"官方简中"的标准

mtgch `card_detail` JSON 里有 4 个简中相关字段：

| 字段 | 含义 |
|---|---|
| `zhs_image_uris` | 简中图片 URL（mtgch 给几乎所有卡都加了社区翻译图） |
| `zhs_language` | **仅官方出版过简中的卡才有非空值**（如 `"Chinese Simplified"`） |
| `zhs_image` | 图片来源标识：`"官方"` / `"TrentTouch"` / `"Mio澪"` / `"风云集"` 等社区名 |
| `image_uris` / `lang` | 英文默认图 |

**规则**：
1. `zhs_language` 非空 + `zhs_image_uris` 存在 → 有官方简中版本 → 下载简中图、生成简中 SKU 槽位
2. 否则 → **不下载简中图、不生成简中 SKU 槽位**（即便 `zhs_image_uris` 存在也忽略）

### 双向动态生效

`_get_languages(set_code, cn, card_detail)` 的工作流程：

```
基础列表（系列默认）  ←  白名单机制（MH3/H2R/M3C/MH2/PMH3-s 有 SC）
        ↓
动态过滤（card_detail 存在时）
  ├── zhs_language 非空 → 若基础列表没有 SC，则追加 SC
  └── zhs_language 为空 → 若基础列表有 SC，则移除 SC
        ↓
返回最终语言列表
```

**影响范围**：
- `get_card_images()` —— 简中图 URL 是否返回
- `_get_sku_configs()` —— SKU 槽位列表（含不含 SC）
- 文件名里的 `_zh_` 后缀 —— 没简中图就不传

### 示例

| 系列 | 系列默认 | card_detail.zhs_language | 最终语言 |
|---|---|---|---|
| MH3 某卡 | EN+JA+SC | `None`（社区翻译图） | EN+JA |
| MH3 某卡 | EN+JA+SC | `"Chinese Simplified"` | EN+JA+SC |
| FRA（默认 EN+JA）某卡 | EN+JA | `"Chinese Simplified"` | EN+JA+SC（自动追加） |
| FRA 某卡 | EN+JA | `None` | EN+JA |
| PMH3-s（默认 EN+SC）某卡 | EN+SC | `None` | EN（SC 被移除） |
| PMH3-p（默认 EN）某卡 | EN | `"Chinese Simplified"` | EN（p 后缀硬编码 EN，不追加 SC） |

---

## 七、闪卡双样式展开机制

`_get_foil_style_variants(set_code, cn)` 返回 `[(style_name, style_type, series_name, distinguish_override), ...]`。

- 大部分系列返回单元素 `[(主样式, 主样式, series, None)]`，零侵入
- MH2 #381~441 返回两个：
  1. `("老框", "老框", "摩登新篇2", None)` —— 默认区分美印日印（MH2 默认 True）
  2. `("老框 蚀刻", "老框 蚀刻", "摩登新篇2", False)` —— 强制不区分

`process_card` 的 `suffix == '_re'` 和 `suffix == '_Fonly'` 段都遍历 variants，每个 variant 独立调 `_create_excel_record`，传入 `distinguish_override` 作为 `distinguish_foil_print` 参数，进而被 `_get_sku_configs` 用作最终判断。

**扩展方式**：如果未来有新系列同一张闪卡需要多种样式，只需在 `_get_foil_style_variants` 里加 elif 分支即可。

---

## 八、文件名规范

| 语言 | 平卡 | 闪卡 |
|---|---|---|
| 简中 | `{prefix}{base}_zh_{suffix}` | `{prefix}{base}_zh_{suffix}_闪` |
| 英文 | `{prefix}{base}_en_{suffix}` | `{prefix}{base}_en_{suffix}_闪` |

- `prefix` 通常是系列代号（如 `MH3`）
- `base` 通常是编号（如 `123`）
- `suffix` 取值：`re`（平+闪）、`NFonly`（仅平）、`Fonly`（仅闪）

---

## 九、图片字段到 Excel 的映射

`_create_excel_record(en_image_name, zh_image_name, ...)`：

| 字段 | 取值 |
|---|---|
| 主图 (`:1:0:`) | **en_image_name**（固定英文） |
| EN / JA 槽位图片 | **en_image_name** |
| SC 槽位图片 | **zh_image_name if zh_image_name else en_image_name**（自动回退） |

---

## 十、修改规则 Checklist

要给一个系列加规则，按以下顺序检查：

1. [ ] `get_style_info()` 里加 elif 分支（样式名 / 样式 / 系列名）
2. [ ] `_get_languages()` 里加 elif 分支（如果该系列有官方简中）
3. [ ] `_distinguishes_foil_print()` 里加 elif 分支（如果该系列或某编号不区分）
4. [ ] `_is_non_distinguish_foil_style()` 里加样式名（如果有强制不区分的闪卡样式）
5. [ ] `_get_foil_style_variants()` 里加 elif 分支（如果有同编号多样式闪卡）
6. [ ] `process_card` 里加 set_code 规则块（foil_only / nonfoil_only）
7. [ ] `python -m py_compile main.py` + 跑逻辑测试

---

## 十一、常见陷阱

| 陷阱 | 症状 | 解决 |
|---|---|---|
| **同一个编号的卡既返回平卡又返回闪卡，但样式名重复** | Excel 里两行标题除了"闪"字没区别 | 这是正常行为——一行平卡一行闪卡，由 SKU 槽位区分美印日印 |
| **pmh3 p/s 后缀卡在 `_parse_collector_number` 后丢了后缀** | 编号判断 `381z` 这种 z 后缀时出错 | `get_style_info` 和 `process_card` 都用原始 `collector_number` 字符串检查 `.endswith('z')` |
| **`zhs_language` 被忽略** | MH3 社区翻译图被当成官方简中下载 | 已修复：`get_card_images` 和 `_get_languages` 都检查 `zhs_language` 非空 |
| **`_distinguishes_foil_print` 签名扩展后调用方忘改** | 运行时 TypeError | 所有调用方（`_get_sku_configs` + `process_card`）已同步更新 |
| **`_is_non_distinguish_foil_style` 覆盖顺序错误** | MH3 "蚀刻" 闪卡标题仍有"日印" | 已修复：移到标题拼接之前 |
| **`_re` 按语言拆 Excel 行** | 同一编号出现 4 行（英平/英闪/简平/简闪） | 已修复：不再按语言拆行，语言区分由 SKU 槽位在单行内处理 |
