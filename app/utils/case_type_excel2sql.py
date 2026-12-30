"""
案件类型 Excel -> SQL 转换脚本

输入
    1. 卷宗目录 Excel（如 民事.xls）：每个 sheet = 一个案件审级小类，单列文本
           row0        材料信息N份/0页  —— 元信息，忽略
           row1        案件类型名称（如「第三人撤销之诉案件」）
           row2        正卷            —— 分节标记
           row3        正卷分册        —— 子分节标记，跳过
           row4..n     正卷目录项      —— 依次 sort=1,2,3...
           ...         副卷 / 副卷分册 —— 同上，volume_type=2
           ...         无需归档/无需归档分册 —— 线上 volume_type 仅 1=正卷、2=副卷，整段跳过
    2. 案件类型代码目录（如 案件类型代码及当事人）
           民事案件.json        三方案件类型树，取 案件类型名称 -> dm
           民事案件/<dm>.json   该案件类型的诉讼地位清单，取 data[].mc

输出
    `案件类型-<案件类型名称>.sql`，目标表（字段顺序即线上建表顺序）：
        t_case_type            (16 列)
        t_volume_folder        (12 列，volume_type 1=正卷 2=副卷)
        t_case_party_position  (9 列，case_lx=我方 code，national_code=三方 dm，positions=jsonb)

案件类型 code 分配优先级
    1. --code-map 指定映射（sheet 名或案件类型名 -> {code, short_name, sort}）
    2. 内置 KNOWN_CASE_TYPES（线上 t_case_type item_id=2700 民事分支已存在的类型）
       —— 仅用于复用已有 code/short_name/sort；已存在的类型同样按 Excel 覆盖（先删后插），
       如需保留某些类型不动，用 --skip-codes 指定
    3. 其余按 sheet 顺序从 --start-code / --start-sort 依次递增

用法
    python app/utils/case_type_excel2sql.py \
        --excel "C:/Users/39522/Downloads/民事.xls" \
        --party-base "C:/Users/39522/Downloads/案件类型代码及当事人/案件类型代码及当事人" \
        --out-dir "C:/Users/39522/Downloads/案件类型SQL"

    python app/utils/case_type_excel2sql.py \
         --excel "…/非诉保全审查案件.xls" \
         --party-json "…/非诉保全审查案件.json" --party-dir "…/非诉保全审查案件" \
         --item-id 3100 --parent-id 31003101 --cause-item-id 19000 \
         --start-code 3103 --start-sort 2 \
         --code-map "…/_code_map_非诉保全.json" --out-dir "…/非诉保全审查案件SQL20261109"
"""

import argparse
import json
import os
import re
import sys
import time
from dataclasses import dataclass, field
from typing import Dict, List, Optional

import pandas as pd

# 分节标记 -> t_volume_folder.volume_type；None 表示该段整体跳过（库里只有正卷/副卷两类）
SECTION_HEADERS: Dict[str, Optional[int]] = {
    "正卷": 1,
    "副卷": 2,
    "无需归档": None,
}
# 子分节标记（正卷分册 / 副卷分册 / 无需归档分册），不生成目录项
SUB_SECTION_SUFFIX = "分册"

# 线上 t_case_type（item_id=2700 民事分支）已存在的案件类型快照：name -> (code, short_name, sort)
KNOWN_CASE_TYPES: Dict[str, tuple] = {
    "民事一审案件": ("2702", "民初", 1),
    "民事二审案件": ("2703", "民终", 2),
    "民事申请再审审查案件": ("2704", "民申", 3),
    "民事再审案件": ("2705", "民再", 4),
    "民事依职权再审审查案件": ("2706", "民监", 5),
    "撤销仲裁裁决案件": ("2707", "民特", 6),
    "行为能力认定案件": ("2708", "民特", 7),
    "调解协议司法确认案件": ("2709", "民特", 8),
    "第三人撤销之诉案件": ("2710", "民撤", 9),
}
# 默认不跳过任何案件类型：以 Excel 为准全量覆盖（已存在的类型也是先删后插）
# 如需保留线上已有配置不动，用 --skip-codes 指定
DEFAULT_SKIP_CODES: tuple = ()

# 三方案件类型名称与 Excel/我方口径不一致时的别名：Excel 名称 -> 三方 ajmc
DEFAULT_PARTY_ALIASES: Dict[str, str] = {
    "认定财产无主案件": "财产无主认定案件",
    "宣告失踪、宣告死亡案件": "宣告失踪、死亡案件",
}
# 诉讼地位清单里属于「分类标签」而非诉讼地位的条目（如「原审（一审或二审）诉讼地位」）
PARTY_PLACEHOLDER_KEYWORDS = ("诉讼地位",)


@dataclass
class CaseTypeSheet:
    """解析结果：一个 sheet = 一个案件审级小类。"""

    sheet_name: str
    name: str                                  # 案件类型名称
    short_name: Optional[str]                  # 简称（sheet 名括号前的部分）
    folders: Dict[int, List[str]] = field(default_factory=dict)  # volume_type -> 目录项
    code: str = ""
    sort: int = 0
    meta: str = ""
    item_id: str = "2700"
    parent_id: str = ""                        # t_case_type.parent_id（有二级分组时指向二级节点 id）
    dm: Optional[str] = None                   # 三方案件类型代码（t_case_party_position.national_code）
    positions: List[dict] = field(default_factory=list)
    skipped: List[str] = field(default_factory=list)  # 诉讼地位里被过滤掉的条目

    @property
    def case_type_id(self) -> str:
        return self.item_id + self.code


class SnowflakeId:
    """简易雪花 ID：毫秒时间戳 << 22 | worker << 12 | 序列，产出 19 位 bigint，供 t_volume_folder.id 使用。"""

    EPOCH = 1609430400000  # 2021-01-01 00:00:00 +08:00
    SEQUENCE_BITS = 12
    WORKER_BITS = 10

    def __init__(self, worker_id: int = 1):
        if not 0 <= worker_id < (1 << self.WORKER_BITS):
            raise ValueError("worker_id 超出范围")
        self.worker_id = worker_id
        self.sequence = 0
        self.last_millis = -1

    def next_id(self) -> int:
        millis = int(time.time() * 1000)
        if millis == self.last_millis:
            self.sequence = (self.sequence + 1) & ((1 << self.SEQUENCE_BITS) - 1)
            if self.sequence == 0:  # 同一毫秒内序列用尽，等到下一毫秒
                while millis <= self.last_millis:
                    millis = int(time.time() * 1000)
        else:
            self.sequence = 0
        self.last_millis = millis
        delta = millis - self.EPOCH
        return (delta << (self.SEQUENCE_BITS + self.WORKER_BITS)) \
            | (self.worker_id << self.SEQUENCE_BITS) \
            | self.sequence


class CaseTypeExcel2Sql:
    """案件类型 Excel + 三方诉讼地位 JSON -> t_case_type / t_volume_folder / t_case_party_position SQL。"""

    def __init__(
            self,
            excel_path: str,
            out_dir: Optional[str] = None,
            party_base: Optional[str] = None,
            party_json: Optional[str] = None,
            party_dir: Optional[str] = None,
            merge: bool = False,
            merge_file_name: str = "案件类型-全部.sql",
            start_code: int = 2711,
            start_sort: int = 10,
            parent_id: str = "27002701",
            item_id: str = "2700",
            cause_item_id: str = "19000",
            operator: str = "1991808773135454209",
            with_party_position: bool = True,
            group_map: Optional[Dict[str, dict]] = None,
            party_aliases: Optional[Dict[str, str]] = None,
            party_exclude: Optional[List[str]] = None,
            purge_soft_deleted: bool = True,
            code_map: Optional[Dict[str, dict]] = None,
            name_map: Optional[Dict[str, str]] = None,
            name_from_three_party: bool = False,
            skip_codes: Optional[List[str]] = None,
            id_base: Optional[int] = None,
            worker_id: int = 1,
    ):
        self.excel_path = excel_path
        self.out_dir = out_dir or os.path.dirname(os.path.abspath(excel_path))
        self.party_base = party_base
        self.party_json = party_json or (os.path.join(party_base, "民事案件.json") if party_base else None)
        self.party_dir = party_dir or (os.path.join(party_base, "民事案件") if party_base else None)
        self.merge = merge
        self.merge_file_name = merge_file_name
        self.start_code = start_code
        self.start_sort = start_sort
        self.parent_id = parent_id
        self.item_id = item_id
        self.cause_item_id = cause_item_id
        self.operator = operator
        self.with_party_position = with_party_position
        # 二级分组节点配置：分组名 -> {code, sort, short_name?}；分组节点挂在 parent_id 下
        self.group_map = group_map or {}
        self.party_aliases = {**DEFAULT_PARTY_ALIASES, **(party_aliases or {})}
        self.party_exclude = set(party_exclude or [])
        self.purge_soft_deleted = purge_soft_deleted
        self.code_map = code_map or {}
        self.name_map = name_map or {}
        self.name_from_three_party = name_from_three_party
        self.skip_codes = set(DEFAULT_SKIP_CODES if skip_codes is None else skip_codes)
        self.id_base = id_base
        self.id_generator = SnowflakeId(worker_id)
        self._party_index: Optional[Dict[str, str]] = None

    # ------------------------------------------------------------------ 主流程

    def deal_excel(self) -> List[CaseTypeSheet]:
        sheets = self._parse_sheets()
        self._assign_codes(sheets)
        self._attach_positions(sheets)
        self._apply_name_overrides(sheets)

        generated = [s for s in sheets if s.code not in self.skip_codes]
        skipped = [s for s in sheets if s.code in self.skip_codes]

        os.makedirs(self.out_dir, exist_ok=True)
        merged_blocks: List[str] = []
        group_blocks = [self._build_group_sql(name, spec) for name, spec in self.group_map.items()]
        if self.merge:
            purge_lines: List[str] = []
            if self.purge_soft_deleted:
                purge_lines.append("DELETE FROM t_case_type WHERE  had_deleted = 1;")
                purge_lines.append("DELETE FROM t_volume_folder WHERE had_deleted = 1;")
            if purge_lines:
                merged_blocks.append("\n".join(purge_lines))
            merged_blocks.extend(group_blocks)
        else:
            for name, spec in self.group_map.items():
                file_path = os.path.join(self.out_dir, f"案件类型-二级-{self._safe_name(name)}.sql")
                with open(file_path, "w", encoding="utf-8") as f:
                    f.write(self._build_group_sql(name, spec))
                print(f"已生成二级分组：{file_path}（code={spec['code']}）")
        for item in generated:
            sql = self._build_sql(item, include_purge=not self.merge)
            if self.merge:
                merged_blocks.append(sql)
            else:
                file_path = os.path.join(self.out_dir, f"案件类型-{self._safe_name(item.name)}.sql")
                with open(file_path, "w", encoding="utf-8") as f:
                    f.write(sql)
                print(f"已生成：{file_path}（正卷 {len(item.folders.get(1, []))} 项 / "
                      f"副卷 {len(item.folders.get(2, []))} 项 / 诉讼地位 {len(item.positions)} 项）")

        if self.merge and merged_blocks:
            file_path = os.path.join(self.out_dir, self.merge_file_name)
            with open(file_path, "w", encoding="utf-8") as f:
                f.write("BEGIN;\n\n" + "\n\n".join(merged_blocks) + "\n\nCOMMIT;\n")
            print(f"已生成合并文件：{file_path}（{len(generated)} 个案件类型）")

        self._dump_code_map(generated)
        self._print_summary(generated, skipped)
        return generated

    # ------------------------------------------------------------------ 解析 Excel

    def _parse_sheets(self) -> List[CaseTypeSheet]:
        workbook = pd.ExcelFile(self.excel_path)
        sheets: List[CaseTypeSheet] = []
        for sheet_name in workbook.sheet_names:
            frame = workbook.parse(sheet_name, header=None, dtype=str)
            rows = [self._first_cell_text(row) for row in frame.itertuples(index=False, name=None)]
            if len(rows) < 3:
                print(f"[跳过] sheet「{sheet_name}」行数不足：{len(rows)}")
                continue
            item = self._parse_rows(sheet_name, rows)
            if not item.name:
                print(f"[跳过] sheet「{sheet_name}」未解析到案件类型名称")
                continue
            sheets.append(item)
        return sheets

    def _parse_rows(self, sheet_name: str, rows: List[str]) -> CaseTypeSheet:
        short_name, inner_name = self._parse_sheet_name(sheet_name)
        item = CaseTypeSheet(
            sheet_name=sheet_name,
            name=rows[1] or inner_name,
            short_name=short_name,
            folders={1: [], 2: []},
            item_id=self.item_id,
            parent_id=self.parent_id,
            meta=rows[0],
        )
        current_volume_type: Optional[int] = None
        for text in rows[2:]:
            if not text:
                continue
            if text in SECTION_HEADERS:
                current_volume_type = SECTION_HEADERS[text]
                continue
            if text.endswith(SUB_SECTION_SUFFIX):
                continue  # 正卷分册 / 副卷分册 / 无需归档分册
            if current_volume_type is None:
                continue  # 「无需归档」段整体跳过
            item.folders[current_volume_type].append(text)
        return item

    # ------------------------------------------------------------------ code 分配

    def _assign_codes(self, sheets: List[CaseTypeSheet]) -> None:
        next_code = self.start_code
        next_sort = self.start_sort
        for item in sheets:
            override = self.code_map.get(item.sheet_name) or self.code_map.get(item.name)
            if override:
                item.code = str(override["code"])
                item.sort = int(override.get("sort", next_sort))
                item.short_name = override.get("short_name", item.short_name)
                if override.get("parent_code"):
                    item.parent_id = self.item_id + str(override["parent_code"])
                elif override.get("group"):
                    group_spec = self.group_map.get(override["group"])
                    if not group_spec:
                        raise KeyError(f"未知二级分组：{override['group']}")
                    item.parent_id = self.item_id + str(group_spec["code"])
                continue
            known = KNOWN_CASE_TYPES.get(item.name)
            if known:
                item.code, known_short_name, item.sort = known[0], known[1], known[2]
                item.short_name = item.short_name or known_short_name
                continue
            item.code = str(next_code)
            item.sort = next_sort
            next_code += 1
            next_sort += 1

    # ------------------------------------------------------------------ 诉讼地位

    def _load_party_index(self) -> Dict[str, str]:
        """三方案件类型树：案件类型名称 -> dm（含大类分组节点，取不到 dm 文件时会告警跳过）。"""
        if self._party_index is not None:
            return self._party_index
        index: Dict[str, str] = {}
        if not self.party_json or not os.path.exists(self.party_json):
            print(f"[告警] 未找到三方案件类型 JSON：{self.party_json}，诉讼地位段将不生成")
            self._party_index = index
            return index

        def walk(nodes: List[dict]) -> None:
            for node in nodes:
                name = node.get("ajmc")
                dm = node.get("dm", node.get("id"))
                if name and dm is not None:
                    index[name] = str(dm)
                walk(node.get("children") or [])

        with open(self.party_json, "r", encoding="utf-8") as f:
            payload = json.load(f)
        walk(payload.get("data") or [])
        self._party_index = index
        return index

    def _attach_positions(self, sheets: List[CaseTypeSheet]) -> None:
        if not self.with_party_position:
            return
        index = self._load_party_index()
        if not index:
            return
        for item in sheets:
            if item.code in self.skip_codes:
                continue
            lookup = self.party_aliases.get(item.name, item.name)
            dm = index.get(lookup) or index.get(item.name)
            if not dm:
                print(f"[告警] 案件类型「{item.name}」在三方案件类型树中未找到，跳过诉讼地位")
                continue
            positions = self._load_positions(item, dm)
            if positions is not None:
                item.dm = dm
                item.positions = positions

    def _load_positions(self, item: CaseTypeSheet, dm: str) -> Optional[List[dict]]:
        if not self.party_dir:
            return None
        path = os.path.join(self.party_dir, f"{dm}.json")
        if not os.path.exists(path):
            print(f"[告警] 案件类型「{item.name}」缺少诉讼地位文件：{path}，跳过诉讼地位")
            return None
        with open(path, "r", encoding="utf-8") as f:
            payload = json.load(f)

        positions: List[dict] = []
        for raw in payload.get("data") or []:
            name = (raw.get("mc") or "").strip()
            if not name:
                continue
            if any(keyword in name for keyword in PARTY_PLACEHOLDER_KEYWORDS):
                item.skipped.append(name)  # 「原审（一审或二审）诉讼地位」等分类标签
                continue
            if name in self.party_exclude:
                item.skipped.append(name)  # --party-exclude 指定的条目
                continue
            positions.append({"name": name, "sort": len(positions) + 1, "enabled": 1})
        if not positions:
            print(f"[告警] 案件类型「{item.name}」诉讼地位清单为空：{path}")
        return positions

    # ------------------------------------------------------------------ 名称校正

    def _apply_name_overrides(self, sheets: List[CaseTypeSheet]) -> None:
        """
        校正 t_case_type.name。该名称会透传给三方编目规则接口（case_type 字段），
        与三方 ajmc 不一致会导致接口查不到案件类型。
        """
        if not (self.name_map or self.name_from_three_party):
            return
        dm_to_ajmc = {dm: name for name, dm in self._load_party_index().items()}
        for item in sheets:
            ajmc = dm_to_ajmc.get(item.dm) if item.dm else None
            if item.name in self.name_map:
                print(f"[改名] 「{item.name}」→「{self.name_map[item.name]}」（--name-map）")
                item.name = self.name_map[item.name]
            elif self.name_from_three_party and ajmc and ajmc != item.name:
                print(f"[改名] 「{item.name}」→「{ajmc}」（对齐三方 ajmc，dm={item.dm}）")
                item.name = ajmc

    # ------------------------------------------------------------------ SQL 生成

    def _cause_item_id_literal(self) -> str:
        """cause_item_id 现为 varchar(16)[]，多个字典域用逗号分隔。"""
        values = [v.strip() for v in str(self.cause_item_id).split(",") if v.strip()]
        if not values:
            return "NULL"
        return "ARRAY[" + ", ".join(self._sql_str(v) for v in values) + "]"

    def _build_group_sql(self, name: str, spec: dict) -> str:
        code = str(spec["code"])
        lines: List[str] = []
        lines.append(f"-- 新增二级案件类型 {name}")
        lines.append(f"DELETE FROM t_case_type WHERE code = {self._sql_str(code)};")
        lines.append("INSERT INTO public.t_case_type ("
                     "id, parent_id, code, name, short_name, item_id, sort, enabled, remark, had_deleted, "
                     "created_time, updated_time, created_by, updated_by, has_default, cause_item_id, "
                     "standard_flag, element_material_names) VALUES ("
                     + ", ".join([
                         self._sql_str(self.item_id + code),
                         self._sql_str(self.parent_id),
                         self._sql_str(code),
                         self._sql_str(name),
                         self._sql_str(spec.get("short_name")),
                         self._sql_str(self.item_id),
                         str(int(spec.get("sort", 1))),
                         "1",
                         "NULL",
                         "0",
                         "now()",
                         "now()",
                         self._sql_str(self.operator),
                         self._sql_str(self.operator),
                         "1",
                         self._cause_item_id_literal(),
                         "0",
                         "NULL",
                     ]) + ");")
        lines.append("")
        return "\n".join(lines)

    def _build_sql(self, item: CaseTypeSheet, include_purge: bool = True) -> str:
        lines: List[str] = []
        lines.append(f"-- 新增案件类型 {item.name}")

        # t_case_type
        if include_purge and self.purge_soft_deleted:
            lines.append("DELETE FROM t_case_type WHERE  had_deleted = 1;")
        lines.append(f"DELETE FROM t_case_type WHERE code = {self._sql_str(item.code)};")
        lines.append("INSERT INTO public.t_case_type ("
                     "id, parent_id, code, name, short_name, item_id, sort, enabled, remark, had_deleted, "
                     "created_time, updated_time, created_by, updated_by, has_default, cause_item_id, "
                     "standard_flag, element_material_names) VALUES ("
                     + ", ".join([
                         self._sql_str(item.case_type_id),
                         self._sql_str(item.parent_id or self.parent_id),
                         self._sql_str(item.code),
                         self._sql_str(item.name),
                         self._sql_str(item.short_name),
                         self._sql_str(item.item_id),
                         str(item.sort),
                         "1",
                         "NULL",
                         "0",
                         "now()",
                         "now()",
                         self._sql_str(self.operator),
                         self._sql_str(self.operator),
                         "1",
                         self._cause_item_id_literal(),
                         "0",
                         "NULL",
                     ]) + ");")
        lines.append("")

        # t_volume_folder
        if include_purge and self.purge_soft_deleted:
            lines.append("DELETE FROM t_volume_folder WHERE had_deleted = 1;")
        lines.append(f"DELETE FROM t_volume_folder WHERE case_lx = {self._sql_str(item.code)};")
        for volume_type in (1, 2):
            for sort, folder_name in enumerate(item.folders.get(volume_type, []), start=1):
                lines.append("INSERT INTO public.t_volume_folder VALUES ("
                             + ", ".join([
                                 str(self._next_id()),
                                 self._sql_str(item.code),
                                 str(volume_type),
                                 self._sql_str(folder_name),
                                 str(sort),
                                 "1",
                                 "NULL",
                                 "0",
                                 "now()",
                                 "now()",
                                 self._sql_str(self.operator),
                                 self._sql_str(self.operator),
                             ]) + ");")
        lines.append("")

        # t_case_party_position（case_lx=我方 code，national_code=三方 dm）
        if self.with_party_position and item.dm and item.positions:
            positions_literal = json.dumps(item.positions, ensure_ascii=False)
            lines.append(f"-- 案件类型-诉讼地位（来源：{os.path.basename(self.party_json or '')} dm={item.dm} + "
                         f"{os.path.basename(self.party_dir or '')}/{item.dm}.json）")
            lines.append(f"DELETE FROM \"public\".\"t_case_party_position\" WHERE \"case_lx\" = {self._sql_str(item.code)};")
            lines.append("INSERT INTO \"public\".\"t_case_party_position\" "
                         "(\"case_lx\", \"national_code\", \"positions\", \"enabled\", \"remark\", "
                         "\"created_time\", \"updated_time\", \"created_by\", \"updated_by\") VALUES ("
                         + ", ".join([
                             self._sql_str(item.code),
                             self._sql_str(item.dm),
                             self._sql_str(positions_literal),
                             "1",
                             "NULL",
                             "now()",
                             "now()",
                             self._sql_str(self.operator),
                             self._sql_str(self.operator),
                         ]) + ");")
            lines.append("")

        return "\n".join(lines)

    # ------------------------------------------------------------------ 工具

    def _next_id(self) -> int:
        if self.id_base is not None:
            value = self.id_base
            self.id_base += 1
            return value
        return self.id_generator.next_id()

    @staticmethod
    def _first_cell_text(row) -> str:
        for cell in row:
            if cell is None or (isinstance(cell, float) and pd.isna(cell)):
                continue
            text = str(cell).strip()
            if text and text.lower() != "nan":
                return text
        return ""

    @staticmethod
    def _parse_sheet_name(sheet_name: str):
        """「民撤（第三人撤销之诉案件）」-> ("民撤", "第三人撤销之诉案件")。"""
        match = re.match(r"^\s*(?P<short>[^（(]+?)\s*[（(]\s*(?P<inner>[^）)]+?)\s*[）)]\s*$", sheet_name)
        if match:
            return match.group("short"), match.group("inner")
        return sheet_name.strip(), ""

    @staticmethod
    def _safe_name(name: str) -> str:
        return re.sub(r'[\\/:*?"<>|]', "_", name)

    @staticmethod
    def _sql_str(value: Optional[str]) -> str:
        if value is None:
            return "NULL"
        return "'" + str(value).replace("'", "''") + "'"

    def _dump_code_map(self, sheets: List[CaseTypeSheet]) -> None:
        """输出 sheet -> code/dm 映射，便于人工调整后用 --code-map 重跑。"""
        mapping = {
            item.sheet_name: {
                "code": item.code,
                "name": item.name,
                "short_name": item.short_name,
                "sort": item.sort,
                "parent_id": item.parent_id,
                "national_code": item.dm,
            }
            for item in sheets
        }
        file_path = os.path.join(self.out_dir, "_案件类型映射.json")
        with open(file_path, "w", encoding="utf-8") as f:
            json.dump(mapping, f, ensure_ascii=False, indent=2)
        print(f"案件类型映射：{file_path}")

    def _print_summary(self, generated: List[CaseTypeSheet], skipped: List[CaseTypeSheet]) -> None:
        print(f"\n生成 {len(generated)} 个案件类型（跳过已存在 {len(skipped)} 个）：")
        for item in generated:
            filtered = f"，过滤项：{item.skipped}" if item.skipped else ""
            print(f"  {item.code}  {item.name}（{item.short_name or '-'}，sort={item.sort}，"
                  f"dm={item.dm or '-'}）正卷 {len(item.folders.get(1, []))} / 副卷 {len(item.folders.get(2, []))} / "
                  f"诉讼地位 {len(item.positions)}{filtered}")
        for item in skipped:
            print(f"  [跳过] {item.code}  {item.name}（线上已存在，不动）")


def main():
    # Windows 控制台默认 GBK，统一按 UTF-8 输出，避免中文乱码
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass

    parser = argparse.ArgumentParser(description="案件类型 Excel 转 t_case_type / t_volume_folder / t_case_party_position SQL")
    parser.add_argument("--excel", required=True, help="卷宗目录 Excel（.xls/.xlsx）")
    parser.add_argument("--out-dir", default=None, help="SQL 输出目录，默认与 Excel 同目录")
    parser.add_argument("--party-base", default=None,
                        help="案件类型代码及当事人目录，内含 民事案件.json 与 民事案件/ 子目录")
    parser.add_argument("--party-json", default=None, help="三方案件类型树 JSON，默认 <party-base>/民事案件.json")
    parser.add_argument("--party-dir", default=None, help="诉讼地位 JSON 目录，默认 <party-base>/民事案件")
    parser.add_argument("--merge", action="store_true", help="合并成单个 SQL 文件，默认每个案件类型一个文件")
    parser.add_argument("--merge-file-name", default="案件类型-全部.sql", help="--merge 时的输出文件名")
    parser.add_argument("--start-code", type=int, default=2711, help="未知案件类型的起始 code，默认 2711")
    parser.add_argument("--start-sort", type=int, default=10, help="未知案件类型的起始 sort，默认 10")
    parser.add_argument("--parent-id", default="27002701", help="父级案件类型 id，默认 27002701（民事案件）")
    parser.add_argument("--item-id", default="2700", help="item_id，默认 2700（民事）")
    parser.add_argument("--cause-item-id", default="19000", help="cause_item_id，默认 19000")
    parser.add_argument("--operator", default="1991808773135454209", help="created_by/updated_by")
    parser.add_argument("--no-party-position", action="store_true", help="不生成 t_case_party_position 段")
    parser.add_argument("--skip-codes", default="",
                        help="不生成的案件类型 code，逗号分隔（默认空：以 Excel 为准全量覆盖）")
    parser.add_argument("--party-alias", default=None,
                        help="案件类型名称别名 JSON（Excel 名称 -> 三方 ajmc），如 {\"认定财产无主案件\": \"财产无主认定案件\"}")
    parser.add_argument("--party-exclude", default=None,
                        help="不导入的诉讼地位名称，逗号分隔（如 起诉人）")
    parser.add_argument("--no-purge-soft-deleted", action="store_true",
                        help="不生成 DELETE ... WHERE had_deleted = 1 的物理清理语句")
    parser.add_argument("--code-map", default=None, help="sheet/案件类型 -> {code, short_name, sort, parent_code/group} 映射 JSON")
    parser.add_argument("--group-map", default=None,
                        help="二级分组节点 JSON：分组名 -> {code, sort, short_name?}，生成挂在 parent-id 下的 t_case_type 行")
    parser.add_argument("--name-map", default=None, help="案件类型名称替换 JSON（Excel 名称 -> 入库名称）")
    parser.add_argument("--name-from-three-party", action="store_true",
                        help="t_case_type.name 改用三方 ajmc（名称会作为 case_type 透传给三方编目接口）")
    parser.add_argument("--id-base", type=int, default=None,
                        help="t_volume_folder.id 起始值（默认按雪花算法生成；指定后按 base+1 递增）")
    parser.add_argument("--worker-id", type=int, default=1, help="雪花算法 workerId，默认 1")
    args = parser.parse_args()

    def load_json(path):
        if not path:
            return {}
        with open(path, "r", encoding="utf-8") as fp:
            return json.load(fp)

    converter = CaseTypeExcel2Sql(
        excel_path=args.excel,
        out_dir=args.out_dir,
        party_base=args.party_base,
        party_json=args.party_json,
        party_dir=args.party_dir,
        merge=args.merge,
        merge_file_name=args.merge_file_name,
        start_code=args.start_code,
        start_sort=args.start_sort,
        parent_id=args.parent_id,
        item_id=args.item_id,
        cause_item_id=args.cause_item_id,
        operator=args.operator,
        with_party_position=not args.no_party_position,
        group_map=load_json(args.group_map),
        party_aliases=load_json(args.party_alias),
        party_exclude=[c.strip() for c in (args.party_exclude or "").split(",") if c.strip()],
        purge_soft_deleted=not args.no_purge_soft_deleted,
        code_map=load_json(args.code_map),
        name_map=load_json(args.name_map),
        name_from_three_party=args.name_from_three_party,
        skip_codes=[c.strip() for c in (args.skip_codes or "").split(",") if c.strip()],
        id_base=args.id_base,
        worker_id=args.worker_id,
    )
    converter.deal_excel()


if __name__ == "__main__":
    main()
