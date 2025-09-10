#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import json
import sys
import glob
import os
import openpyxl
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

try:
    # openpyxl 3.1+
    from openpyxl.worksheet.ignored_errors import IgnoredErrors
    HAS_IGNORED_ERRORS = True
except Exception:
    HAS_IGNORED_ERRORS = False

HEADERS = [
    "id", "group", "rule", "protocol", "port",
    "cidrIp", "groupId", "userId", "description", "FirewallOpenMapping"
]

def build_rows(payload):
    """JSON payload -> 엑셀 행(dict) 리스트로 변환. 모든 헤더 키는 누락 시 공백."""
    sg_list = payload.get("securityGroups", []) or []
    rows = []

    for sg in sg_list:
        sg_id = sg.get("id") or ""
        sg_name = sg.get("name") or ""

        # rule_label은 'outbounds' / 'inbounds'
        for rule_key, rule_label in (("outbounds", "outbounds"), ("inbounds", "inbounds")):
            rules = sg.get(rule_key, []) or []
            for rule in rules:
                protocol = rule.get("protocol") or ""
                port_raw = rule.get("port")

                # 포트 문자열 결정: '-' 있으면 그대로 문자열, 없으면 숫자도 문자열로 (모두 텍스트로 저장)
                if port_raw is None:
                    port_val = ""
                else:
                    port_val = str(port_raw)

                def base_row():
                    # 모든 칼럼을 미리 공백으로 채워 두고 필요한 값만 덮어씀 (최종적으로 모두 str)
                    return {
                        "id": sg_id,
                        "group": sg_name,
                        "rule": rule_label,
                        "protocol": protocol,
                        "port": port_val,
                        "cidrIp": "",
                        "groupId": "",
                        "userId": "",
                        "description": "",
                        "FirewallOpenMapping": "",
                    }

                # 1) IPv4: ipRanges[*].cidrIp -> cidrIp
                for r in rule.get("ipRanges", []) or []:
                    row = base_row()
                    row["cidrIp"] = r.get("cidrIp") or ""
                    row["description"] = r.get("description") or ""
                    row["FirewallOpenMapping"] = r.get("FirewallOpenMapping") or ""
                    rows.append(row)

                # 2) IPv6: ipv6Ranges[*].cidrIpv6 -> cidrIp
                for r in rule.get("ipv6Ranges", []) or []:
                    row = base_row()
                    row["cidrIp"] = r.get("cidrIpv6") or ""
                    row["description"] = r.get("description") or ""
                    row["FirewallOpenMapping"] = r.get("FirewallOpenMapping") or ""
                    rows.append(row)

                # 3) SG 참조: userIdGroupPairs[*].groupId/userId
                for r in rule.get("userIdGroupPairs", []) or []:
                    row = base_row()
                    row["groupId"] = r.get("groupId") or ""
                    row["userId"] = r.get("userId") or ""
                    row["description"] = r.get("description") or ""
                    row["FirewallOpenMapping"] = r.get("FirewallOpenMapping") or ""
                    rows.append(row)

                # 하위 배열이 전혀 없는 규칙 추가
                if not (rule.get("ipRanges") or rule.get("ipv6Ranges") or rule.get("userIdGroupPairs")):
                    rows.append(base_row())

    return rows

def write_sheet(ws, rows):
    # 헤더
    ws.append(HEADERS)

    # 데이터 (HEADERS 순서대로 채움, 전부 문자열로 변환)
    for row in rows:
        ws.append([str(row.get(h, "") if row.get(h, "") is not None else "") for h in HEADERS])

    # 시트 전체 왼쪽 정렬 + 세로 중앙 정렬 + 줄바꿈
    align_all = Alignment(horizontal="left", vertical="center", wrap_text=True)
    for r in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=len(HEADERS)):
        for cell in r:
            cell.alignment = align_all
            # 모든 셀을 텍스트 서식('@')으로 지정
            cell.number_format = '@'

    # (지원 시) "숫자가 텍스트로 저장됨" 경고 무시
    if HAS_IGNORED_ERRORS:
        end_col = get_column_letter(ws.max_column)
        rng = f"A1:{end_col}{ws.max_row}"
        ie = IgnoredErrors(numberStoredAsText=True)
        ws.ignored_errors[rng] = ie

    # 열 너비 (A~J)
    width_map = {
        "A": 25,  # id
        "B": 30,  # group
        "C": 15,  # rule
        "D": 10,  # protocol
        "E": 15,  # port
        "F": 15,  # cidrIp
        "G": 20,  # groupId
        "H": 20,  # userId
        "I": 30,  # description
        "J": 20,  # FirewallOpenMapping
    }
    for col, w in width_map.items():
        ws.column_dimensions[col].width = w

def merge_consecutive_equals(ws, col_idx: int, start_row: int, end_row: int):
    """연속 동일 값 구간(길이≥2) 병합"""
    if start_row > end_row:
        return
    run_start = start_row
    prev = ws.cell(row=start_row, column=col_idx).value

    for r in range(start_row + 1, end_row + 1):
        cur = ws.cell(row=r, column=col_idx).value
        if cur != prev:
            if prev not in (None, "") and (r - 1) - run_start + 1 >= 2:
                ws.merge_cells(start_row=run_start, start_column=col_idx,
                               end_row=r - 1, end_column=col_idx)
            run_start = r
            prev = cur

    if prev not in (None, "") and (end_row - run_start + 1) >= 2:
        ws.merge_cells(start_row=run_start, start_column=col_idx,
                       end_row=end_row, end_column=col_idx)

def json_to_excel_with_safe_merge(json_path: str, excel_path: str):
    with open(json_path, "r", encoding="utf-8") as f:
        payload = json.load(f)

    rows = build_rows(payload)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "securityGroups"

    write_sheet(ws, rows)

    # 헤더 아래부터 실제 데이터 범위
    data_start = 2
    data_end = ws.max_row

    # A열(id), B열(group) 병합
    merge_consecutive_equals(ws, col_idx=1, start_row=data_start, end_row=data_end)  # id
    merge_consecutive_equals(ws, col_idx=2, start_row=data_start, end_row=data_end)  # group

    wb.save(excel_path)
    print(f"Excel 저장 완료: {excel_path}")

# ====== 일괄 변환(환경 선택: 1=dev, 2=stg, 3=prd) ======

def pick_env() -> str:
    mapping = {"1": "dev", "2": "stg", "3": "prd"}
    if len(sys.argv) >= 2 and sys.argv[1] in mapping:
        return mapping[sys.argv[1]]
    print("환경을 선택하세요: \n1) dev  2) stg  3) prd\n")
    choice = input("번호 입력 (1/2/3): ").strip()
    env = mapping.get(choice)
    if not env:
        raise SystemExit("잘못된 입력입니다. 1/2/3 중에서 선택하세요.")
    return env

def find_input_dir(env: str) -> str:
    for d in (f"{env}_sg-json", f"{env}_sg_json"):
        if os.path.isdir(d):
            return d
    raise SystemExit(f"입력 폴더를 찾을 수 없습니다: {env}_sg-json 또는 {env}_sg_json")

def ensure_output_dir(env: str) -> str:
    out_dir = f"{env}_sg-xlsx"
    os.makedirs(out_dir, exist_ok=True)
    return out_dir

def main():
    env = pick_env()
    in_dir = find_input_dir(env)
    out_dir = ensure_output_dir(env)

    json_files = sorted(glob.glob(os.path.join(in_dir, "*.json")))
    if not json_files:
        print(f"경고: JSON 파일이 없습니다: {in_dir}/*.json")
        return

    print(f"[{env}] 입력 폴더: {in_dir}")
    print(f"[{env}] 출력 폴더: {out_dir}")
    print(f"총 {len(json_files)}개 JSON 처리 시작...")

    for in_path in json_files:
        base = os.path.splitext(os.path.basename(in_path))[0]
        out_path = os.path.join(out_dir, f"{base}.xlsx")
        try:
            json_to_excel_with_safe_merge(in_path, out_path)
        except Exception as e:
            print(f"실패: {in_path} -> {out_path} ({e})")

    print("모든 변환이 완료되었습니다.")

if __name__ == "__main__":
    main()
