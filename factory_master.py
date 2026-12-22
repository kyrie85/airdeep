# -*- coding: utf-8 -*-
"""
금산공장 표준 마스터 레이아웃 (2026년 체감온도 DATA_0708-OCL2301034(2).xlsx 일일보고 시트 기반)
E열(공장), F열(부서), G열(공정), H열(닉네임), I열(호기), J열(세부위치) 완벽 일치
"""

FACTORY_ZONES_MASTER = [
    {'row_idx': 6, 'factory': '1공장', 'department': '정련Sub팀', 'process': '정련', 'nickname': '57_정련Sub_정련_A1005 1층', 'sub_loc': '1층_A1005', 'location_detail': '1층_A1005 OP판넬 옆 기둥'},
    {'row_idx': 7, 'factory': '1공장', 'department': '정련Sub팀', 'process': '정련', 'nickname': '58_정련Sub_정련_A1005 2층', 'sub_loc': '2층_A1005', 'location_detail': '2층_A1005 OP판넬 옆 기둥'},
    {'row_idx': 8, 'factory': '1공장', 'department': '재료1Sub팀', 'process': '압연', 'nickname': '21_재료1sub_압연_C1002', 'sub_loc': 'C1002', 'location_detail': 'C1002 OP  판넬 옆 기둥'},
    {'row_idx': 9, 'factory': '1공장', 'department': '다올', 'process': '압연', 'nickname': '22_다올_압연_1공장 크릴룸', 'sub_loc': '크릴룸', 'location_detail': '크릴룸'},
    {'row_idx': 10, 'factory': '1공장', 'department': '압출Sub팀', 'process': '압출', 'nickname': '20_압출Sub_압출_B1105', 'sub_loc': 'B1105', 'location_detail': 'B1105 OP판넬'},
    {'row_idx': 11, 'factory': '1공장', 'department': '재료1Sub팀', 'process': '재단', 'nickname': '23_재료1Sub_재단_D1202', 'sub_loc': '', 'location_detail': 'D1202 Main Desk Panel'},
    {'row_idx': 12, 'factory': '1공장', 'department': 'PCRsub팀', 'process': '성형', 'nickname': '25_PCRSub_성형_H1240', 'sub_loc': 'H1240', 'location_detail': 'H1240 호기 C/C 판넬측면'},
    {'row_idx': 13, 'factory': '1공장', 'department': 'UHP1Sub팀', 'process': '성형', 'nickname': '24_UHP1Sub_성형_H1740', 'sub_loc': 'H1740', 'location_detail': 'H1740 호기 B/T 판넬측면'},
    {'row_idx': 14, 'factory': '1공장', 'department': 'PCRsub팀', 'process': '가류', 'nickname': '27_PCRSub_가류_B-C라인 H빔', 'sub_loc': 'B-C라인 H빔', 'location_detail': 'K1B05,K1C05 중앙기둥'},
    {'row_idx': 15, 'factory': '1공장', 'department': 'UHP1Sub팀', 'process': '가류', 'nickname': '26_UHP1Sub_가류_L-M라인 H빔', 'sub_loc': 'L-M라인 H빔', 'location_detail': 'K1L01,K1M01 중앙기둥'},
    {'row_idx': 16, 'factory': '1공장', 'department': '금산QA팀', 'process': '검사', 'nickname': '29_금산QA_검사_PCR 외관검사', 'sub_loc': 'PCR 외관검사', 'location_detail': 'PCR 외관판정장 P.C책상옆'},
    {'row_idx': 17, 'factory': '1공장', 'department': '금산QA팀', 'process': '검사', 'nickname': '28_금산QA_검사_UHP1 기기검사', 'sub_loc': 'UHP1 기기검사', 'location_detail': 'UHP1 기기검사원 책상앞'},
    {'row_idx': 18, 'factory': '1공장', 'department': '세잎', 'process': '출하', 'nickname': '31_세잎_출하_PCR 출하대', 'sub_loc': 'PCR 출하대', 'location_detail': 'PCR 출하대'},
    {'row_idx': 19, 'factory': '1공장', 'department': '세잎', 'process': '출하', 'nickname': '30_세잎_출하_UHP1 출하대', 'sub_loc': 'UHP1 출하대', 'location_detail': 'UHP1 출하'},
    {'row_idx': 20, 'factory': '1공장', 'department': '태인', 'process': 'GIP장', 'nickname': '60_태인_GIP_GIP장 2층', 'sub_loc': 'GIP장', 'location_detail': 'GIP장 2층'},
    {'row_idx': 21, 'factory': '1공장', 'department': '태인', 'process': '선별장', 'nickname': '59_태인_선별장_PCR 선별장 2층', 'sub_loc': '2층_PCR 선별장', 'location_detail': 'PCR 선별장 2층'},
    {'row_idx': 22, 'factory': '1공장', 'department': '태인', 'process': '선별장', 'nickname': '61_태인_선별장_UHP1 선별장 2층', 'sub_loc': '2층_UHP1 선별장', 'location_detail': 'UHP1 선별장 2층'},
    {'row_idx': 23, 'factory': '1공장', 'department': '세잎', 'process': '입고', 'nickname': '69_세잎_1공장_입고장', 'sub_loc': '입고장', 'location_detail': '입고장'},
    {'row_idx': 24, 'factory': '1공장', 'department': 'KMS', 'process': '몰드', 'nickname': '65_KMS_1공장_몰드_조립장', 'sub_loc': '조립장', 'location_detail': '몰드 조립장'},
    {'row_idx': 25, 'factory': '1공장', 'department': '경영관리팀', 'process': '원부재창고', 'nickname': '19_경영관리_원부재창고_테이핑장', 'sub_loc': '테이핑장', 'location_detail': '원부재창고 테이핑장'},
    {'row_idx': 26, 'factory': '2공장', 'department': '정련Sub팀', 'process': '정련', 'nickname': '04_정련Sub_정련_A1013 1층', 'sub_loc': '1층_A1013', 'location_detail': '1층_A1013 OP판넬 옆 기둥'},
    {'row_idx': 27, 'factory': '2공장', 'department': '정련Sub팀', 'process': '정련', 'nickname': '05_정련Sub_정련_A1013 2층', 'sub_loc': '2층_A1013', 'location_detail': '2층_A1013 OP판넬 옆 기둥'},
    {'row_idx': 28, 'factory': '2공장', 'department': 'TBR1Sub팀', 'process': '압출', 'nickname': '12_TBR1Sub_압출_B2101', 'sub_loc': 'B2101', 'location_detail': 'B2101 OP 판넬'},
    {'row_idx': 29, 'factory': '2공장', 'department': 'UHP2Sub팀', 'process': '압출', 'nickname': '06_UHP2Sub_압출_B2103', 'sub_loc': 'B2103', 'location_detail': 'B2103 OP 판넬'},
    {'row_idx': 30, 'factory': '2공장', 'department': 'TBR1Sub팀', 'process': '재단', 'nickname': '14_TBR1Sub_재단_D2301', 'sub_loc': 'D2301', 'location_detail': 'D2301 OP 판넬'},
    {'row_idx': 31, 'factory': '2공장', 'department': 'UHP2Sub팀', 'process': '재단', 'nickname': '07_UHP2Sub_재단_D2203', 'sub_loc': 'D2203', 'location_detail': 'D2203 OP 인근'},
    {'row_idx': 32, 'factory': '2공장', 'department': 'TBR1Sub팀', 'process': '비드', 'nickname': '13_TBR1Sub_비드_비드필러부착대', 'sub_loc': '비드필러부착대', 'location_detail': '비드필러부착원 옆 OP#3 수동 조작반'},
    {'row_idx': 33, 'factory': '2공장', 'department': 'TBR1Sub팀', 'process': '성형', 'nickname': '15_TBR1Sub_성형_H2220', 'sub_loc': 'H2220', 'location_detail': 'H2220 OP 판넬 옆'},
    {'row_idx': 34, 'factory': '2공장', 'department': 'TBR1Sub팀', 'process': '성형', 'nickname': '51_TBR1Sub_성형_GT창고 100라인 하단', 'sub_loc': 'GT창고 100라인 하단', 'location_detail': 'GT창고 100라인 하단'},
    {'row_idx': 35, 'factory': '2공장', 'department': 'TBR1Sub팀', 'process': '성형', 'nickname': '52_TBR1Sub_성형_GT창고 100라인 중단', 'sub_loc': 'GT창고 100라인 중단', 'location_detail': 'GT창고 100라인 중단'},
    {'row_idx': 36, 'factory': '2공장', 'department': 'TBR1Sub팀', 'process': '성형', 'nickname': '53_TBR1Sub_성형_GT창고 100라인 상단', 'sub_loc': 'GT창고 100라인 상단', 'location_detail': 'GT창고 100라인 상단'},
    {'row_idx': 37, 'factory': '2공장', 'department': 'TBR1Sub팀', 'process': '성형', 'nickname': '54_TBR1Sub_성형_GT창고 200라인 하단', 'sub_loc': 'GT창고 200라인 하단', 'location_detail': 'GT창고 200라인 하단'},
    {'row_idx': 38, 'factory': '2공장', 'department': 'TBR1Sub팀', 'process': '성형', 'nickname': '55_TBR1Sub_성형_GT창고 200라인 중단', 'sub_loc': 'GT창고 200라인 중단', 'location_detail': 'GT창고 200라인 중단'},
    {'row_idx': 39, 'factory': '2공장', 'department': 'TBR1Sub팀', 'process': '성형', 'nickname': '56_TBR1Sub_성형_GT창고 200라인 상단', 'sub_loc': 'GT창고 200라인 상단', 'location_detail': 'GT창고 200라인 상단'},
    {'row_idx': 40, 'factory': '2공장', 'department': 'UHP2sub팀', 'process': '성형', 'nickname': '08_UHP2Sub_성형_H2430', 'sub_loc': 'H2430', 'location_detail': 'H2430 OP 판넬'},
    {'row_idx': 41, 'factory': '2공장', 'department': 'TBR1Sub팀', 'process': '가류', 'nickname': '16_TBR1Sub_가류_D-F라인 H빔', 'sub_loc': 'D-F라인 H빔', 'location_detail': 'D-F라인 사이 기둥'},
    {'row_idx': 42, 'factory': '2공장', 'department': 'UHP2Sub팀', 'process': '가류', 'nickname': '09_UHP2Sub_가류_L-M라인 H빔', 'sub_loc': 'L-M라인 H빔', 'location_detail': 'L-M상단 H빔(콘센트 위)'},
    {'row_idx': 43, 'factory': '2공장', 'department': '금산QA팀', 'process': '검사', 'nickname': '10_금산QA_검사_UHP2 외관검사', 'sub_loc': 'UHP2 외관검사', 'location_detail': 'UHP2외관 2번검사대옆'},
    {'row_idx': 44, 'factory': '2공장', 'department': '금산QA팀', 'process': '검사', 'nickname': '17_금산QA_검사_TBR1 기기검사', 'sub_loc': 'TBR1 기기검사', 'location_detail': 'TBR1기기운전자책상옆'},
    {'row_idx': 45, 'factory': '2공장', 'department': '세잎', 'process': '출하', 'nickname': '18_세잎_출하_TBR1 출하대', 'sub_loc': 'TBR1 출하대', 'location_detail': 'TBR1 출하대'},
    {'row_idx': 46, 'factory': '2공장', 'department': '세잎', 'process': '출하', 'nickname': '11_세잎_출하_UHP2 출하대', 'sub_loc': 'UHP2 출하대', 'location_detail': 'UHP2 출하대'},
    {'row_idx': 47, 'factory': '2공장', 'department': 'KMS', 'process': '몰드', 'nickname': '66_KMS_2공장_몰드_조립장', 'sub_loc': '조립장', 'location_detail': '몰드 조립장'},
    {'row_idx': 48, 'factory': '3공장', 'department': '재료3Sub팀', 'process': '압출', 'nickname': '42_재료3Sub_압출_B3102~B3103', 'sub_loc': 'B3102~B3103', 'location_detail': 'B3102~B3103호기 사이 정수기 옆 기둥'},
    {'row_idx': 49, 'factory': '3공장', 'department': '재료3Sub팀', 'process': '재단', 'nickname': '43_재료3Sub_재단_D3402', 'sub_loc': 'D3402', 'location_detail': 'D3402호기 옆 F-11 H빔 기둥'},
    {'row_idx': 50, 'factory': '3공장', 'department': 'UHP3Sub팀', 'process': '성형', 'nickname': '46_UHP3Sub_성형_H3420_H3440', 'sub_loc': 'H3420_H3440', 'location_detail': '성형 H3420,H3440 옆 OP 판넬 옆 기둥'},
    {'row_idx': 51, 'factory': '3공장', 'department': 'UHP3Sub팀', 'process': '가류', 'nickname': '47_UHP3Sub_가류_B01호기', 'sub_loc': 'B01호기', 'location_detail': '가류 B01호기 앞 컴퓨터 책상옆 기둥'},
    {'row_idx': 52, 'factory': '3공장', 'department': '금산QA팀', 'process': '검사', 'nickname': '48_금산_QA_검사_구라인', 'sub_loc': '구라인', 'location_detail': '구라인 바이패스라인앞 기둥'},
    {'row_idx': 53, 'factory': '3공장', 'department': '세잎', 'process': '출하', 'nickname': '45_세잎_출하_수동 출하대', 'sub_loc': '수동 출하대', 'location_detail': 'KWH 수동 1번 출하대'},
    {'row_idx': 54, 'factory': '3공장', 'department': '태인', 'process': '선별장', 'nickname': '62_태인_선별장_UHP3_선별장 2층', 'sub_loc': '2층_UHP3 선별장', 'location_detail': 'UHP3 선별장 2층'},
    {'row_idx': 55, 'factory': '3공장', 'department': '태인', 'process': '폼공정', 'nickname': '64_태인_3공장_폼공정', 'sub_loc': '폼공정', 'location_detail': '폼부착 설비'},
    {'row_idx': 56, 'factory': '3공장', 'department': 'KMS', 'process': '몰드', 'nickname': '67_KMS_3공장_몰드_조립장', 'sub_loc': '조립장', 'location_detail': '몰드 조립장'},
    {'row_idx': 57, 'factory': '3공장', 'department': '세잎', 'process': '입고', 'nickname': '70_세잎_3공장_입고장', 'sub_loc': '입고장', 'location_detail': '입고장'},
    {'row_idx': 58, 'factory': '4공장', 'department': 'TBR2Sub팀', 'process': '압출', 'nickname': '37_TBR2Sub_압출_B2105', 'sub_loc': 'B2105', 'location_detail': 'B2105 OP판넬'},
    {'row_idx': 59, 'factory': '4공장', 'department': 'TBR2Sub팀', 'process': '비드', 'nickname': '36_TBR2Sub_비드_F2104', 'sub_loc': 'F2104', 'location_detail': 'F2104 솔벤트취급장 측면'},
    {'row_idx': 60, 'factory': '4공장', 'department': 'TBR2Sub팀', 'process': '재단', 'nickname': '34_TBR2Sub_재단_D2404', 'sub_loc': 'D2404', 'location_detail': 'D2404 권취부'},
    {'row_idx': 61, 'factory': '4공장', 'department': 'TBR2Sub팀', 'process': '성형', 'nickname': '35_TBR2Sus_성형_H2530', 'sub_loc': 'H2530', 'location_detail': 'H2520 2차 작업자 옆'},
    {'row_idx': 62, 'factory': '4공장', 'department': 'TBR2Sub팀', 'process': '가류', 'nickname': '38_TBR2Sub_가류_Q-R라인 H빔', 'sub_loc': 'Q-R라인 H빔', 'location_detail': 'Q-R 하단 H빔(J-6)'},
    {'row_idx': 63, 'factory': '4공장', 'department': '금산QA팀', 'process': '검사', 'nickname': '39_금산QA_검사_TBR2 외관검사', 'sub_loc': 'TBR2 외관검사', 'location_detail': '외관검사옆'},
    {'row_idx': 64, 'factory': '4공장', 'department': '세잎', 'process': '출하', 'nickname': '40_세잎_출하_TBR2 출하대', 'sub_loc': 'TBR2 출하대', 'location_detail': 'TBR2 2번 출하대'},
    {'row_idx': 65, 'factory': '4공장', 'department': 'KMS', 'process': '몰드', 'nickname': '68_KMS_4공장_몰드_조립장', 'sub_loc': '조립장', 'location_detail': '몰드 조립장'},
    {'row_idx': 66, 'factory': '3정련', 'department': '정련Sub팀', 'process': '정련', 'nickname': '02_정련Sub_정련_A1018 지하', 'sub_loc': '지하_1018', 'location_detail': '지하_A1018 OP판넬'},
    {'row_idx': 67, 'factory': '3정련', 'department': '정련Sub팀', 'process': '정련', 'nickname': '03_정련Sub_정련_A1018 1층', 'sub_loc': '1층_1018', 'location_detail': '1층_A1018 OP판넬'},
    {'row_idx': 68, 'factory': '3압연', 'department': '재료1Sub팀', 'process': '압연', 'nickname': '32_재료_1Sub_압연_C1003', 'sub_loc': 'C1003', 'location_detail': 'C1003 OP 판넬 옆 기둥(소화기 위)'},
    {'row_idx': 69, 'factory': '압출(7,8호기)', 'department': '압출Sub팀', 'process': '압출', 'nickname': '33_압출Sub_압출_B1107', 'sub_loc': 'B1107', 'location_detail': 'B1107 권취부 H빔 기둥'},
    {'row_idx': 70, 'factory': '시험동', 'department': '금산QA팀', 'process': '검사', 'nickname': '01_금산QA_검사_실내주행시험동', 'sub_loc': '실내주행시험동', 'location_detail': '실내주행시험동 타이어 조립장'},
    {'row_idx': 71, 'factory': '기타', 'department': '생산관리팀', 'process': '몰드창고', 'nickname': '41_생산관리_몰드창고_몰드 보관장', 'sub_loc': '몰드 보관장', 'location_detail': '몰드 보관장'},
    {'row_idx': 72, 'factory': '기타', 'department': '세잎', 'process': '완제품창고', 'nickname': '44_세잎_완제품창고_완제품타이어 보관 렉', 'sub_loc': '완제품타이어 보관 렉', 'location_detail': '완제품타이어 보관 렉'},
    {'row_idx': 73, 'factory': '기타', 'department': '한솔로지스유', 'process': '신축원부자재', 'nickname': '49_한솔로지스유_신축원부자재_보관 렉', 'sub_loc': '보관 렉', 'location_detail': '원부자재창고 보관 렉'},
    {'row_idx': 74, 'factory': '기타', 'department': '태인', 'process': '몰드', 'nickname': '63_태인_몰드창고_폼공정', 'sub_loc': '폼공정', 'location_detail': '몰드창고 폼부착 설비'},
]


def get_merge_ranges(start_row=6, end_row=74):
    """
    E열(공장), F열(부서), G열(공정)에 대해 인접한 동일 값 행들을 병합할 (start, end) 범위 튜플 반환
    """
    merges = {"E": [], "F": [], "G": []}
    
    # 1. E열(공장)
    i = 0
    while i < len(FACTORY_ZONES_MASTER):
        val = FACTORY_ZONES_MASTER[i]["factory"]
        start_r = FACTORY_ZONES_MASTER[i]["row_idx"]
        end_r = start_r
        j = i + 1
        while j < len(FACTORY_ZONES_MASTER) and FACTORY_ZONES_MASTER[j]["factory"] == val:
            end_r = FACTORY_ZONES_MASTER[j]["row_idx"]
            j += 1
        if end_r > start_r:
            merges["E"].append((start_r, end_r, val))
        i = j
        
    # 2. F열(부서) - 같은 공장 내에서만 병합
    i = 0
    while i < len(FACTORY_ZONES_MASTER):
        f_val = FACTORY_ZONES_MASTER[i]["department"]
        fac = FACTORY_ZONES_MASTER[i]["factory"]
        start_r = FACTORY_ZONES_MASTER[i]["row_idx"]
        end_r = start_r
        j = i + 1
        while (j < len(FACTORY_ZONES_MASTER) and 
               FACTORY_ZONES_MASTER[j]["department"] == f_val and 
               FACTORY_ZONES_MASTER[j]["factory"] == fac and f_val != ""):
            end_r = FACTORY_ZONES_MASTER[j]["row_idx"]
            j += 1
        if end_r > start_r:
            merges["F"].append((start_r, end_r, f_val))
        i = j

    # 3. G열(공정) - 같은 공장 및 부서 내에서만 병합
    i = 0
    while i < len(FACTORY_ZONES_MASTER):
        g_val = FACTORY_ZONES_MASTER[i]["process"]
        f_val = FACTORY_ZONES_MASTER[i]["department"]
        fac = FACTORY_ZONES_MASTER[i]["factory"]
        start_r = FACTORY_ZONES_MASTER[i]["row_idx"]
        end_r = start_r
        j = i + 1
        while (j < len(FACTORY_ZONES_MASTER) and 
               FACTORY_ZONES_MASTER[j]["process"] == g_val and 
               FACTORY_ZONES_MASTER[j]["department"] == f_val and 
               FACTORY_ZONES_MASTER[j]["factory"] == fac and g_val != ""):
            end_r = FACTORY_ZONES_MASTER[j]["row_idx"]
            j += 1
        if end_r > start_r:
            merges["G"].append((start_r, end_r, g_val))
        i = j
        
    return merges
