"""Bookkeeping for what the converted copy cannot carry as the source had it (both directions)."""
from __future__ import annotations

from collections import Counter

from .api import Loss

# feature -> (kind, Korean label template with {n})
CATALOG: dict[str, tuple[str, str]] = {
    "textbox": ("changed", "글상자 {n}개를 본문 글로 바꿨습니다"),
    "shape": ("dropped", "도형 {n}개가 빠졌습니다"),
    "chart": ("dropped", "차트 {n}개가 빠졌습니다"),
    "smartart": ("dropped", "SmartArt {n}개가 빠졌습니다"),
    "equation": ("changed", "수식 {n}개를 글자로 바꿨습니다"),
    "comment": ("dropped", "메모 {n}개가 빠졌습니다"),
    "tracked_change": ("changed", "변경 내용 추적 {n}곳을 최종본으로 받아들였습니다"),
    "floating_picture": ("changed", "떠 있는 그림 {n}개를 글자처럼 넣었습니다"),
    "ole_object": ("changed", "OLE 개체 {n}개를 그림으로 바꿨습니다"),
    "ole_dropped": ("dropped", "OLE 개체 {n}개가 빠졌습니다"),
    "image_unsupported": ("dropped", "열 수 없는 그림 {n}개가 빠졌습니다"),
    "linked_image": ("dropped", "바깥 파일에 연결된 그림 {n}개가 빠졌습니다"),
    "field": ("changed", "자동 필드 {n}개를 결과 글자로 바꿨습니다"),
    "internal_link": ("changed", "문서 안 링크 {n}개를 보통 글자로 바꿨습니다"),
    "hidden_text": ("dropped", "숨긴 글자 {n}곳이 빠졌습니다"),
    "first_page_header": ("changed", "첫 쪽만 다른 머리말·꼬리말 {n}개를 모든 쪽에 같게 넣었습니다"),
    "alt_chunk": ("dropped", "끼워 넣은 다른 문서 {n}개가 빠졌습니다"),
    "page_border": ("dropped", "쪽 테두리 {n}개가 빠졌습니다"),
    "line_numbers": ("dropped", "줄 번호 {n}개 구역 설정이 빠졌습니다"),
    "vertical_text": ("changed", "세로 쓰기 {n}곳을 가로 쓰기로 바꿨습니다"),
    "form_control": ("changed", "입력 양식 {n}개를 글자로 바꿨습니다"),
    "table_flattened": ("changed", "표 {n}개를 옮기지 못해 칸 내용을 문단으로 넣었습니다"),
    # Hangul -> Word
    "master_page": ("dropped", "바탕쪽 {n}개가 빠졌습니다"),
    "click_here": ("changed", "누름틀 {n}개를 보통 글자로 바꿨습니다"),
    "header_changed": ("changed", "구역 중간에 바뀌는 머리말·꼬리말 {n}개를 구역의 첫 것으로 통일했습니다"),
    "page_hiding": ("dropped", "쪽 감추기 {n}곳이 빠졌습니다"),
    "floating_table": ("changed", "글 옆이나 위에 떠 있던 표 {n}개를 본문 표로 넣었습니다"),
    "grouped_picture": ("changed", "도형·묶음 개체 안의 그림 {n}개를 글자처럼 넣었습니다"),
    "textart": ("changed", "글맵시 {n}개를 보통 글자로 바꿨습니다"),
    "video": ("dropped", "동영상 {n}개가 빠졌습니다"),
    "compose": ("changed", "글자 겹치기 {n}곳을 보통 글자로 바꿨습니다"),
    "dutmal": ("changed", "덧말 {n}곳에서 덧말을 뺐습니다"),
    "hidden_comment": ("dropped", "숨은 설명 {n}개가 빠졌습니다"),
    "auto_number": ("changed", "그림·표 번호 {n}개를 글자로 바꿨습니다"),
    "cell_diagonal": ("dropped", "표 칸의 대각선 {n}개가 빠졌습니다"),
    "equation_omml": ("changed", "수식 {n}개를 Word 수식으로 바꿨습니다(모양이 조금 다를 수 있습니다)"),
    "equation_text": ("changed", "수식 {n}개를 수식 글자로 남겼습니다"),
    "equation_dropped": ("dropped", "수식 {n}개가 빠졌습니다"),
    "doc_history": ("dropped", "문서 이력 {n}개가 빠졌습니다"),
    "presentation": ("dropped", "프레젠테이션 설정 {n}개가 빠졌습니다"),
    "picture_effect": ("changed", "그림 효과 {n}개가 빠졌습니다"),
    "page_background": ("dropped", "쪽 배경 그림 {n}개가 빠졌습니다"),
    "hwp_other": ("dropped", "한글 문서에서 읽지 못한 내용 {n}곳이 빠졌습니다"),
    "font_name_repaired": ("changed", "깨진 글꼴 이름 {n}개를 바로잡았습니다"),
}


class LossLog:
    def __init__(self) -> None:
        self.counts: Counter[str] = Counter()
        self.notes: dict[str, tuple[str, str]] = {}  # feature -> (kind, fixed label)

    def add(self, feature: str, n: int = 1) -> None:
        if n > 0:
            self.counts[feature] += n

    def add_note(self, feature: str, kind: str, label: str) -> None:
        """A loss whose label names something (e.g. a font), not a count."""
        self.notes[feature] = (kind, label)
        self.counts[feature] += 1

    def to_list(self) -> list[Loss]:
        out = []
        for feature, n in sorted(self.counts.items()):
            if feature in self.notes:
                kind, label = self.notes[feature]
            else:
                kind, label = CATALOG.get(feature, ("changed", feature + " {n}곳이 달라졌습니다"))
                label = label.format(n=n)
            out.append(Loss(feature=feature, kind=kind, count=n, label=label))  # type: ignore[arg-type]
        return out
