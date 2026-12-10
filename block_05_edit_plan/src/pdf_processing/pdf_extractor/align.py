"""
Pairs left-column blocks with right-column blocks that sit at roughly
the same vertical position, producing one row per left block (plus any
orphaned right blocks that didn't match anything).
"""

from .config import ROW_Y_TOLERANCE


def align_blocks_by_y_position(
    left_blocks: list, right_blocks: list, y_tolerance: float = ROW_Y_TOLERANCE
) -> list[dict]:
    aligned_rows = []
    used_right_indices = set()

    for l_block in left_blocks:
        l_y0 = l_block["y0"]
        matching_rights = []

        for idx, r_block in enumerate(right_blocks):
            if idx in used_right_indices:
                continue
            same_row = (
                abs(r_block["y0"] - l_y0) <= y_tolerance
                or l_block["y0"] <= r_block["y0"] <= l_block["y1"]
            )
            if same_row:
                matching_rights.append(r_block["text"])
                used_right_indices.add(idx)

        right_text = " ".join(matching_rights) if matching_rights else ""
        aligned_rows.append({
            "covered_services": l_block["text"],
            "what_you_pay": right_text,
        })

    for idx, r_block in enumerate(right_blocks):
        if idx not in used_right_indices:
            aligned_rows.append({
                "covered_services": "",
                "what_you_pay": r_block["text"],
            })

    return aligned_rows
