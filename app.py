import subprocess
import tempfile
from pathlib import Path
import streamlit as st
from PIL import Image, ImageOps
from pptx import Presentation

st.set_page_config(page_title="PPT/PDF 보고서 자동 생성기", layout="centered")
st.title("PPT / PDF 자동 생성기")

tpl_file = st.file_uploader("1. 기존 양식 (.pptx)", type=["pptx"])
photos = st.file_uploader(
    "2. 정렬할 사진들 (여러 장 선택 가능)",
    type=["jpg", "jpeg", "png"],
    accept_multiple_files=True,
)

st.subheader("3. 바꿀 텍스트 입력")
st.caption("원본 PPT에 들어 있는 문구와 바꿀 문구를 입력하세요.")
old_text = st.text_input("원본 문구 (예: {{건물명}})", "{{건물명}}")
new_text = st.text_input("바꿀 문구 (예: OO빌딩)", "")

fit_mode = st.radio(
    "4. 사진 정렬 방식",
    ["칸에 꽉 채우기 (중앙 크롭)", "사진 전체 보이기 (여백 허용)"],
    horizontal=True,
)

if st.button("PPT + PDF 생성", type="primary"):
    if not tpl_file:
        st.error("기존 양식(.pptx) 파일을 먼저 올려주세요.")
    else:
        with st.spinner("양식 정리 및 PDF 변환 중..."):
            with tempfile.TemporaryDirectory() as tmp:
                tmp_path = Path(tmp)
                tpl_path = tmp_path / "template.pptx"
                tpl_path.write_bytes(tpl_file.getvalue())

                prs = Presentation(str(tpl_path))
                photo_idx = 0

                for slide in prs.slides:
                    for shape in list(slide.shapes):
                        # 텍스트 치환 (폰트/크기/색상 유지)
                        if shape.has_text_frame and old_text:
                            for p in shape.text_frame.paragraphs:
                                for run in p.runs:
                                    if old_text in run.text:
                                        run.text = run.text.replace(old_text, new_text)

                        # 표 안의 텍스트 치환
                        if shape.has_table and old_text:
                            for row in shape.table.rows:
                                for cell in row.cells:
                                    for p in cell.text_frame.paragraphs:
                                        for run in p.runs:
                                            if old_text in run.text:
                                                run.text = run.text.replace(old_text, new_text)

                        # 사진 교체 (도형 이름이 '사진'으로 시작하거나 기존 그림일 때)
                        if photo_idx < len(photos) and (
                            shape.name.startswith("사진") or shape.shape_type == 13
                        ):
                            img_file = photos[photo_idx]
                            photo_idx += 1
                            raw_img = tmp_path / f"raw_{photo_idx}_{img_file.name}"
                            raw_img.write_bytes(img_file.getvalue())

                            w_px = max(int(shape.width / 9525), 800)
                            h_px = max(int(shape.height / 9525), 600)
                            fitted_img = tmp_path / f"fit_{photo_idx}.jpg"

                            with Image.open(raw_img) as im:
                                im = ImageOps.exif_transpose(im).convert("RGB")
                                if fit_mode.startswith("칸에"):
                                    im = ImageOps.fit(
                                        im, (w_px, h_px), method=Image.Resampling.LANCZOS
                                    )
                                else:
                                    im = ImageOps.contain(
                                        im, (w_px, h_px), method=Image.Resampling.LANCZOS
                                    )
                                im.save(fitted_img, quality=92)

                            left, top, width, height = (
                                shape.left,
                                shape.top,
                                shape.width,
                                shape.height,
                            )
                            sp = shape._element
                            sp.getparent().remove(sp)
                            slide.shapes.add_picture(
                                str(fitted_img), left, top, width=width, height=height
                            )

                out_pptx = tmp_path / "result.pptx"
                prs.save(str(out_pptx))

                subprocess.run(
                    [
                        "soffice",
                        "--headless",
                        "--convert-to",
                        "pdf",
                        str(out_pptx),
                        "--outdir",
                        str(tmp_path),
                    ],
                    check=False,
                )
                out_pdf = tmp_path / "result.pdf"

                st.success("생성 완료! 아래 버튼으로 다운로드하세요.")
                st.download_button(
                    "PPTX 다운로드",
                    out_pptx.read_bytes(),
                    file_name="result.pptx",
                )
                if out_pdf.exists():
                    st.download_button(
                        "PDF 다운로드",
                        out_pdf.read_bytes(),
                        file_name="result.pdf",
                    )
                else:
                    st.warning("PDF 변환에 실패했습니다. packages.txt 설정을 확인해주세요.")
