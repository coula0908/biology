# 38.2 How Do Endocrine Hormones Produce Their Effects? — 발표 자료

일반생물학 38장 2절 **"How Do Endocrine Hormones Produce Their Effects? (내분비호르몬은 어떻게 효과를 발휘하는가?)"** 발표용 슬라이드입니다. 발표일은 12/8(화)입니다.
32.1 발표 때처럼 영어 슬라이드와 한글판 슬라이드가 있고, 두 판 모두 슬라이드 노트에 그대로 읽을 수 있는 한국어 대본이 들어 있습니다.

| 파일 | 내용 |
|---|---|
| [`38.2_Endocrine_Hormones.pptx`](38.2_Endocrine_Hormones.pptx) | **발표용 (18장, 영어).** 본문 13장, 퀴즈 2문제(문제·정답 4장), 참고 자료 1장 |
| [`38.2_Endocrine_Hormones_Korean.pptx`](38.2_Endocrine_Hormones_Korean.pptx) | **한글판 (18장).** 순서와 배치가 영어판과 같고 슬라이드 글만 한국어입니다. 대본도 같습니다. |
| [`38.2_Endocrine_Hormones_script.docx`](38.2_Endocrine_Hormones_script.docx) | **발표 대본 (Word).** 그대로 읽으면 약 14분 (퀴즈 푸는 시간 별도). 같은 내용의 [`.md`](38.2_Endocrine_Hormones_script.md)도 있습니다. |
| [`38장_복습문제_풀이.docx`](38장_복습문제_풀이.docx) | **복습문제 풀이.** 교재 38장 Chapter Review(pp. 731–732)의 객관식 5, 빈칸 7, 서술형 6, 응용 2문제 |

## 제출 조건 (12/7(월) 18:00까지, jjy@jnu.ac.kr)

- 발표자료: 파일 이름을 `38_2 이름.pptx`로 바꿔서 제출 (예: `38_2 강인수.pptx`)
- 퀴즈 2문제: 슬라이드 14–17 (14·16번이 문제, 15·17번이 정답과 풀이)
- 복습문제 풀이: 파일 이름을 `복습문제_이름.docx`로 바꿔서 제출

## 구성 (18장)

| 구간 | 슬라이드 | 내용 |
|---|---|---|
| 도입 | 1–2 | 표지, 오늘의 질문(교재 Check Your Learning 세 가지) |
| Part 1 · 세 종류 | 3–4 | 스테로이드·펩타이드·아미노산 유도체 호르몬, 수용체 결합의 두 가지 효과 |
| Part 2 · 스테로이드 | 5–6 | **그림 38-2 재구성 도식**(세포 안 수용체 → 유전자 전사), 테스토스테론과 티록신 |
| Part 3 · 펩타이드·아미노산 유도체 | 7–10 | **그림 38-3 재구성 도식**(표면 수용체 → cAMP 2차 전달자), 에피네프린, Case Study 인슐린 저항성, 두 경로 비교표 |
| Part 4 · 피드백 | 11–12 | 음성피드백(ADH), 양성피드백(출산과 옥시토신) |
| 마무리 | 13–18 | 핵심 개념, 퀴즈 1·2(문제와 정답), 참고 자료 |

## 참고 자료

- 주 교재: Audesirk, Audesirk & Byers, *Biology: Life on Earth with Physiology*, Ch. 38 — 38.2 (pp. 718–720), Chapter Review (pp. 731–732). 영문판만 보고 만들었으므로, 한글판의 용어(예: 펩타이드, 아미노산 유도체 호르몬, 2차 전달자)는 일반적인 생물학 용어를 썼습니다.
- 도식은 모두 이 발표를 위해 새로 그렸습니다. 그림은 이미지이고, 그 위의 라벨과 번호는 PowerPoint 글상자라서 바로 고칠 수 있습니다.
- 아이콘: Font Awesome (CC BY 4.0), game-icons.net (CC BY 3.0), Tabler Icons (MIT) — react-icons

## 수정하는 방법

- **간단한 수정**: PowerPoint·Word에서 바로 고치면 됩니다.
- **스크립트로 다시 만들기**: [`source/`](source) 폴더에서 실행합니다. (PowerPoint·Word에서 직접 고친 내용은 덮어쓰이니 주의하세요.)
  - 슬라이드: `source/build.js` (모든 슬라이드 글이 `L(영어, 한국어)` 형태라 한 곳만 고치면 두 판이 같이 바뀝니다)
  - 발표 대본: `source/notes.js` / 복습문제 풀이: `source/review.js`

  ```bash
  cd 38.2_endocrine_hormones/source
  npm install
  npm run build
  ```
