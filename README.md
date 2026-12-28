# AML PPT Skill

A Claude skill that makes PowerPoint slides in the AML lab style, with a full speaking script.
AML 연구실 스타일의 발표 자료(PPT)와 발표 대본을 만들어 주는 Claude 스킬입니다.

![Example slides](docs/preview.png)

## What it makes / 만들어 주는 것
- PowerPoint file (16:9) where everything is editable: real charts, equations, tables and drawings / 차트, 수식, 표, 그림을 모두 PowerPoint에서 수정할 수 있는 PPT 파일
- Speaking script in the slide notes and in Word, with talk time, short version and likely questions / 슬라이드 노트와 Word 대본 (시간, 짧은 발표용 표시, 예상 질문)

## New in version 2 / 버전 2의 새 기능
- Real PowerPoint charts (right-click → Edit Data) / 실제 PowerPoint 차트 (오른쪽 클릭 → 데이터 편집)
- Real equations written from LaTeX / LaTeX로 만드는 실제 수식
- Drawings made of movable shapes / 도형으로 만든 그림
- Automatic checks for long text, missing notes and wrong numbers / 긴 글, 빠진 노트, 숫자 자동 확인

Photos and colour maps are still pictures. 사진과 컬러 맵은 그림으로 들어갑니다.

## Install / 설치

**Claude Code (easy way)** - type these two lines in Claude Code:
```
/plugin marketplace add sojan12780/AML_PPT_SKILL
/plugin install aml-ppt@aml-ppt-skill
```

**Claude Code (copy)** - copy the folder `skills/aml-ppt` into `.claude/skills/` in your home folder.

**Claude app** - download [`aml-ppt.skill`](aml-ppt.skill) and upload it where you manage your skills.

## Use / 사용
Just ask Claude, for example:
- "이 폴더의 결과로 랩 세미나 PPT를 만들고 대본도 써 줘"
- "Make a 15-slide conference PPT from this folder and add the script"

Tell Claude your name, lab, event and date. 이름, 연구실, 행사, 날짜를 알려 주세요.

## Needs / 필요한 것
- Python with `python-pptx`, `python-docx`, `matplotlib`, `pillow`:
  ```
  pip install python-pptx python-docx matplotlib pillow lxml numpy
  ```
- [pandoc](https://pandoc.org) for equations / 수식을 만들 때 필요
- Fonts: 맑은 고딕 and Times New Roman
- To check the slides as pictures: Windows with PowerPoint, or LibreOffice on Mac and Linux

## Try the example / 예제
```
python skills/aml-ppt/scripts/example_native.py out
python skills/aml-ppt/scripts/example.py out
```
The first makes a 10-slide deck with editable charts and equations, the second a 9-slide deck with pictures. All numbers are calculated or simulated.

## Your own logo / 로고 바꾸기
The TUK and AML logos belong to their owners. If you are from another school or lab, ask Claude to use your logo files:
```python
d = Deck2('Title', school='my_school.png', lab='my_lab.png')
```
