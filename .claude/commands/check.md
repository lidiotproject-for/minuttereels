---
description: 소요량 파일 하나로 16개 브랜드 원가서 만들어 보고 문제 찾기
---
소요량 파일: $ARGUMENTS (비어 있으면 data/samples/중국전달소요량.xlsx)
1. 16개 브랜드 모두 costsheet.generator.generate() 로 만들고 recalc 로 재계산.
2. 브랜드마다: 오류(#DIV/0!·#REF!·#NAME?), 부자재가 한 덩어리로 순서대로 들어갔는지(rules.ACC_ORDER),
   업체 칸 중국/국내, 확인필요(노란 칸) 개수를 표로 정리.
3. 결과 파일은 output/검사_<날짜>/ 에 저장하고, 고칠 점을 쉬운 말로 알려줘. 코드는 내가 말하기 전엔 고치지 마.
