# 머메이드 예시

```mermaid
flowchart LR
  A[시작] --> B{확인?}
  B -->|예| C[저장]
  B -->|아니오| D[다시 쓰기]
```

```mermaid
sequenceDiagram
  사용자->>한장: 문서 열기
  한장-->>사용자: 그림 보여 주기
```

```mermaid
pie title 비율
  "가" : 40
  "나" : 60
```

```mermaid
flowchart LR
  A --> 
```

```js
console.log("보통 코드 블록");
```
