# آزمون نمودار فرآیندی

## ۱. جریان بررسی درخواست

```text diagram=process_flow direction=TB
title: بررسی درخواست آزمایشی
node start [shape=terminator]: شروع
node review [shape=process]: بررسی اولیه
node decision [shape=decision]: نیاز به اصلاح؟
node revise [shape=process]: اصلاح درخواست
node approve [shape=process]: ثبت نتیجه
node end [shape=terminator]: پایان
edge start -> review
edge review -> decision
edge decision -> revise [label="بله"]
edge decision -> approve [label="خیر"]
edge revise -> approve
edge approve -> end
```
