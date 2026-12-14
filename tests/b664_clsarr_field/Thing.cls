Attribute VB_Name = "Thing"
Option Explicit
' §56.64 (C2223 桶): 类数组元素 `arr(i)` 的 C 槽类型是 void*
' (`VB6_SA_AT(void*, arr, i)`)。字段读直接 `->` 是 C2223「left of '->' must
' point to struct/union」；修法是接收者类已推断出来时先 cast 回 vb6_cls_Thing*。
Public imageID As Long
