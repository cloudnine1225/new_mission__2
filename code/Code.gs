function onEdit(e) {
  if (!e) return;
  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  const col = e.range.getColumn();
  if (!["문법문제", "어휘문제"].includes(sheet.getName())) return;
  if (row < 2 || col !== 9) return;
  const myAnswer = String(e.range.getValue()).trim().toUpperCase();
  const correctAnswer = String(sheet.getRange(row, 10).getValue()).trim().toUpperCase();
  const result = sheet.getRange(row, 13);
  if (!myAnswer || !correctAnswer) {
    result.clearContent();
    result.setBackground(null);
    return;
  }
  if (myAnswer === correctAnswer) {
    result.setValue("정답");
    result.setBackground("#D9EAD3");
  } else {
    result.setValue("오답");
    result.setBackground("#F4CCCC");
  }
}
