const digits = ["không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín"];

function threeDigits(value, full = false) {
  const hundreds = Math.floor(value / 100);
  const tens = Math.floor((value % 100) / 10);
  const ones = value % 10;
  const words = [];
  if (hundreds || full) words.push(`${digits[hundreds]} trăm`);
  if (tens > 1) {
    words.push(`${digits[tens]} mươi`);
    if (ones === 1) words.push("mốt");
    else if (ones === 4) words.push("tư");
    else if (ones === 5) words.push("lăm");
    else if (ones) words.push(digits[ones]);
  } else if (tens === 1) {
    words.push("mười");
    if (ones === 5) words.push("lăm");
    else if (ones) words.push(digits[ones]);
  } else if (ones) {
    if (hundreds || full) words.push("lẻ");
    words.push(digits[ones]);
  }
  return words.join(" ");
}

export function numberToVietnamese(value) {
  let number = Math.round(Number(value));
  if (number === 0) return "Không đồng";
  const scales = ["", "nghìn", "triệu", "tỷ"];
  const groups = [];
  while (number > 0) {
    groups.push(number % 1000);
    number = Math.floor(number / 1000);
  }
  const words = [];
  for (let index = groups.length - 1; index >= 0; index -= 1) {
    const group = groups[index];
    if (!group) continue;
    words.push(threeDigits(group, index < groups.length - 1 && group < 100));
    if (scales[index]) words.push(scales[index]);
  }
  const result = `${words.join(" ")} đồng`;
  return result[0].toUpperCase() + result.slice(1);
}

export function outputFolderName(unit) {
  const [, month, day] = unit.dateIso.split("-");
  return `${day}${month}_${unit.name.replace(/[<>:"/\\|?*]/g, "_")}`;
}
