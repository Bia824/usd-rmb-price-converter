export type ParsedQuoteRow = {
  category: string;
  model: string;
  storage: string;
  requirement: string;
  price: number | "";
  quantity: number | "";
  original: string;
};

export type TextQuoteParseResult = {
  rows: ParsedQuoteRow[];
  skipped: Array<{
    lineNumber: number;
    text: string;
    reason: string;
  }>;
};

export const TEXT_QUOTE_HEADERS = ["品类", "型号", "内存", "要求", "价格", "数量", "原文"];

const normalizeSpaces = (value: string) => value.replace(/\s+/g, " ").trim();

const normalizeLine = (value: string) =>
  normalizeSpaces(value.replace(/[：]/g, ":").replace(/[￥]/g, "¥"));

const parseNumber = (value: string) => Number(value.replace(/,/g, ""));

const isYearLikeModelNumber = (value: number) =>
  Number.isInteger(value) && value >= 1900 && value <= 2099;

const STORAGE_NUMBERS = ["16", "32", "64", "128", "256", "512", "1024"];
const STORAGE_NUMBER_PATTERN = "(?:16|32|64|128|256|512|1024)";
// Do not include 10 here: in phone quotations, "10+" is commonly a model
// suffix (for example Samsung 10+) rather than RAM followed by storage.
const MEMORY_COMBO_PATTERN = "(?:4|6|8|9|12|16|18|24)\\s*\\+\\s*(?:64|128|256|512|1024)";

const isPriceOnlyLine = (value: string) =>
  /^(?:[¥￥]\s*)?\d[\d,]*(?:\.\d+)?\s*(?:[¥￥])?$/.test(value.trim());

const prepareQuoteLines = (text: string) => {
  const sourceLines = text
    .split(/\r?\n/)
    .map((line, index) => ({ text: normalizeLine(line), lineNumber: index + 1 }))
    .filter((line) => line.text);

  const prepared: Array<{ text: string; lineNumber: number }> = [];

  sourceLines.forEach((line) => {
    const previous = prepared[prepared.length - 1];
    if (previous && /[¥￥]\s*$/.test(previous.text) && isPriceOnlyLine(line.text)) {
      previous.text = normalizeLine(`${previous.text}${line.text}`);
      return;
    }

    if (previous && !extractPrice(previous.text) && isPriceOnlyLine(line.text)) {
      previous.text = normalizeLine(`${previous.text} ${line.text}`);
      return;
    }

    prepared.push({ ...line });
  });

  return prepared;
};

const extractPrice = (line: string) => {
  const isFollowedByQuantityUnit = (match: RegExpMatchArray) => {
    const index = match.index ?? 0;
    const after = line.slice(index + match[0].length, index + match[0].length + 10);
    return /^\s*(?:pcs?|pieces?)\b/i.test(after);
  };

  const currencyBefore = line.match(/[¥￥]\s*(\d[\d,]*(?:\.\d+)?)/);
  const currencyAfter = line.match(/(\d[\d,]*(?:\.\d+)?)\s*[¥￥]/);
  const currencyAfterValue = currencyAfter ? parseNumber(currencyAfter[1]) : null;
  const currencyAfterLooksLikeCapacity =
    currencyAfterValue !== null && STORAGE_NUMBERS.includes(String(currencyAfterValue));

  if (
    currencyAfter &&
    !currencyBefore &&
    !isFollowedByQuantityUnit(currencyAfter) &&
    !currencyAfterLooksLikeCapacity
  ) {
    return {
      price: parseNumber(currencyAfter[1]),
      matchedText: currencyAfter[0],
    };
  }

  if (currencyBefore && !isFollowedByQuantityUnit(currencyBefore)) {
    return {
      price: parseNumber(currencyBefore[1]),
      matchedText: currencyBefore[0],
    };
  }

  const numericMatches = Array.from(line.matchAll(/\d[\d,]*(?:\.\d+)?/g));
  const candidates = numericMatches
    .map((match) => {
      const matchedText = match[0];
      const index = match.index ?? 0;
      const before = line.slice(Math.max(0, index - 2), index);
      const after = line.slice(index + matchedText.length, index + matchedText.length + 8);
      const value = parseNumber(matchedText);

      return {
        price: value,
        matchedText,
        isStorage:
          /^\s*(?:g|gb|tb)\b/i.test(after) ||
          /\+\s*$/.test(before) ||
          (STORAGE_NUMBERS.includes(matchedText) && /^\s+\d+\s*(?:pcs?|pieces?)\b/i.test(after)),
        isSize: /^\s*mm\b/i.test(after),
        isQuantity: /^\s*(?:pcs?|pieces?)\b/i.test(after),
        isModelCode: /[A-Za-z]-?$/.test(before) || /^-?[A-Za-z]/.test(after),
        isYearLikeModelNumber: isYearLikeModelNumber(value),
      };
    })
    .filter((candidate) =>
      candidate.price >= 100 &&
      candidate.price < 100000 &&
      !candidate.isStorage &&
      !candidate.isSize &&
      !candidate.isQuantity &&
      !candidate.isModelCode &&
      !candidate.isYearLikeModelNumber,
    );

  return candidates[candidates.length - 1] ?? null;
};

const splitQuoteEntries = (line: { text: string; lineNumber: number }) => {
  const parts = line.text
    .split(/\s+(?=[\-–—]\s*[A-Za-z])/)
    .map((part) => normalizeLine(part))
    .filter(Boolean);

  if (parts.length < 2) return [line];

  const quotedParts = parts.filter((part) => extractPrice(part));
  if (quotedParts.length < 2 || quotedParts.length !== parts.length) return [line];

  return parts.map((part) => ({
    text: part,
    lineNumber: line.lineNumber,
  }));
};

const extractQuantity = (line: string) => {
  const match = line.match(/(\d+)\s*(?:pcs?|pieces?)\b/i);
  if (!match) return { quantity: "" as const, matchedText: "" };

  return {
    quantity: Number(match[1]),
    matchedText: match[0],
  };
};

const extractStorage = (line: string) => {
  // Suppliers commonly abbreviate 1TB as "1T" and occasionally type "1TBG".
  // Keep the original matched text for model cleanup, but normalize the output
  // so Excel always receives the standard capacity label.
  const oneTerabyte = line.match(/(?:^|[^\d])(1\s*t(?:b(?:g)?)?)(?![A-Za-z])/i);
  if (oneTerabyte) {
    return {
      storage: "1TB",
      matchedText: oneTerabyte[1],
    };
  }

  const comboMatch = line.match(new RegExp(`(?:^|[^A-Za-z0-9])(${MEMORY_COMBO_PATTERN}\\s*(?:gb|g|tb)?)\\b`, "i"));
  if (comboMatch) {
    const comboIndex = comboMatch.index ?? 0;
    const comboText = comboMatch[1];
    const comboOffset = comboMatch[0].indexOf(comboText);
    const prefix = line.slice(0, comboIndex + comboOffset);
    if (!/\b(?:note|tab|pad|iphone|ipad|redmi|galaxy)\s*$/i.test(prefix)) {
      return {
        storage: comboText.replace(/\s+/g, "").toUpperCase(),
        matchedText: comboText,
      };
    }
  }

  const match = line.match(new RegExp(`${STORAGE_NUMBER_PATTERN}\\s*(?:gb|g|tb)\\b`, "i"));
  if (match) {
    return {
      storage: match[0].replace(/\s+/g, "").toUpperCase(),
      matchedText: match[0],
    };
  }

  const compactCapacity = line.match(new RegExp(`(?:^|[^\\d])(${STORAGE_NUMBER_PATTERN})\\s*(?=[¥￥])`, "i"));
  // In chat quotations the GB suffix is often omitted before a quantity, for
  // example "iPhone 16 Pro 256 10pcs". Treat that number as storage rather
  // than inventing a price.
  const bareCapacityBeforeQuantity = line.match(
    new RegExp(`(?:^|[^\\d])(${STORAGE_NUMBER_PATTERN})\\s*(?=\\d+\\s*(?:pcs?|pieces?)\\b)`, "i"),
  );
  if (bareCapacityBeforeQuantity) {
    return {
      storage: `${bareCapacityBeforeQuantity[1]}GB`,
      matchedText: bareCapacityBeforeQuantity[1],
    };
  }

  if (!compactCapacity) return { storage: "", matchedText: "" };

  return {
    storage: `${compactCapacity[1]}GB`,
    matchedText: compactCapacity[1],
  };
};

const extractRequirement = (line: string) => {
  const matches = Array.from(
    line.matchAll(/\b(?:LTE|GPS|cell|cellular|wi-?fi|5G|single\s*sim|dual\s*sim|[12]\s*sim)\b|\b\d+\s*mm\b/gi),
  ).map((match) => normalizeSpaces(match[0]));

  return Array.from(new Set(matches)).join(" ");
};

const inferCategory = (line: string) => {
  const isSamsungPhone = /\b(?:samsung|galaxy|[ams]\d{1,2}[a-z]*|note\s*\d+)/i.test(line);
  if (isSamsungPhone) return "手机";
  if (/\b(?:i?watch|watch)\b/i.test(line)) return "手表";
  if (/\bipad\b/i.test(line)) return "iPad";
  if (/\biphone\b/i.test(line)) return "手机";
  if (/\bnote|not\d+/i.test(line)) return "手机";
  if (/\bs\d{1,2}/i.test(line)) return "手机";
  return "";
};

const cleanModelText = (line: string) =>
  normalizeSpaces(
    line
      .replace(/[¥￥]/g, " ")
      .replace(/[:：]/g, " ")
      .replace(/\b(?:LTE|GPS|cell|cellular|wi-?fi|5G|single\s*sim|dual\s*sim|[12]\s*sim)\b/gi, " ")
      .replace(/\(\s*(?:\/\s*)+\)/g, " ")
      .replace(/\(\s*\)/g, " ")
      .replace(/\(\s*\/\s*/g, "( ")
      .replace(/\s*\/\s*\)/g, " )")
      .replace(/\s+\/\s+/g, " ")
      .replace(/\b\d+\s*mm\b/gi, " ")
      .replace(/\b(?:pcs?|pieces?)\b/gi, " "),
  );

const removeFirst = (line: string, value: string) => {
  if (!value) return line;
  return line.replace(value, " ");
};

const collapseRepeatedModelSegments = (model: string) => {
  const segments = model
    .split(/\s*[-–—]+\s*/)
    .map((segment) => normalizeSpaces(segment))
    .filter(Boolean);

  if (segments.length < 2) return model;

  const normalized = segments.map((segment) => segment.toLowerCase().replace(/\s+/g, ""));
  if (new Set(normalized).size === 1) return segments[0];

  return model;
};

const inferModel = (line: string, storage: string, storageMatchedText: string, priceMatchedText: string, quantityMatchedText: string) => {
  let model = line;
  model = removeFirst(model, priceMatchedText);
  model = removeFirst(model, quantityMatchedText);
  model = removeFirst(model, storageMatchedText);
  model = cleanModelText(model);
  model = model.replace(/^[\s\-–—]+/g, "").replace(/[\s\-–—]+$/g, "").trim();
  model = collapseRepeatedModelSegments(model);

  if (/\bipad\b/i.test(line)) {
    const match = line.match(
      /\b(?:apple\s+)?ipad\b(?:\s+(?!\d+\s*(?:gb|g|tb)\b)(?!wi-?fi\b)(?!cell(?:ular)?\b)[A-Za-z0-9.()]+)+/i,
    );
    if (match) return normalizeSpaces(match[0]);
  }

  if (/\b(?:i?watch|watch)\b/i.test(line)) {
    const match = line.match(/\b(?:i?watch|watch)\s+(?:ultra\s+\d+|series\s+\d+)/i);
    if (match) return normalizeSpaces(match[0]);
  }

  return model || storage;
};

export const parseTextQuoteLine = (line: string): ParsedQuoteRow => {
  const original = normalizeLine(line);
  const priceResult = extractPrice(original);
  const quantityResult = extractQuantity(original);
  const storageResult = extractStorage(original);
  const requirement = extractRequirement(original);
  const model = inferModel(
    original,
    storageResult.storage,
    storageResult.matchedText,
    priceResult?.matchedText ?? "",
    quantityResult.matchedText,
  );

  return {
    category: inferCategory(original),
    model,
    storage: storageResult.storage,
    requirement,
    price: priceResult?.price ?? "",
    quantity: quantityResult.quantity,
    original,
  };
};

const removeMatchedQuoteParts = (
  line: string,
  storageMatchedText: string,
  priceMatchedText: string,
  quantityMatchedText: string,
) =>
  cleanModelText(
    removeFirst(
      removeFirst(removeFirst(line, priceMatchedText), quantityMatchedText),
      storageMatchedText,
    ),
  )
    .replace(/[\s\-+/:：¥￥$]+/g, " ")
    .trim();

const isStorageOnlyQuote = (line: string, row: ParsedQuoteRow) => {
  if (row.price === "" || !row.storage) return false;

  const priceResult = extractPrice(line);
  const quantityResult = extractQuantity(line);
  const storageResult = extractStorage(line);
  return !removeMatchedQuoteParts(
    line,
    storageResult.matchedText,
    priceResult?.matchedText ?? "",
    quantityResult.matchedText,
  );
};

const isModelHeading = (line: string) =>
  /\b(?:iphone[\w+.-]*|ipad[\w+.-]*|iwatch[\w+.-]*|watch[\w+.-]*|galaxy[\w+.-]*|s\d{1,2}\b|note\d*\b|redmi\b)/i.test(line) &&
  !/系列|series/i.test(line);

// A heading carries only the shared model context. A model line with a
// capacity or quantity is still a quote row when its price is missing.
const hasQuoteRowDetails = (row: ParsedQuoteRow) => Boolean(row.storage || row.quantity !== "");

const isStandaloneBrandHeading = (line: string) => /^(?:samsung|apple|iphone)\s*:?$/i.test(line.trim());

const isQuoteRequestText = (line: string) =>
  /\b(?:need|want|looking\s+for|price|prices|models?|versions?)\b|报价|价格/i.test(line);

const extractHeadingRequirement = (line: string) => {
  const battery = line.match(/\b(?:8\d|9\d|100)\s*\+?\s*(?:%\s*)?(?:电池|battery\b)/i);
  return battery ? normalizeSpaces(battery[0]) : "";
};

const combineRequirements = (headingRequirement: string, rowRequirement: string) =>
  Array.from(new Set([headingRequirement, rowRequirement].filter(Boolean))).join(" ");

export const parseTextQuotes = (text: string): TextQuoteParseResult => {
  const rows: ParsedQuoteRow[] = [];
  const skipped: TextQuoteParseResult["skipped"] = [];

  let currentModel = "";
  let currentRequirement = "";

  prepareQuoteLines(text).flatMap(splitQuoteEntries).forEach((line) => {
    const row = parseTextQuoteLine(line.text);

    // Chat quotes often put a model on one line and its capacities/prices on
    // following lines. Treat that model line as context instead of exporting a
    // blank-price row, then apply it to capacity-only price lines.
    if (row.price === "") {
      if (isStandaloneBrandHeading(line.text)) {
        currentModel = "";
        currentRequirement = "";
        return;
      }

      if (!hasQuoteRowDetails(row) && isQuoteRequestText(line.text)) {
        skipped.push({
          lineNumber: line.lineNumber,
          text: line.text,
          reason: "报价说明，不是商品明细",
        });
        return;
      }

      if (isModelHeading(line.text) && !hasQuoteRowDetails(row)) {
        currentModel = row.model;
        return;
      }

      const headingRequirement = extractHeadingRequirement(line.text);
      if (headingRequirement) {
        currentRequirement = headingRequirement;
        return;
      }

      rows.push(row);
      return;
    }

    if (isStorageOnlyQuote(line.text, row) && currentModel) {
      row.model = currentModel;
    } else if (row.model) {
      currentModel = row.model;
    }

    row.requirement = combineRequirements(currentRequirement, row.requirement);
    rows.push(row);
  });

  return { rows, skipped };
};
