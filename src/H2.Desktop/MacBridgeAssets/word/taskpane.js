(function () {
  const statusEl = document.getElementById("status");
  const reconnectButton = document.getElementById("reconnectButton");
  const FORMAT_VN_THOUSANDS = "#.###VN";
  const FORMAT_EN_THOUSANDS = "#.###EN";
  let socket = null;

  function setStatus(text) {
    statusEl.textContent = text;
  }

  function escapeXml(value) {
    return String(value || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function normalizeColor(value) {
    const color = String(value || "").trim();
    return /^#[0-9a-f]{6}$/i.test(color) ? color.toUpperCase() : null;
  }

  function normalizeWordText(value) {
    return String(value == null ? "" : value)
      .replace(/_x005f_x000d__x005f_x000a_/gi, "\n")
      .replace(/_x005f_x000a__x005f_x000d_/gi, "\n")
      .replace(/_x005f_x000d_(?:\r\n?|\n)/gi, "\n")
      .replace(/_x000d_(?:_x000a_|\r\n?|\n)/gi, "\n")
      .replace(/_x005f_x000[ad]_/gi, "\n")
      .replace(/_x000[ad]_/gi, "\n")
      .replace(/\r\n?/g, "\n");
  }

  function resultTextOoxml(value) {
    return normalizeWordText(value)
      .split("\n")
      .map((line, index) => `${index > 0 ? "<w:br/>" : ""}<w:t xml:space="preserve">${escapeXml(line)}</w:t>`)
      .join("");
  }

  function fieldOoxml(fieldCode, displayText, resultColorHex) {
    const code = escapeXml(` MERGEFIELD ${fieldCode} `);
    const text = resultTextOoxml(displayText || fieldCode);
    const color = normalizeColor(resultColorHex);
    const resultProperties = color ? `<w:rPr><w:color w:val="${color.slice(1)}"/></w:rPr>` : "";
    return [
      '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:fldChar w:fldCharType="begin"/></w:r>',
      `<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:instrText xml:space="preserve">${code}</w:instrText></w:r>`,
      '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:fldChar w:fldCharType="separate"/></w:r>',
      `<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${resultProperties}${text}</w:r>`,
      '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:fldChar w:fldCharType="end"/></w:r>'
    ].join("");
  }

  async function insertMergeField(command) {
    const fieldCode = command.fieldCode || "";
    if (!fieldCode) {
      return {
        totalFields: 0,
        updatedFields: 0,
        results: [],
        message: "Field code is empty."
      };
    }

    try {
      await Word.run(async context => {
        const selection = context.document.getSelection();
        selection.insertOoxml(fieldOoxml(fieldCode, command.displayText, command.resultColorHex), Word.InsertLocation.replace);
        await context.sync();
      });
      const message = `Da chen MERGEFIELD ${fieldCode}`;
      setStatus(message);
      return {
        totalFields: 1,
        updatedFields: 1,
        results: [],
        message
      };
    } catch (error) {
      await Word.run(async context => {
        const inserted = context.document.getSelection().insertText(`<<${fieldCode}>>`, Word.InsertLocation.replace);
        const color = normalizeColor(command.resultColorHex);
        if (color) inserted.font.color = color;
        await context.sync();
      });
      const message = `Da chen text field ${fieldCode}. Office.js khong cho chen OOXML field tren ban Word nay.`;
      setStatus(message);
      return {
        totalFields: 1,
        updatedFields: 0,
        results: [{
          name: fieldCode,
          updated: false,
          newValue: null,
          error: "insert_ooxml_failed"
        }],
        message
      };
    }
  }

  function normalizeFieldValues(fieldValues) {
    const result = new Map();
    Object.keys(fieldValues || {}).forEach(key => {
      const rawValue = fieldValues[key];
      const values = Array.isArray(rawValue)
        ? rawValue.map(normalizeWordText)
        : [normalizeWordText(rawValue)];

      result.set(String(key || "").trim().toLowerCase(), values);
    });

    return result;
  }

  function parseMergeFieldCode(code) {
    const rawCode = String(code || "");
    const mergeMatch = rawCode.match(/\bMERGEFIELD\b\s+(?:"([^"]+)"|([^\s\\]+))/i);
    if (!mergeMatch) return null;

    const formatMatch = rawCode.match(/\\@\s*(?:"([^"]*)"|([^\s\\]+))/i);
    return {
      name: String(mergeMatch[1] || mergeMatch[2] || "").trim(),
      format: formatMatch ? normalizeFieldFormat(formatMatch[1] || formatMatch[2] || "") : "",
      rawCode
    };
  }

  function rewriteMergeFieldCode(code, name, format) {
    const fieldName = String(name || "").trim();
    if (!fieldName) throw new Error("Ten field khong duoc de trong.");

    const nameToken = /[\s\\"]/g.test(fieldName)
      ? `"${fieldName.replace(/"/g, '""')}"`
      : fieldName;
    let rewritten = String(code || "").replace(
      /(\bMERGEFIELD\s+)(?:"[^"]+"|[^\s\\]+)/i,
      `$1${nameToken}`);
    rewritten = rewritten.replace(/\s*\\@\s*(?:"[^"]*"|[^\s\\]+)/i, "");

    const fieldFormat = normalizeFieldFormat(format);
    if (!fieldFormat) return rewritten;
    const trailing = (rewritten.match(/\s*$/) || [""])[0];
    const body = rewritten.slice(0, rewritten.length - trailing.length);
    return `${body} \\@ "${fieldFormat.replace(/"/g, '""')}"${trailing}`;
  }

  function formatDefault(value) {
    const text = normalizeWordText(value);
    return /^-?\d+$/.test(text)
      ? String(Number.parseInt(text, 10)).padStart(2, "0")
      : text;
  }

  function isNumberFormat(format) {
    let key = String(format || "").trim().toUpperCase();
    if (/(VN|VI|EN)$/.test(key)) key = key.slice(0, -2);
    return /^[#0][#0.,]+$/.test(key) && /[.,]/.test(key);
  }

  function normalizeFormatItem(format) {
    let key = String(format || "").trim().toUpperCase();
    if (key.endsWith("VI") && isNumberFormat(key)) {
      key = `${key.slice(0, -2)}VN`;
    }
    return key;
  }

  function splitFormatItems(format) {
    const text = String(format || "");
    const result = [];
    let current = "";

    for (let index = 0; index < text.length; index += 1) {
      const character = text[index];
      if (character === ",") {
        const prefix = current.trim();
        let nextIndex = index + 1;
        while (nextIndex < text.length && /\s/.test(text[nextIndex])) nextIndex += 1;
        const isNumericComma = /^[#0.,]+$/.test(prefix) && /[#0]/.test(text[nextIndex] || "");
        if (!isNumericComma) {
          if (prefix) result.push(prefix);
          current = "";
          continue;
        }
      }

      current += character;
    }

    if (current.trim()) result.push(current.trim());
    return result;
  }

  function normalizeFieldFormat(format) {
    return splitFormatItems(format).map(normalizeFormatItem).join(",");
  }

  function splitFormatType(formatType) {
    const text = normalizeFormatItem(formatType);
    const suffix = text.slice(-2);
    if (/^(vn|vi|en)$/i.test(suffix)) {
      return {
        pattern: text.slice(0, -2).trim(),
        type: /^en$/i.test(suffix) ? "EN" : "VN"
      };
    }

    return {
      pattern: text,
      type: "VN"
    };
  }

  function parseDateValue(value) {
    const text = String(value || "").trim();
    if (/^\d+(?:\.\d+)?$/.test(text)) {
      const oaDate = Number.parseFloat(text);
      if (oaDate >= 1 && oaDate <= 2958465) {
        const baseDate = new Date(1899, 11, 30);
        baseDate.setTime(baseDate.getTime() + Math.round(oaDate * 86400000));
        return baseDate;
      }
    }

    let match = text.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
    if (match) {
      return new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
    }

    match = text.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
    if (match) {
      return new Date(Number(match[3]), Number(match[2]) - 1, Number(match[1]));
    }

    const parsed = new Date(text);
    return Number.isNaN(parsed.getTime()) ? null : parsed;
  }

  function applyDateFormat(dateValue, format) {
    const day = String(dateValue.getDate()).padStart(2, "0");
    const month = dateValue.getMonth() + 1;
    const paddedMonth = String(month).padStart(2, "0");
    const year = String(dateValue.getFullYear());

    switch (normalizeFormatItem(format)) {
      case "DD/MM/YYYY":
        return `${day}/${paddedMonth}/${year}`;
      case "DD_MM_YYYY":
        return `Ngay ${day} thang ${paddedMonth} nam ${year}`;
      case "DD":
        return day;
      case "MM":
        return paddedMonth;
      case "YYYY":
        return year;
      default:
        return dateValue.toLocaleDateString("vi-VN");
    }
  }

  function parseNumberValue(value) {
    let text = String(value || "").trim().replace(/\s+/g, "");
    if (!text) return null;

    const lastComma = text.lastIndexOf(",");
    const lastDot = text.lastIndexOf(".");
    if (lastComma >= 0 && lastDot >= 0) {
      const decimalSeparator = lastComma > lastDot ? "," : ".";
      const groupSeparator = decimalSeparator === "," ? "." : ",";
      text = text.replace(new RegExp(`\\${groupSeparator}`, "g"), "").replace(decimalSeparator, ".");
    } else if (lastComma >= 0) {
      const commaCount = (text.match(/,/g) || []).length;
      const trailing = text.length - lastComma - 1;
      text = commaCount > 1 || trailing === 3 ? text.replace(/,/g, "") : text.replace(",", ".");
    } else if (lastDot >= 0) {
      const dotCount = (text.match(/\./g) || []).length;
      text = dotCount > 1 ? text.replace(/\./g, "") : text;
    }

    const parsed = Number.parseFloat(text);
    return Number.isNaN(parsed) ? null : parsed;
  }

  function numberOptionsForPattern(pattern) {
    const dot = pattern.lastIndexOf(".");
    const comma = pattern.lastIndexOf(",");
    if (dot < 0 && comma < 0) {
      return { useGrouping: false, minimumFractionDigits: 0, maximumFractionDigits: 0 };
    }

    if (dot >= 0 && comma >= 0) {
      const decimalIndex = Math.max(dot, comma);
      const decimalPart = pattern.slice(decimalIndex + 1);
      return {
        useGrouping: true,
        minimumFractionDigits: (decimalPart.match(/0/g) || []).length,
        maximumFractionDigits: (decimalPart.match(/[#0]/g) || []).length
      };
    }

    const separatorIndex = Math.max(dot, comma);
    const leading = pattern.slice(0, separatorIndex);
    const trailing = pattern.slice(separatorIndex + 1);
    if (leading === "0") {
      return {
        useGrouping: false,
        minimumFractionDigits: (trailing.match(/0/g) || []).length,
        maximumFractionDigits: (trailing.match(/[#0]/g) || []).length
      };
    }

    return { useGrouping: true, minimumFractionDigits: 0, maximumFractionDigits: 0 };
  }

  function applyNumberFormat(numberValue, format) {
    const split = splitFormatType(format);
    const culture = split.type === "EN" ? "en-US" : "vi-VN";
    return new Intl.NumberFormat(culture, numberOptionsForPattern(split.pattern)).format(numberValue);
  }

  function applyMergeFormat(primaryValue, format, values) {
    let result = normalizeWordText(primaryValue);
    if (!format || !String(format).trim()) return formatDefault(result);

    splitFormatItems(normalizeFieldFormat(format))
      .forEach(item => {
        const rutgonMatch = item.match(/^RUTGON(\d+)$/);
        if (rutgonMatch) {
          const index = Number.parseInt(rutgonMatch[1], 10);
          if (Array.isArray(values) && index + 1 < values.length) {
            result = normalizeWordText(values[index + 1]);
          }
          return;
        }

        if (item === "UPPER") {
          result = result.toLocaleUpperCase("vi-VN");
          return;
        }

        const isDateFormat = /^(DD\/MM\/YYYY|DD_MM_YYYY|DD|MM|YYYY)$/.test(item);
        const dateValue = isDateFormat ? parseDateValue(result) : null;
        if (dateValue) {
          result = applyDateFormat(dateValue, item);
          return;
        }

        if (isNumberFormat(item)) {
          const numberValue = parseNumberValue(result);
          if (numberValue != null) {
            result = applyNumberFormat(numberValue, item);
          }
        }
      });

    return normalizeWordText(result);
  }

  async function updateFieldCollection(context, fields, location, valueMap, results, resultColorHex) {
    try {
      fields.load("items/code");
      await context.sync();
    } catch (error) {
      return;
    }

    for (const field of fields.items) {
      const parsed = parseMergeFieldCode(field.code);
      if (!parsed || !parsed.name) continue;

      const values = valueMap.get(parsed.name.toLowerCase());
      if (!values || values.length === 0) {
        results.push({
          name: parsed.name,
          updated: false,
          newValue: null,
          error: "missing_value"
        });
        continue;
      }

      const newValue = applyMergeFormat(values[0], parsed.format, values);
      try {
        field.result.insertText(newValue, Word.InsertLocation.replace);
        const color = normalizeColor(resultColorHex);
        if (color) field.result.font.color = color;
        results.push({
          name: parsed.name,
          updated: true,
          newValue,
          error: null
        });
      } catch (error) {
        results.push({
          name: parsed.name,
          updated: false,
          newValue,
          error: error && error.message ? error.message : "update_failed"
        });
      }
    }

    await context.sync();
  }

  async function updateSectionFields(context, getFields, location, valueMap, results, resultColorHex) {
    try {
      await updateFieldCollection(context, getFields(), location, valueMap, results, resultColorHex);
    } catch (error) {
      return;
    }
  }

  async function updateMergeFields(command) {
    if (!Office.context.requirements.isSetSupported("WordApi", "1.4")) {
      return {
        totalFields: 0,
        updatedFields: 0,
        results: [],
        message: "WordApi 1.4 is required for direct MERGEFIELD update on macOS."
      };
    }

    const valueMap = normalizeFieldValues(command.fieldValues);
    const results = [];

    let selectedOnly = false;
    await Word.run(async context => {
      const selection = context.document.getSelection();
      selection.load("isEmpty");
      await context.sync();
      selectedOnly = !selection.isEmpty;
      if (selectedOnly) {
        await updateFieldCollection(context, selection.fields, "selection", valueMap, results, command.resultColorHex);
        return;
      }

      await updateFieldCollection(context, context.document.body.fields, "body", valueMap, results, command.resultColorHex);

      const sections = context.document.sections;
      sections.load("items");
      await context.sync();

      for (let index = 0; index < sections.items.length; index += 1) {
        const section = sections.items[index];
        for (const type of ["Primary", "FirstPage", "EvenPages"]) {
          await updateSectionFields(context, () => section.getHeader(type).fields, `header:${index + 1}:${type}`, valueMap, results, command.resultColorHex);
          await updateSectionFields(context, () => section.getFooter(type).fields, `footer:${index + 1}:${type}`, valueMap, results, command.resultColorHex);
        }
      }
    });

    const updatedFields = results.filter(result => result.updated).length;
    const scope = selectedOnly ? "trong vung dang chon" : "trong file Word dang mo";
    const message = `Da update ${updatedFields}/${results.length} MERGEFIELD ${scope}.`;
    setStatus(message);
    return {
      totalFields: results.length,
      updatedFields,
      results,
      message
    };
  }

  async function readFieldCollection(context, fields, location, results) {
    try {
      fields.load("items/code");
      await context.sync();
    } catch (error) {
      return;
    }

    for (const field of fields.items) field.result.load("text");
    await context.sync();

    for (const field of fields.items) {
      const parsed = parseMergeFieldCode(field.code);
      if (!parsed || !parsed.name) continue;
      results.push({
        name: parsed.name,
        format: parsed.format,
        rawCode: parsed.rawCode,
        resultText: field.result.text || "",
        location,
        index: results.length,
        selected: false,
        updated: false,
        newValue: null,
        error: null
      });
    }
  }

  async function readSectionFieldCollection(context, getFields, location, results) {
    try {
      await readFieldCollection(context, getFields(), location, results);
    } catch (error) {
      return;
    }
  }

  async function readAllMergeFields(context) {
    const results = [];
    await readFieldCollection(context, context.document.body.fields, "body", results);

    const sections = context.document.sections;
    sections.load("items");
    await context.sync();
    for (let index = 0; index < sections.items.length; index += 1) {
      const section = sections.items[index];
      for (const type of ["Primary", "FirstPage", "EvenPages"]) {
        await readSectionFieldCollection(context, () => section.getHeader(type).fields, `header:${index + 1}:${type}`, results);
        await readSectionFieldCollection(context, () => section.getFooter(type).fields, `footer:${index + 1}:${type}`, results);
      }
    }

    return results;
  }

  async function getMergeFields() {
    let results = [];
    await Word.run(async context => {
      results = await readAllMergeFields(context);
    });
    return {
      totalFields: results.length,
      updatedFields: 0,
      results,
      message: `Da doc ${results.length} MERGEFIELD.`
    };
  }

  async function updateSingleFieldCollection(context, fields, command, state) {
    if (state.updated) return;
    try {
      fields.load("items/code");
      await context.sync();
    } catch (error) {
      return;
    }

    for (const field of fields.items) {
      const parsed = parseMergeFieldCode(field.code);
      if (!parsed) continue;
      const currentIndex = state.index;
      state.index += 1;
      if (currentIndex !== Number(command.fieldIndex)) continue;

      const rewritten = rewriteMergeFieldCode(field.code, command.fieldName, command.fieldFormat);
      field.code = rewritten;
      state.updated = true;
      state.result = {
        name: String(command.fieldName || "").trim(),
        format: normalizeFieldFormat(command.fieldFormat),
        rawCode: rewritten,
        location: state.location,
        index: currentIndex,
        selected: false,
        updated: true,
        newValue: null,
        error: null
      };
      await context.sync();
      return;
    }
  }

  async function updateSingleSectionFieldCollection(context, getFields, command, state) {
    try {
      await updateSingleFieldCollection(context, getFields(), command, state);
    } catch (error) {
      return;
    }
  }

  async function updateMergeField(command) {
    const state = { index: 0, updated: false, result: null, location: "body" };
    await Word.run(async context => {
      await updateSingleFieldCollection(context, context.document.body.fields, command, state);
      const sections = context.document.sections;
      sections.load("items");
      await context.sync();

      for (let index = 0; index < sections.items.length && !state.updated; index += 1) {
        const section = sections.items[index];
        for (const type of ["Primary", "FirstPage", "EvenPages"]) {
          state.location = `header:${index + 1}:${type}`;
          await updateSingleSectionFieldCollection(context, () => section.getHeader(type).fields, command, state);
          state.location = `footer:${index + 1}:${type}`;
          await updateSingleSectionFieldCollection(context, () => section.getFooter(type).fields, command, state);
          if (state.updated) break;
        }
      }

      if (!state.updated) throw new Error("Field da chon khong con ton tai.");
      if (typeof context.document.save === "function") context.document.save();
      await context.sync();
    });

    return {
      totalFields: 1,
      updatedFields: 1,
      results: [state.result],
      message: "Da luu ten va dinh dang field."
    };
  }

  async function getSelectedMergeField() {
    let selectedResult = null;
    await Word.run(async context => {
      const selectionFields = context.document.getSelection().fields;
      selectionFields.load("items/code");
      await context.sync();
      if (selectionFields.items.length === 0) return;

      const selectedField = selectionFields.items[0];
      selectedField.result.load("text");
      await context.sync();
      const parsed = parseMergeFieldCode(selectedField.code);
      if (!parsed) return;

      const allFields = await readAllMergeFields(context);
      selectedResult = allFields.find(field =>
        field.rawCode === parsed.rawCode && field.resultText === selectedField.result.text)
        || allFields.find(field =>
          field.name.toLowerCase() === parsed.name.toLowerCase() &&
          normalizeFieldFormat(field.format) === normalizeFieldFormat(parsed.format))
        || null;
      if (selectedResult) selectedResult.selected = true;
    });

    return {
      totalFields: selectedResult ? 1 : 0,
      updatedFields: 0,
      results: selectedResult ? [selectedResult] : [],
      message: null
    };
  }

  async function getSections() {
    let sectionCount = 0;
    await Word.run(async context => {
      const sections = context.document.sections;
      sections.load("items");
      await context.sync();
      sectionCount = sections.items.length;
    });

    return {
      totalFields: 0,
      updatedFields: 0,
      results: [],
      sections: Array.from({ length: sectionCount }, (_, index) => ({
        index,
        name: `Section ${index + 1}`
      })),
      message: `Da doc ${sectionCount} section.`
    };
  }

  async function navigateSection(command) {
    const targetIndex = Number(command.sectionIndex);
    if (!Number.isInteger(targetIndex) || targetIndex < 0) {
      throw new Error("Section khong hop le.");
    }
    if (!Office.context.requirements.isSetSupported("WordApi", "1.3")) {
      throw new Error("Dieu huong Section can WordApi 1.3 tro len.");
    }

    await Word.run(async context => {
      const sections = context.document.sections;
      sections.load("items");
      await context.sync();
      if (targetIndex >= sections.items.length) {
        throw new Error("Section da chon khong con ton tai.");
      }

      sections.items[targetIndex].body.getRange("Start").select();
      await context.sync();
    });

    return {
      totalFields: 0,
      updatedFields: 0,
      results: [],
      message: `Da chuyen den Section ${targetIndex + 1}.`
    };
  }

  async function navigateFieldCollection(context, fields, command, state) {
    if (state.found) return;
    try {
      fields.load("items/code");
      await context.sync();
    } catch (error) {
      return;
    }

    for (const field of fields.items) {
      const parsed = parseMergeFieldCode(field.code);
      if (!parsed || !parsed.name) continue;
      const currentIndex = state.index;
      state.index += 1;
      if (currentIndex !== Number(command.fieldIndex)) continue;

      field.result.select();
      state.found = true;
      state.name = parsed.name;
      await context.sync();
      return;
    }
  }

  async function navigateSectionFieldCollection(context, getFields, command, state) {
    try {
      await navigateFieldCollection(context, getFields(), command, state);
    } catch (error) {
      return;
    }
  }

  async function navigateMergeField(command) {
    const targetIndex = Number(command.fieldIndex);
    if (!Number.isInteger(targetIndex) || targetIndex < 0) {
      throw new Error("Field khong hop le.");
    }

    const state = { index: 0, found: false, name: "" };
    await Word.run(async context => {
      await navigateFieldCollection(context, context.document.body.fields, command, state);
      const sections = context.document.sections;
      sections.load("items");
      await context.sync();

      for (let index = 0; index < sections.items.length && !state.found; index += 1) {
        const section = sections.items[index];
        for (const type of ["Primary", "FirstPage", "EvenPages"]) {
          await navigateSectionFieldCollection(context, () => section.getHeader(type).fields, command, state);
          await navigateSectionFieldCollection(context, () => section.getFooter(type).fields, command, state);
          if (state.found) break;
        }
      }

      if (!state.found) throw new Error("Field da chon khong con ton tai.");
    });

    return {
      totalFields: 1,
      updatedFields: 0,
      results: [],
      message: `Da chuyen den field ${state.name}.`
    };
  }

  async function colorFieldCollection(context, fields, resultColorHex, results) {
    const color = normalizeColor(resultColorHex);
    if (!color) return;

    try {
      fields.load("items/code");
      await context.sync();
    } catch (error) {
      return;
    }

    for (const field of fields.items) {
      const parsed = parseMergeFieldCode(field.code);
      if (!parsed) continue;
      field.result.font.color = color;
      results.push({ name: parsed.name, updated: true, newValue: null, error: null });
    }
    await context.sync();
  }

  async function applyFieldColor(command) {
    const results = [];
    await Word.run(async context => {
      await colorFieldCollection(context, context.document.body.fields, command.resultColorHex, results);
      const sections = context.document.sections;
      sections.load("items");
      await context.sync();

      for (let index = 0; index < sections.items.length; index += 1) {
        const section = sections.items[index];
        for (const type of ["Primary", "FirstPage", "EvenPages"]) {
          await colorFieldCollection(context, section.getHeader(type).fields, command.resultColorHex, results);
          await colorFieldCollection(context, section.getFooter(type).fields, command.resultColorHex, results);
        }
      }
    });

    const message = `Da doi mau ${results.length} MERGEFIELD.`;
    setStatus(message);
    return { totalFields: results.length, updatedFields: results.length, results, message };
  }

  function migratedFieldCode(code, mappings) {
    const parsed = parseMergeFieldCode(code);
    if (!parsed || !parsed.name) return null;

    const mapping = (Array.isArray(mappings) ? mappings : []).find(item =>
      item && typeof item.oldField === "string" &&
      item.oldField.trim().toUpperCase() === parsed.name.trim().toUpperCase());
    if (!mapping || typeof mapping.newField !== "string" || !mapping.newField.trim()) return null;

    const name = mapping.newField.trim();
    if (name === parsed.name) return null;
    const encodedName = /\s/.test(name) ? `"${name.replace(/"/g, '""')}"` : name;

    return String(code).replace(/(\bMERGEFIELD\s+)(?:"[^"]+"|[^\s\\]+)/i, `$1${encodedName}`);
  }

  async function migrateFieldCollection(context, fields, mappings, results) {
    try {
      fields.load("items/code");
      await context.sync();
    } catch (error) {
      return;
    }

    for (const field of fields.items) {
      const newCode = migratedFieldCode(field.code, mappings);
      if (!newCode) continue;
      field.code = newCode;
      const parsed = parseMergeFieldCode(newCode);
      results.push({ name: parsed ? parsed.name : "", updated: true, newValue: null, error: null });
    }
    await context.sync();
  }

  async function migrateLegacyFields(command) {
    if (!Office.context.requirements.isSetSupported("WordApi", "1.5")) {
      throw new Error("UpdateVerNew can WordApi 1.5 tro len.");
    }

    const results = [];
    const mappings = command && Array.isArray(command.fieldNameMappings)
      ? command.fieldNameMappings
      : [];
    await Word.run(async context => {
      await migrateFieldCollection(context, context.document.body.fields, mappings, results);
      const sections = context.document.sections;
      sections.load("items");
      await context.sync();
      for (const section of sections.items) {
        for (const type of ["Primary", "FirstPage", "EvenPages"]) {
          await migrateFieldCollection(context, section.getHeader(type).fields, mappings, results);
          await migrateFieldCollection(context, section.getFooter(type).fields, mappings, results);
        }
      }
    });

    const message = `Da doi ${results.length} field sang ten moi.`;
    setStatus(message);
    return { totalFields: results.length, updatedFields: results.length, results, message };
  }

  async function toggleFieldCollection(context, fields, state, results) {
    try {
      fields.load("items/code,items/showCodes");
      await context.sync();
    } catch (error) {
      return;
    }

    for (const field of fields.items) {
      const parsed = parseMergeFieldCode(field.code);
      if (!parsed) continue;
      if (state.value == null) state.value = !field.showCodes;
      field.showCodes = state.value;
      results.push({ name: parsed.name, updated: true, newValue: null, error: null });
    }
    await context.sync();
  }

  async function toggleFieldCodes() {
    if (!Office.context.requirements.isSetSupported("WordApi", "1.5")) {
      throw new Error("Show/Hide can WordApi 1.5 tro len.");
    }

    const results = [];
    const state = { value: null };
    await Word.run(async context => {
      await toggleFieldCollection(context, context.document.body.fields, state, results);
      const sections = context.document.sections;
      sections.load("items");
      await context.sync();
      for (const section of sections.items) {
        for (const type of ["Primary", "FirstPage", "EvenPages"]) {
          await toggleFieldCollection(context, section.getHeader(type).fields, state, results);
          await toggleFieldCollection(context, section.getFooter(type).fields, state, results);
        }
      }
    });

    const message = state.value ? "Dang hien ma field." : "Dang hien ket qua field.";
    setStatus(message);
    return { totalFields: results.length, updatedFields: results.length, results, message };
  }

  function normalizeDocumentPath(value) {
    let text = String(value || "").trim();
    if (!text) return "";
    try {
      if (/^file:/i.test(text)) text = decodeURIComponent(new URL(text).pathname);
    } catch (error) {
    }
    return text.replace(/^\/(?:[A-Za-z]:\/)/, match => match.slice(1)).replace(/\\/g, "/").toLowerCase();
  }

  function isTargetDocument(command) {
    const target = normalizeDocumentPath(command && command.sourcePath);
    if (!target) return true;
    const current = normalizeDocumentPath(Office.context.document.url);
    if (!current) return true;
    return current === target;
  }

  function sendCommandResult(commandId, result) {
    if (!commandId || !socket || socket.readyState !== WebSocket.OPEN) return;

    socket.send(JSON.stringify({
      type: "commandResult",
      commandId,
      totalFields: result.totalFields || 0,
      updatedFields: result.updatedFields || 0,
      results: result.results || [],
      message: result.message || null,
      sections: result.sections || null
    }));
  }

  async function runCommand(command, commandId) {
    try {
      let result = null;
      if (command.type === "insertMergeField") {
        result = await insertMergeField(command);
      } else if (command.type === "updateMergeFields") {
        result = await updateMergeFields(command);
      } else if (command.type === "applyFieldColor") {
        result = await applyFieldColor(command);
      } else if (command.type === "migrateLegacyFields") {
        result = await migrateLegacyFields(command);
      } else if (command.type === "toggleFieldCodes") {
        result = await toggleFieldCodes(command);
      } else if (command.type === "getMergeFields") {
        result = await getMergeFields(command);
      } else if (command.type === "updateMergeField") {
        result = await updateMergeField(command);
      } else if (command.type === "getSelectedMergeField") {
        result = await getSelectedMergeField(command);
      } else if (command.type === "getSections") {
        result = await getSections(command);
      } else if (command.type === "navigateSection") {
        result = await navigateSection(command);
      } else if (command.type === "navigateMergeField") {
        result = await navigateMergeField(command);
      } else if (command.type === "documentUpdated") {
        setStatus(command.message || "Tai lieu da duoc update.");
        result = {
          totalFields: 0,
          updatedFields: 0,
          results: [],
          message: command.message || "Tai lieu da duoc update."
        };
      }

      if (result) sendCommandResult(commandId, result);
    } catch (error) {
      const message = error && error.message ? error.message : String(error);
      setStatus(`Loi Word bridge: ${message}`);
      sendCommandResult(commandId, {
        totalFields: 0,
        updatedFields: 0,
        results: [{
          name: "",
          updated: false,
          newValue: null,
          error: message
        }],
        message
      });
    }
  }

  function connect() {
    if (socket && socket.readyState === WebSocket.OPEN) return;

    const protocol = location.protocol === "https:" ? "wss:" : "ws:";
    socket = new WebSocket(`${protocol}//${location.host}/wordbridge`);
    setStatus("Dang ket noi voi H2...");

    socket.addEventListener("open", () => {
      setStatus("Da ket noi. Chon file Word trong H2 de lien ket, double-click field de chen, hoac bam Update de cap nhat file dang mo.");
      socket.send(JSON.stringify({ type: "ready", host: "Word" }));
    });

    socket.addEventListener("message", event => {
      const envelope = JSON.parse(event.data);
      const command = envelope.command || envelope;
      if (!command || !command.type) return;
      if (!isTargetDocument(command)) return;

      runCommand(command, envelope.commandId);
    });

    socket.addEventListener("close", () => setStatus("Mat ket noi voi app H2. Mo app H2 va bam ket noi lai."));
    socket.addEventListener("error", () => setStatus("Khong ket noi duoc H2 bridge."));
  }

  if (globalThis.__H2_WORD_FORMAT_TESTS__) {
    Object.assign(globalThis.__H2_WORD_FORMAT_TESTS__, {
      normalizeFieldFormat,
      splitFormatItems,
      applyMergeFormat,
      normalizeWordText,
      migratedFieldCode,
      FORMAT_VN_THOUSANDS,
      FORMAT_EN_THOUSANDS
    });
  }

  reconnectButton.addEventListener("click", connect);
  Office.onReady(connect);
})();
