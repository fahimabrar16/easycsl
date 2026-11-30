'use client';

import React, { useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertTriangle,
  Banknote,
  CheckCircle2,
  ClipboardList,
  Download,
  Eraser,
  FileSpreadsheet,
  MessageSquareText,
  Package,
  Phone,
  Play,
  Plus,
  Sparkles,
  Trash2,
} from 'lucide-react';

interface OrderRow {
  id: string;
  invoice: string;
  name: string;
  phone: string;
  address: string;
  codAmount: string;
  note: string;
}

const STEADFAST_HEADERS = [
  'Invoice',
  'Recipient Name',
  'Recipient Phone',
  'Recipient Address',
  'COD Amount',
  'Note',
] as const;

const DEMO_BANGLISH_ORDERS = `Vai amar order ta confirm koren
Name: Tanvir Ahmed
Phone: +88 ০১৭১২-৩৪৫৬৭৮
ঠিকানা: House 14, Road 6, Block C, Mirpur 10, Dhaka
Total ১২৫০ টাকা (COD)
Note: Delivery er age call diben pls, Size XL

---

Nusrat Jahan Mim
01819 876 543
Flat 4B, Green View Apartment, Nasirabad Housing Society, Chattogram
Bill: 1,680 tk
Urgent delivery, fragile glass item

---

নাম: মোঃ রাফিকুল ইসলাম
মোবাইল: ০১৯১১ ২২৩৩৪৪
বাড়ি নং ২২, রোড ৪, সেক্টর ৭, উত্তরা, ঢাকা ১২৩০
COD ৳1420
2 pcs polo t-shirt (Black & Navy)`;

const BENGALI_TO_ENGLISH_DIGITS: Record<string, string> = {
  '০': '0',
  '১': '1',
  '২': '2',
  '৩': '3',
  '৪': '4',
  '৫': '5',
  '৬': '6',
  '৭': '7',
  '৮': '8',
  '৯': '9',
};

const VALID_BD_PHONE_REGEX = /^01[3-9]\d{8}$/;

const NAME_LABEL_REGEX =
  /^(?:recipient\s*name|customer\s*name|full\s*name|name|recipient|customer|নাম|ক্রেতার\s*নাম|প্রাপক)\s*[:=\-ঃ]\s*(.+)$/i;

const PHONE_LABEL_REGEX =
  /^(?:recipient\s*phone|phone\s*no|phone|mobile\s*no|mobile|mob|phn|cell|contact|number|মোবাইল\s*নং|মোবাইল|ফোন|নাম্বার)\s*[:=\-ঃ]\s*(.+)$/i;

const ADDRESS_LABEL_REGEX =
  /^(?:delivery\s*(?:address|location|point|place)|shipping\s*address|recipient\s*address|address|addr|location|ঠিকানা|ডেলিভারি\s*ঠিকানা)\s*[:=\-ঃ]\s*(.+)$/i;

const NOTE_LABEL_REGEX =
  /^(?:note|notes|instruction|instructions|remark|remarks|comment|product|item|items|size|color|কালার|সাইজ|নোট|বিবরণ)\s*[:=\-ঃ]\s*(.+)$/i;

const CONVERSATIONAL_PHRASE_REGEX =
  /\b(?:order\s*confir\w*|order\s+ta\s+confir\w*|confirm\s*(?:order|koren|kore|pl[sz])|order\s*koren|order\s*details?|bhaiya|vaiya|assalamu\s*alaikum|assalamualaikum|as-salamu\s*alaykum|hello|hlw|hi)\b|(?:ভাইয়া|ভাইয়া|আসসালামু\s*আলাইকুম|অর্ডার\s*(?:কনফার্ম|ডিটেইলস)|ভাই\s+আমার\s+অর্ডার|vai\s+amar\s+order)/i;

const STANDALONE_FILLER_REGEX =
  /^(?:(?:salam|সালাম)(?:\s+(?:vai|bhai|bhaiya|vaiya|apu|bro|dear|ভাইয়া|ভাইয়া|ভাই|আপু))?|vai|bhai|apu|bro|dear|sir|madam|urgent|please|pls|thanks|thank\s*you|order(?:\s*info)?|ভাই|আপু|অর্ডার|ধন্যবাদ)[\s:.\-!?,]*$/i;

const ADDRESS_KEYWORD_REGEX =
  /\b(?:house|h\s*#?\s*\d|road|rd|r\s*#?\s*\d|sector|sec|block|blk|lane|avenue|ave|flat|floor|apt|apartment|building|plaza|tower|market|bazar|bazaar|village|gram|para|moholla|post|p\.?o\.?|thana|upazila|district|zilla|division|city|dhaka|mirpur|uttara|dhanmondi|gulshan|banani|mohammadpur|bashundhara|badda|rampura|khilgaon|motijheel|jatrabari|savar|gazipur|narayanganj|chattogram|chittagong|nasirabad|sylhet|rajshahi|khulna|barishal|rangpur|mymensingh|cumilla|comilla|bogura|feni|noakhali|cox'?s?\s*bazar)\b|(?:বাড়ি|বাসা|হাউজ|রোড|সড়ক|ব্লক|সেক্টর|লেন|ফ্ল্যাট|তলা|গ্রাম|পাড়া|মহল্লা|পোস্ট|থানা|উপজেলা|জেলা|ঢাকা|মিরপুর|উত্তরা|ধানমন্ডি|গুলশান|বনানী|চট্টগ্রাম|সিলেট|রাজশাহী|খুলনা|বরিশাল|রংপুর|ময়মনসিংহ|কুমিল্লা)/i;

const NOTE_KEYWORD_REGEX =
  /\b(?:pcs?|pieces?|size|color|colour|xl|xxl|xxxl|medium|large|small|urgent|fragile|handle\s*with\s*care|call\s*(?:me|before|diben|koren|korben)|phone\s*(?:diben|koren|korben)|before\s*delivery|delivery\s*(?:er\s*age|instruction)|ashar\s*age|porshu\s*dorkar|kal\s*dorkar|ajke\s*dorkar|dorkar|advance|bkash|nagad|rocket|shirt|t-shirt|polo|panjabi|saree|kurti|dress|bag|watch|shoe|shoes)\b|(?:পিস|সাইজ|কালার|জরুরি|ভঙ্গুর|ফ্র্যাজাইল|সাবধানে|পরশু\s*দরকার|কাল\s*দরকার|আজকে\s*দরকার|দরকার|কল\s*(?:দিবেন|করবেন)|ফোন\s*(?:দিবেন|করবেন)|ডেলিভারির\s*আগে|আসার\s*আগে|আগে\s*(?:ফোন|কল)|বিকাশ|নগদ)/i;

function normalizeBengaliDigits(text: string): string {
  return text.replace(/[০-৯]/g, (digit) => BENGALI_TO_ENGLISH_DIGITS[digit] ?? digit);
}

function cleanPhoneCandidate(raw: string): string {
  const ascii = normalizeBengaliDigits(raw);
  const digitsOnly = ascii.replace(/\D/g, '');
  if (digitsOnly.startsWith('8801') && digitsOnly.length >= 13) {
    return digitsOnly.slice(2);
  }
  return digitsOnly;
}

function isValidBdPhone(phone: string): boolean {
  return VALID_BD_PHONE_REGEX.test(phone);
}

function extractPhoneFromText(text: string): { phone: string; matchedRaw: string | null } {
  const ascii = normalizeBengaliDigits(text);

  // Strict 11-digit BD mobile (013-019) allowing +88/88 prefix and spaces/dashes/dots
  const strictRegex = /(?:^|[^\d])((?:\+?88\s*[-.]?\s*)?0\s*1\s*[3-9](?:[\s.-]*\d){8})(?!\d)/g;
  for (const match of ascii.matchAll(strictRegex)) {
    const candidate = cleanPhoneCandidate(match[1]);
    if (isValidBdPhone(candidate)) {
      return { phone: candidate, matchedRaw: match[1].trim() };
    }
  }

  // Fallback for near-phone numbers so malformed numbers appear with an amber warning
  const fallbackRegex =
    /(?:(?:phone|phn|mob|mobile|cell|contact|number|no|নাম্বার|মোবাইল|ফোন)\s*[:=\-ঃ]?\s*([+\d][\d\s().-]{6,17}\d))|(?:^|[^\d])((?:\+?88\s*[-.]?\s*)?01\d[\d\s.-]{6,12}\d)(?!\d)/i;
  const fallbackMatch = ascii.match(fallbackRegex);
  if (fallbackMatch) {
    const rawMatched = (fallbackMatch[1] ?? fallbackMatch[2] ?? '').trim();
    const cleaned = cleanPhoneCandidate(rawMatched);
    if (cleaned.length >= 8) {
      return { phone: cleaned, matchedRaw: rawMatched };
    }
  }

  return { phone: '', matchedRaw: null };
}

function extractCodAmount(text: string): string {
  const ascii = normalizeBengaliDigits(text);

  // Mask out phone-like digit sequences so phone digits are never mistaken for COD
  const masked = ascii.replace(
    /(?:\+?88\s*[-.]?\s*)?0\s*1\s*[3-9](?:[\s.-]*\d){7,9}/g,
    ' __PHONE__ '
  );

  const codPatterns: Array<{ regex: RegExp; allowZero?: boolean }> = [
    // 1. Explicit COD / Cash on delivery / বাকি / baki keywords FIRST (prefix or suffix)
    {
      regex:
        /(?:cash\s*on\s*delivery|cod|baki|বাকি|বাকী)\s*[:=\-ঃ]?\s*(?:৳|tk\.?|taka|bdt|টাকা)?\s*(\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?/i,
      allowZero: true,
    },
    {
      regex:
        /(\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?\s*(?:৳|tk\.?|taka|bdt|টাকা|\/-)?\s*(?:\(\s*)?(?:cash\s*on\s*delivery|cod|baki|বাকি|বাকী)(?:\s*\))?(?=$|[\s,.)(\]-])/i,
      allowZero: true,
    },
    // 2. Total / Bill / Payable / Collect / মোট
    {
      regex:
        /(?:total|bill|payable|collect|due|মোট)\s*[:=\-ঃ]?\s*(?:৳|tk\.?|taka|bdt|টাকা)?\s*(\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?/i,
    },
    // 3. Currency symbol ৳ before or after number (৳1420, ১০০০ ৳, 1000৳)
    { regex: /৳\s*(\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?/ },
    { regex: /(\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?\s*৳/ },
    // 4. Number followed by tk / taka / bdt / টাকা / /-
    {
      regex:
        /(\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?\s*(?:tk\.?|taka|bdt|টাকা|\/-)(?=$|[\s,.)(\]-])/i,
    },
    // 5. General amount / price / dam labels
    {
      regex:
        /(?:amount|price|dam|দাম|টাকা)\s*[:=\-ঃ]?\s*(?:৳)?\s*(\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?/i,
    },
  ];

  for (const { regex, allowZero } of codPatterns) {
    const match = masked.match(regex);
    if (match?.[1]) {
      const normalized = match[1].replace(/,/g, '');
      const numeric = Number(normalized);
      if (Number.isFinite(numeric) && (allowZero ? numeric >= 0 : numeric > 0)) {
        return String(Math.round(numeric));
      }
    }
  }

  return '';
}

function stripCodSnippet(line: string): string {
  const ascii = normalizeBengaliDigits(line);
  const codStripRegex =
    /(?:(?:cash\s*on\s*delivery|cod|বাকি|বাকী|total|bill|payable|collect|due|amount|price|dam|মোট|দাম)\s*[:=\-ঃ]?\s*)?(?:৳\s*\d[\d,]*(?:\.\d{1,2})?|\d[\d,]*(?:\.\d{1,2})?\s*(?:৳|tk\.?|taka|bdt|টাকা|\/-)|(?:cash\s*on\s*delivery|cod|বাকি|বাকী|total|bill|payable|collect|মোট)\s*[:=\-ঃ]?\s*\d[\d,]*(?:\.\d{1,2})?)/gi;

  // Check if stripping on normalized line leaves meaningful non-COD text
  const strippedAscii = ascii
    .replace(codStripRegex, ' ')
    .replace(/\(\s*(?:cod|cash\s*on\s*delivery|বাকি|বাকী)\s*\)/gi, ' ')
    .replace(/\b(?:cod|tk|taka|bdt|টাকা|বাকি|বাকী)\b/gi, ' ')
    .replace(/^[\s.,।:\-–—/|()]+|[\s.,।:\-–—/|()]+$/g, '')
    .trim();

  if (!strippedAscii) {
    return '';
  }

  // If original line had Bangla non-digit characters alongside COD, strip using original-compatible pattern
  const originalCleaned = line
    .replace(
      /(?:(?:cash\s*on\s*delivery|cod|বাকি|বাকী|total|bill|payable|collect|due|amount|price|dam|মোট|দাম)\s*[:=\-ঃ]?\s*)?(?:৳\s*[0-9০-৯,]+(?:\.[0-9০-৯]{1,2})?|[0-9০-৯,]+(?:\.[0-9০-৯]{1,2})?\s*(?:৳|tk\.?|taka|bdt|টাকা|\/-)|(?:cash\s*on\s*delivery|cod|বাকি|বাকী|total|bill|payable|collect|মোট)\s*[:=\-ঃ]?\s*[0-9০-৯,]+(?:\.[0-9০-৯]{1,2})?)/gi,
      ' '
    )
    .replace(/\(\s*(?:cod|cash\s*on\s*delivery|বাকি|বাকী)\s*\)/gi, ' ')
    .replace(/^[\s.,।:\-–—/|()]+|[\s.,।:\-–—/|()]+$/g, '')
    .trim();

  return originalCleaned;
}

function isGreetingOrFiller(line: string): boolean {
  const normalized = line.normalize('NFC').trim();
  if (!normalized) return true;
  if (STANDALONE_FILLER_REGEX.test(normalized)) return true;
  if (CONVERSATIONAL_PHRASE_REGEX.test(normalized)) {
    // Keep if the line actually carries a delivery instruction/note (e.g. "Bhaiya call diben")
    // or an address/phone/COD, otherwise discard completely.
    const hasPayload =
      NOTE_KEYWORD_REGEX.test(normalized) ||
      ADDRESS_KEYWORD_REGEX.test(normalized) ||
      Boolean(extractPhoneFromText(normalized).matchedRaw) ||
      Boolean(extractCodAmount(normalized));
    return !hasPayload;
  }
  return false;
}

function isCleanUnlabeledName(line: string): boolean {
  const normalized = line.normalize('NFC').trim();
  if (!normalized) return false;
  if (STANDALONE_FILLER_REGEX.test(normalized)) return false;
  if (CONVERSATIONAL_PHRASE_REGEX.test(normalized)) return false;
  if (ADDRESS_KEYWORD_REGEX.test(normalized)) return false;
  if (NOTE_KEYWORD_REGEX.test(normalized)) return false;
  if (/\d/.test(normalizeBengaliDigits(normalized))) return false;
  const words = normalized.split(/\s+/).filter(Boolean);
  return words.length >= 2 && words.length <= 4;
}

function stripPhoneSnippet(line: string): string {
  return line
    .replace(/(?:\+?88\s*[-.]?\s*)?[0০]\s*[1১]\s*[3-9৩-৯](?:[\s.-]*[0-9০-৯]){7,9}/g, ' ')
    .replace(
      /^(?:recipient\s*phone|phone\s*no|phone|mobile\s*no|mobile|mob|phn|cell|contact|number|মোবাইল\s*নং|মোবাইল|ফোন|নাম্বার)\s*[:=\-ঃ]?\s*/i,
      ''
    )
    .replace(/^[\s,:\-–—/|]+|[\s,:\-–—/|]+$/g, '')
    .trim();
}

function splitOrderChunks(rawText: string): string[] {
  const normalized = rawText.replace(/\r\n/g, '\n').trim();
  if (!normalized) {
    return [];
  }

  // Primary split by explicit divider lines (---, ===, ***) or blank lines
  const primaryChunks = normalized
    .split(/\n\s*(?:[-=*_]{3,}\s*\n|\s*\n)+/)
    .map((chunk) => chunk.trim())
    .filter(Boolean);

  const finalChunks: string[] = [];

  for (const chunk of primaryChunks) {
    const lines = chunk
      .split('\n')
      .map((line) => line.trim())
      .filter(Boolean);

    const phoneLineIndices: number[] = [];
    lines.forEach((line, idx) => {
      const { phone } = extractPhoneFromText(line);
      if (isValidBdPhone(phone)) {
        phoneLineIndices.push(idx);
      }
    });

    if (phoneLineIndices.length <= 1) {
      finalChunks.push(chunk);
      continue;
    }

    // Secondary split when multiple orders were pasted without blank lines
    const splitPoints = new Set<number>([0]);
    for (let i = 1; i < phoneLineIndices.length; i++) {
      const prevPhoneIdx = phoneLineIndices[i - 1];
      const currPhoneIdx = phoneLineIndices[i];
      const lineBeforePhone = currPhoneIdx - 1;

      if (lineBeforePhone > prevPhoneIdx) {
        const candidatePrevLine = lines[lineBeforePhone];
        const looksLikeNewOrderStart =
          NAME_LABEL_REGEX.test(candidatePrevLine) ||
          (isCleanUnlabeledName(candidatePrevLine) && !extractCodAmount(candidatePrevLine));

        splitPoints.add(looksLikeNewOrderStart ? lineBeforePhone : currPhoneIdx);
      } else {
        splitPoints.add(currPhoneIdx);
      }
    }

    const sortedStarts = Array.from(splitPoints).sort((a, b) => a - b);
    for (let i = 0; i < sortedStarts.length; i++) {
      const start = sortedStarts[i];
      const end = i + 1 < sortedStarts.length ? sortedStarts[i + 1] : lines.length;
      const subChunk = lines.slice(start, end).join('\n').trim();
      if (subChunk) {
        finalChunks.push(subChunk);
      }
    }
  }

  return finalChunks;
}

function parseSingleOrderBlock(block: string, invoice: string, id: string): OrderRow {
  const { phone } = extractPhoneFromText(block);
  const codAmount = extractCodAmount(block);

  const lines = block
    .normalize('NFC')
    .split('\n')
    .map((line) =>
      line
        .trim()
        .replace(/^(?:order\s*#?\d+\s*[:.)\-]?|#\d+\s*[:.)\-]?|\d+[.)]\s+)/i, '')
        .trim()
    )
    .filter(Boolean);

  // Step 1: Strip leading filler/greeting lines entirely before scanning
  while (lines.length > 0 && isGreetingOrFiller(lines[0])) {
    lines.shift();
  }

  let name = '';
  const addressParts: string[] = [];
  const noteParts: string[] = [];
  const unlabeledRemainder: string[] = [];

  for (const line of lines) {
    if (isGreetingOrFiller(line)) {
      continue;
    }

    const nameMatch = line.match(NAME_LABEL_REGEX);
    if (nameMatch) {
      const candidate = stripPhoneSnippet(stripCodSnippet(nameMatch[1])).trim();
      if (candidate && !name) {
        name = candidate;
      }
      continue;
    }

    const addressMatch = line.match(ADDRESS_LABEL_REGEX);
    if (addressMatch) {
      const candidate = stripPhoneSnippet(stripCodSnippet(addressMatch[1])).trim();
      if (candidate) {
        addressParts.push(candidate);
      }
      continue;
    }

    const noteMatch = line.match(NOTE_LABEL_REGEX);
    if (noteMatch) {
      const candidate = stripPhoneSnippet(noteMatch[1]).trim();
      if (candidate) {
        noteParts.push(candidate);
      }
      continue;
    }

    const phoneMatch = line.match(PHONE_LABEL_REGEX);
    if (phoneMatch) {
      // Line was explicitly labeled as phone; keep any non-phone trailing text if meaningful
      const leftover = stripCodSnippet(stripPhoneSnippet(phoneMatch[1]));
      if (leftover && leftover.length > 2 && !isGreetingOrFiller(leftover)) {
        unlabeledRemainder.push(leftover);
      }
      continue;
    }

    // Strip any inline phone or COD snippet from unlabeled lines
    let cleanedLine = line;
    if (extractPhoneFromText(cleanedLine).matchedRaw) {
      cleanedLine = stripPhoneSnippet(cleanedLine);
    }
    if (extractCodAmount(cleanedLine)) {
      cleanedLine = stripCodSnippet(cleanedLine);
    }

    if (cleanedLine && !isGreetingOrFiller(cleanedLine)) {
      unlabeledRemainder.push(cleanedLine);
    }
  }

  // Step 2: If no explicit Name: prefix was found, pick the first clean unlabeled name line
  // and remove it strictly from remaining lines so it can never leak into recipientAddress.
  let consumedNameIndex = -1;
  if (!name) {
    consumedNameIndex = unlabeledRemainder.findIndex((line) => isCleanUnlabeledName(line));
    if (consumedNameIndex !== -1) {
      name = unlabeledRemainder[consumedNameIndex].trim();
    }
  }

  // Step 3: Classify remaining lines (excluding the consumed name line) into note vs address
  unlabeledRemainder.forEach((line, idx) => {
    if (idx === consumedNameIndex) return;
    if (name && line.trim().toLowerCase() === name.trim().toLowerCase()) return;

    const looksLikeAddress =
      ADDRESS_KEYWORD_REGEX.test(line) ||
      (/\d/.test(normalizeBengaliDigits(line)) && line.includes(','));
    const looksLikeNote = NOTE_KEYWORD_REGEX.test(line);

    if (looksLikeNote && !looksLikeAddress) {
      noteParts.push(line);
    } else if (looksLikeAddress) {
      addressParts.push(line);
    } else if (addressParts.length === 0) {
      addressParts.push(line);
    } else {
      noteParts.push(line);
    }
  });

  const cleanAddress = addressParts
    .filter((part) => !name || part.trim().toLowerCase() !== name.trim().toLowerCase())
    .join(', ')
    .replace(/,\s*,+/g, ', ')
    .trim();

  return {
    id,
    invoice,
    name: name.trim(),
    phone,
    address: cleanAddress,
    codAmount,
    note: noteParts.join(' | ').trim(),
  };
}

function getNextInvoiceNumber(orders: OrderRow[]): number {
  let maxNumber = 1000;
  for (const order of orders) {
    const match = order.invoice.match(/(\d+)$/);
    if (match) {
      const num = Number(match[1]);
      if (Number.isFinite(num) && num > maxNumber) {
        maxNumber = num;
      }
    }
  }
  return maxNumber + 1;
}

function createOrderId(): string {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return crypto.randomUUID();
  }
  return `ord-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
}

export default function Home() {
  const [rawChat, setRawChat] = useState<string>('');
  const [orders, setOrders] = useState<OrderRow[]>([]);
  const [parseFeedback, setParseFeedback] = useState<{
    type: 'success' | 'warning';
    message: string;
  } | null>(null);

  const stats = useMemo(() => {
    const totalOrders = orders.length;
    const validPhones = orders.filter((o) => isValidBdPhone(o.phone.trim())).length;
    const totalCod = orders.reduce((sum, o) => {
      const val = Number(normalizeBengaliDigits(o.codAmount).replace(/,/g, ''));
      return sum + (Number.isFinite(val) && val > 0 ? val : 0);
    }, 0);
    return { totalOrders, validPhones, totalCod };
  }, [orders]);

  const handleLoadDemo = () => {
    setRawChat(DEMO_BANGLISH_ORDERS);
    setParseFeedback(null);
  };

  const handleParseOrders = () => {
    const chunks = splitOrderChunks(rawChat);
    if (chunks.length === 0) {
      setParseFeedback({
        type: 'warning',
        message: 'Paste customer messages first, or click "Load Demo Banglish Orders".',
      });
      return;
    }

    const parsed = chunks.map((chunk, index) =>
      parseSingleOrderBlock(chunk, `INV-${1001 + index}`, createOrderId())
    );

    setOrders(parsed);
    const validCount = parsed.filter((o) => isValidBdPhone(o.phone)).length;
    setParseFeedback({
      type: 'success',
      message: `Extracted ${parsed.length} order${parsed.length === 1 ? '' : 's'} (${validCount}/${parsed.length} valid BD phones).`,
    });
  };

  const handleTextareaKeyDown = (e: React.KeyboardEvent<HTMLTextAreaElement>) => {
    if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
      e.preventDefault();
      handleParseOrders();
    }
  };

  const handleAddBlankOrder = () => {
    const nextNum = getNextInvoiceNumber(orders);
    setOrders((prev) => [
      ...prev,
      {
        id: createOrderId(),
        invoice: `INV-${nextNum}`,
        name: '',
        phone: '',
        address: '',
        codAmount: '',
        note: '',
      },
    ]);
  };

  const handleUpdateOrder = (
    id: string,
    field: keyof Omit<OrderRow, 'id'>,
    value: string
  ) => {
    setOrders((prev) =>
      prev.map((row) => {
        if (row.id !== id) return row;
        if (field === 'phone') {
          // Keep phone input clean: convert Bengali digits, strip +88 prefix if pasted, remove spaces/dashes
          const normalized = normalizeBengaliDigits(value)
            .replace(/^\+?88(?=01)/, '')
            .replace(/[\s-]/g, '');
          return { ...row, phone: normalized };
        }
        if (field === 'codAmount') {
          const normalizedCod = normalizeBengaliDigits(value).replace(/[^\d.]/g, '');
          return { ...row, codAmount: normalizedCod };
        }
        return { ...row, [field]: value };
      })
    );
  };

  const handleDeleteOrder = (id: string) => {
    setOrders((prev) => prev.filter((row) => row.id !== id));
  };

  const handleExportExcel = () => {
    if (orders.length === 0) return;

    const sheetRows: (string | number)[][] = [
      [...STEADFAST_HEADERS],
      ...orders.map((order) => {
        const codNum = Number(normalizeBengaliDigits(order.codAmount).replace(/,/g, ''));
        return [
          order.invoice.trim(),
          order.name.trim(),
          String(order.phone ?? '').trim(),
          order.address.trim(),
          Number.isFinite(codNum) && codNum > 0 ? codNum : 0,
          order.note.trim(),
        ];
      }),
    ];

    const worksheet = XLSX.utils.aoa_to_sheet(sheetRows);

    // Explicitly enforce plain-string cell type & text format '@' on Recipient Phone column (index 2)
    // so leading zeros (e.g., '017...') are strictly preserved in Steadfast Excel imports.
    for (let r = 1; r <= orders.length; r++) {
      const cellRef = XLSX.utils.encode_cell({ r, c: 2 });
      const phoneValue = String(orders[r - 1].phone ?? '').trim();
      worksheet[cellRef] = {
        t: 's',
        v: phoneValue,
        z: '@',
      };
    }

    worksheet['!cols'] = [
      { wch: 14 }, // Invoice
      { wch: 24 }, // Recipient Name
      { wch: 17 }, // Recipient Phone
      { wch: 44 }, // Recipient Address
      { wch: 13 }, // COD Amount
      { wch: 30 }, // Note
    ];

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Steadfast Orders');
    XLSX.writeFile(workbook, 'Steadfast_Bulk_Orders.xlsx');
  };

  return (
    <div className="min-h-screen bg-zinc-950 text-zinc-100 flex flex-col">
      {/* Top Navigation / Header */}
      <header className="border-b border-zinc-800/80 bg-zinc-900/70 backdrop-blur-sm sticky top-0 z-20">
        <div className="max-w-[1600px] mx-auto px-4 sm:px-6 py-3.5 flex flex-wrap items-center justify-between gap-4">
          <div className="flex items-center gap-3">
            <div className="h-10 w-10 rounded-xl bg-emerald-500/15 border border-emerald-500/30 flex items-center justify-center text-emerald-400">
              <Package className="h-5 w-5" />
            </div>
            <div>
              <div className="flex items-center gap-2.5">
                <h1 className="text-lg font-semibold tracking-tight text-zinc-50">
                  Steadfast Courier Desk
                </h1>
                <span className="inline-flex items-center rounded-full bg-emerald-500/10 border border-emerald-500/25 px-2.5 py-0.5 text-[11px] font-medium text-emerald-400">
                  F-Commerce Bulk Exporter
                </span>
              </div>
              <p className="text-xs text-zinc-400 mt-0.5">
                Turn messy Facebook, WhatsApp &amp; Messenger chats into verified Steadfast{' '}
                <code className="text-zinc-300 font-mono">.xlsx</code> sheets
              </p>
            </div>
          </div>

          <div className="hidden sm:flex items-center gap-2 text-xs text-zinc-400 bg-zinc-950/70 border border-zinc-800 rounded-lg px-3 py-1.5">
            <FileSpreadsheet className="h-3.5 w-3.5 text-emerald-400" />
            <span>Leading-zero safe text export</span>
            <span className="text-zinc-600">•</span>
            <span className="font-mono text-zinc-300">Steadfast_Bulk_Orders.xlsx</span>
          </div>
        </div>
      </header>

      {/* Main Split Workspace */}
      <main className="flex-1 max-w-[1600px] w-full mx-auto px-4 sm:px-6 py-6 grid grid-cols-1 lg:grid-cols-12 gap-6 items-start">
        {/* Left Panel: Raw Chat Studio */}
        <section className="lg:col-span-5 bg-zinc-900 border border-zinc-800 rounded-2xl overflow-hidden flex flex-col shadow-xl shadow-black/30">
          <div className="px-5 py-4 border-b border-zinc-800 flex flex-wrap items-center justify-between gap-3 bg-zinc-900/90">
            <div className="flex items-center gap-2.5">
              <MessageSquareText className="h-4 w-4 text-emerald-400" />
              <h2 className="text-sm font-semibold text-zinc-100">Raw Chat Studio</h2>
            </div>

            <div className="flex items-center gap-2">
              {rawChat.trim().length > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    setRawChat('');
                    setParseFeedback(null);
                  }}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-zinc-800 bg-zinc-950 px-2.5 py-1.5 text-xs font-medium text-zinc-400 hover:text-zinc-200 hover:border-zinc-700 transition-colors cursor-pointer"
                >
                  <Eraser className="h-3.5 w-3.5" />
                  Clear
                </button>
              )}
              <button
                type="button"
                onClick={handleLoadDemo}
                className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-500/30 bg-emerald-500/10 px-3 py-1.5 text-xs font-medium text-emerald-400 hover:bg-emerald-500/20 transition-colors cursor-pointer"
              >
                <Sparkles className="h-3.5 w-3.5" />
                Load Demo Banglish Orders
              </button>
            </div>
          </div>

          <div className="p-4 sm:p-5 flex flex-col gap-3.5">
            <div className="flex flex-wrap items-center gap-1.5 text-[11px] text-zinc-400">
              <span className="rounded bg-zinc-950 border border-zinc-800 px-2 py-0.5">
                Auto-converts <span className="text-zinc-200">০-৯ → 0-9</span>
              </span>
              <span className="rounded bg-zinc-950 border border-zinc-800 px-2 py-0.5">
                Strips <span className="text-zinc-200">+88</span> &amp; spaces
              </span>
              <span className="rounded bg-zinc-950 border border-zinc-800 px-2 py-0.5">
                Detects <span className="text-zinc-200">৳ / tk / টাকা / COD</span>
              </span>
            </div>

            <textarea
              value={rawChat}
              onChange={(e) => setRawChat(e.target.value)}
              onKeyDown={handleTextareaKeyDown}
              placeholder={`Paste 1 or multiple customer orders here (separate orders with blank lines or ---):\n\nName: Tanvir Ahmed\nPhone: +88 ০১৭১২-৩৪৫৬৭৮\nAddress: House 14, Road 6, Mirpur 10, Dhaka\nTotal ১২৫০ টাকা`}
              rows={16}
              className="w-full min-h-[360px] lg:min-h-[440px] rounded-xl bg-zinc-950 border border-zinc-800 px-4 py-3.5 text-sm leading-relaxed text-zinc-100 placeholder:text-zinc-600 focus:outline-none focus:border-emerald-500 focus:ring-1 focus:ring-emerald-500/40 resize-y font-sans"
            />

            {parseFeedback && (
              <div
                className={`rounded-xl px-3.5 py-2.5 text-xs flex items-center gap-2 border ${
                  parseFeedback.type === 'success'
                    ? 'bg-emerald-500/10 border-emerald-500/25 text-emerald-300'
                    : 'bg-amber-500/10 border-amber-500/25 text-amber-300'
                }`}
              >
                {parseFeedback.type === 'success' ? (
                  <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-400" />
                ) : (
                  <AlertTriangle className="h-4 w-4 shrink-0 text-amber-400" />
                )}
                <span>{parseFeedback.message}</span>
              </div>
            )}

            <div className="flex flex-wrap items-center justify-between gap-3 pt-1">
              <span className="text-xs text-zinc-500">
                Tip: Press{' '}
                <kbd className="rounded border border-zinc-700 bg-zinc-950 px-1.5 py-0.5 font-mono text-[11px] text-zinc-300">
                  Ctrl
                </kbd>{' '}
                +{' '}
                <kbd className="rounded border border-zinc-700 bg-zinc-950 px-1.5 py-0.5 font-mono text-[11px] text-zinc-300">
                  Enter
                </kbd>{' '}
                to parse
              </span>

              <button
                type="button"
                onClick={handleParseOrders}
                className="inline-flex items-center justify-center gap-2 rounded-xl bg-emerald-500 hover:bg-emerald-400 active:bg-emerald-600 px-4 py-2.5 text-sm font-semibold text-zinc-950 transition-colors shadow-lg shadow-emerald-500/15 cursor-pointer"
              >
                <Play className="h-4 w-4 fill-current" />
                Parse &amp; Extract Orders
              </button>
            </div>
          </div>
        </section>

        {/* Right Panel: Verification & Export Grid */}
        <section className="lg:col-span-7 flex flex-col gap-4 min-w-0">
          {/* Live Stats Bar */}
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
            <div className="bg-zinc-900 border border-zinc-800 rounded-xl px-4 py-3.5 flex items-center justify-between">
              <div>
                <p className="text-xs font-medium text-zinc-400">Total Orders</p>
                <p className="text-2xl font-semibold text-zinc-50 mt-0.5 tabular-nums">
                  {stats.totalOrders}
                </p>
              </div>
              <div className="h-9 w-9 rounded-lg bg-zinc-950 border border-zinc-800 flex items-center justify-center text-zinc-400">
                <ClipboardList className="h-4 w-4" />
              </div>
            </div>

            <div className="bg-zinc-900 border border-zinc-800 rounded-xl px-4 py-3.5 flex items-center justify-between">
              <div>
                <p className="text-xs font-medium text-zinc-400">Valid Phones</p>
                <p className="text-2xl font-semibold mt-0.5 tabular-nums flex items-baseline gap-1.5">
                  <span
                    className={
                      stats.totalOrders > 0 && stats.validPhones === stats.totalOrders
                        ? 'text-emerald-400'
                        : stats.totalOrders > 0
                          ? 'text-amber-400'
                          : 'text-zinc-50'
                    }
                  >
                    {stats.validPhones}
                  </span>
                  <span className="text-sm font-normal text-zinc-500">
                    / {stats.totalOrders}
                  </span>
                </p>
              </div>
              <div
                className={`h-9 w-9 rounded-lg border flex items-center justify-center ${
                  stats.totalOrders > 0 && stats.validPhones === stats.totalOrders
                    ? 'bg-emerald-500/10 border-emerald-500/25 text-emerald-400'
                    : stats.totalOrders > 0
                      ? 'bg-amber-500/10 border-amber-500/25 text-amber-400'
                      : 'bg-zinc-950 border-zinc-800 text-zinc-400'
                }`}
              >
                <Phone className="h-4 w-4" />
              </div>
            </div>

            <div className="bg-zinc-900 border border-zinc-800 rounded-xl px-4 py-3.5 flex items-center justify-between">
              <div>
                <p className="text-xs font-medium text-zinc-400">Total COD Collection</p>
                <p className="text-2xl font-semibold text-emerald-400 mt-0.5 tabular-nums">
                  ৳{stats.totalCod.toLocaleString('en-US')}
                </p>
              </div>
              <div className="h-9 w-9 rounded-lg bg-emerald-500/10 border border-emerald-500/25 flex items-center justify-center text-emerald-400">
                <Banknote className="h-4 w-4" />
              </div>
            </div>
          </div>

          {/* Grid Card */}
          <div className="bg-zinc-900 border border-zinc-800 rounded-2xl overflow-hidden shadow-xl shadow-black/30 flex flex-col">
            <div className="px-5 py-4 border-b border-zinc-800 flex flex-wrap items-center justify-between gap-3">
              <div>
                <h2 className="text-sm font-semibold text-zinc-100">
                  Verification &amp; Export Grid
                </h2>
                <p className="text-xs text-zinc-400 mt-0.5">
                  Review and edit fields inline before exporting to Steadfast
                </p>
              </div>

              <div className="flex flex-wrap items-center gap-2.5">
                <button
                  type="button"
                  onClick={handleAddBlankOrder}
                  className="inline-flex items-center gap-1.5 rounded-xl border border-zinc-700 bg-zinc-800/80 hover:bg-zinc-800 px-3.5 py-2 text-xs font-medium text-zinc-100 transition-colors cursor-pointer"
                >
                  <Plus className="h-3.5 w-3.5 text-emerald-400" />
                  + Add Blank Order
                </button>

                <button
                  type="button"
                  onClick={handleExportExcel}
                  disabled={orders.length === 0}
                  className="inline-flex items-center gap-2 rounded-xl bg-emerald-500 hover:bg-emerald-400 disabled:bg-zinc-800 disabled:text-zinc-500 disabled:cursor-not-allowed px-4 py-2 text-xs sm:text-sm font-semibold text-zinc-950 transition-colors shadow-lg shadow-emerald-500/15 cursor-pointer"
                >
                  <Download className="h-4 w-4" />
                  Export Steadfast Excel (.xlsx)
                </button>
              </div>
            </div>

            {orders.length === 0 ? (
              <div className="px-6 py-16 text-center flex flex-col items-center justify-center">
                <div className="h-12 w-12 rounded-2xl bg-zinc-950 border border-zinc-800 flex items-center justify-center text-zinc-500 mb-3">
                  <FileSpreadsheet className="h-6 w-6" />
                </div>
                <p className="text-sm font-medium text-zinc-200">No orders in the grid yet</p>
                <p className="text-xs text-zinc-400 max-w-md mt-1.5 leading-relaxed">
                  Paste customer messages in Raw Chat Studio and click{' '}
                  <span className="text-emerald-400 font-medium">Parse &amp; Extract Orders</span>,
                  load the demo Banglish orders, or add a blank order manually.
                </p>
              </div>
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse min-w-[820px]">
                  <thead>
                    <tr className="border-b border-zinc-800 bg-zinc-950/60 text-[11px] font-semibold uppercase tracking-wider text-zinc-400">
                      <th className="py-3 px-3 w-[112px]">Invoice</th>
                      <th className="py-3 px-2.5 w-[160px]">Recipient Name</th>
                      <th className="py-3 px-2.5 w-[165px]">Recipient Phone</th>
                      <th className="py-3 px-2.5 min-w-[220px]">Recipient Address</th>
                      <th className="py-3 px-2.5 w-[110px]">COD Amount</th>
                      <th className="py-3 px-2.5 w-[160px]">Note</th>
                      <th className="py-3 px-2.5 w-[48px] text-center">Del</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-zinc-800/80 text-xs">
                    {orders.map((order) => {
                      const phoneValid = isValidBdPhone(order.phone.trim());
                      return (
                        <tr
                          key={order.id}
                          className="hover:bg-zinc-950/40 transition-colors align-top"
                        >
                          <td className="p-2.5">
                            <input
                              type="text"
                              value={order.invoice}
                              onChange={(e) =>
                                handleUpdateOrder(order.id, 'invoice', e.target.value)
                              }
                              aria-label="Invoice ID"
                              className="w-full rounded-lg bg-zinc-950 border border-zinc-800 px-2.5 py-1.5 font-mono text-xs text-zinc-200 focus:outline-none focus:border-emerald-500"
                            />
                          </td>

                          <td className="p-2.5">
                            <input
                              type="text"
                              value={order.name}
                              onChange={(e) =>
                                handleUpdateOrder(order.id, 'name', e.target.value)
                              }
                              placeholder="Customer name"
                              aria-label="Recipient Name"
                              className="w-full rounded-lg bg-zinc-950 border border-zinc-800 px-2.5 py-1.5 text-xs text-zinc-100 placeholder:text-zinc-600 focus:outline-none focus:border-emerald-500"
                            />
                          </td>

                          <td className="p-2.5">
                            <div className="relative flex items-center">
                              <input
                                type="text"
                                inputMode="tel"
                                value={order.phone}
                                onChange={(e) =>
                                  handleUpdateOrder(order.id, 'phone', e.target.value)
                                }
                                placeholder="017XXXXXXXX"
                                aria-label="Recipient Phone"
                                className={`w-full rounded-lg bg-zinc-950 border pl-2.5 pr-8 py-1.5 font-mono text-xs focus:outline-none ${
                                  phoneValid
                                    ? 'border-zinc-800 text-zinc-100 focus:border-emerald-500'
                                    : 'border-amber-500/50 text-amber-200 focus:border-amber-400'
                                }`}
                              />
                              <span
                                title={
                                  phoneValid
                                    ? 'Valid 11-digit BD mobile number'
                                    : 'Invalid BD mobile: expected 11 digits starting with 013-019'
                                }
                                className="absolute right-2.5 flex items-center pointer-events-none"
                              >
                                {phoneValid ? (
                                  <CheckCircle2 className="h-3.5 w-3.5 text-emerald-400" />
                                ) : (
                                  <AlertTriangle className="h-3.5 w-3.5 text-amber-400" />
                                )}
                              </span>
                            </div>
                            {!phoneValid && (
                              <p className="text-[10px] text-amber-400/90 mt-1 leading-tight">
                                Need 11 digits (013-019)
                              </p>
                            )}
                          </td>

                          <td className="p-2.5">
                            <textarea
                              rows={2}
                              value={order.address}
                              onChange={(e) =>
                                handleUpdateOrder(order.id, 'address', e.target.value)
                              }
                              placeholder="Full delivery address"
                              aria-label="Recipient Address"
                              className="w-full rounded-lg bg-zinc-950 border border-zinc-800 px-2.5 py-1.5 text-xs text-zinc-100 placeholder:text-zinc-600 focus:outline-none focus:border-emerald-500 resize-y leading-snug"
                            />
                          </td>

                          <td className="p-2.5">
                            <div className="relative flex items-center">
                              <span className="absolute left-2.5 text-zinc-500 text-xs pointer-events-none">
                                ৳
                              </span>
                              <input
                                type="text"
                                inputMode="numeric"
                                value={order.codAmount}
                                onChange={(e) =>
                                  handleUpdateOrder(order.id, 'codAmount', e.target.value)
                                }
                                placeholder="0"
                                aria-label="COD Amount"
                                className="w-full rounded-lg bg-zinc-950 border border-zinc-800 pl-6 pr-2 py-1.5 font-mono text-xs text-emerald-300 placeholder:text-zinc-600 focus:outline-none focus:border-emerald-500 text-right"
                              />
                            </div>
                          </td>

                          <td className="p-2.5">
                            <input
                              type="text"
                              value={order.note}
                              onChange={(e) =>
                                handleUpdateOrder(order.id, 'note', e.target.value)
                              }
                              placeholder="Delivery note..."
                              aria-label="Note"
                              className="w-full rounded-lg bg-zinc-950 border border-zinc-800 px-2.5 py-1.5 text-xs text-zinc-200 placeholder:text-zinc-600 focus:outline-none focus:border-emerald-500"
                            />
                          </td>

                          <td className="p-2.5 text-center">
                            <button
                              type="button"
                              onClick={() => handleDeleteOrder(order.id)}
                              title="Delete order row"
                              aria-label={`Delete ${order.invoice}`}
                              className="inline-flex items-center justify-center h-7 w-7 rounded-lg text-zinc-500 hover:text-rose-400 hover:bg-rose-500/10 transition-colors cursor-pointer"
                            >
                              <Trash2 className="h-3.5 w-3.5" />
                            </button>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}

            <div className="px-5 py-3 border-t border-zinc-800 bg-zinc-950/50 flex flex-wrap items-center justify-between gap-2 text-[11px] text-zinc-400">
              <span>
                Headers:{' '}
                <span className="text-zinc-300 font-mono">
                  {STEADFAST_HEADERS.join(' | ')}
                </span>
              </span>
              <span className="text-zinc-500">
                Phone column formatted as text (<code className="text-zinc-300">@</code>) to keep
                leading zeros
              </span>
            </div>
          </div>
        </section>
      </main>
    </div>
  );
}
