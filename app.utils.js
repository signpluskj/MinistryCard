var escapeHtml = (str) => {
  if (str == null) return "";
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
};
if (typeof window !== "undefined") {
  window.escapeHtml = escapeHtml;
}

const todayISO = () => {
  const d = new Date();
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, "0");
  const day = String(d.getDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
};

const parseVisitDate = (value) => {
  if (!value) {
    return null;
  }
  if (value instanceof Date) {
    return Number.isNaN(value.getTime()) ? null : value;
  }
  const text = String(value).trim();
  const direct = new Date(text);
  if (!Number.isNaN(direct.getTime())) {
    return direct;
  }
  const normalized = text.replace(/\s+/g, "");
  const m = normalized.match(/^(\d{2,4})[./-](\d{1,2})[./-](\d{1,2})$/);
  if (m) {
    const y = m[1].length === 2 ? 2000 + Number(m[1]) : Number(m[1]);
    const mo = Number(m[2]) - 1;
    const d = Number(m[3]);
    const dt = new Date(y, mo, d);
    return Number.isNaN(dt.getTime()) ? null : dt;
  }
  const parsed = new Date(
    normalized.replace(/\./g, "-").replace(/\//g, "-")
  );
  return Number.isNaN(parsed.getTime()) ? null : parsed;
};

const formatDate = (value) => {
  if (!value) {
    return "";
  }
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) {
    return value;
  }
  const yy = String(date.getFullYear()).slice(-2);
  const mm = String(date.getMonth() + 1).padStart(2, "0");
  const dd = String(date.getDate()).padStart(2, "0");
  return `${yy}/${mm}/${dd}`;
};

const toISODate = (value) => {
  const d = parseVisitDate(value);
  if (!d) {
    return "";
  }
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, "0");
  const day = String(d.getDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
};

const toAssignmentDateText = (value) => {
  const d = parseVisitDate(value);
  if (!d) {
    return "";
  }
  const yy = String(d.getFullYear()).slice(-2);
  const mm = String(d.getMonth() + 1).padStart(2, "0");
  const dd = String(d.getDate()).padStart(2, "0");
  return `${yy}/${mm}/${dd}`;
};

const formatVolunteerDateText = (value) => {
  if (!value) {
    return "";
  }
  const d = parseVisitDate(value);
  if (!d) {
    return "";
  }
  const m = String(d.getMonth() + 1).padStart(2, "0");
  const day = String(d.getDate()).padStart(2, "0");
  return `${m}/${day}`;
};

const isTrueValue = (value) =>
  value === true ||
  value === "TRUE" ||
  value === "true" ||
  value === "Y" ||
  value === "1" ||
  value === 1;

const getVisitDateValue = (row) =>
  row["방문일"] ||
  row["방문날짜"] ||
  row["방문일자"] ||
  row["날짜"] ||
  row["방문일시"] ||
  row["일자"] ||
  "";

const getVisitCardNumber = (row) => row["카드번호"] || row["구역카드"] || "";

const parseCardNumber = (value) => {
  const raw = String(value || "").trim();
  const mPair = raw.match(/(\d+)\s*-\s*(\d+)/);
  if (mPair) {
    const area = Number(mPair[1]);
    const num = Number(mPair[2]);
    if (!Number.isNaN(area) && !Number.isNaN(num)) {
      return { raw, area, num };
    }
  }
  const mSingle = raw.match(/(\d+)/);
  if (mSingle) {
    const area = Number(mSingle[1]);
    if (!Number.isNaN(area)) {
      return { raw, area, num: null };
    }
  }
  return { raw, area: null, num: null };
};

const compareAreaIds = (a, b, areaOrder = []) => {
  const order = (areaOrder && areaOrder.length > 0)
    ? areaOrder
    : ["춘천", "가평", "화천", "양구", "홍천", "찾기봉사"];

  const getOrderIndex = (id) => {
    const sId = String(id);
    for (let i = 0; i < order.length; i++) {
      if (sId.startsWith(order[i])) return i;
    }
    return -1;
  };

  const idxA = getOrderIndex(a);
  const idxB = getOrderIndex(b);

  if (idxA !== -1 && idxB !== -1) {
    if (idxA !== idxB) return idxA - idxB;
    const na = Number(a.replace(/[^0-9]/g, ''));
    const nb = Number(b.replace(/[^0-9]/g, ''));
    if (!isNaN(na) && !isNaN(nb) && na !== nb) return na - nb;
    return a.localeCompare(b, "ko-KR");
  }
  if (idxA !== -1) return -1;
  if (idxB !== -1) return 1;

  const na = Number(a);
  const nb = Number(b);
  if (!Number.isNaN(na) && !Number.isNaN(nb)) return na - nb;
  return String(a).localeCompare(String(b), "ko-KR");
};

const compareCardNumbers = (a, b) => {
  const pa = parseCardNumber(a);
  const pb = parseCardNumber(b);
  if (pa.area != null && pb.area != null) {
    if (pa.area !== pb.area) {
      return pa.area - pb.area;
    }
    if (pa.num != null && pb.num != null && pa.num !== pb.num) {
      return pa.num - pb.num;
    }
    if (pa.num != null && pb.num == null) {
      return 1;
    }
    if (pa.num == null && pb.num != null) {
      return -1;
    }
  }
  return pa.raw.localeCompare(pb.raw, "ko-KR");
};

const getCardAreaKey = (card) =>
  String((card && (card["구역번호"] != null ? card["구역번호"] : card.area_id)) || "").trim();

const getCardNumKey = (card) =>
  String((card && (card["카드번호"] != null ? card["카드번호"] : card.card_number)) || "").trim();

const parseCardNumberParts = (value) => {
  const raw = String(value == null ? "" : value).trim();
  if (!raw) return null;
  const match = raw.match(/^(.*?)(\d+)(\D*)$/);
  if (!match) return null;
  const prefix = match[1];
  const digits = match[2];
  const suffix = match[3];
  const num = Number(digits);
  if (!Number.isFinite(num)) return null;
  const padLength = digits.length > 1 && digits.startsWith("0") ? digits.length : 0;
  return { raw, prefix, num, padLength, suffix };
};

const formatCardNumberParts = (parts, newNum) => {
  if (!parts || !Number.isFinite(newNum) || newNum < 0) return "";
  const numStr =
    parts.padLength > 0
      ? String(newNum).padStart(parts.padLength, "0")
      : String(newNum);
  return `${parts.prefix}${numStr}${parts.suffix}`;
};

const getSeriesPadLength = (areaCards, targetParts) => {
  if (!targetParts) return 0;
  let maxPad = targetParts.padLength || 0;
  (areaCards || []).forEach((c) => {
    const p = parseCardNumberParts(getCardNumKey(c));
    if (p && p.prefix === targetParts.prefix && p.suffix === targetParts.suffix) {
      if (p.padLength > maxPad) maxPad = p.padLength;
    }
  });
  return maxPad;
};

const getNextCardNumber = (areaCards, areaId = "") => {
  const list = (areaCards || []).filter((c) => getCardNumKey(c));
  if (!list.length) {
    return areaId ? `${areaId}-1` : "1";
  }
  const sorted = list.slice().sort((a, b) => compareCardNumbers(getCardNumKey(a), getCardNumKey(b)));
  for (let i = sorted.length - 1; i >= 0; i--) {
    const p = parseCardNumberParts(getCardNumKey(sorted[i]));
    if (p) {
      const padLength = getSeriesPadLength(list, p);
      return formatCardNumberParts({ ...p, padLength }, p.num + 1);
    }
  }
  return areaId ? `${areaId}-1` : "1";
};

const buildInsertCardShiftPlan = (allCards, targetArea, targetCardNumber) => {
  const area = String(targetArea || "").trim();
  const numStr = String(targetCardNumber || "").trim();
  const areaCards = (allCards || []).filter((c) => getCardAreaKey(c) === area);
  const exactExists = areaCards.some((c) => getCardNumKey(c) === numStr);
  const targetParts = parseCardNumberParts(numStr);

  if (!targetParts) {
    return {
      exactExists,
      canShift: false,
      reason: "숫자가 포함되지 않은 카드번호는 자동 번호 밀기를 사용할 수 없습니다.",
      steps: [],
      displayChanges: []
    };
  }

  const padLength = getSeriesPadLength(areaCards, targetParts);
  const sameSeries = areaCards
    .map((c) => ({ card: c, raw: getCardNumKey(c), parts: parseCardNumberParts(getCardNumKey(c)) }))
    .filter(
      (item) =>
        item.parts &&
        item.parts.prefix === targetParts.prefix &&
        item.parts.suffix === targetParts.suffix &&
        item.parts.num >= targetParts.num
    );

  // 실행 순서: 큰 번호 -> 작은 번호 (충돌 방지)
  const desc = sameSeries.slice().sort((a, b) => b.parts.num - a.parts.num);
  const asc = sameSeries.slice().sort((a, b) => a.parts.num - b.parts.num);

  const steps = desc.map((item) => ({
    fromArea: area,
    fromCard: item.raw,
    toArea: area,
    toCard: formatCardNumberParts({ ...item.parts, padLength }, item.parts.num + 1),
    isPrimary: false
  }));

  const displayChanges = asc.map((item) => ({
    fromArea: area,
    fromCard: item.raw,
    toArea: area,
    toCard: formatCardNumberParts({ ...item.parts, padLength }, item.parts.num + 1),
    isPrimary: false
  }));

  // 중복 결과 번호 검증
  const targetSet = new Set(steps.map((s) => s.toCard));
  if (targetSet.size !== steps.length) {
    return {
      exactExists,
      canShift: false,
      reason: "동일한 숫자 형식의 카드가 중복되어 자동 밀기를 진행할 수 없습니다.",
      steps: [],
      displayChanges: []
    };
  }

  return {
    exactExists,
    canShift: true,
    reason: "",
    steps,
    displayChanges
  };
};

const buildEditCardMovePlan = (allCards, oldArea, oldCard, newArea, newCard, mode = "none") => {
  const srcArea = String(oldArea || "").trim();
  const srcCard = String(oldCard || "").trim();
  const dstArea = String(newArea || "").trim();
  const dstCard = String(newCard || "").trim();

  if (srcArea === dstArea && srcCard === dstCard) {
    return {
      changed: false,
      collision: false,
      canShift: false,
      valid: true,
      reason: "",
      steps: [],
      displayChanges: []
    };
  }

  const cards = allCards || [];
  const collisionCard = cards.find(
    (c) => getCardAreaKey(c) === dstArea && getCardNumKey(c) === dstCard
  );
  const collision = Boolean(collisionCard);

  if (!collision) {
    const step = {
      fromArea: srcArea,
      fromCard: srcCard,
      toArea: dstArea,
      toCard: dstCard,
      isPrimary: true
    };
    return {
      changed: true,
      collision: false,
      canShift: false,
      valid: true,
      reason: "",
      steps: [step],
      displayChanges: [step]
    };
  }

  const dstParts = parseCardNumberParts(dstCard);
  const srcParts = parseCardNumberParts(srcCard);
  const canShift = Boolean(dstParts);

  if (mode === "none") {
    return {
      changed: true,
      collision: true,
      canShift,
      valid: false,
      reason: "이미 존재하는 카드번호입니다. 처리 방식을 선택하거나 다른 번호를 입력해 주세요.",
      steps: [],
      displayChanges: []
    };
  }

  const tempToken = `__TMP_${Date.now()}_${Math.random().toString(36).slice(2, 8)}__`;

  if (mode === "swap") {
    const steps = [
      { fromArea: srcArea, fromCard: srcCard, toArea: srcArea, toCard: tempToken, isPrimary: false, isTempPark: true },
      { fromArea: dstArea, fromCard: dstCard, toArea: srcArea, toCard: srcCard, isPrimary: false },
      { fromArea: srcArea, fromCard: tempToken, toArea: dstArea, toCard: dstCard, isPrimary: true }
    ];
    const displayChanges = [
      { fromArea: srcArea, fromCard: srcCard, toArea: dstArea, toCard: dstCard, isPrimary: true },
      { fromArea: dstArea, fromCard: dstCard, toArea: srcArea, toCard: srcCard, isPrimary: false }
    ];
    return {
      changed: true,
      collision: true,
      canShift,
      valid: true,
      reason: "",
      steps,
      displayChanges
    };
  }

  if (mode === "shift") {
    if (!dstParts) {
      return {
        changed: true,
        collision: true,
        canShift: false,
        valid: false,
        reason: "숫자가 포함되지 않은 카드번호는 자동 번호 밀기를 사용할 수 없습니다.",
        steps: [],
        displayChanges: []
      };
    }

    const dstAreaCards = cards.filter((c) => getCardAreaKey(c) === dstArea);
    const padLength = getSeriesPadLength(dstAreaCards, dstParts);
    const sameAreaSameSeries =
      srcArea === dstArea &&
      srcParts &&
      srcParts.prefix === dstParts.prefix &&
      srcParts.suffix === dstParts.suffix;

    if (sameAreaSameSeries) {
      if (dstParts.num < srcParts.num) {
        // 앞 번호로 이동 (예: 5 -> 2): [2..4]를 +1씩 밀고 5를 2로 이동
        const between = dstAreaCards
          .map((c) => ({ raw: getCardNumKey(c), parts: parseCardNumberParts(getCardNumKey(c)) }))
          .filter(
            (item) =>
              item.raw !== srcCard &&
              item.parts &&
              item.parts.prefix === dstParts.prefix &&
              item.parts.suffix === dstParts.suffix &&
              item.parts.num >= dstParts.num &&
              item.parts.num < srcParts.num
          );
        const desc = between.slice().sort((a, b) => b.parts.num - a.parts.num);
        const asc = between.slice().sort((a, b) => a.parts.num - b.parts.num);

        const steps = [
          { fromArea: srcArea, fromCard: srcCard, toArea: srcArea, toCard: tempToken, isPrimary: false, isTempPark: true },
          ...desc.map((item) => ({
            fromArea: dstArea,
            fromCard: item.raw,
            toArea: dstArea,
            toCard: formatCardNumberParts({ ...item.parts, padLength }, item.parts.num + 1),
            isPrimary: false
          })),
          { fromArea: srcArea, fromCard: tempToken, toArea: dstArea, toCard: dstCard, isPrimary: true }
        ];
        const displayChanges = [
          { fromArea: srcArea, fromCard: srcCard, toArea: dstArea, toCard: dstCard, isPrimary: true },
          ...asc.map((item) => ({
            fromArea: dstArea,
            fromCard: item.raw,
            toArea: dstArea,
            toCard: formatCardNumberParts({ ...item.parts, padLength }, item.parts.num + 1),
            isPrimary: false
          }))
        ];
        return {
          changed: true,
          collision: true,
          canShift: true,
          valid: true,
          reason: "",
          steps,
          displayChanges
        };
      } else if (dstParts.num > srcParts.num) {
        // 뒤 번호로 이동 (예: 2 -> 5): [3..5]를 -1씩 당기고 2를 5로 이동
        const between = dstAreaCards
          .map((c) => ({ raw: getCardNumKey(c), parts: parseCardNumberParts(getCardNumKey(c)) }))
          .filter(
            (item) =>
              item.raw !== srcCard &&
              item.parts &&
              item.parts.prefix === dstParts.prefix &&
              item.parts.suffix === dstParts.suffix &&
              item.parts.num > srcParts.num &&
              item.parts.num <= dstParts.num
          );
        const asc = between.slice().sort((a, b) => a.parts.num - b.parts.num);

        const steps = [
          { fromArea: srcArea, fromCard: srcCard, toArea: srcArea, toCard: tempToken, isPrimary: false, isTempPark: true },
          ...asc.map((item) => ({
            fromArea: dstArea,
            fromCard: item.raw,
            toArea: dstArea,
            toCard: formatCardNumberParts({ ...item.parts, padLength }, item.parts.num - 1),
            isPrimary: false
          })),
          { fromArea: srcArea, fromCard: tempToken, toArea: dstArea, toCard: dstCard, isPrimary: true }
        ];
        const displayChanges = [
          { fromArea: srcArea, fromCard: srcCard, toArea: dstArea, toCard: dstCard, isPrimary: true },
          ...asc.map((item) => ({
            fromArea: dstArea,
            fromCard: item.raw,
            toArea: dstArea,
            toCard: formatCardNumberParts({ ...item.parts, padLength }, item.parts.num - 1),
            isPrimary: false
          }))
        ];
        return {
          changed: true,
          collision: true,
          canShift: true,
          valid: true,
          reason: "",
          steps,
          displayChanges
        };
      }
    }

    // 다른 구역으로 이동 또는 다른 접두사 시리즈로 이동: 대상 번호 이상을 +1씩 밀고 이동
    const shiftList = dstAreaCards
      .map((c) => ({ raw: getCardNumKey(c), parts: parseCardNumberParts(getCardNumKey(c)) }))
      .filter(
        (item) =>
          !(dstArea === srcArea && item.raw === srcCard) &&
          item.parts &&
          item.parts.prefix === dstParts.prefix &&
          item.parts.suffix === dstParts.suffix &&
          item.parts.num >= dstParts.num
      );
    const desc = shiftList.slice().sort((a, b) => b.parts.num - a.parts.num);
    const asc = shiftList.slice().sort((a, b) => a.parts.num - b.parts.num);

    const steps = [
      ...desc.map((item) => ({
        fromArea: dstArea,
        fromCard: item.raw,
        toArea: dstArea,
        toCard: formatCardNumberParts({ ...item.parts, padLength }, item.parts.num + 1),
        isPrimary: false
      })),
      { fromArea: srcArea, fromCard: srcCard, toArea: dstArea, toCard: dstCard, isPrimary: true }
    ];
    const displayChanges = [
      { fromArea: srcArea, fromCard: srcCard, toArea: dstArea, toCard: dstCard, isPrimary: true },
      ...asc.map((item) => ({
        fromArea: dstArea,
        fromCard: item.raw,
        toArea: dstArea,
        toCard: formatCardNumberParts({ ...item.parts, padLength }, item.parts.num + 1),
        isPrimary: false
      }))
    ];
    return {
      changed: true,
      collision: true,
      canShift: true,
      valid: true,
      reason: "",
      steps,
      displayChanges
    };
  }

  return {
    changed: true,
    collision: true,
    canShift,
    valid: false,
    reason: "알 수 없는 번호 변경 방식입니다.",
    steps: [],
    displayChanges: []
  };
};

const normalizeAssignmentName = (value) => {
  return String(value || "")
    .replace(/\s*\((오전|오후)\)\s*$/g, "")
    .trim();
};

const formatAssignmentDate = (value) => {
  if (!value) {
    return "";
  }
  if (typeof value === "string") {
    if (/^\d{2}\/\d{2}\/\d{2}$/.test(value)) {
      return value;
    }
    const isoMatch = value.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (isoMatch) {
      const yy = isoMatch[1].slice(-2);
      const mm = isoMatch[2];
      const dd = isoMatch[3];
      return yy + "/" + mm + "/" + dd;
    }
  }
  try {
    const d = new Date(value);
    if (!isNaN(d.getTime())) {
      const yy = String(d.getFullYear()).slice(-2);
      const mm = String(d.getMonth() + 1).padStart(2, "0");
      const dd = String(d.getDate()).padStart(2, "0");
      return yy + "/" + mm + "/" + dd;
    }
  } catch (e) {
  }
  return String(value);
};

const toIsoDate = (dateStr) => {
  if (!dateStr) return null;
  const s = String(dateStr).trim();
  if (!s) return null;
  if (/^\d{2}\/\d{2}\/\d{2}$/.test(s)) {
    return "20" + s.replace(/\//g, "-");
  }
  const isoMatch = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (isoMatch) return isoMatch[0];
  try {
    const d = new Date(s);
    if (!isNaN(d.getTime())) return d.toISOString().split("T")[0];
  } catch (e) {
  }
  return null;
};

const escapeAttr = (str) =>
  String(str == null ? "" : str)
    .replace(/&/g, "&amp;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");

const isSuperAdmin = () =>
  typeof state !== "undefined" &&
  (state.isSuperAdmin === true ||
    (state.user && String(state.user.role || "").trim() === "최고관리자"));

const isAdmin = () =>
  isSuperAdmin() ||
  (typeof state !== "undefined" &&
    state.user &&
    String(state.user.role || "").trim() === "관리자");

const isLeader = () =>
  isAdmin() ||
  (typeof state !== "undefined" &&
    state.user &&
    String(state.user.role || "").trim() === "인도자");

if (typeof window !== "undefined") {
  window.todayISO = todayISO;
  window.parseVisitDate = parseVisitDate;
  window.formatDate = formatDate;
  window.toISODate = toISODate;
  window.isTrueValue = isTrueValue;
  window.compareAreaIds = compareAreaIds;
  window.compareCardNumbers = compareCardNumbers;
  window.parseCardNumberParts = parseCardNumberParts;
  window.formatCardNumberParts = formatCardNumberParts;
  window.getNextCardNumber = getNextCardNumber;
  window.buildInsertCardShiftPlan = buildInsertCardShiftPlan;
  window.buildEditCardMovePlan = buildEditCardMovePlan;
  window.escapeHtml = escapeHtml;
  window.escapeAttr = escapeAttr;
  window.isSuperAdmin = isSuperAdmin;
  window.isAdmin = isAdmin;
  window.isLeader = isLeader;
}

