const saveVolunteerWeekToSupabase = async (weekStart, weekData) => {
  if (!supabaseClient) return { success: false, message: "Supabase client not initialized" };
  try {
    const { error } = await supabaseClient
      .from("volunteer_weeks")
      .upsert({
        week_start: weekStart,
        data: weekData
      });

    if (error) throw error;
    return { success: true };
  } catch (err) {
    console.error("Failed to save volunteer week:", err);
    return { success: false, message: err.message };
  }
};

const updateCardFlagsInSupabase = async (areaId, cardNumber, flags) => {
  if (!supabaseClient) throw new Error("Supabase 클라이언트가 초기화되지 않았습니다.");

  const payload = {};
  if (flags.hasOwnProperty("revisit")) payload.revisit = flags.revisit;
  if (flags.hasOwnProperty("study")) payload.study = flags.study;
  if (flags.hasOwnProperty("sixMonths")) payload.six_months = flags.sixMonths;
  if (flags.hasOwnProperty("banned")) payload.banned = flags.banned;
  if (flags.hasOwnProperty("invite")) payload.invite = flags.invite;

  const { error } = await supabaseClient
    .from("cards")
    .update(payload)
    .eq("area_id", String(areaId))
    .eq("card_number", String(cardNumber));

  if (error) throw error;
  return { success: true, ...flags };
};

const deleteCardInSupabase = async (areaId, cardNumber) => {
  if (!supabaseClient) throw new Error("Supabase 클라이언트가 초기화되지 않았습니다.");

  const { data: card, error: selectError } = await supabaseClient
    .from("cards")
    .select("*")
    .eq("area_id", String(areaId))
    .eq("card_number", String(cardNumber))
    .maybeSingle();

  if (selectError) {
    console.warn("Error finding card for deletion:", selectError);
  }

  if (card) {
    const { error: insertError } = await supabaseClient
      .from("deleted_cards")
      .upsert({
        area_id: String(card.area_id),
        card_number: String(card.card_number),
        address: card.address,
        detail_address: card.detail_address,
        town: card.town,
        memo: card.memo,
        deleted_at: new Date().toISOString()
      }, { onConflict: "area_id, card_number" });

    if (insertError) {
      console.error("Failed to archive deleted card:", insertError);
    }

    const { error: deleteError } = await supabaseClient
      .from("cards")
      .delete()
      .eq("area_id", String(areaId))
      .eq("card_number", String(cardNumber));

    if (deleteError) {
      console.error("Failed to delete card from cards table:", deleteError);
      throw deleteError;
    }
  }

  return { success: true };
};

const fetchCardsForAreasInSupabase = async (areaIds) => {
  if (!supabaseClient) throw new Error("Supabase 클라이언트가 초기화되지 않았습니다.");
  const uniqueAreas = Array.from(new Set((areaIds || []).map((a) => String(a || "").trim()).filter(Boolean)));
  if (!uniqueAreas.length) return [];

  const allRows = [];
  const pageSize = 1000;
  let from = 0;
  while (true) {
    const { data, error } = await supabaseClient
      .from("cards")
      .select("id, area_id, card_number, town, address, detail_address, memo, revisit, study, six_months, banned")
      .in("area_id", uniqueAreas)
      .range(from, from + pageSize - 1);
    if (error) throw error;
    const rows = data || [];
    allRows.push(...rows);
    if (rows.length < pageSize) break;
    from += pageSize;
  }
  return allRows;
};

const fetchAllVisitsForCardInSupabase = async (areaId, cardNumber) => {
  if (!supabaseClient) throw new Error("Supabase 클라이언트가 초기화되지 않았습니다.");
  const allRows = [];
  const pageSize = 1000;
  let from = 0;
  while (true) {
    const { data, error } = await supabaseClient
      .from("visits")
      .select("id, area_id, card_number, visit_date, worker")
      .eq("area_id", String(areaId))
      .eq("card_number", String(cardNumber))
      .range(from, from + pageSize - 1);
    if (error) throw error;
    const rows = data || [];
    allRows.push(...rows);
    if (rows.length < pageSize) break;
    from += pageSize;
  }
  return allRows;
};

const ensureAreasExistInSupabase = async (areaIds) => {
  if (!supabaseClient) return;
  const uniqueAreas = Array.from(new Set((areaIds || []).map((a) => String(a || "").trim()).filter(Boolean)));
  if (!uniqueAreas.length) return;

  const { data: existing, error: selErr } = await supabaseClient
    .from("areas")
    .select("area_id")
    .in("area_id", uniqueAreas);
  if (selErr) {
    console.warn("Could not verify areas existence:", selErr);
    return;
  }
  const existingSet = new Set((existing || []).map((r) => String(r.area_id)));
  const missing = uniqueAreas.filter((a) => !existingSet.has(a)).map((a) => ({ area_id: a }));
  if (missing.length > 0) {
    const { error: insErr } = await supabaseClient
      .from("areas")
      .upsert(missing, { onConflict: "area_id", ignoreDuplicates: true });
    if (insErr) {
      console.warn("Could not auto-create missing area rows:", insErr);
    }
  }
};

const executeCardNumberPlanInSupabase = async ({
  steps = [],
  insertNewCard = null,
  primaryCardUpdates = null,
  freshCards = null,
  onProgress = null
}) => {
  if (!supabaseClient) throw new Error("Supabase 클라이언트가 초기화되지 않았습니다.");

  const makeKey = (a, c) => `${String(a)}::${String(c)}`;
  const involvedAreas = new Set();
  steps.forEach((s) => {
    if (s.fromArea) involvedAreas.add(String(s.fromArea));
    if (s.toArea) involvedAreas.add(String(s.toArea));
  });
  if (insertNewCard && insertNewCard.area_id) {
    involvedAreas.add(String(insertNewCard.area_id));
  }

  const dbCards = freshCards || (await fetchCardsForAreasInSupabase(Array.from(involvedAreas)));
  const dbCardMap = new Map(dbCards.map((c) => [makeKey(c.area_id, c.card_number), c]));

  // 1. 사전 시뮬레이션: 모든 이동 단계와 신규 삽입에 cards 유니크 충돌이 없는지 검증
  const simSet = new Set(dbCardMap.keys());
  const originTracker = new Map(); // currentKey -> { origArea, origCard }
  dbCards.forEach((c) => {
    originTracker.set(makeKey(c.area_id, c.card_number), {
      origArea: String(c.area_id),
      origCard: String(c.card_number)
    });
  });

  const initialSourceKeys = new Set();
  for (const step of steps) {
    const fromKey = makeKey(step.fromArea, step.fromCard);
    const toKey = makeKey(step.toArea, step.toCard);
    if (!simSet.has(fromKey)) {
      throw new Error(`원본 카드(${step.fromArea} - ${step.fromCard})를 찾을 수 없습니다. 새로고침 후 다시 시도해 주세요.`);
    }
    if (simSet.has(toKey)) {
      throw new Error(`대상 카드번호(${step.toArea} - ${step.toCard})가 이미 존재하여 변경할 수 없습니다.`);
    }
    if (dbCardMap.has(fromKey)) {
      initialSourceKeys.add(fromKey);
    }
    simSet.delete(fromKey);
    simSet.add(toKey);
    const origin = originTracker.get(fromKey);
    originTracker.delete(fromKey);
    if (origin) originTracker.set(toKey, origin);
  }

  if (insertNewCard) {
    const insertKey = makeKey(insertNewCard.area_id, insertNewCard.card_number);
    if (simSet.has(insertKey)) {
      throw new Error(`이미 존재하는 카드번호입니다. (${insertNewCard.area_id} - ${insertNewCard.card_number})`);
    }
  }

  // 2. 새로 점유되는 최종 대상 번호에 고아 방문내역(삭제된 카드 등)과 유니크 키 충돌이 있는지 사전 검증
  const newlyOccupiedDestinations = [];
  for (const [finalKey, origin] of originTracker.entries()) {
    const origKey = makeKey(origin.origArea, origin.origCard);
    if (finalKey !== origKey && !initialSourceKeys.has(finalKey)) {
      const sepIdx = finalKey.indexOf("::");
      const dstArea = finalKey.slice(0, sepIdx);
      const dstCard = finalKey.slice(sepIdx + 2);
      newlyOccupiedDestinations.push({ dstArea, dstCard, origArea: origin.origArea, origCard: origin.origCard });
    }
  }

  for (const item of newlyOccupiedDestinations) {
    const destVisits = await fetchAllVisitsForCardInSupabase(item.dstArea, item.dstCard);
    if (destVisits.length > 0) {
      const srcVisits = await fetchAllVisitsForCardInSupabase(item.origArea, item.origCard);
      const destKeySet = new Set(
        destVisits.map((v) => `${String(v.visit_date || "")}::${String(v.worker || "")}`)
      );
      const conflict = srcVisits.find((v) =>
        destKeySet.has(`${String(v.visit_date || "")}::${String(v.worker || "")}`)
      );
      if (conflict) {
        throw new Error(
          `대상 번호(${item.dstArea} - ${item.dstCard})에 이전 방문내역(${conflict.visit_date}, ${conflict.worker || "미기재"})과 동일한 기록이 남아 있어 번호를 변경할 수 없습니다.`
        );
      }
    }
  }

  // 3. 대상 구역이 areas 테이블에 존재하도록 보장
  const targetAreas = new Set();
  steps.forEach((s) => {
    if (s.toArea) targetAreas.add(String(s.toArea));
  });
  if (insertNewCard && insertNewCard.area_id) {
    targetAreas.add(String(insertNewCard.area_id));
  }
  await ensureAreasExistInSupabase(Array.from(targetAreas));

  // 롤백 시 복원할 원본 기본 카드 필드 보관
  let primaryOriginBackup = null;
  if (primaryCardUpdates) {
    const primaryStep = steps.find((s) => s.isPrimary);
    if (primaryStep) {
      const finalKey = makeKey(primaryStep.toArea, primaryStep.toCard);
      const origin = originTracker.get(finalKey);
      if (origin) {
        const origCardRow = dbCardMap.get(makeKey(origin.origArea, origin.origCard));
        if (origCardRow) {
          primaryOriginBackup = {
            town: origCardRow.town,
            address: origCardRow.address,
            detail_address: origCardRow.detail_address,
            memo: origCardRow.memo,
            revisit: origCardRow.revisit,
            study: origCardRow.study,
            six_months: origCardRow.six_months,
            banned: origCardRow.banned
          };
        }
      }
    }
  }

  // 4. 단계별 실행 (cards + visits 함께 이동, 오류 시 역순 자동 롤백)
  const completedSteps = [];
  const totalOps = steps.length + (insertNewCard ? 1 : 0);

  try {
    for (let i = 0; i < steps.length; i++) {
      const step = steps[i];
      if (typeof onProgress === "function") {
        onProgress(`구역카드 및 방문내역 번호 변경 중... (${i + 1}/${totalOps})`);
      }

      const cardUpdatePayload = {
        area_id: String(step.toArea),
        card_number: String(step.toCard)
      };
      if (step.isPrimary && primaryCardUpdates) {
        Object.assign(cardUpdatePayload, primaryCardUpdates);
      }

      const { error: cardErr } = await supabaseClient
        .from("cards")
        .update(cardUpdatePayload)
        .eq("area_id", String(step.fromArea))
        .eq("card_number", String(step.fromCard));

      if (cardErr) throw cardErr;

      const { error: visitErr } = await supabaseClient
        .from("visits")
        .update({
          area_id: String(step.toArea),
          card_number: String(step.toCard)
        })
        .eq("area_id", String(step.fromArea))
        .eq("card_number", String(step.fromCard));

      if (visitErr) {
        // 방금 변경한 cards 행 즉시 원복
        const revertPayload = {
          area_id: String(step.fromArea),
          card_number: String(step.fromCard)
        };
        if (step.isPrimary && primaryOriginBackup) {
          Object.assign(revertPayload, primaryOriginBackup);
        }
        await supabaseClient
          .from("cards")
          .update(revertPayload)
          .eq("area_id", String(step.toArea))
          .eq("card_number", String(step.toCard));
        throw visitErr;
      }

      completedSteps.push(step);
    }

    if (insertNewCard) {
      if (typeof onProgress === "function") {
        onProgress(`새 구역카드 저장 중... (${totalOps}/${totalOps})`);
      }
      const { error: insErr } = await supabaseClient
        .from("cards")
        .insert(insertNewCard);
      if (insErr) throw insErr;
    }

    return {
      success: true,
      movedCount: steps.filter((s) => !s.isTempPark).length
    };
  } catch (err) {
    // 부분 완료된 단계 역순 롤백
    if (completedSteps.length > 0) {
      if (typeof onProgress === "function") {
        onProgress("오류가 발생하여 이전 상태로 되돌리는 중...");
      }
      for (let j = completedSteps.length - 1; j >= 0; j--) {
        const s = completedSteps[j];
        try {
          const revertCardPayload = {
            area_id: String(s.fromArea),
            card_number: String(s.fromCard)
          };
          if (s.isPrimary && primaryOriginBackup) {
            Object.assign(revertCardPayload, primaryOriginBackup);
          }
          await supabaseClient
            .from("cards")
            .update(revertCardPayload)
            .eq("area_id", String(s.toArea))
            .eq("card_number", String(s.toCard));

          await supabaseClient
            .from("visits")
            .update({
              area_id: String(s.fromArea),
              card_number: String(s.fromCard)
            })
            .eq("area_id", String(s.toArea))
            .eq("card_number", String(s.toCard));
        } catch (rollbackErr) {
          console.error("Card rename rollback failed for step:", s, rollbackErr);
        }
      }
    }
    throw err;
  }
};

const saveCardWithNumberManagementInSupabase = async ({
  isNew,
  oldArea = "",
  oldCard = "",
  targetArea,
  targetCard,
  fields,
  autoShift = false,
  collisionMode = "none",
  onProgress = null
}) => {
  if (!supabaseClient) throw new Error("Supabase 클라이언트가 초기화되지 않았습니다.");

  const dstArea = String(targetArea || "").trim();
  const dstCard = String(targetCard || "").trim();
  const srcArea = String(oldArea || "").trim();
  const srcCard = String(oldCard || "").trim();

  if (!dstArea || !dstCard) {
    throw new Error("구역번호와 카드번호를 모두 입력해 주세요.");
  }

  // Case 1: 기존 카드의 일반 정보만 수정 (구역번호/카드번호 변경 없음)
  if (!isNew && srcArea === dstArea && srcCard === dstCard) {
    if (typeof onProgress === "function") onProgress("구역카드를 저장하는 중...");
    const { error } = await supabaseClient
      .from("cards")
      .update(fields)
      .eq("area_id", srcArea)
      .eq("card_number", srcCard);
    if (error) throw error;
    return { success: true, shiftedCount: 0, numberChanged: false };
  }

  // 최신 DB 카드 목록 조회 (동시 수정 방지)
  const areasToFetch = isNew ? [dstArea] : [srcArea, dstArea];
  const freshCards = await fetchCardsForAreasInSupabase(areasToFetch);

  if (isNew) {
    const plan = buildInsertCardShiftPlan(freshCards, dstArea, dstCard);
    if (plan.exactExists && !autoShift) {
      throw new Error(`이미 존재하는 카드번호입니다. (${dstArea} - ${dstCard})`);
    }
    if (autoShift && !plan.canShift) {
      throw new Error(plan.reason || "자동 번호 밀기를 진행할 수 없습니다.");
    }

    const insertPayload = {
      area_id: dstArea,
      card_number: dstCard,
      ...fields,
      meet: false,
      absent: false
    };

    const steps = autoShift ? plan.steps : [];
    await executeCardNumberPlanInSupabase({
      steps,
      insertNewCard: insertPayload,
      primaryCardUpdates: null,
      freshCards,
      onProgress
    });

    return {
      success: true,
      shiftedCount: steps.length,
      numberChanged: steps.length > 0
    };
  }

  // Case 2: 기존 카드의 구역번호 또는 카드번호 변경
  const movePlan = buildEditCardMovePlan(
    freshCards,
    srcArea,
    srcCard,
    dstArea,
    dstCard,
    collisionMode
  );

  if (!movePlan.valid) {
    throw new Error(movePlan.reason || "카드번호를 변경할 수 없습니다.");
  }

  await executeCardNumberPlanInSupabase({
    steps: movePlan.steps,
    insertNewCard: null,
    primaryCardUpdates: fields,
    freshCards,
    onProgress
  });

  return {
    success: true,
    shiftedCount: Math.max(0, movePlan.displayChanges.length - 1),
    numberChanged: true,
    displayChanges: movePlan.displayChanges
  };
};

const deleteVolunteerWeekFromSupabase = async (weekStart) => {
  if (!supabaseClient) return { success: false, message: "Supabase client not initialized" };
  try {
    const { error } = await supabaseClient
      .from("volunteer_weeks")
      .delete()
      .eq("week_start", weekStart);

    if (error) throw error;
    return { success: true };
  } catch (err) {
    console.error("Failed to delete volunteer week:", err);
    return { success: false, message: err.message };
  }
};

const deleteExpiredDataFromSupabase = async () => {
  if (!supabaseClient) return { success: false, message: "Supabase client not initialized" };
  try {
    const today = todayISO();

    // 1. 지나간 봉사 신청 주간 삭제
    //    - 주간의 모든 날짜(days)가 오늘 이전인 주간만 삭제
    const { data: allWeeks, error: fetchError } = await supabaseClient
      .from("volunteer_weeks")
      .select("*");

    if (fetchError) throw fetchError;

    const expiredWeekStarts = (allWeeks || [])
      .filter(row => {
        const days = (row.data && row.data.days) || [];
        if (days.length === 0) {
          // 날짜 정보가 없으면 week_start 기준으로 판단 (주간 시작 + 7일이 오늘 이전)
          const ws = row.week_start || "";
          if (!ws) return true;
          const wsDate = new Date(ws);
          if (isNaN(wsDate.getTime())) return false;
          const weekEnd = new Date(wsDate.getTime() + 7 * 24 * 60 * 60 * 1000);
          return weekEnd.toISOString().slice(0, 10) < today;
        }
        // 주간 내 날짜 중 오늘 이후인 것이 하나도 없으면 지나간 주간
        return !days.some(d => d.isoDate && d.isoDate >= today);
      })
      .map(row => row.week_start);

    let deletedWeeks = 0;
    for (const weekStart of expiredWeekStarts) {
      const { error } = await supabaseClient
        .from("volunteer_weeks")
        .delete()
        .eq("week_start", weekStart);
      if (!error) deletedWeeks++;
    }

    // 2. 지나간 차량 배정 삭제 (오늘 이전 날짜)
    const { error: carDeleteError, count: deletedCars } = await supabaseClient
      .from("car_assignments")
      .delete({ count: "exact" })
      .lt("date", today);

    if (carDeleteError) throw carDeleteError;

    return {
      success: true,
      deletedWeeks,
      deletedCars: deletedCars || 0
    };
  } catch (err) {
    console.error("Failed to delete expired data:", err);
    return { success: false, message: err.message };
  }
};

const deleteSelectedVolunteerWeeksFromSupabase = async (weekStarts) => {
  if (!supabaseClient) return { success: false, message: "Supabase client not initialized" };
  if (!weekStarts || !weekStarts.length) return { success: false, message: "선택된 주간이 없습니다." };
  try {
    // 1. 선택된 주간 정보 가져와서 포함된 날짜들 수집 (차량 배정 삭제용)
    const { data: weeksToDelete, error: fetchError } = await supabaseClient
      .from("volunteer_weeks")
      .select("*")
      .in("week_start", weekStarts);

    if (fetchError) throw fetchError;

    const datesToDelete = new Set();
    (weeksToDelete || []).forEach(row => {
      const days = (row.data && row.data.days) || [];
      days.forEach(d => {
        if (d.isoDate) datesToDelete.add(d.isoDate);
      });
      if (row.week_start) datesToDelete.add(row.week_start);
    });

    // 2. 선택된 volunteer_weeks 삭제
    let deletedWeeks = 0;
    for (const weekStart of weekStarts) {
      const { error } = await supabaseClient
        .from("volunteer_weeks")
        .delete()
        .eq("week_start", weekStart);
      if (!error) deletedWeeks++;
    }

    // 3. 해당 날짜들의 차량 배정 삭제
    let deletedCars = 0;
    if (datesToDelete.size > 0) {
      const dateArray = Array.from(datesToDelete);
      for (const d of dateArray) {
        const { error: carDeleteError, count } = await supabaseClient
          .from("car_assignments")
          .delete({ count: "exact" })
          .eq("date", d);
        if (!carDeleteError && count) deletedCars += count;
      }
    }

    return {
      success: true,
      deletedWeeks,
      deletedCars
    };
  } catch (err) {
    console.error("Failed to delete selected volunteer weeks:", err);
    return { success: false, message: err.message };
  }
};

const saveVolunteerMemos = async (weekday, slotName, fixedMemo, targetIsoDate, extraMemo) => {
  if (!supabaseClient) return { success: false, message: "Supabase client not initialized" };
  try {
    const { data: weeks, error: fetchError } = await supabaseClient
      .from("volunteer_weeks")
      .select("*");

    if (fetchError) throw fetchError;

    const targetFixed = fixedMemo !== undefined ? String(fixedMemo) : null;
    const targetExtra = extraMemo !== undefined ? String(extraMemo) : null;

    const updates = (weeks || []).map(row => {
      const weekData = { ...row.data };
      let changed = false;
      (weekData.days || []).forEach(d => {
        // 1. 요일 메모: 지정된 봉사요일(weekday)에 해당하는 모든 주간의 해당 요일에 일괄 반영
        if (targetFixed !== null && d.weekday === weekday) {
          if (slotName === "오후") {
            if ((d.fixedMemoPM || "") !== targetFixed) {
              d.fixedMemoPM = targetFixed;
              changed = true;
            }
          } else {
            if ((d.fixedMemoAM || "") !== targetFixed) {
              d.fixedMemoAM = targetFixed;
              changed = true;
            }
          }
        }
        // 2. 날짜 메모: 오직 지정된 특정 날짜(targetIsoDate)에만 단독 반영 (다른 날짜에는 절대 반영되지 않음)
        if (targetExtra !== null && d.isoDate === targetIsoDate) {
          if (slotName === "오후") {
            if ((d.extraMemoPM || "") !== targetExtra) {
              d.extraMemoPM = targetExtra;
              changed = true;
            }
          } else {
            if ((d.extraMemoAM || "") !== targetExtra) {
              d.extraMemoAM = targetExtra;
              changed = true;
            }
          }
        }
      });
      return changed ? { week_start: row.week_start, data: weekData } : null;
    }).filter(u => u !== null);

    if (updates.length > 0) {
      const { error: updateError } = await supabaseClient
        .from("volunteer_weeks")
        .upsert(updates, { onConflict: "week_start" });

      if (updateError) throw updateError;
    }

    return { success: true };
  } catch (err) {
    console.error("Failed to save volunteer memos:", err);
    return { success: false, message: err.message };
  }
};

const batchUpdateVolunteerWeekdayMemos = async (weekday, slotName, memo) => {
  return await saveVolunteerMemos(weekday, slotName, memo, null, null);
};

const restoreDeletedCardInSupabase = async (areaId, cardNumber) => {
  if (!supabaseClient) throw new Error("Supabase 클라이언트가 초기화되지 않았습니다.");

  const { data: deletedCard, error: selectError } = await supabaseClient
    .from("deleted_cards")
    .select("*")
    .eq("area_id", String(areaId))
    .eq("card_number", String(cardNumber))
    .single();

  if (selectError) throw selectError;

  if (deletedCard) {
    const { data: existingActive, error: activeCheckErr } = await supabaseClient
      .from("cards")
      .select("id")
      .eq("area_id", String(deletedCard.area_id))
      .eq("card_number", String(deletedCard.card_number))
      .maybeSingle();

    if (activeCheckErr) throw activeCheckErr;
    if (existingActive) {
      throw new Error(
        `이미 사용 중인 카드번호(${deletedCard.area_id} - ${deletedCard.card_number})가 있어 바로 복원할 수 없습니다.`
      );
    }

    await ensureAreasExistInSupabase([String(deletedCard.area_id)]);

    const { error: insertError } = await supabaseClient
      .from("cards")
      .insert({
        area_id: String(deletedCard.area_id),
        card_number: String(deletedCard.card_number),
        address: deletedCard.address,
        detail_address: deletedCard.detail_address,
        town: deletedCard.town,
        memo: deletedCard.memo
      });

    if (insertError) throw insertError;

    const { error: deleteError } = await supabaseClient
      .from("deleted_cards")
      .delete()
      .eq("area_id", String(areaId))
      .eq("card_number", String(cardNumber));

    if (deleteError) throw deleteError;
  }

  return { success: true };
};

const fetchAllRowsFromSupabase = async (tableName, options = {}) => {
  if (!supabaseClient) throw new Error("Supabase 클라이언트가 초기화되지 않았습니다.");
  const pageSize = 1000;
  const maxRows = options.maxRows || Infinity;
  const allRows = [];
  let from = 0;
  while (allRows.length < maxRows) {
    const fetchCount = Math.min(pageSize, maxRows - allRows.length);
    let query = supabaseClient.from(tableName).select("*");
    if (options.orderColumn) {
      query = query.order(options.orderColumn, { ascending: Boolean(options.ascending) });
    }
    const { data, error } = await query.range(from, from + fetchCount - 1);
    if (error) throw error;
    const rows = data || [];
    allRows.push(...rows);
    if (rows.length < fetchCount) break;
    from += fetchCount;
  }
  return allRows;
};

const purgeDeletedCardInSupabase = async (areaId, cardNumber) => {
  if (!supabaseClient) throw new Error("Supabase 클라이언트가 초기화되지 않았습니다.");

  const { error } = await supabaseClient
    .from("deleted_cards")
    .delete()
    .eq("area_id", String(areaId))
    .eq("card_number", String(cardNumber));

  if (error) throw error;
  return { success: true };
};

const apiRequest = async (action, payload = {}, method = "POST") => {
  if (!state.apiUrl) {
    if (state.isSuperAdmin) {
      showOverlay(elements.configPanel);
    }
    throw new Error("API URL이 설정되지 않았습니다.");
  }
  try {
    if (method === "GET") {
      const url = new URL(state.apiUrl);
      url.searchParams.set("action", action);
      const res = await fetch(url.toString(), { method: "GET" });
      return res.json();
    }
    const body = new URLSearchParams({ action, ...payload }).toString();
    const res = await fetch(state.apiUrl, {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded;charset=UTF-8" },
      body
    });
    return res.json();
  } catch (error) {
    alert("서버에 연결할 수 없습니다. 나중에 다시 시도해 주세요.");
    throw error;
  }
};

const loadVolunteerConfig = async () => {
  if (!supabaseClient) return;
  try {
    const { data, error } = await supabaseClient
      .from("volunteer_weeks")
      .select("*")
      .order("week_start", { ascending: true });

    if (error) throw error;

    if (data && data.length > 0) {
      state.volunteerWeeks = data.map(row => ({
        ...row.data,
        weekStartText: row.week_start
      }));
    } else {
      state.volunteerWeeks = [];
    }
    ensureVolunteerSelection();
  } catch (err) {
    console.error("Failed to load volunteer config:", err);
  }
};

const syncCardInfoOnly = async () => {
  if (!isSuperAdmin()) {
    alert("최고관리자 권한이 필요합니다.");
    return;
  }
  if (!supabaseClient) {
    alert("Supabase 설정이 올바르지 않습니다.");
    return;
  }
  if (!confirm("구글 시트에서 구역카드 정보(읍면동, 주소, 상세주소, 정보)만 가져와서 덮어쓰시겠습니까?\n(방문 내역이나 상태는 유지됩니다)")) {
    return;
  }

  setLoading(true, "구글 시트에서 카드 정보 가져오는 중...");
  try {
    const data = await apiRequest("bootstrap", {}, "GET");
    if (data.error) throw new Error(data.error);

    setLoading(true, "구역카드 정보 업데이트 중...");
    const cards = (data.cards || []).map(c => ({
      area_id: String(c["구역번호"] || ""),
      card_number: String(c["카드번호"] || ""),
      town: c["읍면동"],
      address: c["주소"],
      detail_address: c["상세주소"],
      memo: c["정보"]
    })).filter(c => c.area_id && c.card_number);

    if (cards.length) {
      const { error } = await supabaseClient.from("cards").upsert(cards, { onConflict: "area_id, card_number" });
      if (error) throw error;
    }

    setLoading(true, "데이터 다시 불러오는 중...");
    await loadData();
    renderAreas();
    renderCards();
    renderAdminPanel();
    alert("구역카드 정보가 업데이트되었습니다.");
  } catch (err) {
    console.error("Sync card info error:", err);
    alert("동기화 중 오류가 발생했습니다: " + err.message);
  } finally {
    setLoading(false);
  }
};

const migrateToSupabase = async () => {
  if (!isSuperAdmin()) {
    alert("최고관리자 권한이 필요합니다.");
    return;
  }
  if (!supabaseClient) {
    alert("Supabase 설정이 올바르지 않습니다.");
    return;
  }
  if (!confirm("구글 시트의 데이터를 Supabase로 복사하시겠습니까?")) {
    return;
  }

  setLoading(true, "구글 시트에서 데이터 가져오는 중...");
  try {
    const data = await apiRequest("bootstrap", {}, "GET");
    if (data.error) throw new Error(data.error);

    console.log("Data from Google Sheets:", data);

    const checkError = (res, stage) => {
      if (res.error) {
        console.error(`Error at ${stage}:`, res.error);
        throw new Error(`[${stage}] ${res.error.message}\n${res.error.details || ""}`);
      }
    };

    setLoading(true, "구역번호(areas) 동기화 중...");
    const areas = (data.areas || []).map(a => ({
      area_id: String(a["구역번호"] || ""),
      start_date: toIsoDate(a["시작날짜"]),
      end_date: toIsoDate(a["완료날짜"]),
      leader: a["인도자"],
      start_date_backup: toIsoDate(a["시작날짜백업"]),
      end_date_backup: toIsoDate(a["완료날짜백업"]),
      leader_backup: a["인도자백업"]
    })).filter(a => a.area_id);
    console.log("Processed areas:", areas);
    if (areas.length) {
      const res = await supabaseClient.from("areas").upsert(areas, { onConflict: "area_id" });
      checkError(res, "areas");
    }

    setLoading(true, "구역카드(cards) 동기화 중...");
    const cards = (data.cards || []).map(c => ({
      area_id: String(c["구역번호"] || ""),
      card_number: String(c["카드번호"] || ""),
      address: c["주소"],
      detail_address: c["상세주소"],
      memo: c["정보"],
      town: c["읍면동"],
      recent_visit_date: toIsoDate(c["최근방문일"]),
      prev_visit_date: toIsoDate(c["이전봉사일"]),
      meet: !!c["만남"],
      absent: !!c["부재"],
      revisit: !!c["재방"],
      study: !!c["연구"],
      six_months: !!c["6개월"],
      banned: !!c["방문금지"],
      car_id: String(c["차량"] || ""),
      assignment_date: toIsoDate(c["배정날짜"]),
      invite: !!c["초대장"],
      regular_worker: c["정기방문자"] || null
    })).filter(c => c.area_id && c.card_number);
    console.log("Processed cards:", cards);
    if (cards.length) {
      const res = await supabaseClient.from("cards").upsert(cards, { onConflict: "area_id, card_number" });
      checkError(res, "cards");
    }

    setLoading(true, "삭제된카드(deleted_cards) 동기화 중...");
    const deletedCards = (data.deletedCards || []).map(dc => ({
      area_id: String(dc["구역번호"] || ""),
      card_number: String(dc["카드번호"] || ""),
      address: dc["주소"],
      detail_address: dc["상세주소"],
      town: dc["읍면동"],
      memo: dc["정보"],
      deleted_at: toIsoDate(dc["삭제일"]) || new Date().toISOString()
    })).filter(dc => dc.area_id && dc.card_number);
    console.log("Processed deleted cards:", deletedCards);
    if (deletedCards.length) {
      const res = await supabaseClient.from("deleted_cards").upsert(deletedCards, { onConflict: "area_id, card_number" });
      checkError(res, "deleted_cards");
    }

    setLoading(true, "전도인명단(evangelists) 동기화 중...");
    const evangelists = (data.evangelists || []).map(e => ({
      name: String(e["이름"] || ""),
      password: String(e["비밀번호"] || ""),
      role: e["역할"] || e["권한"] || "전도인",
      gender: e["성별"] || "",
      driver: isTrueValue(e["운전자"]),
      capacity: Number(e["차량"]) || 0,
      spouse: e["부부"] || "",
      is_deaf: isTrueValue(e["농인"])
    })).filter(e => e.name);
    console.log("Processed evangelists:", evangelists);
    if (evangelists.length) {
      const res = await supabaseClient.from("evangelists").upsert(evangelists, { onConflict: "name" });
      checkError(res, "evangelists");
    }

    setLoading(true, "완료내역(completions) 동기화 중...");
    const completions = (data.completions || []).map(c => ({
      area_id: String(c["구역번호"] || c["areaId"] || ""),
      start_date: toIsoDate(c["시작날짜"] || c["startDate"]),
      end_date: toIsoDate(c["완료날짜"] || c["completionDate"] || c["endDate"]),
      leader: c["인도자"] || c["leader"]
    })).filter(c => c.area_id && c.end_date);
    console.log("Processed completions:", completions);
    if (completions.length) {
      const res = await supabaseClient.from("completions").upsert(completions, { onConflict: "area_id, end_date" });
      checkError(res, "completions");
    }

    setLoading(true, "방문기록(visits) 동기화 중...");
    const visits = (data.visits || []).map(v => ({
      area_id: String(v["구역번호"] || v["areaId"] || ""),
      card_number: String(v["카드번호"] || v["구역카드"] || v["cardNumber"] || ""),
      visit_date: toIsoDate(v["방문날짜"] || v["방문일"] || v["날짜"]),
      worker: String(v["전도인"] || v["방문자"] || "").trim(),
      result: v["결과"] || v["방문결과"],
      note: v["메모"] || v["비고"]
    })).filter(v => v.area_id && v.card_number && v.visit_date);
    if (visits.length) {
      for (let i = 0; i < visits.length; i += 200) {
        // ignoreDuplicates: true 를 사용하여 이미 존재하는 방문기록은 덮어쓰지 않음
        const res = await supabaseClient.from("visits").upsert(visits.slice(i, i + 200), { 
          onConflict: "area_id, card_number, visit_date, worker",
          ignoreDuplicates: true 
        });
        checkError(res, `visits (chunk ${i / 200 + 1})`);
      }
    }

    setLoading(true, "차량배정(assignments) 동기화 중...");
    const assignments = (data.assignments || []).map(a => ({
      date: toIsoDate(a["날짜"]),
      slot: a["시간대"] || "오전",
      car_id: String(a["차량"] || ""),
      driver: a["운전자"] || a["이름"],
      passengers: Array.isArray(a["동승자"]) ? a["동승자"] : []
    })).filter(a => a.date && a.car_id);
    if (assignments.length) {
      const res = await supabaseClient.from("car_assignments").upsert(assignments, {
        onConflict: "date, slot, car_id",
        ignoreDuplicates: true
      });
      checkError(res, "car_assignments");
    }

    setLoading(true, "봉사신청(volunteer_weeks) 동기화 중...");
    try {
      const volData = await apiRequest("getVolunteerConfig", {});
      if (volData && volData.weeks && volData.weeks.length > 0) {
        for (const week of volData.weeks) {
          const weekStart = week.weekStartISO || toIsoDate(week.weekStartText);
          if (weekStart) {
            const { error: volError } = await supabaseClient
              .from("volunteer_weeks")
              .upsert({
                week_start: weekStart,
                data: week
              });
            if (volError) console.error("Volunteer sync error for week " + weekStart, volError);
          }
        }
      }
    } catch (err) {
      console.warn("Volunteer data sync failed (optional):", err);
    }

    setLoading(true, "초대장배부(invite_campaign) 동기화 중...");
    try {
      if (data.inviteCampaign) {
        const ic = data.inviteCampaign;
        if (ic.startDate) {
          await supabaseClient.from("invite_campaign").upsert({
            status: ic.active ? "active" : "finished",
            start_date: toIsoDate(ic.startDate),
            end_date: toIsoDate(ic.endDate),
            memo: ic.memo || ""
          }, { onConflict: "start_date" });
        }
      }
    } catch (err) {
      console.warn("Invite campaign sync failed (optional):", err);
    }

    alert("동기화가 완료되었습니다!");
    location.reload();
  } catch (err) {
    console.error("Migration error:", err);
    alert("동기화 실패: " + err.message);
  } finally {
    setLoading(false);
  }
};

const migrateToSheets = async () => {
  if (!isSuperAdmin()) {
    alert("최고관리자 권한이 필요합니다.");
    return;
  }
  if (!confirm("Supabase의 데이터를 구글 시트로 '전체 덮어쓰기' 하시겠습니까?\n이 작업은 구글 시트의 기존 내용을 삭제하고 Supabase 내용으로 교체합니다.")) {
    return;
  }

  setLoading(true, "Supabase에서 데이터 가져오는 중...");
  try {
    if (!supabaseClient) throw new Error("Supabase 클라이언트가 초기화되지 않았습니다.");

    const areas = await fetchAllRowsFromSupabase("areas");
    const cards = await fetchAllRowsFromSupabase("cards");
    const deletedCards = await fetchAllRowsFromSupabase("deleted_cards");
    const evangelists = await fetchAllRowsFromSupabase("evangelists");
    const completions = await fetchAllRowsFromSupabase("completions");
    const visits = await fetchAllRowsFromSupabase("visits", { orderColumn: "visit_date", ascending: false });
    const assignments = await fetchAllRowsFromSupabase("car_assignments");
    const volunteerWeeks = await fetchAllRowsFromSupabase("volunteer_weeks");
    const inviteCampaign = await fetchAllRowsFromSupabase("invite_campaign");

    const payload = {
      areas: (areas || []).map(a => ({
        "구역번호": a.area_id, 
        "시작날짜": a.start_date, 
        "완료날짜": a.end_date, 
        "인도자": a.leader,
        "시작날짜백업": a.start_date_backup,
        "완료날짜백업": a.end_date_backup,
        "인도자백업": a.leader_backup
      })),
      cards: (cards || []).map(c => ({
        "구역번호": c.area_id, 
        "카드번호": c.card_number, 
        "읍면동": c.town, 
        "주소": c.address, 
        "상세주소": c.detail_address,
        "정보": c.memo,
        "정기방문자": c.regular_worker,
        "최근방문일": c.recent_visit_date, 
        "이전봉사일": c.prev_visit_date,
        "만남": c.meet, 
        "부재": c.absent, 
        "재방": c.revisit, 
        "연구": c.study,
        "6개월": c.six_months, 
        "방문금지": c.banned, 
        "차량": c.car_id, 
        "배정날짜": c.assignment_date,
        "초대장": c.invite
      })),
      deletedCards: (deletedCards || []).map(dc => ({
        "구역번호": dc.area_id, "카드번호": dc.card_number, "주소": dc.address, "삭제일": dc.deleted_at
      })),
      evangelists: (evangelists || []).map(e => ({
        "이름": e.name, 
        "비밀번호": e.password, 
        "역할": e.role,
        "성별": e.gender,
        "농인": e.is_deaf,
        "운전자": e.driver,
        "차량": e.capacity,
        "부부": e.spouse
      })),
      completions: (completions || []).map(c => ({
        "구역번호": c.area_id, 
        "완료날짜": c.end_date, 
        "인도자": c.leader,
        "비고": ""
      })),
      visits: (visits || []).map(v => ({
        "구역번호": v.area_id,
        "카드번호": v.card_number,
        "방문날짜": v.visit_date,
        "전도인": v.worker,
        "결과": v.result,
        "메모": v.note
      })),
      assignments: (assignments || []).map(a => ({
        "날짜": a.date,
        "시간대": a.slot,
        "차량": a.car_id,
        "이름": a.driver,
        "역할": (a.passengers || []).join(", ")
      })),
      volunteerWeeks: (volunteerWeeks || []).map(vw => ({
        "주차시작": vw.week_start,
        "데이터": JSON.stringify(vw.data)
      })),
      inviteCampaign: (inviteCampaign || []).map(ic => ({
        "상태": ic.status,
        "시작일": ic.start_date,
        "종료일": ic.end_date,
        "메모": ic.memo
      }))
    };

    setLoading(true, "구글 시트로 데이터 전송 중...");
    const res = await apiRequest("syncFromSupabase", { data: JSON.stringify(payload) });

    if (res.success) {
      alert("구글 시트 덮어쓰기가 완료되었습니다!");
    } else {
      throw new Error(res.message);
    }
  } catch (err) {
    console.error("Sync to Sheets error:", err);
    alert("동기화 실패: " + err.message);
  } finally {
    setLoading(false);
  }
};

const loadData = async () => {
  setLoading(true, "데이터 불러오는 중...");
  try {
    if (supabaseClient) {
      try {
        const areas = await fetchAllRowsFromSupabase("areas");

        if (areas && areas.length > 0) {
          let cards = [];
          try {
            cards = await fetchAllRowsFromSupabase("cards");
          } catch (cardsError) {
            console.error("Supabase load error (cards):", cardsError);
          }

          const evangelists = await fetchAllRowsFromSupabase("evangelists");
          const { data: assignments } = await supabaseClient.from("car_assignments").select("*").gte("date", todayISO());
          const { data: inviteCampaign } = await supabaseClient.from("invite_campaign").select("*").order("created_at", { ascending: false }).limit(1);
          const completions = await fetchAllRowsFromSupabase("completions");
          const deletedCards = await fetchAllRowsFromSupabase("deleted_cards", { orderColumn: "deleted_at", ascending: false });

          updateAppTitle();

          state.data.areas = (areas || []).map(a => ({
            "구역번호": a.area_id, "시작날짜": a.start_date, "완료날짜": a.end_date, "인도자": a.leader
          }));
          state.data.cards = (cards || []).map(c => ({
            id: c.id,
            "구역번호": c.area_id, "카드번호": c.card_number, "주소": c.address,
            "상세주소": c.detail_address, "정보": c.memo, "읍면동": c.town,
            "정기방문자": c.regular_worker,
            "최근방문일": c.recent_visit_date, "이전봉사일": c.prev_visit_date,
            "만남": c.meet, "부재": c.absent, "재방": c.revisit, "연구": c.study,
            "6개월": c.six_months, "방문금지": c.banned, "차량": c.car_id, "배정날짜": c.assignment_date,
            "초대장": c.invite
          }));
          state.data.deletedCards = (deletedCards || []).map(dc => ({
            id: dc.id,
            "구역번호": dc.area_id, "카드번호": dc.card_number, "주소": dc.address,
            "상세주소": dc.detail_address, "정보": dc.memo, "읍면동": dc.town,
            "삭제일": dc.deleted_at
          }));
          state.data.evangelists = (evangelists || []).map(e => ({
            "이름": e.name, "비밀번호": e.password, "역할": e.role,
            "성별": e.gender, "농인": isTrueValue(e.is_deaf), "운전자": isTrueValue(e.driver),
            "차량": e.capacity, "부부": e.spouse
          }));
          state.data.assignments = (assignments || []).map(a => ({
            id: a.id,
            "날짜": a.date, "시간대": a.slot, "차량": a.car_id, "이름": a.driver, "동승자": a.passengers || []
          }));
          state.inviteCampaign = inviteCampaign && inviteCampaign[0] ? {
            id: inviteCampaign[0].id,
            active: inviteCampaign[0].status === "active",
            startDate: inviteCampaign[0].start_date,
            endDate: inviteCampaign[0].end_date,
            memo: inviteCampaign[0].memo
          } : null;
          state.data.completions = (completions || []).map(c => ({
            id: c.id,
            "구역번호": c.area_id, "시작날짜": c.start_date, "완료날짜": c.end_date, "인도자": c.leader
          }));

          const visits = await fetchAllRowsFromSupabase("visits", {
            orderColumn: "visit_date",
            ascending: false,
            maxRows: 3000
          });
          state.data.visits = (visits || []).map(v => ({
            id: v.id,
            "구역번호": v.area_id, "카드번호": v.card_number, "방문날짜": v.visit_date,
            "전도인": v.worker, "결과": v.result, "메모": v.note
          }));

          console.log("Supabase data loaded");
          return;
        }
      } catch (supaErr) {
        console.warn("Supabase loading failed, trying Google Sheets:", supaErr);
      }
    }

    const data = await apiRequest("bootstrap", {}, "GET");
    if (data.error) throw new Error(data.error);

    state.data.cards = data.cards || [];
    state.data.areas = data.areas || data.areaStatus || [];
    state.data.completions = data.completions || [];
    state.data.visits = data.visits || [];
    state.data.evangelists = data.evangelists || [];
    state.data.assignments = data.assignments || [];
    state.data.assignments = sanitizeAssignmentRows(state.data.assignments);
    state.inviteCampaign = data.inviteCampaign || null;
    state.data.deletedCards = data.deletedCards || [];

    console.log("Google Sheets data loaded (Fallback)");
  } catch (err) {
    console.error("Data load error:", err);
    alert("데이터를 불러오지 못했습니다: " + err.message);
  } finally {
    setLoading(false);
  }
};
