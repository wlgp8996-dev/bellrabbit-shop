/**
 * 벨래빗상점 실시간 QR 셀프 계산대 — Google Apps Script 백엔드
 *
 * 배포 방법 (딱 1번, 약 30초):
 * 1) 구글 시트 열기: https://docs.google.com/spreadsheets/d/15qBH-en318P2Qp51z12iTmxcmFt3Dw_ApaF4daWQiKM/edit
 * 2) 상단 메뉴 [확장 프로그램] -> [Apps Script]
 * 3) 기본 코드 지우고 이 파일 내용을 전체 붙여넣기 -> 저장 (Ctrl/Cmd + S)
 * 4) 우측 상단 [배포] -> [새 배포] -> 유형: [웹 앱]
 *    - 실행 주체: 나
 *    - 액세스 권한: 모든 사용자
 * 5) [배포] 클릭 후 나온 https://script.google.com/macros/s/.../exec 주소를
 *    지혜님 채팅창에 붙여넣어 주세요!
 */

const SHEET_ID = "15qBH-en318P2Qp51z12iTmxcmFt3Dw_ApaF4daWQiKM";
const NOTIFY_EMAIL = "wlgp8996@gmail.com"; // 주문 들어올 때마다 즉시 이메일 알림 발송
const TAB_PRODUCTS = "상품·재고";
const TAB_ORDERS   = "주문내역";
const TAB_MEMBERS  = "회원·도장판";
const TAB_SETTINGS = "설정";

function sha256Hex(text) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

function getSpreadsheet() {
  return SpreadsheetApp.openById(SHEET_ID);
}

function readSettings() {
  const sh = getSpreadsheet().getSheetByName(TAB_SETTINGS);
  const rows = sh.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) map[String(rows[i][0]).trim()] = rows[i][1];
  }
  return map;
}

function readProducts() {
  const sh = getSpreadsheet().getSheetByName(TAB_PRODUCTS);
  const rows = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0]) continue;
    const stock = Number(r[4] || 0);
    out.push({
      id: String(r[0]),
      name: String(r[1]),
      cat: String(r[2]),
      price: Number(r[3] || 0),
      stock: stock,
      soldOut: stock <= 0,
      ownerOnly: String(r[6] || "").toUpperCase() === "Y",
      bundleGroup: String(r[7] || ""),
      emoji: String(r[8] || "🎁")
    });
  }
  return out;
}

function normPhone(v) {
  let d = String(v || "").replace(/\D/g, "");
  if (d.length === 10 && d.startsWith("10")) d = "0" + d;
  return d;
}

function findMemberRow(phone) {
  const sh = getSpreadsheet().getSheetByName(TAB_MEMBERS);
  const rows = sh.getDataRange().getValues();
  const key = normPhone(phone);
  for (let i = 1; i < rows.length; i++) {
    if (normPhone(rows[i][0]) === key) return { rowIdx: i + 1, data: rows[i] };
  }
  return null;
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || "catalog";
  if (action === "catalog") {
    return jsonOut({
      ok: true,
      settings: readSettings(),
      products: readProducts()
    });
  }
  return jsonOut({ ok: false, error: "unknown_action" });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);
  try {
    const body = JSON.parse((e.postData && e.postData.contents) || "{}");
    const action = body.action;

    if (action === "signup") {
      const phone = normPhone(body.phone);
      const pin = String(body.pin || "");
      const name = String(body.name || "").trim();
      if (phone.length < 10 || !/^\d{6}$/.test(pin) || !name) {
        return jsonOut({ ok: false, error: "전화번호, 이름, 숫자 6자리 비밀번호를 정확히 입력해 주세요." });
      }
      if (findMemberRow(phone)) {
        return jsonOut({ ok: false, error: "이미 가입된 전화번호예요. 로그인해 주세요!" });
      }
      const salt = Utilities.getUuid().slice(0, 12);
      const hash = sha256Hex(salt + ":" + pin);
      const sh = getSpreadsheet().getSheetByName(TAB_MEMBERS);
      sh.appendRow(["'" + phone, hash, salt, name, 0, "N", "N", "N", new Date().toISOString().slice(0, 10)]);
      return jsonOut({
        ok: true,
        member: { phone: phone, name: name, stamps: 0, used5: false, used10: false, usedYt: false }
      });
    }

    if (action === "login") {
      const phone = normPhone(body.phone);
      const pin = String(body.pin || "");
      const found = findMemberRow(phone);
      if (!found) return jsonOut({ ok: false, error: "가입되지 않은 전화번호예요." });
      const r = found.data;
      const hash = sha256Hex(String(r[2]) + ":" + pin);
      if (hash !== String(r[1])) return jsonOut({ ok: false, error: "비밀번호 6자리가 맞지 않아요." });
      return jsonOut({
        ok: true,
        member: {
          phone: phone,
          name: String(r[3]),
          stamps: Number(r[4] || 0),
          used5: String(r[5]) === "Y",
          used10: String(r[6]) === "Y",
          usedYt: String(r[7]) === "Y"
        }
      });
    }

    if (action === "order") {
      const ss = getSpreadsheet();
      const prodSh = ss.getSheetByName(TAB_PRODUCTS);
      const prodRows = prodSh.getDataRange().getValues();
      const orderItems = body.items || [];
      if (!orderItems.length) return jsonOut({ ok: false, error: "담은 상품이 없어요." });

      // Check & subtract stock atomically
      const rowMap = {};
      for (let i = 1; i < prodRows.length; i++) {
        rowMap[String(prodRows[i][0])] = { rowIdx: i + 1, price: Number(prodRows[i][3] || 0), stock: Number(prodRows[i][4] || 0), name: String(prodRows[i][1]), ownerOnly: String(prodRows[i][6]).toUpperCase() === "Y" };
      }
      for (const it of orderItems) {
        const info = rowMap[String(it.id)];
        if (!info || info.ownerOnly) return jsonOut({ ok: false, error: "주문할 수 없는 상품이 포함돼 있어요." });
        if (info.stock < Number(it.qty || 0)) {
          return jsonOut({ ok: false, error: `${info.name} 재고가 부족해요! (남은 수량 ${info.stock}개)` });
        }
      }
      for (const it of orderItems) {
        const info = rowMap[String(it.id)];
        const newStock = Math.max(0, info.stock - Number(it.qty || 0));
        prodSh.getRange(info.rowIdx, 5).setValue(newStock);
        info.stock = newStock;
      }

      const orderNo = "BR-" + String(Date.now()).slice(-6);
      const itemsText = orderItems.map(it => `${it.name} x${it.qty}`).join(" / ");
      const orderSh = ss.getSheetByName(TAB_ORDERS);
      const nowStr = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd HH:mm");

      orderSh.appendRow([
        orderNo,
        nowStr,
        body.fulfillment || "매장",
        body.depositor || "",
        normPhone(body.memberPhone || ""),
        body.shipName || "",
        body.shipPhone || "",
        body.shipAddr || "",
        itemsText,
        Number(body.rawTotal || 0),
        Number(body.bundleDisc || 0),
        Number(body.ytDisc || 0),
        body.ytId || "",
        Number(body.deliveryFee || 0),
        Number(body.finalTotal || 0),
        body.cashType || "미신청",
        body.cashNum || "",
        "입금확인대기",
        "확인대기"
      ]);

      // 즉시 주문 알림 이메일 발송 (아이폰 Gmail 푸시 알림!)
      try {
        const tag = (body.fulfillment === "택배") ? "[택배주문]" : "[매장·계좌이체]";
        const subject = `🐰 ${tag} ${body.depositor || "고객"}님 ${Number(body.finalTotal || 0).toLocaleString("ko-KR")}원 (${orderNo})`;
        const lines = [
          `새 주문이 들어왔어요!`,
          ``,
          `주문번호: ${orderNo}`,
          `일시: ${nowStr}`,
          `수령방식: ${body.fulfillment || "매장"}`,
          `입금자명: ${body.depositor || ""}`,
          `품목: ${itemsText}`,
          `최종금액: ${Number(body.finalTotal || 0).toLocaleString("ko-KR")}원`,
          body.ytId ? `유튜브 할인: ${body.ytId} (−1,000원, 실제 구독 확인 필요)` : "",
          body.fulfillment === "택배" ? `배송정보: ${body.shipName} / ${body.shipPhone} / ${body.shipAddr}` : "",
          body.cashType && body.cashType !== "미신청" ? `현금영수증 요청: ${body.cashType} (${body.cashNum})` : "",
          ``,
          `시트 바로 열기: https://docs.google.com/spreadsheets/d/${SHEET_ID}/edit`
        ].filter(Boolean).join("\n");
        MailApp.sendEmail(NOTIFY_EMAIL, subject, lines);
      } catch (mailErr) {
        // 메일 권한 미승인 시에도 주문 저장은 정상 완료
      }

      return jsonOut({
        ok: true,
        orderNo: orderNo,
        time: nowStr,
        products: readProducts()
      });
    }


    if (action === "my_orders") {
      const phone = normPhone(body.phone || "");
      const pin = String(body.pin || "").trim();
      if (!phone || !/^\d{6}$/.test(pin)) return jsonOut({ ok: false, error: "전화번호와 숫자 6자리를 입력해 주세요." });
      const foundM = findMemberRow(phone);
      if (!foundM || sha256Hex(String(foundM.data[2]) + ":" + pin) !== String(foundM.data[1])) {
        return jsonOut({ ok: false, error: "회원 정보가 맞지 않아요." });
      }
      const oRows = sheet(TAB_ORDERS).getDataRange().getValues();
      const out = [];
      for (let i = oRows.length - 1; i >= 1; i--) {
        const r = oRows[i];
        const rowPhone = normPhone(r[4] || "");
        const rowCash = normPhone(r[6] || "");
        if (rowPhone === phone || rowCash === phone) {
          out.push({
            orderNo: String(r[0] || ""),
            time: String(r[1] || ""),
            fulfillment: String(r[2] || "매장"),
            depositor: String(r[3] || ""),
            itemsText: String(r[8] || ""),
            finalTotal: Number(r[13] || r[9] || 0),
            status: String(r[16] || "입금 확인 대기")
          });
        }
      }
      return jsonOut({ ok: true, orders: out });
    }

    if (action === "cancel_order") {
      const orderNo = String(body.orderNo || "").trim();
      if (!orderNo) return jsonOut({ ok: false, error: "주문번호가 없어요." });
      const ss = getSpreadsheet();
      const oSh = ss.getSheetByName(TAB_ORDERS);
      const oRows = oSh.getDataRange().getValues();
      let foundRow = -1;
      let rowData = null;
      for (let i = 1; i < oRows.length; i++) {
        if (String(oRows[i][0] || "").trim() === orderNo) {
          foundRow = i + 1;
          rowData = oRows[i];
          break;
        }
      }
      if (foundRow === -1) return jsonOut({ ok: false, error: "주문번호를 찾지 못했어요." });

      const prevDeposit = String(rowData[17] || "");
      const prevStampStatus = String(rowData[18] || "");
      if (prevDeposit === "취소됨") return jsonOut({ ok: true, already: true });

      // Mark R(18)=취소됨, S(19)=제외
      oSh.getRange(foundRow, 18).setValue("취소됨");
      oSh.getRange(foundRow, 19).setValue("제외");

      // Restore stock from items text ("상품명 x수량 / ...")
      const itemsText = String(rowData[8] || "");
      if (itemsText) {
        const pSh = ss.getSheetByName(TAB_PRODUCTS);
        const pRows = pSh.getDataRange().getValues();
        const nameToRow = {};
        for (let i = 1; i < pRows.length; i++) {
          nameToRow[String(pRows[i][1] || "").trim()] = { rowIdx: i + 1, stock: Number(pRows[i][4] || 0) };
        }
        itemsText.split(" / ").forEach(part => {
          const m = part.match(/^(.+?)\s*x(\d+)$/);
          if (!m) return;
          const nm = m[1].trim();
          const qty = Number(m[2] || 0);
          if (nameToRow[nm] && qty > 0) {
            const next = nameToRow[nm].stock + qty;
            pSh.getRange(nameToRow[nm].rowIdx, 5).setValue(next);
            nameToRow[nm].stock = next;
          }
        });
      }

      // Subtract stamps from 회원·도장판 if previously 적립완료
      const memPhone = normPhone(body.phone || rowData[4] || "");
      const finalAmt = Math.max(0, Number(rowData[14] || rowData[9] || 0) - Number(rowData[13] || 0));
      const lostStamps = Math.floor(finalAmt / 5000);
      if (prevStampStatus === "적립완료" && memPhone && lostStamps > 0) {
        const mSh = ss.getSheetByName(TAB_MEMBERS);
        const mRows = mSh.getDataRange().getValues();
        for (let i = 1; i < mRows.length; i++) {
          if (normPhone(mRows[i][0] || "") === memPhone) {
            const cur = Number(mRows[i][4] || 0);
            mSh.getRange(i + 1, 5).setValue(Math.max(0, cur - lostStamps));
            break;
          }
        }
      }
      return jsonOut({ ok: true, orderNo: orderNo, status: "취소됨" });
    }

    if (action === "admin_overview") {
      if (String(body.pin || "") !== "080846") return jsonOut({ ok: false, error: "비밀번호가 맞지 않아요." });
      const ss = getSpreadsheet();
      const todayStr = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd");

      const oRows = ss.getSheetByName(TAB_ORDERS).getDataRange().getValues();
      const orders = [];
      let totalPaid = 0, todayPaid = 0, waitCount = 0;
      for (let i = oRows.length - 1; i >= 1; i--) {
        const r = oRows[i];
        if (!r[0]) continue;
        const amt = Number(r[14] || r[9] || 0);
        const dep = String(r[17] || "입금확인대기");
        const t = String(r[1] || "");
        if (dep === "입금완료") {
          totalPaid += amt;
          if (t.indexOf(todayStr) === 0) todayPaid += amt;
        } else if (dep === "입금확인대기") {
          waitCount++;
        }
        orders.push({
          orderNo: String(r[0] || ""),
          time: t,
          fulfillment: String(r[2] || "매장"),
          depositor: String(r[3] || ""),
          phone: normPhone(r[4] || ""),
          shipName: String(r[5] || ""),
          shipPhone: String(r[6] || ""),
          shipAddr: String(r[7] || ""),
          itemsText: String(r[8] || ""),
          ytHandle: String(r[12] || ""),
          deliveryFee: Number(r[13] || 0),
          finalTotal: amt,
          cashType: String(r[15] || "미신청"),
          cashNum: String(r[16] || ""),
          depositStatus: dep,
          stampStatus: String(r[18] || "확인대기")
        });
      }

      const pRows = ss.getSheetByName(TAB_PRODUCTS).getDataRange().getValues();
      const products = [];
      for (let i = 1; i < pRows.length; i++) {
        if (!pRows[i][0]) continue;
        products.push({
          id: String(pRows[i][0]),
          name: String(pRows[i][1] || ""),
          cat: String(pRows[i][2] || ""),
          price: Number(pRows[i][3] || 0),
          stock: Number(pRows[i][4] || 0),
          ownerOnly: String(pRows[i][6] || "").toUpperCase() === "Y"
        });
      }

      const mRows = ss.getSheetByName(TAB_MEMBERS).getDataRange().getValues();
      const members = [];
      for (let i = 1; i < mRows.length; i++) {
        if (!mRows[i][0]) continue;
        members.push({
          phone: normPhone(mRows[i][0]),
          name: String(mRows[i][3] || ""),
          stamps: Number(mRows[i][4] || 0),
          used5: String(mRows[i][5] || "N"),
          used10: String(mRows[i][6] || "N"),
          ytUsed: String(mRows[i][7] || "N"),
          joinedAt: String(mRows[i][8] || "")
        });
      }

      return jsonOut({
        ok: true,
        summary: { totalPaid: totalPaid, todayPaid: todayPaid, waitCount: waitCount, orderCount: orders.length, memberCount: members.length },
        orders: orders,
        products: products,
        members: members
      });
    }

    if (action === "admin_confirm_deposit") {
      if (String(body.pin || "") !== "080846") return jsonOut({ ok: false, error: "비밀번호가 맞지 않아요." });
      const orderNo = String(body.orderNo || "").trim();
      const ss = getSpreadsheet();
      const oSh = ss.getSheetByName(TAB_ORDERS);
      const oRows = oSh.getDataRange().getValues();
      let foundRow = -1, rowData = null;
      for (let i = 1; i < oRows.length; i++) {
        if (String(oRows[i][0] || "").trim() === orderNo) { foundRow = i + 1; rowData = oRows[i]; break; }
      }
      if (foundRow === -1) return jsonOut({ ok: false, error: "주문을 찾지 못했어요." });
      const prevStamp = String(rowData[18] || "");
      oSh.getRange(foundRow, 18).setValue("입금완료");

      const memPhone = normPhone(rowData[4] || "");
      const baseAmt = Math.max(0, Number(rowData[14] || rowData[9] || 0) - Number(rowData[13] || 0));
      const addSt = Math.floor(baseAmt / 5000);
      let added = 0;
      if (prevStamp !== "적립완료" && memPhone && addSt > 0) {
        const mSh = ss.getSheetByName(TAB_MEMBERS);
        const mRows = mSh.getDataRange().getValues();
        for (let i = 1; i < mRows.length; i++) {
          if (normPhone(mRows[i][0] || "") === memPhone) {
            mSh.getRange(i + 1, 5).setValue(Number(mRows[i][4] || 0) + addSt);
            oSh.getRange(foundRow, 19).setValue("적립완료");
            added = addSt;
            break;
          }
        }
      }
      return jsonOut({ ok: true, orderNo: orderNo, addedStamps: added });
    }

    if (action === "admin_update_stock") {
      if (String(body.pin || "") !== "080846") return jsonOut({ ok: false, error: "비밀번호가 맞지 않아요." });
      const id = String(body.id || "").trim();
      const stock = Math.max(0, Number(body.stock || 0));
      const pSh = getSpreadsheet().getSheetByName(TAB_PRODUCTS);
      const pRows = pSh.getDataRange().getValues();
      for (let i = 1; i < pRows.length; i++) {
        if (String(pRows[i][0] || "").trim() === id) {
          pSh.getRange(i + 1, 5).setValue(stock);
          return jsonOut({ ok: true, id: id, stock: stock });
        }
      }
      return jsonOut({ ok: false, error: "상품을 찾지 못했어요." });
    }

    if (action === "admin_update_stamp") {
      if (String(body.pin || "") !== "080846") return jsonOut({ ok: false, error: "비밀번호가 맞지 않아요." });
      const phone = normPhone(body.phone || "");
      const delta = Number(body.delta || 0);
      const mSh = getSpreadsheet().getSheetByName(TAB_MEMBERS);
      const mRows = mSh.getDataRange().getValues();
      for (let i = 1; i < mRows.length; i++) {
        if (normPhone(mRows[i][0] || "") === phone) {
          const next = Math.max(0, Number(mRows[i][4] || 0) + delta);
          mSh.getRange(i + 1, 5).setValue(next);
          return jsonOut({ ok: true, phone: phone, stamps: next });
        }
      }
      return jsonOut({ ok: false, error: "회원을 찾지 못했어요." });
    }

    if (action === "admin_delete_order") {
      if (String(body.pin || "") !== "080846") return jsonOut({ ok: false, error: "비밀번호가 맞지 않아요." });
      const orderNo = String(body.orderNo || "").trim();
      const ss = getSpreadsheet();
      const oSh = ss.getSheetByName(TAB_ORDERS);
      const oRows = oSh.getDataRange().getValues();
      let foundRow = -1, rowData = null;
      for (let i = 1; i < oRows.length; i++) {
        if (String(oRows[i][0] || "").trim() === orderNo) { foundRow = i + 1; rowData = oRows[i]; break; }
      }
      if (foundRow === -1) return jsonOut({ ok: false, error: "주문을 찾지 못했어요." });

      const prevDep = String(rowData[17] || "");
      const prevStamp = String(rowData[18] || "");

      // Restore stock only if it wasn't already cancelled
      if (prevDep !== "취소됨") {
        const itemsText = String(rowData[8] || "");
        if (itemsText) {
          const pSh = ss.getSheetByName(TAB_PRODUCTS);
          const pRows = pSh.getDataRange().getValues();
          const nameToRow = {};
          for (let i = 1; i < pRows.length; i++) {
            nameToRow[String(pRows[i][1] || "").trim()] = { rowIdx: i + 1, stock: Number(pRows[i][4] || 0) };
          }
          itemsText.split(" / ").forEach(part => {
            const m = part.match(/^(.+?)\s*x(\d+)$/);
            if (!m) return;
            const nm = m[1].trim(), qty = Number(m[2] || 0);
            if (nameToRow[nm] && qty > 0) {
              const next = nameToRow[nm].stock + qty;
              pSh.getRange(nameToRow[nm].rowIdx, 5).setValue(next);
              nameToRow[nm].stock = next;
            }
          });
        }
      }

      // Subtract stamps if previously 적립완료
      const memPhone = normPhone(rowData[4] || "");
      const baseAmt = Math.max(0, Number(rowData[14] || rowData[9] || 0) - Number(rowData[13] || 0));
      const lostSt = Math.floor(baseAmt / 5000);
      if (prevStamp === "적립완료" && memPhone && lostSt > 0) {
        const mSh = ss.getSheetByName(TAB_MEMBERS);
        const mRows = mSh.getDataRange().getValues();
        for (let i = 1; i < mRows.length; i++) {
          if (normPhone(mRows[i][0] || "") === memPhone) {
            mSh.getRange(i + 1, 5).setValue(Math.max(0, Number(mRows[i][4] || 0) - lostSt));
            break;
          }
        }
      }

      oSh.deleteRow(foundRow);
      return jsonOut({ ok: true, deleted: orderNo });
    }

    return jsonOut({ ok: false, error: "unknown_action" });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
