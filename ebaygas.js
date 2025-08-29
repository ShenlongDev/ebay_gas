// セッションID取得のためのヘッダー作成関数
function build_request_header_for_get_session_id(client_id, dev_id, client_secret) {
    const header = build_request_header("967", "GetSessionID");
    header["X-EBAY-API-APP-NAME"] = client_id;
    header["X-EBAY-API-DEV-NAME"] = dev_id;
    header["X-EBAY-API-CERT-NAME"] = client_secret;
    return header;
}

// トークン取得のためのヘッダー作成関数
function build_request_header_for_fetch_token(client_id, dev_id, client_secret)8{
    const header = build_request_header("967", "FetchToken");
    header["X-EBAY-API-APP-NAME"] = client_id;
    header["X-EBAY-API-DEV-NAME"] = dev_id;
    header["X-EBAY-API-CERT-NAME"] = client_secret;
    return header;
}

// セッションID取得関数
function get_session_id(runame) {
    const settings_sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("settings");
    const client_id = settings_sheet.getRange("B6").getValue();
    const dev_id = settings_sheet.getRange("B8").getValue();
    const client_secret = settings_sheet.getRange("B7").getValue();
    const header = build_request_header_for_get_session_id(client_id, dev_id, client_secret);
    const body = `<?xml version="1.0" encoding="utf-8"?>
                  <GetSessionIDRequest xmlns="urn:ebay:apis:eBLBaseComponents">
                    <RuName>${runame}</RuName>
                  </GetSessionIDRequest>`;
    //const res = call_ebay_API(header, body);
    const res = call_ebay_API2(header, body);
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("token");
    sheet.getRange("D3").setValue(res["GetSessionIDResponse"]["SessionID"]["Text"]);
    return res["GetSessionIDResponse"]["SessionID"]["Text"];
}

// ログインURL取得関数
function get_login_url() {
    const settings_sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("settings");
    const runame = settings_sheet.getRange("B5").getValue();
    const session_id = get_session_id(runame);
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("token");
    const login_url = `https://signin.ebay.com/ws/eBayISAPI.dll?SignIn&RUName=${runame}&SessID=${session_id}`;
    sheet.getRange("D2").setValue(`=HYPERLINK("${login_url}","${login_url}")`);
    //return `https://signin.ebay.com/ws/eBayISAPI.dll?SignIn&RUName=${runame}&SessID=${session_id}`;
}

// ユーザートークン取得関数
function get_user_token() {
    const settings_sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("settings");
    const client_id = settings_sheet.getRange("B6").getValue();
    const dev_id = settings_sheet.getRange("B8").getValue();
    const client_secret = settings_sheet.getRange("B7").getValue();
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("token");
    const session_id = sheet.getRange("D3").getValue();
    const header = build_request_header_for_fetch_token(client_id, dev_id, client_secret);
    const body = `<?xml version="1.0" encoding="utf-8"?>
                  <FetchTokenRequest xmlns="urn:ebay:apis:eBLBaseComponents">
                    <SessionID>${session_id}</SessionID>
                  </FetchTokenRequest>`;
    //const res = call_ebay_API(header, body);
    const res = call_ebay_API2(header, body);
    settings_sheet.getRange("B3").setValue(res["FetchTokenResponse"]["eBayAuthToken"]["Text"]);
}

// ユーザートークンの有効性確認のためのAPIコール関数
function call_get_ebay_official_time() {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("token");
    const settings_sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("settings");
    const user_token = settings_sheet.getRange("B3").getValue();
    const header = build_request_header("391", "GeteBayOfficialTime");
    const body = `<?xml version='1.0' encoding='utf-8'?>
                  <GeteBayOfficialTimeRequest xmlns="urn:ebay:apis:eBLBaseComponents">
                  <RequesterCredentials>
                    <eBayAuthToken>${user_token}</eBayAuthToken>
                  </RequesterCredentials>
                  </GeteBayOfficialTimeRequest>`;
    //const res = call_ebay_API(header, body);
    const res = call_ebay_API2(header, body);
    sheet.getRange("D10").setValue(res["GeteBayOfficialTimeResponse"]["Ack"]["Text"]);
}

function main() {
    console.log('main')
    /** ========================= メインルーチン =========================*/

    /** ============ 処理フロー ============
    // ☑︎APIコールに必要なuser access tokenを取得
    // ☑︎過去10分間のオーダーを取得(→call_get_orders_api)し、OrderID, ItemID, UserIDを配列形式(→order_item_buyer_id_array)で返す
    // ☑︎オーダーが存在すればItemIDとUserIDを使用して購入者にメッセージ送信(→call_add_member_mesage_aaq_to_partner_api)
    // ☑︎OrderID, ItemID, UserIDをordersシートに記録
    // もし追跡番号が取得できたらそのOrderID, ItemID, UserID, TrackingNumberをtracking_number_available_orders配列に入れて返す。
    // tracking_number_available_ordersから1件ずつ取得し、追跡番号反映時のメッセージを送信
    // tracking_number_available_ordersにあるOrderIDのレコードをシートから検索し、取得できた日付をシートに記録
    // 追跡番号を取得できた日から指定した◯日後を過ぎた時、受注時のメッセージを送信し、対象のOrderIDを削除*/

    // ============ 各種設定箇所 ============
    // ====== スプレッドシート設定 ======
    const settingSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("settings");
    const messageSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("messages");
    const ordersSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("orders");
    const user_token = settingSheet.getRange("B3").getValue();
    const received_message_send_timing_day = settingSheet.getRange("B4").getValue();
    const received_message_send_timing_unix_time = 1000 * 60 * 60 * 24 * received_message_send_timing_day
    // 20230512>>>>>>>>>>>>>
    const data_del_timing_day = settingSheet.getRange("B9").getValue();
    const data_del_timing_unix_time = 1000 * 60 * 60 * 24 * data_del_timing_day
    const date = new Date()
    const today = Utilities.formatDate(date, "GMT", "yyyy-MM-dd")
    // <<<<<<<<<<<<20230512

    // ====== 注文受注確認間隔設定 ======
    const now = get_date()
    const minutes_ago_setting = get_date(minutes_ago = 65)

    console.log(minutes_ago_setting)

    // ====== 各種メッセージ設定 ======
    // === 注文受注時 ===
    const ordered_message_subject = messageSheet.getRange("B4").getValue();
    const ordered_message_body = messageSheet.getRange("B5").getValue();
    // === 追跡番号反映後 ===
    const tracking_number_message_subject = messageSheet.getRange("C4").getValue();
    const tracking_number_message_body = messageSheet.getRange("C5").getValue();
    // === 商品受取後 ===
    const item_received_message_subject = messageSheet.getRange("D4").getValue();
    const item_received_message_body = messageSheet.getRange("D5").getValue();

    // ============ 注文受注確認 ============
    console.log('注文受注確認')
    const res = call_get_orders_api(user_token, minutes_ago_setting, now)
    console.log('res.resAck= ' * res.resAck + ' res.msg= ' + res.msg)

    var row = 0
    if (res.resAck != 'Failure' && res.msg != 'None') {
        // ============ 注文受注時メッセージ送信 ============
        console.log('注文受注時メッセージ送信')
        console.log('受注数= ' + res.arrOrderData.length)
        /* buyer_id重複なしをメッセージ送信 */
        for (let i = 0; i < res.arrOrderData.length; i++) {
            const order_id = res.arrOrderData[i][0]
            const item_id = res.arrOrderData[i][1]
            const buyer_id = res.arrOrderData[i][2]
            const createdTime = res.arrOrderData[i][4]
            const order_id_finder = ordersSheet.createTextFinder(buyer_id)

            if (order_id_finder.findAll().length == 0) {
                console.log('重複なし order_id=' + order_id + ' buyer_id= ' + buyer_id)
                var resMsg = call_add_member_mesage_aaq_to_partner_api(user_token, item_id, ordered_message_subject, ordered_message_body, buyer_id)

                //OrderID,ItemID,BuyerID,追跡番号,追跡番号反映日(GMT)	注文日(GMT)	注文受注後	追跡番号反映後
                write_order_id_to_sheet(ordersSheet, order_id, item_id, buyer_id, '', '', today, resMsg.resAck)
                //write_order_id_to_sheet(ordersSheet, order_id, item_id, buyer_id,'' ,'' , createdTime, resMsg.resAck) 
            } else {
                console.log('重複あり order_id=' + order_id + ' buyer_id= ' + buyer_id)
            }
        }
    } else if (res.msg == 'None') {
        console.log('受注数= None')
    } else {
        console.log('受注数= 取得失敗')
    }

    // ============ 追跡番号反映確認 ============
    console.log('追跡番号反映確認')
    const order_item_buyer_id_from_sheet = get_order_item_buyer_id_from_sheet(ordersSheet)
    const xml_order_ids_array = xml_orders_array_generator(order_item_buyer_id_from_sheet)
    const orders_res = call_get_orders_api(user_token, "", "", xml_order_ids_array)

    if (orders_res.resAck != 'Failure') {
        // ============ 追跡番号反映時メッセージ送信とスプレッドシートへ記入 ============
        console.log('追跡番号反映時メッセージ送信とスプレッドシートへ記入')
        for (let i = 0; i < orders_res.arrOrderData.length; i++) {
            const order_id = orders_res.arrOrderData[i][0]
            const item_id = orders_res.arrOrderData[i][1]
            const buyer_id = orders_res.arrOrderData[i][2]
            const tracking_number = orders_res.arrOrderData[i][3]
            //　追跡番号なしは、抜ける
            if (tracking_number == '') { continue }

            const order_id_finder = ordersSheet.createTextFinder(buyer_id)
            if (order_id_finder.findAll()[0] === undefined) {
                continue;
            }
            row = order_id_finder.findAll()[0].getRow()
            // 追跡番号が登録されていなければメッセージ送信
            if (ordersSheet.getRange(`D${row}`).getValue() == '' && ordersSheet.getRange(`H${row}`).getValue() == '') {
                console.log('追跡番号メッセージ order_id=' + order_id + '/item_id=' + item_id + '/buyer_id=' + buyer_id + '/tracking_number=' + tracking_number)
                ordersSheet.getRange(`D${row}`).setValue(tracking_number)
                ordersSheet.getRange(`E${row}`).setValue(today)
                resMsg = call_add_member_mesage_aaq_to_partner_api(user_token, item_id, tracking_number_message_subject, tracking_number_message_body, buyer_id)
                ordersSheet.getRange(`H${row}`).setValue(resMsg.resAck)
            } else {
                console.log('追跡番号送信済み order_id=' + order_id + '/item_id=' + item_id + '/buyer_id' + buyer_id + '/tracking_number=' + tracking_number)
            }
        }
    } else {
        console.log('追跡番号取得失敗')
    }

    // ============ 追跡番号反映後の経過日数確認とメッセージ送信 ============
    console.log('追跡番号反映後の経過日数確認とメッセージ送信')
    for (let i = 0; i < order_item_buyer_id_from_sheet.length; i++) {
        console.log(i)
        const order_id = order_item_buyer_id_from_sheet[i][0]
        const item_id = order_item_buyer_id_from_sheet[i][1]
        const buyer_id = order_item_buyer_id_from_sheet[i][2]
        const tracking_number_str = order_item_buyer_id_from_sheet[i][3]
        const tracking_number_got_date_str = order_item_buyer_id_from_sheet[i][4]
        const order_day_got_date_str = order_item_buyer_id_from_sheet[i][5]

        const order_id_finder = ordersSheet.createTextFinder(order_id)
        const row = order_id_finder.findAll()[0].getRow()

        if (tracking_number_str != "" && received_message_send_timing_day != '') {
            /** 追跡番号があるか & 　商品受け取りメッセージ送信タイミングが設定されているか */
            if (date.getTime() - tracking_number_got_date_str.getTime() > received_message_send_timing_unix_time) {
                console.log('商品受け取りメッセージ送信処理 order_id=' + order_id + ' item_id=' + item_id + ' buyer_id=' + buyer_id)
                console.log('追跡番号反映日(GMT)= ' + Utilities.formatDate(tracking_number_got_date_str, "GMT", "yyyy-MM-dd"))
                resMsg = call_add_member_mesage_aaq_to_partner_api(user_token, item_id, item_received_message_subject, item_received_message_body, buyer_id)
                if (resMsg.resAck == 'Success') {
                    console.log('商品受け取りメッセージ送信 Success')
                    console.log('削除処理 order_id=' + order_id + ' item_id=' + item_id + ' buyer_id=' + buyer_id)
                    ordersSheet.deleteRow(row)
                    //ordersSheet.getRange(`I${row}`).setValue('追跡番号からのdelete row='+row)

                } else {
                    console.log('商品受け取りメッセージ送信失敗')
                }
            }
        } else if (data_del_timing_day != '' && order_day_got_date_str != '') {
            /** 自動削除が設定されているか */
            if (date.getTime() - order_day_got_date_str.getTime() > data_del_timing_unix_time) {
                console.log('定期削除 order_id=' + order_id + ' item_id=' + item_id + ' buyer_id=' + buyer_id)
                console.log('注文日(GMT)=' + Utilities.formatDate(order_day_got_date_str, "GMT", "yyyy-MM-dd"))
                ordersSheet.deleteRow(row)
                //ordersSheet.getRange(`I${row}`).setValue('自動削除からのdelete row='+row)
            }
        }
    }
}


// ordersシートにあるorderID, ItemID, BuyerID, TrackingNumberを取得し、配列で返す
// TrackingNumberに値が入っているレコードはGetOrdersから除外する
// TrackingNumberに値があるかつ今日の日付が追跡番号取得日から◯日後であった場合、メッセージを送信
function get_order_item_buyer_id_from_sheet(sheet) {
    console.log('function Name= get_order_item_buyer_id_from_sheet')
    const lastRow = sheet.getLastRow();
    //const range = sheet.getRange(`A2:E${lastRow}`)
    const range = sheet.getRange(`A2:H${lastRow}`)
    return range.getValues()
}

function xml_orders_array_generator(orders_array) {
    console.log('function Name= xml_orders_array_generator')
    let xml_order_ids_array = ""
    for (let i = 0; i < orders_array.length; i++) {
        // 追跡番号が入っていないOrderのOrderIDのみ配列に入れる
        if (orders_array[i][0] != "" && orders_array[i][3] == "") {
            const order_id = orders_array[i][0]
            xml_order_ids_array += `<OrderID>${order_id}</OrderID>`
        }
    }
    return xml_order_ids_array
}

function write_order_id_to_sheet(sheet, order_id, item_id, buyer_id, tracking_number = '', tracking_number_date = '', order_date = '', order_msg = '', trac_msg1 = '', trac_msg2 = '') {
    console.log('function Name= write_order_id_to_sheet')
    const order_id_finder = sheet.createTextFinder(order_id)
    if (order_id_finder.findAll() == 0) {
        //sheet.appendRow([order_id, item_id, buyer_id])
        sheet.appendRow([order_id, item_id, buyer_id, tracking_number, tracking_number_date, order_date, order_msg, trac_msg1, trac_msg2])//20230511
    }
}

/**
 * 20230513 使用しない
 * レスポンスからOrderID、ItemID、BuyerIDを取得
 */
/*function get_order_item_buyer_id(res){
  console.log('function Name= get_order_item_buyer_id')
  const order_item_buyer_id_array = []
  if(!Object.keys(res["GetOrdersResponse"]["OrderArray"]).length){
    return order_item_buyer_id_array
  }else{
    let orderID = ''
    let itemID = ''
    let buyerUserID = ''
    // 取得したorderが1件だけの時はlengthがundefinedになる
    if(res["GetOrdersResponse"]["OrderArray"]["Order"].length === undefined){
      
      orderID=res["GetOrdersResponse"]["OrderArray"]["Order"]["OrderID"]["Text"]
      if(res["GetOrdersResponse"]["OrderArray"]["Order"]["TransactionArray"]["Transaction"]["Item"]["ItemID"].length === undefined){
        itemID=res["GetOrdersResponse"]["OrderArray"]["Order"]["TransactionArray"]["Transaction"]["Item"]["ItemID"]["Text"]
      }else{
        itemID=res["GetOrdersResponse"]["OrderArray"]["Order"]["TransactionArray"]["Transaction"]["Item"]["ItemID"][0]["Text"]
      }
      buyerUserID=res["GetOrdersResponse"]["OrderArray"]["Order"]["BuyerUserID"]["Text"]
      order_item_buyer_id_array.push([orderID, itemID, buyerUserID])
    }else{
      const order_num = res["GetOrdersResponse"]["OrderArray"]["Order"].length
      for(let i=0; i<order_num; i++){
        orderID=res["GetOrdersResponse"]["OrderArray"]["Order"][i]["OrderID"]["Text"]
        if(res["GetOrdersResponse"]["OrderArray"]["Order"][i]["TransactionArray"]["Transaction"].length === undefined){
          itemID=res["GetOrdersResponse"]["OrderArray"]["Order"][i]["TransactionArray"]["Transaction"]["Item"]["ItemID"]["Text"]
        }else{
          itemID=res["GetOrdersResponse"]["OrderArray"]["Order"][i]["TransactionArray"]["Transaction"][0]["Item"]["ItemID"]["Text"]
        }
        buyerUserID=res["GetOrdersResponse"]["OrderArray"]["Order"][i]["BuyerUserID"]["Text"]
        order_item_buyer_id_array.push([orderID, itemID, buyerUserID])
      }
    }
    return order_item_buyer_id_array
  }
}*/

/**
 * 20230512 使用しない
 * 追跡番号取得用
 * 追跡番号が取得できたOrderは、OrderID, TrackingNumberを配列形式で返す
 *//*
function get_tracking_number(res){
 console.log('function Name= get_tracking_number')
 const date = new Date()
 const today = Utilities.formatDate(date, "GMT", "yyyy-MM-dd")
 const order_id_tracking_number_array = []
 const orders = res["GetOrdersResponse"]["OrderArray"]["Order"]
 if(orders.length === undefined){
   const order_id = orders["OrderID"]["Text"]
   const item_id = orders["TransactionArray"]["Transaction"]["Item"]["ItemID"]["Text"]
   const buyer_id = orders["BuyerUserID"]["Text"]
   try{
     const tracking_number = orders["TransactionArray"]["Transaction"]["ShippingDetails"]["ShipmentTrackingDetails"]["ShipmentTrackingNumber"]["Text"]
     order_id_tracking_number_array.push([
       order_id,
       item_id,
       buyer_id,
       tracking_number,
       today
     ])
   }catch(e){
   }
 }else{
   const order_num = orders.length
   for(let i=0; i<order_num; i++){
     const order_id = orders[i]["OrderID"]["Text"]
     const item_id = orders[i]["TransactionArray"]["Transaction"]["Item"]["ItemID"]["Text"]
     const buyer_id = orders[i]["BuyerUserID"]["Text"]
     try{
       const tracking_number = orders[i]["TransactionArray"]["Transaction"]["ShippingDetails"]["ShipmentTrackingDetails"]["ShipmentTrackingNumber"]["Text"]
       order_id_tracking_number_array.push([
         order_id,
         item_id,
         buyer_id,
         tracking_number,
         today
       ])
     }catch(e){
     }      
   }
 }
 return order_id_tracking_number_array
}*/

function get_date(minutes_ago = 0) {
    console.log('function Name= get_date')
    const now = new Date()
    const date = new Date(now - 1000 * 60 * minutes_ago)
    return Utilities.formatDate(date, "GMT", "yyyy-MM-dd'T'HH:mm:ss'Z'")
}

function build_request_header(api_compatibility_level, api_call_name) {
    console.log('function Name= build_request_header')
    return {
        "X-EBAY-API-SITEID": "0",
        "X-EBAY-API-COMPATIBILITY-LEVEL": String(api_compatibility_level),
        "X-EBAY-API-CALL-NAME": api_call_name,
        "Content-Type": "text/xml"
    }
}

function call_get_orders_api(user_token, time_from, time_to, xml_order_ids_array = "") {
    console.log('function Name= call_get_orders_api')
    console.log('time_from~to= ' + time_from + ' ~ ' + time_to)
    console.log('xml_order_ids_array:' + xml_order_ids_array)
    //time_to, time_fromはYYYY-MM-DDTHH:MM:SSZの書式
    const header = build_request_header("967", "GetOrders")
    if (xml_order_ids_array == "") {
        const body = `<?xml version="1.0" encoding="utf-8"?>
                    <GetOrdersRequest xmlns="urn:ebay:apis:eBLBaseComponents">
                      <RequesterCredentials>
                        <eBayAuthToken>${user_token}</eBayAuthToken>
                      </RequesterCredentials>
                      <ErrorLanguage>en_US</ErrorLanguage>
                      <WarningLevel>High</WarningLevel>
                      <CreateTimeFrom>${time_from}</CreateTimeFrom>
                      <CreateTimeTo>${time_to}</CreateTimeTo>
                      <OrderRole>Seller</OrderRole>
                    </GetOrdersRequest>`
        return call_ebay_API(header, body, 'GetOrdersRequest_受注')
    } else {
        const body = `<?xml version="1.0" encoding="utf-8"?>
                    <GetOrdersRequest xmlns="urn:ebay:apis:eBLBaseComponents">
                      <RequesterCredentials>
                        <eBayAuthToken>${user_token}</eBayAuthToken>
                      </RequesterCredentials>
                      <ErrorLanguage>en_US</ErrorLanguage>
                      <WarningLevel>High</WarningLevel>
                      <OrderIDArray>${xml_order_ids_array}</OrderIDArray>
                      <OrderRole>Seller</OrderRole>
                    </GetOrdersRequest>`
        return call_ebay_API(header, body, 'GetOrdersRequest_追跡番号')
    }
}

function call_add_member_mesage_aaq_to_partner_api(user_token, item_id, subject, message, recipient_id) {
    console.log('function Name= call_add_member_mesage_aaq_to_partner_api')
    // recipient_idは送信先のユーザーID
    const header = build_request_header("967", "AddMemberMessageAAQToPartner")
    const body = `<?xml version="1.0" encoding="utf-8"?>
                  <AddMemberMessageAAQToPartnerRequest xmlns="urn:ebay:apis:eBLBaseComponents">
                  <RequesterCredentials>
                    <eBayAuthToken>${user_token}</eBayAuthToken>
                  </RequesterCredentials>
                  <ErrorLanguage>en_US</ErrorLanguage>
                  <WarningLevel>High</WarningLevel>
                  <ItemID>${item_id}</ItemID>
                  <MemberMessage>
                    <Subject>${subject}</Subject>
                    <Body>${message}</Body>
                    <QuestionType>General</QuestionType>
                  <RecipientID>${recipient_id}</RecipientID>
                  </MemberMessage>
                </AddMemberMessageAAQToPartnerRequest>`

    return call_ebay_API(header, body, 'AddMemberMessageAAQToPartnerRequest')
}

function call_ebay_API(header, body, callname = '') {
    console.log('function Name= call_ebay_API' + ' header= ' + header + ' body= ' + body)
    const endPoint = "https://api.ebay.com/ws/api.dll"
    const options = {
        headers: header,
        "method": "post",
        "payload": body
    }
    let response = UrlFetchApp.fetch(endPoint, options)
    console.log(response.getContentText())

    let resAck = fncParser(response.getContentText(), 'Ack', '<Ack>', '</Ack>', 0)
    let totalNumberOfPages = fncParser(response.getContentText(), 'TotalNumberOfPages', '<TotalNumberOfPages>', '</TotalNumberOfPages>', 0)
    let msg = 'None'
    let getOrderID = ''
    let getItemID = ''
    let getBuyerUserID = ''
    let getTrackingNumber = ''
    let getCreatedTime = ''
    let arrOrderData = []
    if (totalNumberOfPages == 0) {
        return { resAck, msg }
    }
    let arrGetOrder = fncParser(response.getContentText(), 'Order', '<Order>', '</Order>', 'ALL')

    for (let i = 0; i < arrGetOrder.length; i++) {
        getOrderID = fncParser(arrGetOrder[i], 'OrderID', '<OrderID>', '</OrderID>', 0)
        getItemID = fncParser(arrGetOrder[i], 'ItemID', '<ItemID>', '</ItemID>', 0)
        getBuyerUserID = fncParser(arrGetOrder[i], 'BuyerUserID', '<BuyerUserID>', '</BuyerUserID>', 0)
        getTrackingNumber = fncParser(arrGetOrder[i], 'ShipmentTrackingNumber', '<ShipmentTrackingNumber>', '</ShipmentTrackingNumber>', 0)
        getCreatedTime = fncParser(arrGetOrder[i], 'CreatedTime', '<CreatedTime>', '</CreatedTime>', 0)
        arrOrderData.push([getOrderID, getItemID, getBuyerUserID, getTrackingNumber, getCreatedTime])
        console.log('getOrderID= ' + getOrderID + '/getItemID= ' + getItemID + '/getBuyerUserID= ' + getBuyerUserID + '/getTrackingNumber= ' + getTrackingNumber + '/getCreatedTime= ' + getCreatedTime)
    }
    msg = 'OK'
    return { resAck, arrOrderData, msg }
}

function call_ebay_API2(header, body) {
    console.log('function Name= call_ebay_API')
    const endPoint = "https://api.ebay.com/ws/api.dll"
    const options = {
        headers: header,
        "method": "post",
        "payload": body
    }
    let response = UrlFetchApp.fetch(endPoint, options)
    console.log(response.getContentText())
    //return xmlToJson(UrlFetchApp.fetch(endPoint, options))
    return xmlToJson(response)
}

function getSettings() {
    // 必要なsettings値はuser_tokenくらい？
    const settingSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("settings");
    const token = settingSheet.getRange("B5").getValue();
    const clientId = settingSheet.getRange("B7").getValue();
    const clientSecret = settingSheet.getRange("B8").getValue();
    return {
        "token": token,
        "clientId": clientId,
        "clientSecret": clientSecret
    }

}

// 使わないかも？
function getAccessToken(clientId, clientSecret) {
    const plainAuthorization = clientId + ":" + clientSecret;
    const encodedAuthorization = base64Encode(plainAuthorization)
    console.log(encodedAuthorization)
    const endPoint = "https://api.ebay.com/identity/v1/oauth2/token";
    const headers = {
        "Content-Type": "application/x-www-form-urlencoded",
        "Authorization": "Basic " + encodedAuthorization,
    }
    const scope = "https://api.ebay.com/oauth/api_scope"
    const grantType = "client_credentials"
    const body = encodeURI("grant_type=" + grantType + "&scope=" + scope);
    const options = {
        headers: headers,
        "method": "post",
        "payload": body
    }
    const rawRespose = UrlFetchApp.fetch(endPoint, options)
    const response = JSON.parse(rawRespose.getContentText());
    return response["access_token"]

}

function base64Encode(plainText) {
    return Utilities.base64Encode(plainText, Utilities.Charset.UTF_8)
}


// xml→JSON
function xmlToJson(xml) {
    console.log('function Name= xmlToJson')
    var doc = XmlService.parse(xml);
    var result = {};
    var root = doc.getRootElement();
    result[root.getName()] = elementToJson(root);
    return result;
}

function elementToJson(element) {
    var result = {};
    element.getAttributes().forEach(function (attribute) {
        result[attribute.getName()] = attribute.getValue();
    });
    element.getChildren().forEach(function (child) {
        var key = child.getName();
        var value = elementToJson(child);
        if (result[key]) {
            if (!(result[key] instanceof Array)) {
                result[key] = [result[key]];
            }
            result[key].push(value);
        } else {
            result[key] = value;
        }
    });
    if (element.getText()) {
        result['Text'] = element.getText();
    }
    return result;
}

/**
 * XMLデータから抽出
 * XmlData;Xmlデータ
 * tag; A
 * tag1; <A>
 * tag2; </A>
 */
function fncParser(XmlData, tag, tag1, tag2, index = '') {
    var TagWord = new RegExp(tag)
    if (XmlData.match(TagWord)) {
        if (index === 'ALL') {
            return Parser.data(XmlData)
                .from(tag1)
                .to(tag2)
                .iterate()
        } else {
            return Parser.data(XmlData)
                .from(tag1)
                .to(tag2)
                .iterate()[index]
        }
    } else {
        return ''
    }
}

function onOpen() {
    var ui = SpreadsheetApp.getUi()
    ui.createMenu('メニュー').addItem('タイマー開始・停止', 'intervalTrigger').addToUi()
}

function intervalTrigger() {
    console.log('intervalTrigger')
    if (chkTrigger('main')) {
        delTrigger('main')
        fncMessage('', 'タイマー停止しました。')
    } else {
        setTrigger()
        fncMessage('', 'タイマー開始しました。')
    }
}

function setTrigger() {
    console.log('setTrigger')
    //1時間ごとに繰り返し定期実行するトリガー作成
    ScriptApp.newTrigger('main').timeBased().everyHours(1).create();
}
/**
 * トリガー有無チェック
 */
function chkTrigger(str) {
    var triggers = ScriptApp.getProjectTriggers();
    for (var trigger of triggers) {
        console.log('str= ' + str)
        console.log('trigger= ' + trigger.getHandlerFunction())
        if (trigger.getHandlerFunction() == str) {
            return true
        }
    }
    return false
}

/**
 * トリガー削除
 */
function delTrigger(str) {
    console.log('delTrigger name=' + str)
    var triggers = ScriptApp.getProjectTriggers();
    for (var trigger of triggers) {
        if (trigger.getHandlerFunction() == str) {
            ScriptApp.deleteTrigger(trigger);
        }
    }
}

/**
 * メッセージ
 * mtitle;タイトル
 * msg;メッセージ
 * mtime;秒間のポップアップ
 */
function fncMessage(mtitle, msg, mtime) {
    // タイトルが "mtitle"、メッセージが "msg"のmtime秒間のポップアップを表示します。
    SpreadsheetApp.getActiveSpreadsheet().toast(mtitle, msg, mtime);
}