/**
 * Go To Hometown - GASバックエンド（CORS対応版）
 * 新人用:   https://nsg0509.github.io/goto-hometown/shinj.html
 * 指導者用: https://nsg0509.github.io/goto-hometown/shido.html
 */

const SPREADSHEET_ID  = '179LHVqL7303digvfLLKtCRwLOH6UFB0z7it5n_nCw6o';
const PHOTO_FOLDER_ID = '1cn5e9XupTVkP4KT_iTfB7UGzaNoXwPXF';
const SHEET_SHINJ = '新人回答';
const SHEET_SHIDO = '指導者回答';

function doGet(e) {
  var action = (e.parameter.action || '').trim();
  var token  = (e.parameter.token  || '').trim();
  if (action === 'preview' && token) return showPreviewPage(token);
  return makeResponse(JSON.stringify({status:'ok'}));
}

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var result = handlePost(data);
    return makeResponse(JSON.stringify(result));
  } catch(err) {
    return makeResponse(JSON.stringify({success:false, message:err.message}));
  }
}

function doOptions(e) {
  return makeResponse('');
}

function makeResponse(body) {
  return ContentService
    .createTextOutput(body)
    .setMimeType(ContentService.MimeType.JSON);
}

function handlePost(data) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    if (data.type === 'shinj') {
      var sheet  = ss.getSheetByName(SHEET_SHINJ);
      var folder = DriveApp.getFolderById(PHOTO_FOLDER_ID);
      var sub    = folder.createFolder(data.name + '_' + data.dept);
      var photoIds = [];
      for (var i = 0; i < (data.photos || []).length; i++) {
        var p = data.photos[i];
        if (p && p.data) {
          var blob = Utilities.newBlob(Utilities.base64Decode(p.data), p.mimeType, p.name);
          photoIds.push(sub.createFile(blob).getId());
        }
      }
      var token = Utilities.base64Encode(data.name + '_' + new Date().getTime()).replace(/[^a-zA-Z0-9]/g,'').substring(0,20);
      sheet.appendRow([new Date(), data.name, data.dept, data.comment, photoIds[0]||'', photoIds[1]||'', token]);
      var url = ScriptApp.getService().getUrl();
      return {success:true, previewUrl: url + '?action=preview&token=' + token};
    }
    if (data.type === 'shido') {
      ss.getSheetByName(SHEET_SHIDO).appendRow([new Date(), data.targetName, data.shidoName, data.comment]);
      return {success:true};
    }
    return {success:false, message:'不明なタイプです'};
  } catch(err) {
    return {success:false, message:err.message};
  }
}

function showPreviewPage(token) {
  var ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  var rows  = ss.getSheetByName(SHEET_SHINJ).getDataRange().getValues();
  var found = null;
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][6]).trim() === token) { found = rows[i]; break; }
  }
  if (!found) return HtmlService.createHtmlOutput('<p style="padding:20px;color:#c00;">確認ページが見つかりません。</p>');
  var name    = found[1];
  var dept    = found[2];
  var comment = String(found[3]).replace(/</g,'&lt;').replace(/>/g,'&gt;').split(String.fromCharCode(10)).join('<br>');
  var p1id    = found[4];
  var p2id    = found[5];
  var sRows   = ss.getSheetByName(SHEET_SHIDO).getDataRange().getValues();
  var sName='', sComment='（未入力）';
  for (var j = 1; j < sRows.length; j++) {
    if (String(sRows[j][1]).trim() === name) {
      sName    = sRows[j][2];
      sComment = String(sRows[j][3]).replace(/</g,'&lt;').replace(/>/g,'&gt;').split(String.fromCharCode(10)).join('<br>');
      break;
    }
  }
  function ph(id) { return id ? '<img src="https://drive.google.com/uc?id='+id+'" style="width:100%;max-height:155px;object-fit:cover;border-radius:6px;display:block;margin-bottom:5px;">' : ''; }
  var html = '<!DOCTYPE html><html lang="ja"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><style>body{font-family:Yu Gothic UI,sans-serif;background:#fce8ee;padding:16px;margin:0}.card{max-width:560px;margin:0 auto;background:#fff;border-radius:14px;overflow:hidden;box-shadow:0 4px 20px rgba(0,0,0,.08)}.hd{background:linear-gradient(135deg,#f9d0da,#c4ddf0);padding:16px 20px}.hd h1{font-size:15px;color:#3d3550;margin:0}.hd p{font-size:12px;color:#6b6080;margin:4px 0 0}.bd{padding:18px}.note{background:#e8f4ee;border-left:3px solid #7db89a;padding:10px 14px;font-size:12px;color:#2d5c42;border-radius:0 8px 8px 0;line-height:1.7;margin-bottom:14px}.slide{border:2px solid #f9d0da;border-radius:10px;overflow:hidden}.banner{background:linear-gradient(135deg,#f9d0da,#c4ddf0);padding:7px 12px;font-size:11px;font-weight:700;color:#3d3550}.b2{display:flex;gap:10px;padding:12px}.lft{flex:1;min-width:0}.rgt{width:125px;flex-shrink:0}.lbl{font-size:10px;font-weight:700;color:#c0607a;margin-bottom:2px}.txt{font-size:11px;color:#3d3550;line-height:1.8}.nm{font-size:11px;font-weight:700;color:#3d3550;text-align:right;margin-top:4px}hr{border:none;border-top:1px solid #eee;margin:8px 0}.ts{font-size:11px;color:#bbb;text-align:right;margin-top:10px}</style></head><body><div class="card"><div class="hd"><h1>Go To Hometown｜内容確認ページ</h1><p>師長さん向けの確認用ページです。</p></div><div class="bd"><div class="note">内容に問題がなければ新人にその旨をお伝えください。修正が必要な場合はキャリア支援室へご連絡ください。</div><div class="slide"><div class="banner">Go To Hometown｜卒業生の近況報告</div><div class="b2"><div class="lft"><div class="lbl">【新人　近況】</div><div class="txt">'+comment+'</div><div class="nm">　'+dept+'　'+name+'</div><hr><div class="lbl">【実地指導者より】</div><div class="txt">'+sComment+'</div>'+(sName?'<div class="nm">　実地指導者　'+sName+'</div>':'')+'</div><div class="rgt">'+ph(p1id)+ph(p2id)+'</div></div></div><div class="ts">このURLは本人・師長・キャリア支援室のみ共有してください</div></div></div></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('確認用プレビュー｜'+name).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function exportMergedCSV() {
  var ss  = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sd  = ss.getSheetByName(SHEET_SHINJ).getDataRange().getValues().slice(1);
  var shd = ss.getSheetByName(SHEET_SHIDO).getDataRange().getValues().slice(1);
  var shidoMap = {};
  for (var i=0;i<shd.length;i++) shidoMap[String(shd[i][1]).trim()] = shd[i];
  var rows = [['氏名','部署','新人コメント','指導者氏名','指導者コメント','写真1パス','写真2パス']];
  for (var i=0;i<sd.length;i++) {
    var name=String(sd[i][1]).trim(), sh=shidoMap[name]||[];
    rows.push([name,String(sd[i][2]).trim(),String(sd[i][3]).trim(),sh[2]?String(sh[2]).trim():'',sh[3]?String(sh[3]).trim():'',String(sd[i][4]).trim(),String(sd[i][5]).trim()]);
  }
  var csv = rows.map(function(r){return r.map(function(c){return '"'+String(c).replace(/"/g,'""')+'"'}).join(',')}).join('\n');
  var folder = DriveApp.getFolderById(PHOTO_FOLDER_ID);
  var it = folder.getFilesByName('merged_data.csv');
  while(it.hasNext()) it.next().setTrashed(true);
  folder.createFile(Utilities.newBlob('\uFEFF'+csv,'text/csv','merged_data.csv'));
  Logger.log('CSV出力完了');
}
