// Helper to ensure sheet exists with headers
function getOrCreateSheet(ss, sheetName, headers) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    if (headers && headers.length > 0) {
      sheet.appendRow(headers);
    }
  } else if (headers && headers.length > 0 && sheet.getLastColumn() < headers.length) {
    var currentColumns = Math.max(sheet.getLastColumn(), 0);
    sheet.getRange(1, currentColumns + 1, 1, headers.length - currentColumns)
      .setValues([headers.slice(currentColumns)]);
  }
  return sheet;
}

// OSRM routing helpers. These are used only to calculate road distance/time.
// Google Maps navigation is handled entirely by the frontend.
function geocodeForOSRM_(place) {
  var q = String(place || '').trim();
  if (!q) throw new Error('A place is missing.');
  var url = 'https://nominatim.openstreetmap.org/search?format=jsonv2&limit=1&countrycodes=in&q=' + encodeURIComponent(q + ', India');
  var response = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    headers: { 'User-Agent': 'AKASH-DriveLog/1.0 (personal routing calculator)' }
  });
  var code = response.getResponseCode();
  if (code < 200 || code >= 300) throw new Error('Geocoding service returned HTTP ' + code + '.');
  var data = JSON.parse(response.getContentText() || '[]');
  if (!data.length) throw new Error('Could not find place: ' + q);
  return { lat: Number(data[0].lat), lon: Number(data[0].lon), display: data[0].display_name || q };
}

function formatOSRMTime_(seconds) {
  var mins = Math.max(1, Math.round(Number(seconds || 0) / 60));
  var hours = Math.floor(mins / 60);
  var remaining = mins % 60;
  return hours ? (hours + ' hr ' + String(remaining).padStart(2, '0') + ' mins') : (remaining + ' mins');
}

function fetchOSRMRouteVariant_(coords, excludeClass) {
  var coordinateString = coords.map(function(c) { return c.lon + ',' + c.lat; }).join(';');
  var url = 'https://router.project-osrm.org/route/v1/driving/' + coordinateString +
    '?alternatives=3&overview=full&geometries=geojson&steps=false' +
    (excludeClass ? '&exclude=' + encodeURIComponent(excludeClass) : '');
  var response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  var code = response.getResponseCode();
  if (code < 200 || code >= 300) throw new Error('OSRM returned HTTP ' + code + '.');
  var data = JSON.parse(response.getContentText() || '{}');
  if (data.code !== 'Ok' || !data.routes || !data.routes.length) {
    throw new Error('OSRM could not find a drivable route for these places.');
  }
  return data.routes;
}

function makeOSRMUniqueRoutes_(routes) {
  var unique = [];
  routes.forEach(function(route) {
    var duplicate = unique.some(function(existing) {
      return Math.abs(Number(existing.distance) - Number(route.distance)) < 50 &&
             Math.abs(Number(existing.duration) - Number(route.duration)) < 5;
    });
    if (!duplicate) unique.push(route);
  });
  return unique.slice(0, 3);
}

function osrmRoute_(from, to, stops) {
  var places = [from].concat(stops || []).concat([to]);
  var coords = places.map(geocodeForOSRM_);
  var candidates = [];

  // Keep all Via points in ONE OSRM request so every candidate is a complete
  // route through the requested stops in their exact order.
  var normalRoutes = fetchOSRMRouteVariant_(coords, '');
  normalRoutes.forEach(function(route, idx) {
    route._routeName = idx === 0 ? 'Fastest / Recommended Route' : ('Alternative Route ' + (idx + 1));
    candidates.push(route);
  });

  // If the normal OSRM request does not provide enough distinct alternatives,
  // request additional real road strategies. These remain genuine OSRM routes.
  if (candidates.length < 3) {
    try {
      var noMotorway = fetchOSRMRouteVariant_(coords, 'motorway');
      noMotorway.forEach(function(route) {
        route._routeName = 'Alternative — Avoid Motorways';
        candidates.push(route);
      });
    } catch (ignoreMotorway) {}
  }

  if (candidates.length < 3) {
    try {
      var noToll = fetchOSRMRouteVariant_(coords, 'toll');
      noToll.forEach(function(route) {
        route._routeName = 'Alternative — Avoid Tolls';
        candidates.push(route);
      });
    } catch (ignoreToll) {}
  }

  var unique = makeOSRMUniqueRoutes_(candidates);
  return unique.map(function(route, idx) {
    return {
      id: idx + 1,
      name: idx === 0 ? 'Fastest / Recommended Route' : (route._routeName || ('Alternative Route ' + (idx + 1))),
      distance: Number(route.distance || 0) / 1000,
      time: formatOSRMTime_(route.duration),
      durationSeconds: Number(route.duration || 0),
      via: (stops || []).length ? (stops || []).join(' → ') : 'Direct route',
      geometry: route.geometry || null
    };
  });
}
function handleOSRMRouteRequest_(e) {
  try {
    var from = String(e.parameter.from || '').trim();
    var to = String(e.parameter.to || '').trim();
    var stops = [];
    if (e.parameter.stops) {
      try { stops = JSON.parse(e.parameter.stops); } catch (ignore) { stops = []; }
    }
    if (!from || !to) throw new Error('Both From and Destination are required.');
    if (!Array.isArray(stops)) stops = [];
    if (stops.length > 10) throw new Error('Maximum 10 Via stops are supported by this routing setup.');
    var routes = osrmRoute_(from, to, stops);
    var output = ContentService.createTextOutput(JSON.stringify({ status: 'success', routes: routes }));
    output.setMimeType(ContentService.MimeType.JSON);
    return output;
  } catch (err) {
    var errorOutput = ContentService.createTextOutput(JSON.stringify({ status: 'error', error: String(err.message || err) }));
    errorOutput.setMimeType(ContentService.MimeType.JSON);
    return errorOutput;
  }
}

// Normalize Google Sheets checkbox/text values consistently.
function isRoundTripValue_(value) {
  if (value === true || value === 1) return true;
  var normalized = String(value == null ? "" : value).trim().toLowerCase();
  return normalized === "true" || normalized === "1" || normalized === "yes" || normalized === "y" || normalized === "round trip" || normalized === "roundtrip";
}

// GET: Reads all data and auto-creates any missing sheets/tabs
function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.action === "osrm_route") {
      return handleOSRMRouteRequest_(e);
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    if (e && e.parameter && e.parameter.action === "setup_reminders") {
      setupDailyReminderTrigger();
      var setupOutput=ContentService.createTextOutput(JSON.stringify({status:"success",message:"Daily reminder trigger enabled."}));
      setupOutput.setMimeType(ContentService.MimeType.JSON); return setupOutput;
    }
    
    // 1. Read Journeys
    var journeys = [];
    var jSheet = getOrCreateSheet(ss, "Journeys", ["Date", "Vehicle", "Start", "Destination", "Trip Name", "Start Odo", "End Odo", "Distance (KM)", "Notes", "Logged At", "Round Trip", "Via / Stops", "Journey ID"]);
    if (jSheet.getLastRow() > 1) {
      var jData = jSheet.getRange(2, 1, jSheet.getLastRow() - 1, jSheet.getLastColumn()).getValues();
      var idWrites = [];
      for (var i = 0; i < jData.length; i++) {
        var row = jData[i];
        if (row[0] || row[1] || row[7]) {
          var jid = String(row[12] || "");
          if (!jid) { jid = "jr_" + Utilities.getUuid().replace(/-/g, "").slice(0, 12); idWrites.push([i + 2, jid]); }
          var dateVal = row[0];
          if (dateVal instanceof Date) {
            dateVal = Utilities.formatDate(dateVal, Session.getScriptTimeZone(), "yyyy-MM-dd");
          }
          journeys.push({
            id: jid,
            rowIndex: i + 2,
            date: String(dateVal || ""),
            vehicle: String(row[1] || "Car Mode"),
            startPlace: String(row[2] || ""),
            destination: String(row[3] || ""),
            tripName: String(row[4] || ""),
            startOdo: row[5] !== "" ? Number(row[5]) : "",
            endOdo: row[6] !== "" ? Number(row[6]) : "",
            distance: Number(row[7]) || 0,
            notes: String(row[8] || ""),
            roundTrip: isRoundTripValue_(row[10]),
            localDrive: ["KBT DRIVE", "KBT QUICK HOP", "KBT LOCAL LOOP", "LOCAL TRIP", "LOCAL DRIVE"].indexOf(String(row[4] || "").trim().toUpperCase()) !== -1,
            localDistance: ["KBT DRIVE", "LOCAL TRIP", "LOCAL DRIVE"].indexOf(String(row[4] || "").trim().toUpperCase()) !== -1 ? ((Number(row[7]) || 0) / (isRoundTripValue_(row[10]) ? 2 : 1)) : (String(row[4] || "").trim().toUpperCase() === "KBT QUICK HOP" ? ((Number(row[7]) || 0) / (isRoundTripValue_(row[10]) ? 2 : 1)) : (String(row[4] || "").trim().toUpperCase() === "KBT LOCAL LOOP" ? ((Number(row[7]) || 0) / (isRoundTripValue_(row[10]) ? 2 : 1)) : 0)),
            stops: String(row[11] || "").split("||").map(function(s){return s.trim();}).filter(Boolean)
          });
        }
      }
    }

    // Give legacy rows a permanent Journey ID so every device refers to the same record.
    if (typeof idWrites !== "undefined" && idWrites.length) {
      if (!jSheet.getRange(1, 13).getValue()) jSheet.getRange(1, 13).setValue("Journey ID");
      idWrites.forEach(function(w) { jSheet.getRange(w[0], 13).setValue(w[1]); });
    }

    // 2. Read Fuel Logs
    var fuel = [];
    var fSheet = getOrCreateSheet(ss, "Fuel_Logs", ["Date", "Vehicle", "Liters", "Rate / L", "Total Cost", "Odometer", "Logged At"]);
    if (fSheet.getLastRow() > 1) {
      var fData = fSheet.getRange(2, 1, fSheet.getLastRow() - 1, fSheet.getLastColumn()).getValues();
      for (var i = 0; i < fData.length; i++) {
        var row = fData[i];
        var dVal = row[0];
        if (dVal instanceof Date) {
          dVal = Utilities.formatDate(dVal, Session.getScriptTimeZone(), "yyyy-MM-dd");
        }
        fuel.push({
          id: Date.now() - (i * 1000),
          rowIndex: i + 2,
          date: String(dVal || ""),
          vehicle: String(row[1] || ""),
          liters: Number(row[2]) || 0,
          rate: Number(row[3]) || 0,
          cost: Number(row[4]) || 0,
          odo: row[5] !== "" ? String(row[5]) : ""
        });
      }
    }

    // 3. Read Maintenance Logs
    var maint = [];
    var mSheet = getOrCreateSheet(ss, "Maintenance_Logs", ["Date", "Vehicle", "Service", "Cost (INR)", "Odometer", "Notes", "Logged At", "Service Interval (KM)"]);
    if (mSheet.getLastColumn() < 8) mSheet.getRange(1, 8).setValue("Service Interval (KM)");
    if (mSheet.getLastRow() > 1) {
      var mData = mSheet.getRange(2, 1, mSheet.getLastRow() - 1, 8).getValues();
      for (var i = 0; i < mData.length; i++) {
        var row = mData[i];
        var dVal = row[0];
        if (dVal instanceof Date) {
          dVal = Utilities.formatDate(dVal, Session.getScriptTimeZone(), "yyyy-MM-dd");
        }
        maint.push({
          id: Date.now() - (i * 1000),
          rowIndex: i + 2,
          date: String(dVal || ""),
          vehicle: String(row[1] || ""),
          service: String(row[2] || ""),
          cost: Number(row[3]) || 0,
          odo: row[4] !== "" ? String(row[4]) : "",
          notes: String(row[5] || ""),
          interval: Number(row[7]) || 0
        });
      }
    }

    // 4. Read Mileage Calculator History
    var mileageCalculations = [];
    var mcSheet = getOrCreateSheet(ss, "Mileage_Calculations", ["Date", "Vehicle", "Distance (KM)", "Billable Distance (KM)", "Mileage (KM/L)", "Fuel Price", "Tolls", "Fuel Used (L)", "Fuel Cost", "Total Cost", "Round Trip", "Logged At"]);
    if (mcSheet.getLastRow() > 1) {
      var mcData = mcSheet.getRange(2, 1, mcSheet.getLastRow() - 1, mcSheet.getLastColumn()).getValues();
      for (var i = 0; i < mcData.length; i++) {
        var row = mcData[i];
        var dVal = row[0];
        if (dVal instanceof Date) {
          dVal = Utilities.formatDate(dVal, Session.getScriptTimeZone(), "yyyy-MM-dd");
        }
        if (row[0] || row[1] || row[2]) {
          mileageCalculations.push({
            id: Date.now() - (i * 1000),
            date: String(dVal || ""),
            vehicle: String(row[1] || ""),
            distance: Number(row[2]) || 0,
            billableDistance: Number(row[3]) || 0,
            mileage: Number(row[4]) || 0,
            fuelPrice: Number(row[5]) || 0,
            tolls: Number(row[6]) || 0,
            liters: Number(row[7]) || 0,
            fuelCost: Number(row[8]) || 0,
            total: Number(row[9]) || 0,
            roundTrip: row[10] === true || String(row[10]).toLowerCase() === "true" || String(row[10]) === "1"
          });
        }
      }
    }

    // 4. Read Metadata (Tyre data, Reminder email, Vaults)
    var tyreData = {};
    var reminderEmail = "akashgkbt@gmail.com";
    var vaultDocs = [];
    var generalDocs = [];
    var reminderState = {};
    var wallpaperUrl = "";
    var metaSheet = getOrCreateSheet(ss, "App_Metadata", ["Key", "Value"]);
    if (metaSheet.getLastRow() > 1) {
      var mData = metaSheet.getRange(2, 1, metaSheet.getLastRow() - 1, 2).getValues();
      for (var i = 0; i < mData.length; i++) {
        var k = String(mData[i][0]).trim();
        var v = String(mData[i][1]);
        if (k === "tyreData") {
          try { tyreData = JSON.parse(v); } catch(e){}
        } else if (k === "reminderEmail") {
          reminderEmail = v;
        } else if (k === "vaultDocs") {
          try { vaultDocs = JSON.parse(v); } catch(e){}
        } else if (k === "generalDocs") {
          try { generalDocs = JSON.parse(v); } catch(e){}
        } else if (k === "reminderState") {
          try { reminderState = JSON.parse(v); } catch(e){}
        } else if (k === "wallpaperUrl") {
          wallpaperUrl = v;
        }
      }
    }

    // 5. Read Vehicles
    var vehicles = [];
    var vSheet = getOrCreateSheet(ss, "Vehicles", ["ID", "Name", "Category", "Sublabel", "Service Interval", "Created At", "Aliases"]);
    if (vSheet.getLastRow() > 1) {
      var vData = vSheet.getRange(2, 1, vSheet.getLastRow() - 1, vSheet.getLastColumn()).getValues();
      for (var i = 0; i < vData.length; i++) {
        var row = vData[i];
        if (row[0] && row[1]) {
          var icon = 'fa-car';
          if (row[2] === 'bike') icon = 'fa-motorcycle';
          if (row[2] === 'scooter') icon = 'fa-bicycle';
          vehicles.push({
            id: String(row[0]),
            name: String(row[1]),
            category: String(row[2] || 'car'),
            sublabel: String(row[3] || ''),
            icon: icon,
            interval: Number(row[4]) || 5000,
            aliases: (function() {
              var stored = row[6] ? String(row[6]) : "";
              // Recover aliases written into the Created At column by the earlier
              // fleet-edit bug. Real timestamps are never treated as aliases.
              if (!stored && row[5]) {
                var legacyValue = String(row[5]).trim();
                if (legacyValue && !/^\d{1,4}[-/ ]\w{2,}[-/ ]\d{2,4}/i.test(legacyValue) &&
                    !/^\\d{4}-\\d{2}-\\d{2}T/.test(legacyValue) && legacyValue.indexOf("GMT") === -1) {
                  stored = legacyValue;
                }
              }
              var aliases = stored.split("||").map(function(alias){return alias.trim();}).filter(Boolean);
              // Stable legacy names for the original built-in fleet IDs. This
              // recovers old journey rows even if an earlier rename failed to
              // persist its alias in the Vehicles sheet.
              var legacyById = {
                car: ["CAR MODE", "CAR"],
                unicorn: ["UNICORN"],
                activa: ["ACTIVA"],
                other_bike: ["OTHER BIKE"]
              };
              (legacyById[String(row[0]).trim().toLowerCase()] || []).forEach(function(alias) {
                if (aliases.indexOf(alias) === -1) aliases.push(alias);
              });
              return aliases;
            })(),
            lastServiceOdo: 0
          });
        }
      }
    }

    var activeJourneys = [];
    var activeSheet = getOrCreateSheet(ss, "Active_Journeys", ["ID","Date","Vehicle","Start","Destination","Trip Name","Start Odo","Via / Stops","Started At"]);
    // One-time migration: preserve the previous single-trip sheet as the first row
    // in the new multi-trip sheet. Never discard an unclosed trip during migration.
    var legacyActive = ss.getSheetByName("Active_Journey");
    if (legacyActive && legacyActive.getLastRow() > 1 && legacyActive.getRange(2,1).getValue()) {
      var legacyRow = legacyActive.getRange(2,1,1,9).getValues()[0];
      var existsLegacy = activeSheet.getLastRow() > 1 && activeSheet.getRange(2,1,activeSheet.getLastRow()-1,1).getValues().some(function(r){return String(r[0])===String(legacyRow[0]);});
      if (!existsLegacy) activeSheet.appendRow(legacyRow);
      legacyActive.getRange(2,1,Math.max(1,legacyActive.getLastRow()-1),9).clearContent();
    }
    if (activeSheet.getLastRow() > 1) {
      var activeRows = activeSheet.getRange(2,1,activeSheet.getLastRow()-1,9).getValues();
      activeRows.forEach(function(ar, idx) {
        if (!ar[0]) return;
        activeJourneys.push({id:String(ar[0]),date:ar[1] instanceof Date ? Utilities.formatDate(ar[1],Session.getScriptTimeZone(),"yyyy-MM-dd") : String(ar[1]||""),vehicle:String(ar[2]||"Car Mode"),startPlace:String(ar[3]||""),destination:String(ar[4]||""),tripName:String(ar[5]||""),startOdo:Number(ar[6])||0,stops:String(ar[7]||"").split("||").map(function(x){return x.trim();}).filter(Boolean),startedAt:String(ar[8]||"")});
      });
    }
    var activeJourney = activeJourneys.length ? activeJourneys[0] : null;

    var responseData = {
      status: "success",
      journeys: journeys,
      activeJourney: activeJourney,
      activeJourneys: activeJourneys,
      fuel: fuel,
      maint: maint,
      mileageCalculations: mileageCalculations,
      vehicles: vehicles,
      tyreData: tyreData,
      reminderEmail: reminderEmail,
      vaultDocs: vaultDocs,
      generalDocs: generalDocs,
      reminderState: reminderState,
      wallpaperUrl: wallpaperUrl
    };
    var callback = e && e.parameter ? String(e.parameter.callback || "") : "";
    if (callback) {
      if (!/^[A-Za-z_$][0-9A-Za-z_$]*$/.test(callback)) throw new Error("Invalid JSONP callback.");
      return ContentService.createTextOutput(callback + "(" + JSON.stringify(responseData) + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(JSON.stringify(responseData)).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    var errorData = {status: "error", message: err.toString()};
    var errorCallback = e && e.parameter ? String(e.parameter.callback || "") : "";
    if (errorCallback && /^[A-Za-z_$][0-9A-Za-z_$]*$/.test(errorCallback)) {
      return ContentService.createTextOutput(errorCallback + "(" + JSON.stringify(errorData) + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(JSON.stringify(errorData)).setMimeType(ContentService.MimeType.JSON);
  }
}

// DAILY EMAIL REMINDERS
function setupDailyReminderTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t){ if(t.getHandlerFunction()==="sendVehicleReminders") ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger("sendVehicleReminders").timeBased().everyDays(1).atHour(8).create();
}
function sendVehicleReminders() {
  var ss=SpreadsheetApp.getActiveSpreadsheet(), meta=getOrCreateSheet(ss,"App_Metadata",["Key","Value"]), rows=meta.getDataRange().getValues();
  var email="akashgkbt@gmail.com", tyre={}, docs=[], state={};
  for(var i=1;i<rows.length;i++){var k=String(rows[i][0]||"").trim(),v=String(rows[i][1]||"");if(k==="reminderEmail")email=v;else if(k==="tyreData"){try{tyre=JSON.parse(v)}catch(e){}}else if(k==="vaultDocs"){try{docs=JSON.parse(v)}catch(e){}}else if(k==="reminderState"){try{state=JSON.parse(v)}catch(e){}}}
  if(!email)return;
  var today=new Date(), tz=Session.getScriptTimeZone(), todayKey=Utilities.formatDate(today,tz,"yyyy-MM-dd"), alerts=[];
  Object.keys(tyre).forEach(function(vehicle){var raw=tyre[vehicle],last=typeof raw==="string"?raw:(raw&&raw.lastRefill)||"";if(!last)return;var d=new Date(last+"T00:00:00"),left=15-Math.floor((today-d)/86400000),send=[15,7,3,1,0].indexOf(left)!==-1||(left<0&&Math.abs(left)%5===0),key="tyre|"+vehicle+"|"+left+"|"+todayKey;if(send&&!state[key]){alerts.push("TYRE REFILL — "+vehicle+": "+(left>0?left+" day(s) remaining.":left===0?"DUE TODAY.":"OVERDUE by "+Math.abs(left)+" day(s)."));state[key]=todayKey;}});
  var vm={},vs=ss.getSheetByName("Vehicles");if(vs&&vs.getLastRow()>1)vs.getRange(2,1,vs.getLastRow()-1,2).getValues().forEach(function(r){if(r[0]&&r[1])vm[String(r[0])]=String(r[1]);});
  docs.forEach(function(doc){if(!doc||!doc.expiry||!doc.vehicleId)return;var t=String(doc.title||"").toLowerCase(),type=t.indexOf("insurance")!==-1?"INSURANCE":(t.indexOf("pucc")!==-1||t.indexOf("puc")!==-1?"PUCC":((t.indexOf("rc book")!==-1||t==="rc")?"RC":""));if(!type)return;var days=Math.ceil((new Date(doc.expiry+"T00:00:00")-today)/86400000),send=[30,15,7,3,1,0].indexOf(days)!==-1||(days<0&&Math.abs(days)%5===0),key="expiry|"+(doc.id||doc.link||doc.title)+"|"+days+"|"+todayKey;if(send&&!state[key]){alerts.push(type+" EXPIRY — "+(vm[String(doc.vehicleId)]||doc.vehicleId)+": "+(days>0?"expires in "+days+" day(s) ("+doc.expiry+").":days===0?"expires TODAY.":"EXPIRED "+Math.abs(days)+" day(s) ago ("+doc.expiry+")."));state[key]=todayKey;}});
  if(alerts.length)MailApp.sendEmail({to:email,subject:"AKASH DRIVELOG — Vehicle Reminder",body:"Vehicle reminders for "+todayKey+"\\n\\n"+alerts.map(function(a){return "• "+a}).join("\\n")+"\\n\\nOpen AKASH DRIVELOG to update the records."});
  var r=meta.getDataRange().getValues(),sj=JSON.stringify(state),found=false;for(var j=1;j<r.length;j++)if(String(r[j][0]||"").trim()==="reminderState"){meta.getRange(j+1,2).setValue(sj);found=true;break;}if(!found)meta.appendRow(["reminderState",sj]);
}

// Run this once from the Apps Script editor if Google requests authorization
// for the daily email reminder trigger.
function authorizeAndCreateDailyReminder() {
  setupDailyReminderTrigger();
  Logger.log("AKASH DRIVELOG daily reminder trigger created.");
}


// TEMPORARY ODOMETER PHOTO STORAGE — photos are trashed 5 days after journey save.
function getOdometerPhotoFolder_() {
  var name = "AKASH DRIVELOG - Temporary Odometer Photos";
  var folders = DriveApp.getFoldersByName(name);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(name);
}
function saveOdometerPhotos_(payload) {
  if (!payload || !Array.isArray(payload.photos) || !payload.photos.length) throw new Error("No odometer photos received.");
  var folder = getOdometerPhotoFolder_();
  var sheet = getOrCreateSheet(SpreadsheetApp.getActiveSpreadsheet(), "Odometer_Photos", ["Journey ID","Photo Type","Drive File ID","Uploaded At","Delete After"]);
  var now = new Date();
  var expires = new Date(now.getTime() + 5 * 24 * 60 * 60 * 1000);
  payload.photos.forEach(function(photo) {
    if (!photo || !photo.dataUrl) return;
    var match = String(photo.dataUrl).match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,([\s\S]+)$/);
    if (!match) throw new Error("Invalid photo data.");
    var bytes = Utilities.base64Decode(match[2]);
    var mime = match[1];
    var blob = Utilities.newBlob(bytes, mime, "DriveLog_" + String(payload.journeyId || "trip") + "_" + String(photo.name || "odometer.jpg"));
    var file = folder.createFile(blob);
    file.setDescription("Temporary AKASH DRIVELOG odometer photo. Auto-delete after five days.");
    sheet.appendRow([String(payload.journeyId || ""), String(photo.name || "odometer.jpg"), file.getId(), now, expires]);
  });
  ensureOdometerPhotoCleanupTrigger_();
  return {status:"success"};
}
function ensureOdometerPhotoCleanupTrigger_() {
  var exists = ScriptApp.getProjectTriggers().some(function(t){return t.getHandlerFunction()==="deleteExpiredOdometerPhotos";});
  if (!exists) ScriptApp.newTrigger("deleteExpiredOdometerPhotos").timeBased().everyDays(1).atHour(3).create();
}
function deleteExpiredOdometerPhotos() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName("Odometer_Photos");
  if (!sh || sh.getLastRow() < 2) return;
  var rows = sh.getRange(2,1,sh.getLastRow()-1,5).getValues();
  var now = new Date();
  rows.forEach(function(row, index) {
    var fileId = String(row[2] || "");
    var expires = row[4] instanceof Date ? row[4] : new Date(row[4]);
    if (!fileId || !expires || isNaN(expires.getTime()) || expires > now) return;
    try { DriveApp.getFileById(fileId).setTrashed(true); } catch (err) { Logger.log("Photo already unavailable: " + fileId); }
    sh.getRange(index + 2, 3).setValue("DELETED");
  });
}

// Locate a journey row by its permanent ID first; fall back to the row number only
// when that row is a legacy row without an ID or carries the same ID.
function findJourneyRow_(sheet, id, rowIndex) {
  var last = sheet.getLastRow();
  if (last < 2) return -1;
  var jid = String(id || "");
  if (jid && sheet.getLastColumn() >= 13) {
    var ids = sheet.getRange(2, 13, last - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) { if (String(ids[i][0]) === jid) return i + 2; }
  }
  var r = Number(rowIndex);
  if (r >= 2 && r <= last) {
    if (sheet.getLastColumn() >= 13) {
      var cell = String(sheet.getRange(r, 13).getValue() || "");
      if (cell && jid && cell !== jid) return -1; // that row is a different journey now
    }
    return r;
  }
  return -1;
}

// Update a renamed fleet vehicle in all sheets that store a vehicle name.
function updateVehicleNameInLogSheet_(ss, sheetName, vehicleColumn, oldName, newName) {
  var sh = ss.getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return;
  var range = sh.getRange(2, vehicleColumn, sh.getLastRow() - 1, 1);
  var values = range.getValues();
  var oldKey = String(oldName || "").trim().replace(/\s+/g, " ").toUpperCase();
  var changed = false;
  values.forEach(function(row) {
    if (String(row[0] || "").trim().replace(/\s+/g, " ").toUpperCase() === oldKey) {
      row[0] = newName;
      changed = true;
    }
  });
  if (changed) range.setValues(values);
}

// POST: Saves or syncs features and explicitly updates App_Metadata rows
// Normalize user-entered text at the database boundary as well as in the frontend.
function driveLogUpper_(value) {
  return value === null || value === undefined ? "" : String(value).trim().toLocaleUpperCase();
}
function driveLogUpperStops_(value) {
  return Array.isArray(value) ? value.map(driveLogUpper_).filter(Boolean) : [];
}

function doPost(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var data = JSON.parse(e.postData.contents);
    var type = data.type;
    var p = data.payload;
    var time = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");

    if (type === "active_journey_start") {
      var active = getOrCreateSheet(ss, "Active_Journeys", ["ID","Date","Vehicle","Start","Destination","Trip Name","Start Odo","Via / Stops","Started At"]);
      var newId = String(p.id || new Date().getTime());
      var existingIds = active.getLastRow() > 1 ? active.getRange(2,1,active.getLastRow()-1,1).getValues().map(function(r){return String(r[0]);}) : [];
      if (existingIds.indexOf(newId) !== -1) throw new Error("This trip ID already exists.");
      active.appendRow([newId,p.date||"",driveLogUpper_(p.vehicle||"Car Mode"),driveLogUpper_(p.startPlace),driveLogUpper_(p.destination),driveLogUpper_(p.tripName),Number(p.startOdo)||0,driveLogUpperStops_(p.stops).join(" || "),p.startedAt||time]);
    }
    else if (type === "active_journey_update") {
      var active = getOrCreateSheet(ss, "Active_Journeys", ["ID","Date","Vehicle","Start","Destination","Trip Name","Start Odo","Via / Stops","Started At"]);
      var rows = active.getLastRow() > 1 ? active.getRange(2,1,active.getLastRow()-1,9).getValues() : [];
      var rowOffset = rows.findIndex(function(r){return String(r[0]) === String(p.id||"");});
      if (rowOffset < 0) throw new Error("Unclosed trip not found for update.");
      active.getRange(rowOffset+2,1,1,9).setValues([[String(p.id),p.date||"",driveLogUpper_(p.vehicle||"Car Mode"),driveLogUpper_(p.startPlace),driveLogUpper_(p.destination),driveLogUpper_(p.tripName),Number(p.startOdo)||0,driveLogUpperStops_(p.stops).join(" || "),p.startedAt||time]]);
    }
    else if (type === "active_journey_clear") {
      // Legacy action is intentionally disabled: starting another trip must never erase an unclosed trip.
      throw new Error("Unclosed trips cannot be deleted when starting a new trip.");
    }
    else if (type === "journey_complete") {
      var active = getOrCreateSheet(ss, "Active_Journeys", ["ID","Date","Vehicle","Start","Destination","Trip Name","Start Odo","Via / Stops","Started At"]);
      var rows = active.getLastRow() > 1 ? active.getRange(2,1,active.getLastRow()-1,9).getValues() : [];
      var rowOffset = rows.findIndex(function(r){return String(r[0]) === String(p.activeJourneyId||"");});
      if (rowOffset < 0) throw new Error("The selected unclosed trip could not be matched. Please sync and try again.");
      var stored = rows[rowOffset];
      var j = getOrCreateSheet(ss, "Journeys", ["Date", "Vehicle", "Start", "Destination", "Trip Name", "Start Odo", "End Odo", "Distance (KM)", "Notes", "Logged At", "Round Trip", "Via / Stops", "Journey ID"]);
      j.appendRow([p.date||stored[1],driveLogUpper_(p.vehicle||stored[2]),driveLogUpper_(p.startPlace||stored[3]),driveLogUpper_(p.destination||stored[4]),driveLogUpper_(p.tripName||stored[5]),Number(p.startOdo)||Number(stored[6]),Number(p.endOdo)||0,Number(p.distance)||0,driveLogUpper_(p.notes),time,isRoundTripValue_(p.roundTrip) ? "TRUE" : "FALSE",driveLogUpperStops_(p.stops).join(" || "),String(p.id||"")]);
      active.deleteRow(rowOffset+2);
    }
    else if (type === "odometer_photos") {
      saveOdometerPhotos_(p);
    }
    else if (type === "journey") {
      var s = getOrCreateSheet(ss, "Journeys", ["Date", "Vehicle", "Start", "Destination", "Trip Name", "Start Odo", "End Odo", "Distance (KM)", "Notes", "Logged At", "Round Trip", "Via / Stops", "Journey ID"]);
      var journeyNameInput = String(p.tripName || "").trim().toUpperCase();
      var localDrive = p.localDrive === true || String(p.localDrive).toLowerCase() === "true" || ["KBT DRIVE", "KBT QUICK HOP", "KBT LOCAL LOOP", "LOCAL TRIP", "LOCAL DRIVE"].indexOf(journeyNameInput) !== -1;
      var legacyLocalBase = journeyNameInput === "KBT QUICK HOP" ? 0.5 : (journeyNameInput === "KBT LOCAL LOOP" || journeyNameInput === "KBT DRIVE" || journeyNameInput === "LOCAL TRIP" || journeyNameInput === "LOCAL DRIVE" ? 1 : 1);
      var localBaseDistance = localDrive ? (Number(p.localDistance) > 0 ? Number(p.localDistance) : legacyLocalBase) : 0;
      var localRoundTrip = localDrive && isRoundTripValue_(p.roundTrip);
      var journeyDistance = localDrive ? localBaseDistance * (localRoundTrip ? 2 : 1) : (Number(p.distance) || 0);
      var journeyName = localDrive ? (localBaseDistance === 0.25 ? "KBT QUICK HOP" : (localBaseDistance === 0.5 ? "KBT LOCAL LOOP" : (journeyNameInput === "KBT LOCAL LOOP" ? "KBT LOCAL LOOP" : "KBT DRIVE"))) : (p.tripName || "");
      var journeyId=String(p.id||"");
      var duplicateJourney=false;
      if(journeyId && s.getLastRow()>1 && s.getLastColumn()>=13) {
        var knownIds=s.getRange(2,13,s.getLastRow()-1,1).getValues();
        duplicateJourney=knownIds.some(function(r){return String(r[0])===journeyId;});
      }
      if(!duplicateJourney) {
        s.appendRow([p.date||"", driveLogUpper_(p.vehicle||"Car Mode"), localDrive ? "KADAMBATHUR" : driveLogUpper_(p.startPlace), localDrive ? "" : driveLogUpper_(p.destination), driveLogUpper_(journeyName), localDrive ? "" : (p.startOdo!==""?p.startOdo:""), localDrive ? "" : (p.endOdo!==""?p.endOdo:""), journeyDistance, driveLogUpper_(p.notes), time, (localDrive ? localRoundTrip : isRoundTripValue_(p.roundTrip)) ? "TRUE" : "FALSE", localDrive ? "" : driveLogUpperStops_(Array.isArray(p.via)?p.via:p.stops).join(" || "),journeyId]);
      }
    } 
    else if (type === "edit_journey") {
      var s = getOrCreateSheet(ss, "Journeys", ["Date", "Vehicle", "Start", "Destination", "Trip Name", "Start Odo", "End Odo", "Distance (KM)", "Notes", "Logged At", "Round Trip", "Via / Stops"]);
      if (s.getLastRow() > 1) {
        var targetRow = findJourneyRow_(s, p.id, p.rowIndex);
        if (targetRow !== -1) {
          var editName = String(p.tripName||"").trim().toUpperCase();
          var editLocalDrive = p.localDrive === true || String(p.localDrive).toLowerCase() === "true" || ["KBT DRIVE","KBT QUICK HOP","KBT LOCAL LOOP","LOCAL TRIP","LOCAL DRIVE"].indexOf(editName) !== -1;
          var editLocalBase = editLocalDrive ? (Number(p.localDistance) > 0 ? Number(p.localDistance) : (editName === "KBT QUICK HOP" ? 0.5 : 1)) : 0;
          var editRoundTrip = isRoundTripValue_(p.roundTrip);
          var editDistance = editLocalDrive ? editLocalBase * (editRoundTrip ? 2 : 1) : (Number(p.distance)||0);
          var editLocalName = editLocalBase === 0.25 ? "KBT QUICK HOP" : (editLocalBase === 0.5 ? "KBT LOCAL LOOP" : (editName === "KBT LOCAL LOOP" ? "KBT LOCAL LOOP" : "KBT DRIVE"));
          s.getRange(targetRow, 1, 1, 12).setValues([[p.date||"", driveLogUpper_(p.vehicle||"Car Mode"), editLocalDrive ? "KADAMBATHUR" : driveLogUpper_(p.startPlace), editLocalDrive ? "" : driveLogUpper_(p.destination), editLocalDrive ? editLocalName : driveLogUpper_(p.tripName), editLocalDrive ? "" : (p.startOdo!==""?p.startOdo:""), editLocalDrive ? "" : (p.endOdo!==""?p.endOdo:""), editDistance, driveLogUpper_(p.notes), time+" (Edited)", editRoundTrip ? "TRUE" : "FALSE", editLocalDrive ? "" : driveLogUpperStops_(Array.isArray(p.via)?p.via:p.stops).join(" || ")]]);
        }
      }
    }
    else if (type === "delete_journey") {
      var s = ss.getSheetByName("Journeys");
      if (s && s.getLastRow() > 1) {
        var delRow = findJourneyRow_(s, p.id, p.rowIndex);
        if (delRow > 0) s.deleteRow(delRow);
      }
    }
    else if (type === "sync_tyre" || type === "sync_reminder_email" || type === "sync_vault" || type === "sync_general_vault" || type === "sync_wallpaper") {
      var meta = getOrCreateSheet(ss, "App_Metadata", ["Key", "Value"]);
      var key = type === "sync_tyre" ? "tyreData" : (type === "sync_reminder_email" ? "reminderEmail" : (type === "sync_vault" ? "vaultDocs" : (type === "sync_general_vault" ? "generalDocs" : "wallpaperUrl")));
      var val = type === "sync_wallpaper" ? String(p || "") : ((type === "sync_tyre" || type === "sync_vault" || type === "sync_general_vault") ? JSON.stringify(p) : p.email);
      
      var dataRange = meta.getDataRange().getValues();
      var found = false;
      for (var i = 1; i < dataRange.length; i++) {
        if (String(dataRange[i][0]).trim() === key) {
          meta.getRange(i + 1, 2).setValue(val);
          found = true;
          break;
        }
      }
      if (!found) {
        meta.appendRow([key, val]);
      }
    }
    else if (type === "fuel") {
      var s = getOrCreateSheet(ss, "Fuel_Logs", ["Date", "Vehicle", "Liters", "Rate / L", "Total Cost", "Odometer", "Logged At"]);
      s.appendRow([p.date||"", p.vehicle||"Car Mode", Number(p.liters)||0, Number(p.rate)||0, Number(p.cost)||0, p.odo||"", time]);
    } 
    else if (type === "mileage_calculation") {
      var s = getOrCreateSheet(ss, "Mileage_Calculations", ["Date", "Vehicle", "Distance (KM)", "Billable Distance (KM)", "Mileage (KM/L)", "Fuel Price", "Tolls", "Fuel Used (L)", "Fuel Cost", "Total Cost", "Round Trip", "Logged At"]);
      s.appendRow([
        p.date||"",
        p.vehicle||"Car Mode",
        Number(p.distance)||0,
        Number(p.billableDistance)||0,
        Number(p.mileage)||0,
        Number(p.fuelPrice)||0,
        Number(p.tolls)||0,
        Number(p.liters)||0,
        Number(p.fuelCost)||0,
        Number(p.total)||0,
        p.roundTrip ? "TRUE" : "FALSE",
        time
      ]);
    }
    else if (type === "maintenance") {
      var s = getOrCreateSheet(ss, "Maintenance_Logs", ["Date", "Vehicle", "Service", "Cost (INR)", "Odometer", "Notes", "Logged At", "Service Interval (KM)"]);
      if (s.getLastColumn() < 8) s.getRange(1, 8).setValue("Service Interval (KM)");
      s.appendRow([p.date||"", p.vehicle||"Car Mode", p.service||"", Number(p.cost)||0, p.odo||"", p.notes||"", time, Number(p.interval)||0]);
    } 
    else if (type === "delete_fuel") {
      var fs = ss.getSheetByName("Fuel_Logs");
      if (fs && fs.getLastRow() > 1 && Number(p.rowIndex) >= 2 && Number(p.rowIndex) <= fs.getLastRow()) fs.deleteRow(Number(p.rowIndex));
    }
    else if (type === "delete_maintenance") {
      var ms = ss.getSheetByName("Maintenance_Logs");
      if (ms && ms.getLastRow() > 1 && Number(p.rowIndex) >= 2 && Number(p.rowIndex) <= ms.getLastRow()) ms.deleteRow(Number(p.rowIndex));
    }
    else if (type === "edit_vehicle") {
      var fleetSheet = getOrCreateSheet(ss, "Vehicles", ["ID", "Name", "Category", "Sublabel", "Service Interval", "Created At", "Aliases"]);
      var vehicle = p.vehicle || {};
      var oldName = String(p.oldName || "").trim();
      var newName = driveLogUpper_(vehicle.name);
      if (!vehicle.id || !newName) throw new Error("Vehicle ID and name are required to edit a fleet vehicle.");
      var fleetRows = fleetSheet.getLastRow() > 1 ? fleetSheet.getRange(2, 1, fleetSheet.getLastRow() - 1, 7).getValues() : [];
      var fleetIndex = fleetRows.findIndex(function(row) { return String(row[0]) === String(vehicle.id); });
      if (fleetIndex < 0) {
        // The fleet row was never saved in the sheet: create it so the rename is not lost.
        fleetSheet.appendRow([vehicle.id, newName, vehicle.category || "car", driveLogUpper_(vehicle.sublabel), Number(vehicle.interval) || 5000, time, ""]);
        fleetRows = fleetSheet.getRange(2, 1, fleetSheet.getLastRow() - 1, 7).getValues();
        fleetIndex = fleetRows.length - 1;
      }
      var fleetRow = fleetIndex + 2;
      var aliases = Array.isArray(vehicle.aliases) ? vehicle.aliases.map(driveLogUpper_).filter(Boolean) : [];
      if (oldName && oldName.toUpperCase() !== newName && aliases.indexOf(oldName.toUpperCase()) === -1) aliases.push(oldName.toUpperCase());
      if (fleetRows[fleetIndex][6]) {
        String(fleetRows[fleetIndex][6]).split("||").forEach(function(alias) {
          var normalizedAlias = driveLogUpper_(alias);
          if (normalizedAlias && aliases.indexOf(normalizedAlias) === -1) aliases.push(normalizedAlias);
        });
      }
      // Keep Created At (column F) untouched; aliases belong in column G.
      fleetSheet.getRange(fleetRow, 2, 1, 4).setValues([[newName, vehicle.category || "car", driveLogUpper_(vehicle.sublabel), Number(vehicle.interval) || 5000]]);
      fleetSheet.getRange(fleetRow, 7).setValue(aliases.join(" || "));
      var renameKeys = Array.isArray(p.oldNames) ? p.oldNames.map(driveLogUpper_).filter(Boolean) : [];
      if (oldName) renameKeys.push(driveLogUpper_(oldName));
      aliases.forEach(function(alias) { renameKeys.push(driveLogUpper_(alias)); });
      renameKeys = renameKeys.filter(function(value, index, list) { return value && list.indexOf(value) === index; });
      renameKeys.forEach(function(alias) {
        updateVehicleNameInLogSheet_(ss, "Journeys", 2, alias, newName);
        updateVehicleNameInLogSheet_(ss, "Fuel_Logs", 2, alias, newName);
        updateVehicleNameInLogSheet_(ss, "Maintenance_Logs", 2, alias, newName);
        updateVehicleNameInLogSheet_(ss, "Mileage_Calculations", 2, alias, newName);
        updateVehicleNameInLogSheet_(ss, "Active_Journeys", 3, alias, newName);
      });
    }
    else if (type === "new_vehicle" || type === "sync_fleet") {
      var s = getOrCreateSheet(ss, "Vehicles", ["ID", "Name", "Category", "Sublabel", "Service Interval", "Created At", "Aliases"]);
      if (type === "new_vehicle") {
        var exists = false;
        if (s.getLastRow() > 1) {
          var ids = s.getRange(2, 1, s.getLastRow() - 1, 1).getValues();
          for (var vi = 0; vi < ids.length; vi++) {
            if (String(ids[vi][0]) === String(p.id)) { exists = true; break; }
          }
        }
        if (!exists) {
          s.appendRow([p.id, p.name, p.category, p.sublabel||"", p.interval||5000, time, ""]);
        }
      } else if (Array.isArray(p)) {
        if (s.getLastRow() > 1) {
          s.getRange(2, 1, s.getLastRow() - 1, s.getLastColumn()).clearContent();
        }
        p.forEach(function(veh) {
          s.appendRow([veh.id, veh.name, veh.category, veh.sublabel||"", veh.interval||5000, time, Array.isArray(veh.aliases) ? veh.aliases.map(driveLogUpper_).filter(Boolean).join(" || ") : ""]);
        });
      }
    }

    var resOutput = ContentService.createTextOutput(JSON.stringify({ status: "success" }));
    resOutput.setMimeType(ContentService.MimeType.JSON);
    return resOutput;

  } catch (err) {
    var errOutput = ContentService.createTextOutput(JSON.stringify({ status: "error", error: err.toString() }));
    errOutput.setMimeType(ContentService.MimeType.JSON);
    return errOutput;
  }
}

/**
 * ONE-TIME MIGRATION: normalize historical 1.0 KM local-drive rows.
 * Matching is deliberately conservative: distance must be 1 KM, both odometer
 * fields must be blank, and the old trip name must be blank/LOCAL TRIP/LOCAL DRIVE/KBT DRIVE.
 * It changes only Start, Destination, Trip Name, Round Trip, and Via / Stops.
 * Run manually once from the Apps Script editor after deploying the updated code.
 */
function migrateHistoricalLocalDrivesToKbtDrive() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName("Journeys");
  if (!sh || sh.getLastRow() < 2) { Logger.log("No journey rows found."); return; }
  var last = sh.getLastRow();
  var rows = sh.getRange(2, 1, last - 1, 12).getValues();
  var updated = 0;
  rows.forEach(function(r, i) {
    var km = Number(r[7]);
    var startOdo = String(r[5] == null ? "" : r[5]).trim();
    var endOdo = String(r[6] == null ? "" : r[6]).trim();
    var oldName = String(r[4] == null ? "" : r[4]).trim().toUpperCase();
    var eligibleName = !oldName || oldName === "LOCAL TRIP" || oldName === "LOCAL DRIVE" || oldName === "KBT DRIVE";
    if (Math.abs(km - 1) < 0.000001 && !startOdo && !endOdo && eligibleName) {
      var sheetRow = i + 2;
      sh.getRange(sheetRow, 3, 1, 3).setValues([["KADAMBATHUR", "", "KBT DRIVE"]]);
      sh.getRange(sheetRow, 11, 1, 2).setValues([["FALSE", ""]]);
      updated++;
    }
  });
  Logger.log("Updated " + updated + " historical 1 KM local-drive rows.");
  return updated;
}