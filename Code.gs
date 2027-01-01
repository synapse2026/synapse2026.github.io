/**
 * ============================================================================
 * TECHNOVA 3.0 / SYNAPSE: COMPLETE MASTER GOOGLE APPS SCRIPT (Code.gs)
 * 
 * Includes:
 *  1. Multi-Folder Google Drive Router (Song Selfies, Mentor Selfies, Live Snaps, Winners, Placements)
 *  2. Registration System & Attendance Scanning (search, updatePayment, markEventAttendance, bulk)
 *  3. Event Management & Winner Marking (markWinner, markTeamWinner, updateEventStep)
 *  4. Spotify DJ & Crowd Song Voting System (getAllSongs, getTopSong, voteSong, resetVotes, musicSignal)
 *  5. Stage Live TV HUD Data Feeds (getLiveTVData, getStats, getEventStatusBoard, getMasterData)
 *  6. Audio State Control (getMusicState, setMusicState)
 * ============================================================================
 */

// --- 1. GOOGLE DRIVE MASTER & SUBFOLDER CONFIGURATION ---
// Base root folder ID (from your existing configuration):
var MASTER_FOLDER_ID = "1MyCBxgjfApUFruH_UQLi3_DteRpuPbWT";

// Optional: If you want to use existing folder IDs for specific categories, paste them here.
// Leave as "" and the script will automatically create & manage subfolders inside your Master Folder!
var FOLDERS = {
  SONG_SELFIE:    "", // 🎵 Student Song Voter Selfies (vote_your_song.html)
  MENTOR_SELFIE:  "", // 📸 Mentor / Faculty Selfies (mentor_cam.html)
  LIVE_MOMENT:    "", // ⚡ Live Stage & Event Moments (ASSET_Maanager.html)
  WINNER_PHOTO:   "", // 🏆 Winner Photos & Certificates
  PLACEMENT:      "", // 📄 Placement Offers & Documents
  GENERAL_ASSET:  ""  // 🎨 Sponsor Logos, Banners & Other Media
};

/**
 * Resolves the destination folder for an upload category.
 * Automatically locates or creates a clean subfolder inside your Master Google Drive folder.
 */
function getTargetFolder(category) {
  var specificId = FOLDERS[category];
  if (specificId && specificId.trim().length > 10 && !specificId.startsWith("PASTE_")) {
    try {
      return DriveApp.getFolderById(specificId.trim());
    } catch (e) {
      Logger.log("Specific folder ID lookup failed: " + e.message);
    }
  }

  // Get or fallback to Master Folder
  var masterFolder;
  try {
    masterFolder = DriveApp.getFolderById(MASTER_FOLDER_ID);
  } catch (e) {
    var masterItr = DriveApp.getFoldersByName("TECHNOVA_3.0_MEDIA");
    masterFolder = masterItr.hasNext() ? masterItr.next() : DriveApp.createFolder("TECHNOVA_3.0_MEDIA");
  }

  var folderNames = {
    SONG_SELFIE:   "Technova_Song_Selfies",
    MENTOR_SELFIE: "Technova_Mentor_Selfies",
    LIVE_MOMENT:   "Technova_Live_Snaps",
    WINNER_PHOTO:  "Technova_Winners",
    PLACEMENT:     "Technova_Placements",
    GENERAL_ASSET: "Technova_General_Assets"
  };

  var targetName = folderNames[category] || ("Technova_" + category);
  var subItr = masterFolder.getFoldersByName(targetName);
  if (subItr.hasNext()) {
    return subItr.next();
  }
  return masterFolder.createFolder(targetName);
}

/**
 * Helper to save Base64 file into a specific Google Drive folder, make public,
 * and return high-res direct CDN links for the stage display.
 */
function saveBase64ToDrive(base64Data, fileName, mimeType, folder) {
  if (!base64Data) throw new Error("Empty file payload");
  var cleanData = base64Data.replace(/^data:[a-zA-Z0-9_/+-]+;base64,/, '').trim();
  var decoded = Utilities.base64Decode(cleanData);
  var blob = Utilities.newBlob(decoded, mimeType || "image/jpeg", fileName || ("file_" + Date.now()));
  
  var file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  
  var isVideo = (fileName || "").toLowerCase().endsWith(".mp4");
  var fileUrl = "";
  if (!isVideo && (mimeType || "").indexOf("pdf") === -1) {
    fileUrl = "https://lh3.googleusercontent.com/d/" + file.getId() + "=s2000";
  } else {
    fileUrl = "https://drive.google.com/uc?export=view&id=" + file.getId();
  }
  return { id: file.getId(), url: fileUrl };
}

// ----------------------------------------------------------------------------
// 2. HTTP POST HANDLER (Uploads, Selfies, Registrations)
// ----------------------------------------------------------------------------
function doPost(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return ContentService.createTextOutput(JSON.stringify({"status": "error", "message": "No data received"}))
        .setMimeType(ContentService.MimeType.JSON);
    }

    var data = JSON.parse(e.postData.contents);
    var action = data.action;

    // --- A. 📄 PLACEMENT OFFER UPLOADS ---
    if (action === "uploadPlacementOffer") {
      var folder = getTargetFolder("PLACEMENT");
      var fileInfo = saveBase64ToDrive(data.fileData, data.fileName || "placement.pdf", "application/pdf", folder);
      
      var assetSheet = ss.getSheetByName("Assets") || ss.insertSheet("Assets");
      assetSheet.appendRow(["PLACEMENT_OFFER", fileInfo.url, data.tag, new Date()]);
      SpreadsheetApp.flush();

      return ContentService.createTextOutput(JSON.stringify({
        "status": "success",
        "url": fileInfo.url
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // --- B. 🎵 SONG VOTER SELFIE UPLOADS ---
    var isSongVoteSelfie = (action === "uploadAsset" && data.type === "SONG_SELFIE") ||
                           (data.tag && data.tag.indexOf("[SONG_VOTE]") !== -1) ||
                           (data.name && data.name.indexOf("[SONG_VOTE]") !== -1);

    // --- B.1 🎶 ADD SONG(S) TO POLL ---
    if (action === "addSong" || action === "addSongsBatch") {
      var songSheet = ss.getSheetByName("SongPoll") || ss.insertSheet("SongPoll");
      var songsToAdd = data.songs || (data.name && data.uri ? [data] : []);
      var existingUris = new Set();
      var pollData = songSheet.getDataRange().getValues();
      for (var i = 1; i < pollData.length; i++) {
        existingUris.add(pollData[i][2]);
      }
      var addedCount = 0;
      for (var j = 0; j < songsToAdd.length; j++) {
        var s = songsToAdd[j];
        var sUri = s.uri || "";
        if (sUri.indexOf("open.spotify.com/track/") !== -1) {
          sUri = "spotify:track:" + sUri.split("/track/")[1].split("?")[0];
        }
        if (s.name && sUri && !existingUris.has(sUri)) {
          songSheet.appendRow([s.name, s.artist || "", sUri, 0, "", ""]);
          existingUris.add(sUri);
          addedCount++;
        }
      }
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({ status: "success", added: addedCount }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (isSongVoteSelfie) {
      var folder = getTargetFolder("SONG_SELFIE");
      var rawPayload = data.fileData || data.img;
      var fName = data.fileName || ("song_selfie_" + Date.now() + ".jpg");
      var fileInfo = saveBase64ToDrive(rawPayload, fName, "image/jpeg", folder);

      var assetSheet = ss.getSheetByName("Assets") || ss.insertSheet("Assets");
      var tag = data.tag || data.name || "[SONG_VOTE] Student DJ";
      assetSheet.appendRow(["SONG_SELFIE", fileInfo.url, tag, new Date()]);
      SpreadsheetApp.flush();

      return ContentService.createTextOutput(JSON.stringify({
        "status": "success",
        "url": fileInfo.url,
        "category": "SONG_SELFIE"
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // --- C. 📸 MENTOR SELFIE (Mentor Cam) ---
    if (action === "mentorSelfie") {
      var folder = getTargetFolder("MENTOR_SELFIE");
      var cleanName = (data.name || "Mentor").toString().replace(/[^a-z0-9]/gi, '_');
      var fName = "MENTOR_" + cleanName + "_" + Date.now() + ".jpg";
      var fileInfo = saveBase64ToDrive(data.img, fName, "image/jpeg", folder);

      var assetSheet = ss.getSheetByName("Assets") || ss.insertSheet("Assets");
      var metaStr = (data.name || "Mentor") + " (" + (data.dept || "Technova") + " " + (data.sem || "") + ")";
      assetSheet.appendRow(["MENTOR_SELFIE", fileInfo.url, metaStr, new Date()]);
      SpreadsheetApp.flush();

      return ContentService.createTextOutput("Success").setMimeType(ContentService.MimeType.TEXT);
    }

    // --- D. ⚡ ASSET UPLOADS (Live Moments, Sponsors, Achievements) ---
    if (action === "uploadAsset") {
      var isVideo = (data.fileName || "").toLowerCase().endsWith(".mp4");
      var mime = isVideo ? "video/mp4" : "image/jpeg";
      var isLiveMoment = (data.type === "LIVE_MOMENT");
      var folder = getTargetFolder(isLiveMoment ? "LIVE_MOMENT" : "GENERAL_ASSET");

      var fileInfo = saveBase64ToDrive(data.fileData, data.fileName, mime, folder);

      var assetSheet = ss.getSheetByName("Assets") || ss.insertSheet("Assets");
      if (assetSheet.getLastRow() === 0) {
        assetSheet.appendRow(["Type", "URL", "Tag/Event", "Timestamp"]);
      }
      assetSheet.appendRow([data.type, fileInfo.url, data.tag || "General Moment", new Date()]);
      SpreadsheetApp.flush();

      return ContentService.createTextOutput("Success").setMimeType(ContentService.MimeType.TEXT);
    }

    // --- E. 🏆 WINNER PHOTO UPLOADS ---
    if (action === "uploadWinnerPhoto") {
      var folder = getTargetFolder("WINNER_PHOTO");
      var fName = "WINNER_" + (data.event || "Event") + "_" + (data.position || "Pos") + "_" + Date.now() + ".jpg";
      var fileInfo = saveBase64ToDrive(data.image, fName, "image/jpeg", folder);

      var assetSheet = ss.getSheetByName("Assets") || ss.insertSheet("Assets");
      if (assetSheet.getLastRow() === 0) {
        assetSheet.appendRow(["Type", "URL", "Event", "Timestamp"]);
      }
      assetSheet.appendRow(["PHOTO", fileInfo.url, data.event, new Date()]);
      updateEventStatusToCompleted(ss, data.event);
      SpreadsheetApp.flush();

      return ContentService.createTextOutput("PhotoUploaded").setMimeType(ContentService.MimeType.TEXT);
    }

    // --- F. 📝 STANDARD REGISTRATIONS ---
    var sheet = ss.getSheets()[0];
    var eventList = Array.isArray(data.events) ? data.events.join(", ") : (data.events || "");
    sheet.appendRow([
      new Date(),
      data.name || "",
      "'" + (data.mobile || ""),
      data.email || "",
      data.college || "",
      data.department || data.dept || "",
      data.semester || data.sem || "",
      eventList
    ]);
    SpreadsheetApp.flush();

    return ContentService.createTextOutput(JSON.stringify({"result": "success"})).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    var logSheet = ss.getSheetByName("Logs") || ss.insertSheet("Logs");
    logSheet.appendRow([new Date(), "doPost Error: " + err.toString()]);
    return ContentService.createTextOutput(JSON.stringify({"result": "error", "error": err.toString()})).setMimeType(ContentService.MimeType.JSON);
  }
}

// ----------------------------------------------------------------------------
// 3. HTTP GET HANDLER (All Live TV, DJ Voting, Attendance & Admin APIs)
// ----------------------------------------------------------------------------
function doGet(e) {
  if (!e || !e.parameter) {
    return ContentService.createTextOutput("Manual run detected. Please use the Web App URL.").setMimeType(ContentService.MimeType.TEXT);
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheets()[0];
  var data = sheet.getDataRange().getValues();
  var action = e.parameter.action;

  // --- 1. GET UNIQUE EVENTS ---
  if (action === "getUniqueEvents") {
    var eventsSet = new Set();
    for (var i = 1; i < data.length; i++) {
      var rowEvents = (data[i][7] || "").toString().split(",");
      rowEvents.forEach(function(evt) {
        var trimmed = evt.trim();
        if (trimmed) eventsSet.add(trimmed);
      });
    }
    return ContentService.createTextOutput(JSON.stringify(Array.from(eventsSet).sort())).setMimeType(ContentService.MimeType.JSON);
  }

  // --- 2. SEARCH REGISTRATION BY MOBILE ---
  else if (action === "search" && e.parameter.mobile) {
    var mobile = e.parameter.mobile;
    for (var i = 1; i < data.length; i++) {
      if ((data[i][2] || "").toString() === mobile) {
        return ContentService.createTextOutput(JSON.stringify({
          name: data[i][1],
          mobile: data[i][2],
          college: data[i][4],
          dept: data[i][5],
          events: data[i][7],
          payment: data[i][8] || "NOT COMPLETED",
          status: data[i][9] || "ABSENT"
        })).setMimeType(ContentService.MimeType.JSON);
      }
    }
    return ContentService.createTextOutput("NotFound").setMimeType(ContentService.MimeType.TEXT);
  }

  // --- 3. GET PARTICIPANTS LIST FOR AN EVENT ---
  else if (action === "getEventList" && e.parameter.event) {
    var eventName = e.parameter.event;
    var participantList = [];
    for (var i = 1; i < data.length; i++) {
      if ((data[i][7] || "").toString().indexOf(eventName) !== -1 && data[i][8] === "COMPLETED") {
        var allTeamsStr = data[i][12] ? data[i][12].toString() : "";
        var specificTeam = "";
        if (allTeamsStr) {
          var teamParts = allTeamsStr.split('|');
          for (var j = 0; j < teamParts.length; j++) {
            var part = teamParts[j].trim();
            if (part.startsWith(eventName + ":")) {
              specificTeam = part.replace(eventName + ":", "").trim();
              break;
            }
          }
        }
        participantList.push({
          name: data[i][1],
          mobile: data[i][2],
          college: data[i][4],
          dept: data[i][5],
          semester: data[i][6],
          eventStatus: (data[i][10] && typeof data[i][10] === 'string') ? data[i][10] : "ABSENT",
          winnerStatus: data[i][11] || "",
          teamName: specificTeam
        });
      }
    }
    return ContentService.createTextOutput(JSON.stringify(participantList)).setMimeType(ContentService.MimeType.JSON);
  }

  // --- 4. UPDATE PAYMENT & SCANNER STATUS ---
  else if (action === "updatePayment") {
    var mobile = e.parameter.mobile;
    var newEventsStr = e.parameter.newEvents;
    var lock = LockService.getScriptLock();
    try {
      lock.waitLock(10000);
    } catch (e) {
      return ContentService.createTextOutput("Error: Server Busy. Try again.").setMimeType(ContentService.MimeType.TEXT);
    }

    var freshData = sheet.getDataRange().getValues();
    var found = false;

    for (var i = 1; i < freshData.length; i++) {
      if ((freshData[i][2] || "").toString() === mobile) {
        sheet.getRange(i + 1, 9).setValue("COMPLETED");
        sheet.getRange(i + 1, 10).setValue("PRESENT");

        if (newEventsStr && newEventsStr !== "undefined" && newEventsStr !== "") {
          var existingEvents = freshData[i][7] ? freshData[i][7].toString() : "";
          var currentEventsArray = existingEvents.split(',').map(function(s) { return s.trim(); }).filter(Boolean);
          var eventsToAdd = newEventsStr.split(',');

          eventsToAdd.forEach(function(evt) {
            var trimmedEvt = evt.trim();
            var alreadyHas = currentEventsArray.some(function(item) {
              return item.toLowerCase() === trimmedEvt.toLowerCase();
            });
            if (trimmedEvt !== "" && !alreadyHas) {
              currentEventsArray.push(trimmedEvt);
            }
          });
          sheet.getRange(i + 1, 8).setValue(currentEventsArray.join(", "));
        }

        SpreadsheetApp.flush();
        lock.releaseLock();
        found = true;
        return ContentService.createTextOutput("Success").setMimeType(ContentService.MimeType.TEXT);
      }
    }

    lock.releaseLock();
    if (!found) {
      return ContentService.createTextOutput("Error: Mobile Not Found").setMimeType(ContentService.MimeType.TEXT);
    }
  }

  // --- 5. ATTENDANCE & WINNER ACTIONS ---
  else if (action === "markEventAttendance") {
    var mobile = e.parameter.mobile;
    var eventName = e.parameter.event;
    var teamName = e.parameter.team || "";
    for (var i = 1; i < data.length; i++) {
      if ((data[i][2] || "").toString() === mobile && data[i][8] === "COMPLETED") {
        var existing = data[i][10] ? data[i][10].toString() : "";
        if (existing.indexOf(eventName + ": PRESENT") === -1) {
          var newValue = (existing === "" || existing === "ABSENT") ? eventName + ": PRESENT" : existing + " | " + eventName + ": PRESENT";
          sheet.getRange(i + 1, 11).setValue(newValue);
          if (teamName !== "") {
            var existingTeams = data[i][12] ? data[i][12].toString() : "";
            var teamEntry = eventName + ": " + teamName;
            if (existingTeams.indexOf(teamEntry) === -1) {
              var newTeamValue = (existingTeams === "" || existingTeams === "N/A") ? teamEntry : existingTeams + " | " + teamEntry;
              sheet.getRange(i + 1, 13).setValue(newTeamValue);
            }
          }
        }
        return ContentService.createTextOutput("Success").setMimeType(ContentService.MimeType.TEXT);
      }
    }
  }

  else if (action === "bulkMarkAttendanceWithTeam") {
    var mobileList = (e.parameter.mobiles || "").split(",");
    var eventName = e.parameter.event;
    var teamName = e.parameter.team || "";
    for (var i = 1; i < data.length; i++) {
      if (mobileList.indexOf((data[i][2] || "").toString()) !== -1) {
        var existingAtt = data[i][10] ? data[i][10].toString() : "";
        if (existingAtt.indexOf(eventName + ": PRESENT") === -1) {
          var newAtt = (existingAtt === "" || existingAtt === "ABSENT") ? eventName + ": PRESENT" : existingAtt + " | " + eventName + ": PRESENT";
          sheet.getRange(i + 1, 11).setValue(newAtt);
        }
        if (teamName !== "") {
          var existingTeams = data[i][12] ? data[i][12].toString() : "";
          var teamEntry = eventName + ": " + teamName;
          if (existingTeams.indexOf(teamEntry) === -1) {
            var newTeamValue = (existingTeams === "" || existingTeams === "N/A") ? teamEntry : existingTeams + " | " + teamEntry;
            sheet.getRange(i + 1, 13).setValue(newTeamValue);
          }
        }
      }
    }
    return ContentService.createTextOutput("Success").setMimeType(ContentService.MimeType.TEXT);
  }

  else if (action === "markWinner") {
    var mobile = e.parameter.mobile;
    var pos = e.parameter.position;
    var eventName = e.parameter.event;
    for (var i = 1; i < data.length; i++) {
      if ((data[i][2] || "").toString() === mobile && data[i][8] === "COMPLETED") {
        var existing = data[i][11] ? data[i][11].toString() : "";
        var prefix = (existing === "" || existing === "ABSENT") ? "" : " | ";
        var newValue = existing + prefix + eventName + ": " + pos;
        sheet.getRange(i + 1, 12).setValue(newValue);
        return ContentService.createTextOutput("Success: " + newValue).setMimeType(ContentService.MimeType.TEXT);
      }
    }
  }

  else if (action === "markTeamWinner") {
    var teamName = e.parameter.team;
    var pos = e.parameter.position;
    var eventName = e.parameter.event;
    var count = 0;
    var teamMatchStr = eventName + ": " + teamName;
    for (var i = 1; i < data.length; i++) {
      if (data[i][12] && data[i][12].toString().indexOf(teamMatchStr) !== -1) {
        var existingWins = data[i][11] ? data[i][11].toString() : "";
        if (existingWins.indexOf(eventName + ": " + pos) === -1) {
           var prefix = (existingWins === "" || existingWins === "ABSENT") ? "" : " | ";
           var newValue = existingWins + prefix + eventName + ": " + pos + " (" + teamName + ")";
           sheet.getRange(i + 1, 12).setValue(newValue);
           count++;
        }
      }
    }
    return ContentService.createTextOutput("Success: Marked " + count + " members.").setMimeType(ContentService.MimeType.TEXT);
  }

  else if (action === "bulkAttendance") {
    var eventName = e.parameter.event;
    var count = 0;
    for (var i = 1; i < data.length; i++) {
      if ((data[i][7] || "").toString().indexOf(eventName) !== -1 && data[i][8] === "COMPLETED") {
        var existing = data[i][10] ? data[i][10].toString() : "";
        if (existing.indexOf(eventName + ": PRESENT") === -1) {
          var newValue = (existing === "" || existing === "ABSENT") ? eventName + ": PRESENT" : existing + " | " + eventName + ": PRESENT";
          sheet.getRange(i + 1, 11).setValue(newValue);
          count++;
        }
      }
    }
    return ContentService.createTextOutput("Successfully marked " + count + " present.").setMimeType(ContentService.MimeType.TEXT);
  }

  else if (action === "getStats") {
    var stats = { total: data.length - 1, paid: 0, unpaid: 0, present: 0, winners: 0 };
    for (var i = 1; i < data.length; i++) {
      if (data[i][8] === "COMPLETED") stats.paid++; else stats.unpaid++;
      if (data[i][10] && data[i][10].toString().trim() !== "" && data[i][10] !== "ABSENT") {
        var attendances = data[i][10].toString().split("|");
        stats.present += attendances.length;
      }
      if (data[i][11] && data[i][11].toString().trim() !== "") {
        var wins = data[i][11].toString().split("|");
        stats.winners += wins.length;
      }
    }
    return ContentService.createTextOutput(JSON.stringify(stats)).setMimeType(ContentService.MimeType.JSON);
  }

  // --- 6. LIVE TV HUD DATA (Standardized Assets, Photos, Ticker) ---
  else if (action === "getLiveTVData") {
    var stats = { paid: 0, winners: 0 };
    var winnerDetails = [];
    var recentAttendees = [];

    for (var i = 1; i < data.length; i++) {
      var name = data[i][1];
      var college = data[i][4];
      var payment = data[i][8];
      var presence = data[i][10];
      var winnerField = data[i][11];

      if (payment === "COMPLETED") stats.paid++;

      if (presence && presence.toString().trim() !== "" && presence.toString().trim() !== "ABSENT") {
        recentAttendees.push(name + " (" + college + ")");
      }

      if (winnerField && winnerField.toString().trim() !== "") {
        stats.winners++;
        winnerDetails.push(name + " (" + college + ") | " + winnerField);
      }
    }

    var photos = [];
    var sponsors = [];
    var assetSheet = ss.getSheetByName("Assets");

    if (assetSheet) {
      var assetData = assetSheet.getDataRange().getValues();
      for (var j = 1; j < assetData.length; j++) {
        var type = assetData[j][0] ? assetData[j][0].toString().trim() : "";
        var rawUrl = assetData[j][1] ? assetData[j][1].toString().trim() : "";
        var tagOrEvent = assetData[j][2] ? assetData[j][2].toString().trim() : "";

        if (!rawUrl) continue;

        var finalUrl = rawUrl;
        if (rawUrl.indexOf("drive.google.com") > -1) {
          var fileId = "";
          if (rawUrl.indexOf("id=") > -1) {
            fileId = rawUrl.split("id=")[1].split("&")[0];
          } else if (rawUrl.indexOf("/d/") > -1) {
            fileId = rawUrl.split("/d/")[1].split("/")[0];
          }
          if (fileId) {
            finalUrl = "https://lh3.googleusercontent.com/d/" + fileId + "=s2000";
          }
        }

        var mediaTypes = ["PHOTO", "LIVE_MOMENT", "ACHIEVEMENT", "STUDENT_REEL", "SPONSOR_VIDEO", "MENTOR_SELFIE", "SONG_SELFIE"];
        if (mediaTypes.indexOf(type) !== -1) {
          photos.push({
            url: finalUrl,
            event: tagOrEvent,
            type: type
          });
        } else if (type === "SPONSOR" || type === "SPONSOR_LOGO") {
          sponsors.push(finalUrl);
        }
      }
    }

    return ContentService.createTextOutput(JSON.stringify({
      stats: stats,
      photos: photos,
      sponsors: sponsors,
      winnerDetails: winnerDetails,
      recentAttendees: recentAttendees
    })).setMimeType(ContentService.MimeType.JSON);
  }

  // --- 7. MASTER REGISTRATIONS DATA ---
  else if (action === "getMasterData") {
    var masterList = [];
    for (var i = 1; i < data.length; i++) {
      masterList.push({
        name: data[i][1] || "Unknown",
        mobile: data[i][2] || "",
        college: data[i][4] || "",
        dept: data[i][5] || "",
        sem: data[i][6] || "",
        events: data[i][7] ? data[i][7].toString() : "",
        payment: data[i][8] || "PENDING",
        attendance: data[i][10] || "",
        winner: data[i][11] || "",
        team: data[i][12] || ""
      });
    }
    return ContentService.createTextOutput(JSON.stringify(masterList)).setMimeType(ContentService.MimeType.JSON);
  }

  // --- 8. 🎵 SPOTIFY DJ & CROWD SONG VOTING ---
  else if (action === "voteSong") {
    var songSheet = ss.getSheetByName("SongPoll") || ss.insertSheet("SongPoll");
    var uri = e.parameter.songUri;
    var vName = e.parameter.voterName || "Guest";
    var vBranch = e.parameter.voterBranch || "";
    var vSem = e.parameter.voterSem || "";
    var newVoter = vName + (vBranch ? (" (" + vBranch + " " + vSem + ")") : "");

    var pollData = songSheet.getDataRange().getValues();
    for (var i = 1; i < pollData.length; i++) {
      if (pollData[i][2] == uri) {
        // Increment votes
        songSheet.getRange(i + 1, 4).setValue((Number(pollData[i][3]) || 0) + 1);

        // Update last 5 voters for this song (Col F)
        var currentList = pollData[i][5] ? pollData[i][5].toString().split(" | ") : [];
        currentList.unshift(newVoter);
        songSheet.getRange(i + 1, 6).setValue(currentList.slice(0, 5).join(" | "));

        // Update global last 5 voters (Cell G1)
        var globalCell = songSheet.getRange("G1").getValue();
        var globalList = globalCell ? globalCell.toString().split(" | ") : [];
        globalList.unshift(newVoter);
        songSheet.getRange("G1").setValue(globalList.slice(0, 5).join(" | "));

        // Fire signal in E1
        songSheet.getRange("E1").setValue(new Date().getTime());

        return ContentService.createTextOutput("Vote Recorded").setMimeType(ContentService.MimeType.TEXT);
      }
    }
    return ContentService.createTextOutput("Song Not Found").setMimeType(ContentService.MimeType.TEXT);
  }

  else if (action === "getTopSong") {
    var songSheet = ss.getSheetByName("SongPoll");
    if (!songSheet) return ContentService.createTextOutput(JSON.stringify({ votes: 0, uri: "none", name: "None" })).setMimeType(ContentService.MimeType.JSON);
    var pollData = songSheet.getDataRange().getValues();
    var topSong = { votes: 0, uri: "none", name: "None" };

    for (var i = 1; i < pollData.length; i++) {
      var v = Number(pollData[i][3]) || 0;
      if (v > topSong.votes) {
        var rawVoter = pollData[i][5] ? pollData[i][5].toString().split(" | ")[0] : "";
        var voterName = rawVoter;
        var voterBranch = "";
        var voterSem = "";
        if (rawVoter.indexOf("(") > -1) {
          voterName = rawVoter.split("(")[0].trim();
          var inside = rawVoter.match(/\(([^)]+)\)/);
          if (inside && inside[1]) {
            var parts = inside[1].trim().split(" ");
            voterBranch = parts[0] || "";
            voterSem = parts[1] || "";
          }
        }

        // Find matching student selfie from Assets sheet
        var selfieUrl = "";
        var assetSheet = ss.getSheetByName("Assets");
        if (assetSheet) {
          var assetData = assetSheet.getDataRange().getValues();
          for (var a = assetData.length - 1; a >= 1; a--) {
            var aType = assetData[a][0] ? assetData[a][0].toString().trim() : "";
            var aUrl = assetData[a][1] ? assetData[a][1].toString().trim() : "";
            var aTag = assetData[a][2] ? assetData[a][2].toString().trim() : "";
            if (aType === "SONG_SELFIE" || aTag.indexOf("[SONG_VOTE]") > -1) {
              if (voterName && voterName !== "Guest" && aTag.toLowerCase().indexOf(voterName.toLowerCase()) > -1) {
                selfieUrl = aUrl;
                break;
              } else if (!selfieUrl) {
                selfieUrl = aUrl;
              }
            }
          }
        }

        if (selfieUrl && selfieUrl.indexOf("drive.google.com") > -1) {
          var fId = "";
          if (selfieUrl.indexOf("id=") > -1) fId = selfieUrl.split("id=")[1].split("&")[0];
          else if (selfieUrl.indexOf("/d/") > -1) fId = selfieUrl.split("/d/")[1].split("/")[0];
          if (fId) selfieUrl = "https://lh3.googleusercontent.com/d/" + fId + "=s2000";
        }

        topSong = {
          name: pollData[i][0],
          artist: pollData[i][1],
          uri: pollData[i][2],
          votes: v,
          lastVoter: rawVoter,
          voterName: voterName,
          voterBranch: voterBranch,
          voterSem: voterSem,
          selfieUrl: selfieUrl,
          selfie: selfieUrl,
          selfieData: selfieUrl
        };
      }
    }
    return ContentService.createTextOutput(JSON.stringify(topSong)).setMimeType(ContentService.MimeType.JSON);
  }

  else if (action === "getAllSongs") {
    var songSheet = ss.getSheetByName("SongPoll");
    if (!songSheet) return ContentService.createTextOutput(JSON.stringify({ songs: [] })).setMimeType(ContentService.MimeType.JSON);
    var pollData = songSheet.getDataRange().getValues();
    var songList = [];
    var globalRecentVoter = songSheet.getRange("G1").getValue();

    for (var i = 1; i < pollData.length; i++) {
      songList.push({
        name: pollData[i][0],
        artist: pollData[i][1],
        uri: pollData[i][2],
        votes: pollData[i][3],
        lastVoter: pollData[i][5] || ""
      });
    }
    return ContentService.createTextOutput(JSON.stringify({
      songs: songList,
      recentVoter: globalRecentVoter
    })).setMimeType(ContentService.MimeType.JSON);
  }

  else if (action === "addSong") {
    var songSheet = ss.getSheetByName("SongPoll") || ss.insertSheet("SongPoll");
    var name = e.parameter.name || e.parameter.title;
    var artist = e.parameter.artist || "";
    var uri = e.parameter.uri || e.parameter.songUri || "";
    if (uri && uri.indexOf("open.spotify.com/track/") !== -1) {
      var trackId = uri.split("/track/")[1].split("?")[0];
      uri = "spotify:track:" + trackId;
    }
    if (name && uri) {
      var pollData = songSheet.getDataRange().getValues();
      for (var i = 1; i < pollData.length; i++) {
        if (pollData[i][2] === uri) {
          return ContentService.createTextOutput("Song Already Exists").setMimeType(ContentService.MimeType.TEXT);
        }
      }
      songSheet.appendRow([name, artist, uri, 0, "", ""]);
      SpreadsheetApp.flush();
      return ContentService.createTextOutput("Song Added Successfully").setMimeType(ContentService.MimeType.TEXT);
    }
    return ContentService.createTextOutput("Missing name or uri").setMimeType(ContentService.MimeType.TEXT);
  }

  else if (action === "resetVotes") {
    var songSheet = ss.getSheetByName("SongPoll");
    var uri = e.parameter.uri;
    if (songSheet) {
      var pollData = songSheet.getDataRange().getValues();
      for (var i = 1; i < pollData.length; i++) {
        if (pollData[i][2] == uri) {
          songSheet.getRange(i + 1, 4).setValue(0);
          songSheet.getRange("E1").setValue(new Date().getTime());
          return ContentService.createTextOutput("Reset Complete").setMimeType(ContentService.MimeType.TEXT);
        }
      }
    }
    return ContentService.createTextOutput("URI Not Found").setMimeType(ContentService.MimeType.TEXT);
  }

  else if (action === "setMusicSignal") {
    var songSheet = ss.getSheetByName("SongPoll") || ss.insertSheet("SongPoll");
    songSheet.getRange("E1").setValue(new Date().getTime());
    return ContentService.createTextOutput("Signal Sent").setMimeType(ContentService.MimeType.TEXT);
  }

  else if (action === "checkMusicSignal") {
    var songSheet = ss.getSheetByName("SongPoll");
    var signalTime = songSheet ? songSheet.getRange("E1").getValue() : 0;
    return ContentService.createTextOutput(JSON.stringify({ signalTime: signalTime })).setMimeType(ContentService.MimeType.JSON);
  }

  // --- 9. AUDIO PLAYBACK STATE ---
  else if (action === "setMusicState") {
    var state = e.parameter.state || "idle";
    var audioSheet = ss.getSheetByName("AudioStatus") || ss.insertSheet("AudioStatus");
    audioSheet.getRange("A1").setValue(state);
    audioSheet.getRange("B1").setValue(new Date().getTime());
    return ContentService.createTextOutput("State Updated").setMimeType(ContentService.MimeType.TEXT);
  }

  else if (action === "getMusicState") {
    var audioSheet = ss.getSheetByName("AudioStatus");
    if (!audioSheet) return ContentService.createTextOutput("idle").setMimeType(ContentService.MimeType.TEXT);
    return ContentService.createTextOutput(audioSheet.getRange("A1").getValue() || "idle").setMimeType(ContentService.MimeType.TEXT);
  }

  // --- 10. EVENT PROGRESS & STATUS BOARD ---
  else if (action === "getEventStatus") {
    var eventName = e.parameter.event;
    var statusSheet = ss.getSheetByName("EventStatus") || ss.insertSheet("EventStatus");
    if (statusSheet.getLastRow() === 0) {
      statusSheet.appendRow(["Event Name", "Entry Started", "Event Started", "Event Completed"]);
    }
    var statusData = statusSheet.getDataRange().getValues();
    var result = { entry: false, started: false, completed: false };

    for (var i = 1; i < statusData.length; i++) {
      if (statusData[i][0] === eventName) {
        result = {
          entry: statusData[i][1] === true,
          started: statusData[i][2] === true,
          completed: statusData[i][3] === true
        };
        break;
      }
    }
    return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
  }

  else if (action === "updateEventStep") {
    var eventName = e.parameter.event;
    var step = e.parameter.step;
    var val = (e.parameter.value === "true");
    var statusSheet = ss.getSheetByName("EventStatus") || ss.insertSheet("EventStatus");
    var statusData = statusSheet.getDataRange().getValues();
    var col = (step === "entry") ? 2 : (step === "start") ? 3 : 4;
    var found = false;

    for (var i = 1; i < statusData.length; i++) {
      if (statusData[i][0] === eventName) {
        statusSheet.getRange(i + 1, col).setValue(val);
        found = true;
        break;
      }
    }
    if (!found) {
      var newRow = [eventName, false, false, false];
      newRow[col - 1] = val;
      statusSheet.appendRow(newRow);
    }
    return ContentService.createTextOutput("Success").setMimeType(ContentService.MimeType.TEXT);
  }

  else if (action === "getEventStatusBoard") {
    var statusSheet = ss.getSheetByName("EventStatus") || ss.insertSheet("EventStatus");
    if (statusSheet.getLastRow() === 0) {
      statusSheet.appendRow(["Event Name", "Entry Started", "Event Started", "Event Completed"]);
      return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);
    }

    var statusData = statusSheet.getDataRange().getValues();
    var masterData = ss.getSheets()[0].getDataRange().getValues();
    var events = [];

    for (var i = 1; i < statusData.length; i++) {
      var eventName = statusData[i][0];
      var isEntry = statusData[i][1] === true;
      var isStarted = statusData[i][2] === true;
      var participantsForThisEvent = [];

      if (isEntry || isStarted) {
        for (var j = 1; j < masterData.length; j++) {
          var attendanceStr = masterData[j][10] ? masterData[j][10].toString() : "";
          if (attendanceStr.indexOf(eventName + ": PRESENT") !== -1) {
            participantsForThisEvent.push(masterData[j][1] + " (" + masterData[j][4] + ")");
          }
        }
      }

      events.push({
        name: eventName,
        entry: isEntry,
        started: isStarted,
        completed: statusData[i][3] === true,
        attendees: participantsForThisEvent
      });
    }
    return ContentService.createTextOutput(JSON.stringify(events)).setMimeType(ContentService.MimeType.JSON);
  }

  // --- 11. 🛰️ LIVE STAGE CONTROL REMOTE SECTIONS SYNC ---
  else if (action === "setStageSections") {
    var configStr = e.parameter.config || "{}";
    var stageSheet = ss.getSheetByName("StageConfig") || ss.insertSheet("StageConfig");
    stageSheet.getRange("A1").setValue(configStr);
    stageSheet.getRange("B1").setValue(new Date().getTime());
    return ContentService.createTextOutput(JSON.stringify({ status: "success", timestamp: new Date().getTime() })).setMimeType(ContentService.MimeType.JSON);
  }

  else if (action === "getStageSections") {
    var stageSheet = ss.getSheetByName("StageConfig");
    if (!stageSheet) {
      return ContentService.createTextOutput(JSON.stringify({ config: null })).setMimeType(ContentService.MimeType.JSON);
    }
    var configStr = stageSheet.getRange("A1").getValue();
    var ts = stageSheet.getRange("B1").getValue() || 0;
    var parsed = null;
    try { parsed = JSON.parse(configStr); } catch (err) {}
    return ContentService.createTextOutput(JSON.stringify({ config: parsed, timestamp: ts })).setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService.createTextOutput("TECHNOVA 3.0 API LIVE").setMimeType(ContentService.MimeType.TEXT);
}

// ----------------------------------------------------------------------------
// 4. HELPER FUNCTIONS
// ----------------------------------------------------------------------------
function updateEventStatusToCompleted(ss, eventName) {
  var statusSheet = ss.getSheetByName("EventStatus") || ss.insertSheet("EventStatus");
  var data = statusSheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === eventName) {
      statusSheet.getRange(i + 1, 4).setValue(true);
      return;
    }
  }
  statusSheet.appendRow([eventName, false, false, true]);
}

function triggerPermissions() {
  var folder = DriveApp.getFolderById(MASTER_FOLDER_ID);
  Logger.log("Master Folder verified: " + folder.getName());
}


// ----------------------------------------------------------------------------
// ONE-CLICK BATCH POPULATOR: Run this function directly in Apps Script Editor!
// ----------------------------------------------------------------------------
function populateTrendingSongs50() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("SongPoll") || ss.insertSheet("SongPoll");
  var existingData = sheet.getDataRange().getValues();
  var existingUris = {};
  for (var i = 1; i < existingData.length; i++) {
    if (existingData[i][2]) {
      existingUris[existingData[i][2].toString().trim()] = true;
    }
  }

  var newSongs = [
    ["Illuminati", "Sushin Shyam, Dabzee", "spotify:track:1kFNFsAZ4iZy4vjBEtT12I", 0],
    ["Jaada", "Sushin Shyam", "spotify:track:3b38fvc4ky0er6WEBruHMf", 0],
    ["Armadham", "Sushin Shyam, Pranavam Sasi", "spotify:track:18afrwnlrByAjhi3Ve0Ehn", 0],
    ["Scene Mone", "Vishnu Vijay", "spotify:track:0OvNPwqO7vtruEZx88qUy3", 0],
    ["Welcome to Hyderabad", "Vishnu Vijay", "spotify:track:48Vv4jxkXzJRZ9DNgPV7xv", 0],
    ["Pala Pally Thirupally", "Jakes Bejoy", "spotify:track:22bYBTbMlfs95PWLLdrCRv", 0],
    ["Mathaappoo", "Vishnu Vijay", "spotify:track:4S6fWZgeIaZdNgAscxC3WN", 0],
    ["Ole Melody", "Haricharan, Benny Dayal", "spotify:track:4wMpv5KCDYSCQ0rWwKON0E", 0],
    ["Angu Vaana Konilu", "Dhibu Ninan Thomas", "spotify:track:0xpeiTGSEchBhqrjDuIcSS", 0],
    ["Manavalan Thug", "Dabzee, SA", "spotify:track:0MHiYjjcHNYM9KURa6NveF", 0],
    ["Karthaave", "Sushin Shyam", "spotify:track:5aagBt06tk4l8RN3wFSNLL", 0],
    ["Hukum", "Anirudh Ravichander", "spotify:track:1VhFZ2cCflcwp74w5Vzv7y", 0],
    ["Badass", "Anirudh Ravichander", "spotify:track:18zQ8Buw6fuhoZFVHJ9D5n", 0],
    ["Naa Ready", "Anirudh Ravichander, Vijay", "spotify:track:1LFZ8BPO0iW8oGk0Lcd5NV", 0],
    ["Kaavaalaa", "Anirudh Ravichander, Shilpa Rao", "spotify:track:3M9G4jJAgDLB9ycinua8Wo", 0],
    ["Arabic Kuthu", "Anirudh Ravichander, Jonita Gandhi", "spotify:track:6yvxu91deFKt3X1QoV6qMv", 0],
    ["Katchi Sera", "Sai Abhyankkar", "spotify:track:1zzejMGRYKP5XOa3FmzXfa", 0],
    ["Aasa Kooda", "Sai Abhyankkar", "spotify:track:0MTdYgTZ25sLCO6kVnDoje", 0],
    ["Whistle Podu", "Yuvan Shankar Raja, Vijay", "spotify:track:3mWkJmVJdkcre98mKUKeVD", 0],
    ["Spark", "Yuvan Shankar Raja", "spotify:track:5w25DMMte9qAJ0J9g6Q25Q", 0],
    ["Matta", "Yuvan Shankar Raja", "spotify:track:4qd9iBgu7G9yCdbDtHfaWK", 0],
    ["Vaathi Coming", "Anirudh Ravichander", "spotify:track:4dJrjWtAhEkW7VdPYSL1Ip", 0],
    ["Jalabulanjangu", "Anirudh Ravichander", "spotify:track:4HdzYTQiouB9BVYX7JOrhh", 0],
    ["Ranjithame", "Thaman S, Vijay", "spotify:track:1LbBOhicFmu7ktJqIHCELt", 0],
    ["Tauba Tauba", "Karan Aujla", "spotify:track:1WaqQIJ0iENGWZ1QmYvYNK", 0],
    ["Aaj Ki Raat", "Sachin-Jigar, Madhubanti Bagchi", "spotify:track:5AnWrUzsrFgBvhn6dUElnr", 0],
    ["Aayi Nai", "Sachin-Jigar, Pawan Singh", "spotify:track:2TnmSSPkcPdHYYw2Lu84C1", 0],
    ["Khoobsurat", "Vishal Mishra, Sachin-Jigar", "spotify:track:1o8YPl0hyGbpRcHplXNvsm", 0],
    ["Chaleya", "Anirudh Ravichander, Arijit Singh", "spotify:track:4nc6XiUze2Yh7wFueGOPv7", 0],
    ["Not Ramaiya Vastavaiya", "Anirudh Ravichander", "spotify:track:0bq1DsWLC4glKh9etnmalg", 0],
    ["Jawan Title Track", "Anirudh Ravichander", "spotify:track:5ja7KEX82BcQ53oU0KuVpH", 0],
    ["Arjan Vailly", "Bhupinder Babbal", "spotify:track:1YKPRycM3GzKbZUYDgLrmn", 0],
    ["Kesariya", "Pritam, Arijit Singh", "spotify:track:6VBhH7CyP56BXjp8VsDFPZ", 0],
    ["Apna Bana Le", "Sachin-Jigar, Arijit Singh", "spotify:track:5bQ6oDLqvw8tywmnSmwEyL", 0],
    ["Jhoome Jo Pathaan", "Vishal-Shekhar, Arijit Singh", "spotify:track:6FAYpZ4jve8vpvTwUvjK6H", 0],
    ["Ghungroo", "Vishal-Shekhar, Arijit Singh", "spotify:track:1Ef0TmgS1QrVO6tKHrMMmH", 0],
    ["Espresso", "Sabrina Carpenter", "spotify:track:2HRqTpkrJO5ggZyyK6NPWz", 0],
    ["Please Please Please", "Sabrina Carpenter", "spotify:track:5N3hjp1WNayUPZrA8kJmJP", 0],
    ["Not Like Us", "Kendrick Lamar", "spotify:track:6AI3ezQ4o3HUoP6Dhudph3", 0],
    ["Greedy", "Tate McRae", "spotify:track:3rUGC1vUpkDG9CZFHMur1t", 0],
    ["Beautiful Things", "Benson Boone", "spotify:track:6tNQ70jh4OwmPGpYy6R2o9", 0],
    ["Fortnight", "Taylor Swift, Post Malone", "spotify:track:6dODwocEuGzHAavXqTbwHv", 0],
    ["Cruel Summer", "Taylor Swift", "spotify:track:1BxfuPKGuaTgP7aM0Bbdwr", 0],
    ["As It Was", "Harry Styles", "spotify:track:4LRPiXqCikLlN15c3yImP7", 0],
    ["Levitating", "Dua Lipa", "spotify:track:39LLxExYz6ewLAcYrzQQyP", 0],
    ["Starboy", "The Weeknd, Daft Punk", "spotify:track:7MXVkk9YMctZqd1Srtv4MB", 0],
    ["Flowers", "Miley Cyrus", "spotify:track:0yLdNVWF3Srea0uzk55zFn", 0],
    ["Kuthanthram", "Sushin Shyam, Vedan", "spotify:track:11BKSlBxpkxrHvPi8uxXzV", 0],
    ["Kudukku", "Shaan Rahman, Vineeth Sreenivasan", "spotify:track:1BSq1FKj2mJx9csa1Rf9TV", 0],
    ["Shape of You", "Ed Sheeran", "spotify:track:7qiZfU4dY1lWllzX7mPBI3", 0]
  ];

  var rowsToAdd = [];
  for (var j = 0; j < newSongs.length; j++) {
    if (!existingUris[newSongs[j][2]]) {
      rowsToAdd.push(newSongs[j]);
    }
  }

  if (rowsToAdd.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAdd.length, 4).setValues(rowsToAdd);
    SpreadsheetApp.flush();
    Logger.log("Successfully added " + rowsToAdd.length + " new trending tracks to SongPoll!");
    return "Added " + rowsToAdd.length + " songs.";
  } else {
    Logger.log("All 50 tracks already exist in SongPoll.");
    return "All 50 tracks already present.";
  }
}
