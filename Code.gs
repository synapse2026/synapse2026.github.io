/**
 * ============================================================================
 * TECHNOVA 3.0 / SYNAPSE: COMPLETE ALL-IN-ONE BACKEND SCRIPT (Code.gs)
 * 
 * Features Included:
 *  1. Multi-Folder Google Drive Router (Song Selfies, Mentor Cam, Live Snaps, Winners)
 *  2. Live TV HUD Data Feeds (Photo stream, Paid counts, Winners count, Attendee ticker)
 *  3. Spotify DJ & Crowd Voting System (getAllSongs, getTopSong, voteSong, resetVotes)
 *  4. Music State & Signal Real-Time Sync (setMusicState, checkMusicSignal)
 *  5. Event Status Board & Master Registrations
 * ============================================================================
 */

// ----------------------------------------------------------------------------
// 1. GOOGLE DRIVE FOLDER CONFIGURATION
// ----------------------------------------------------------------------------
// Paste your specific Google Drive Folder IDs below, OR leave them as "" 
// to let the script automatically create and manage them in your Google Drive!
const FOLDERS = {
  SONG_SELFIE:    "", // 🎵 Folder for Student Song Voter Selfies
  MENTOR_SELFIE:  "", // 📸 Folder for Mentor / Teacher Selfies
  LIVE_MOMENT:    "", // ⚡ Folder for Stage & Live Event Moments
  WINNER_PHOTO:   "", // 🏆 Folder for Winner Photos & Certificates
  GENERAL_ASSET:  ""  // 🎨 Folder for Sponsor Logos, Videos & General Assets
};

/**
 * Resolves destination folder for a given category.
 * If no folder ID is provided or lookup fails, auto-creates/locates a subfolder
 * inside a master "TECHNOVA_3.0_MEDIA" folder in your Google Drive.
 */
function getTargetFolder(category) {
  const folderId = FOLDERS[category];
  if (folderId && folderId.trim().length > 10 && !folderId.startsWith("PASTE_")) {
    try {
      return DriveApp.getFolderById(folderId.trim());
    } catch (err) {
      Logger.log("Folder lookup failed for ID " + folderId + ": " + err.message);
    }
  }

  // Auto-creation under master "TECHNOVA_3.0_MEDIA" folder
  let masterFolder;
  const masterItr = DriveApp.getFoldersByName("TECHNOVA_3.0_MEDIA");
  if (masterItr.hasNext()) {
    masterFolder = masterItr.next();
  } else {
    masterFolder = DriveApp.createFolder("TECHNOVA_3.0_MEDIA");
  }

  const categoryFolderName = "Technova_" + category;
  const subItr = masterFolder.getFoldersByName(categoryFolderName);
  if (subItr.hasNext()) {
    return subItr.next();
  }
  return masterFolder.createFolder(categoryFolderName);
}

/**
 * Saves base64 image data to Google Drive, sets public view permissions,
 * and returns direct high-resolution URLs compatible with the Live TV HUD.
 */
function saveBase64ToDrive(base64Data, fileName, mimeType, folder) {
  if (!base64Data) throw new Error("Empty image payload");
  
  // Strip data URL prefixes if present
  const cleanBase64 = base64Data.replace(/^data:image\/[a-zA-Z0-9_-]+;base64,/, '').trim();
  const decoded = Utilities.base64Decode(cleanBase64);
  const blob = Utilities.newBlob(decoded, mimeType || "image/jpeg", fileName || ("img_" + Date.now() + ".jpg"));
  
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  
  const directUrl = "https://lh3.googleusercontent.com/d/" + file.getId() + "=s2000";
  return { id: file.getId(), url: directUrl, viewUrl: file.getUrl() };
}

// ----------------------------------------------------------------------------
// 2. HTTP POST HANDLER (Uploads, Selfies, Registrations)
// ----------------------------------------------------------------------------
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return responseJson({ status: "error", message: "No post data received" });
    }

    const data = JSON.parse(e.postData.contents);
    const action = data.action;
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // --- A. 🎵 SONG VOTER SELFIE (Dedicated category) ---
    const isSongVoteSelfie = (action === "uploadAsset" && data.type === "SONG_SELFIE") ||
                             (data.tag && data.tag.includes("[SONG_VOTE]")) ||
                             (data.name && data.name.includes("[SONG_VOTE]"));

    if (isSongVoteSelfie) {
      const folder = getTargetFolder("SONG_SELFIE");
      const imgPayload = data.fileData || data.img;
      const fName = data.fileName || ("song_selfie_" + Date.now() + ".jpg");
      const fileInfo = saveBase64ToDrive(imgPayload, fName, "image/jpeg", folder);

      const photoSheet = ss.getSheetByName("Photos") || ss.insertSheet("Photos");
      const tag = data.tag || data.name || "[SONG_VOTE] Student DJ";
      photoSheet.appendRow([new Date(), fileInfo.url, tag, "SONG_SELFIE", folder.getName()]);

      return responseJson({ status: "success", type: "SONG_SELFIE", url: fileInfo.url, folder: folder.getName() });
    }

    // --- B. 📸 MENTOR SELFIE (Standard Mentor Cam) ---
    if (action === "mentorSelfie") {
      const folder = getTargetFolder("MENTOR_SELFIE");
      const fName = "mentor_" + Date.now() + ".jpg";
      const fileInfo = saveBase64ToDrive(data.img, fName, "image/jpeg", folder);

      const photoSheet = ss.getSheetByName("Photos") || ss.insertSheet("Photos");
      const metaStr = (data.name || "Mentor") + " | " + (data.dept || "Faculty") + " | " + (data.sem || "Technova");
      photoSheet.appendRow([new Date(), fileInfo.url, metaStr, "MENTOR_SELFIE", folder.getName()]);

      return responseJson({ status: "success", type: "MENTOR_SELFIE", url: fileInfo.url, folder: folder.getName() });
    }

    // --- C. ⚡ LIVE EVENT MOMENTS & GENERAL ASSETS ---
    if (action === "uploadAsset") {
      const isLiveMoment = (data.type === "LIVE_MOMENT");
      const category = isLiveMoment ? "LIVE_MOMENT" : "GENERAL_ASSET";
      const folder = getTargetFolder(category);
      const fName = data.fileName || ("asset_" + Date.now() + ".jpg");
      const fileInfo = saveBase64ToDrive(data.fileData, fName, "image/jpeg", folder);

      const photoSheet = ss.getSheetByName("Photos") || ss.insertSheet("Photos");
      photoSheet.appendRow([new Date(), fileInfo.url, data.tag || "Live Event Moment", data.type || "LIVE_MOMENT", folder.getName()]);

      return responseJson({ status: "success", type: data.type || "LIVE_MOMENT", url: fileInfo.url, folder: folder.getName() });
    }

    // --- D. 🏆 WINNER PHOTO UPLOAD ---
    if (action === "uploadWinnerPhoto") {
      const folder = getTargetFolder("WINNER_PHOTO");
      const fName = "winner_" + Date.now() + ".jpg";
      const fileInfo = saveBase64ToDrive(data.image, fName, "image/jpeg", folder);

      const photoSheet = ss.getSheetByName("Photos") || ss.insertSheet("Photos");
      const tag = (data.event || "Event") + " - " + (data.position || "Winner");
      photoSheet.appendRow([new Date(), fileInfo.url, tag, "WINNER_PHOTO", folder.getName()]);

      return responseJson({ status: "success", type: "WINNER_PHOTO", url: fileInfo.url, folder: folder.getName() });
    }

    // --- E. 📝 USER REGISTRATION ---
    if (action === "register") {
      let regSheet = ss.getSheetByName("Registrations") || ss.getSheetByName("Master") || ss.insertSheet("Registrations");
      regSheet.appendRow([
        new Date(),
        data.name || "",
        data.mobile || "",
        data.college || "",
        data.dept || "",
        data.sem || "",
        data.events || "",
        data.payment || "PENDING",
        data.attendance || "",
        data.winner || "",
        data.team || ""
      ]);
      return responseJson({ status: "success", message: "Registered successfully" });
    }

    return responseJson({ status: "error", message: "Unknown action: " + action });
  } catch (err) {
    Logger.log("doPost Error: " + err.toString());
    return responseJson({ status: "error", error: err.toString() });
  }
}

// ----------------------------------------------------------------------------
// 3. HTTP GET HANDLER (Live TV HUD, Spotify DJ, Voting, Event Board)
// ----------------------------------------------------------------------------
function doGet(e) {
  try {
    const p = (e && e.parameter) ? e.parameter : {};
    const action = p.action || "getLiveTVData";
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const props = PropertiesService.getScriptProperties();

    // ==========================================
    // 🎵 SPOTIFY DJ & CROWD VOTING SYSTEM
    // ==========================================

    // 1. Get All Songs with Vote Counts
    if (action === "getAllSongs") {
      const songSheet = ss.getSheetByName("Songs");
      let songs = [];
      if (songSheet) {
        const rows = songSheet.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
          const r = rows[i];
          if (r[0]) {
            songs.push({
              name: String(r[0] || ""),
              artist: String(r[1] || ""),
              uri: String(r[2] || ""),
              votes: Number(r[3] || 0),
              lastVoter: String(r[4] || "")
            });
          }
        }
      }
      return responseJson({ songs: songs });
    }

    // 2. Cast a Vote for a Song
    if (action === "voteSong") {
      const songUri = p.songUri;
      const voterName = p.voterName || "Student DJ";
      const voterBranch = p.voterBranch || "";
      const voterSem = p.voterSem || "";
      const voterTag = voterName + (voterBranch ? ` (${voterBranch} ${voterSem})` : '');

      const songSheet = ss.getSheetByName("Songs");
      if (songSheet && songUri) {
        const data = songSheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
          if (String(data[i][2]).trim() === String(songUri).trim()) {
            const currentVotes = Number(data[i][3] || 0);
            songSheet.getRange(i + 1, 4).setValue(currentVotes + 1);

            // Append voter to history
            const existingVoters = String(data[i][4] || '');
            const updatedVoters = existingVoters ? (existingVoters + " | " + voterTag) : voterTag;
            songSheet.getRange(i + 1, 5).setValue(updatedVoters);
            break;
          }
        }
      }
      // Signal live stage to refresh votes
      props.setProperty("musicSignal", Date.now().toString());
      return ContentService.createTextOutput("Vote Recorded").setMimeType(ContentService.MimeType.TEXT);
    }

    // 3. Get Top Voted Song
    if (action === "getTopSong") {
      const songSheet = ss.getSheetByName("Songs");
      let topSong = { votes: 0, uri: "none", name: "None", artist: "", voter: "" };
      if (songSheet) {
        const rows = songSheet.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
          const r = rows[i];
          const votes = Number(r[3] || 0);
          if (votes > topSong.votes) {
            topSong = {
              name: String(r[0] || ""),
              artist: String(r[1] || ""),
              uri: String(r[2] || ""),
              votes: votes,
              voter: String(r[4] || "")
            };
          }
        }
      }
      return responseJson(topSong);
    }

    // 4. Reset Votes for a Played Song
    if (action === "resetVotes") {
      const songUri = p.uri;
      const songSheet = ss.getSheetByName("Songs");
      if (songSheet && songUri) {
        const data = songSheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
          if (String(data[i][2]).trim() === String(songUri).trim()) {
            songSheet.getRange(i + 1, 4).setValue(0);
            songSheet.getRange(i + 1, 5).setValue("");
            break;
          }
        }
      }
      props.setProperty("musicSignal", Date.now().toString());
      return responseJson({ status: "reset", uri: songUri });
    }

    // 5. Real-Time Music Signal Trigger
    if (action === "setMusicSignal") {
      props.setProperty("musicSignal", Date.now().toString());
      return responseJson({ status: "signal_set", time: Date.now() });
    }

    // 6. Check Music Signal
    if (action === "checkMusicSignal") {
      const sig = props.getProperty("musicSignal") || "0";
      return responseJson({ signalTime: Number(sig) });
    }

    // 7. Get / Set Music Playback State
    if (action === "getMusicState") {
      const state = props.getProperty("musicState") || "idle";
      return ContentService.createTextOutput(state).setMimeType(ContentService.MimeType.TEXT);
    }
    if (action === "setMusicState") {
      const state = p.state || "idle";
      props.setProperty("musicState", state);
      return responseJson({ status: "updated", state: state });
    }

    // ==========================================
    // 📺 LIVE TV HUD & STATS FEED
    // ==========================================
    if (action === "getLiveTVData") {
      const photoSheet = ss.getSheetByName("Photos");
      let photos = [];
      if (photoSheet) {
        const rows = photoSheet.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
          const r = rows[i];
          if (r[1]) {
            photos.push({
              url: String(r[1]),
              event: String(r[2] || "Technova 3.0"),
              type: String(r[3] || "PHOTO")
            });
          }
        }
      }

      let regSheet = ss.getSheetByName("Registrations") || ss.getSheetByName("Master");
      let paidCount = 0, winCount = 0, recent = [];
      if (regSheet) {
        const regRows = regSheet.getDataRange().getValues();
        for (let j = 1; j < regRows.length; j++) {
          const row = regRows[j];
          const payStatus = String(row[7] || "").toUpperCase();
          if (payStatus === "PAID" || payStatus === "SUCCESS") {
            paidCount++;
          }
          if (row[9]) winCount++;
          if (j >= regRows.length - 10 && row[1]) {
            recent.push({
              name: String(row[1]),
              dept: String(row[4] || ""),
              sem: String(row[5] || "")
            });
          }
        }
      }

      return responseJson({
        stats: { paid: paidCount, winners: winCount },
        photos: photos,
        recentAttendees: recent
      });
    }

    // ==========================================
    // 📋 EVENT STATUS BOARD
    // ==========================================
    if (action === "getEventStatusBoard") {
      let eventSheet = ss.getSheetByName("Events") || ss.getSheetByName("EventStatus");
      let events = [];
      if (eventSheet) {
        const rows = eventSheet.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
          const r = rows[i];
          if (r[0]) {
            events.push({
              name: String(r[0]),
              entry: Boolean(r[1]),
              started: Boolean(r[2]),
              completed: Boolean(r[3]),
              attendees: []
            });
          }
        }
      }
      return responseJson(events);
    }

    // ==========================================
    // 📝 MASTER REGISTRATIONS ROSTER
    // ==========================================
    if (action === "getMasterData") {
      let regSheet = ss.getSheetByName("Registrations") || ss.getSheetByName("Master");
      if (!regSheet) return responseJson([]);
      const data = regSheet.getDataRange().getValues();
      let result = [];
      for (let k = 1; k < data.length; k++) {
        const r = data[k];
        result.push({
          name: r[1],
          mobile: r[2],
          college: r[3],
          dept: r[4],
          sem: r[5],
          events: r[6],
          payment: r[7],
          attendance: r[8],
          winner: r[9],
          team: r[10]
        });
      }
      return responseJson(result);
    }

    return responseJson({ status: "active", message: "TECHNOVA 3.0 API LIVE" });
  } catch (err) {
    Logger.log("doGet Error: " + err.toString());
    return responseJson({ status: "error", error: err.toString() });
  }
}

/**
 * Helper to return standard JSON HTTP response
 */
function responseJson(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
