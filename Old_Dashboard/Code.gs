function getSetupData() {
  var companyName = "";
  var logoUrl = "";
  var rawLogoUrl = "";
  var navbarColor = "#1A7499";
  var sidebarColor = "#1A7499";
  var themeColor = "#1A7499";
  var textColor = "#ffffff";
  var buttonColor = "#1A7499";
  var hyperlinkUrlColor = "";
  var menuBtnColor = "#527BB1"; // Default menu btn color
  var showExpiryDate = true;
  var showCompanyTag = true;
  
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var setupSheet = ss.getSheetByName("SetUP") || ss.getSheetByName("Setup") || ss.getSheetByName("SETUP");
    if (setupSheet) {
      var data = setupSheet.getRange("A1:B35").getValues();
      
      // Map colors and values from the sheet rows using a lookup map
      var setupMap = {};
      for (var i = 0; i < data.length; i++) {
        var key = String(data[i][0]).trim().toLowerCase();
        var val = String(data[i][1]).trim();
        if (key && val) {
          setupMap[key] = val;
        }
      }
      
      // Fetch Company Name dynamically from map or cell B1
      if (setupMap["company name"]) {
        companyName = setupMap["company name"];
      } else if (data[0] && data[0][1]) {
        companyName = String(data[0][1]).trim();
      }

      // Fetch Logo URL dynamically from map or cell B2
      var rawUrl = setupMap["logo url"] || (data[1] ? String(data[1][1]).trim() : "");
      if (rawUrl) {
        rawLogoUrl = rawUrl;
        var fileId = extractFileId(rawUrl);
        if (fileId) {
          logoUrl = "https://drive.google.com/thumbnail?id=" + fileId + "&sz=200";
        } else {
          logoUrl = rawUrl;
        }
      }
      
      if (setupMap["navbar color"]) navbarColor = setupMap["navbar color"];
      if (setupMap["sidebar color"]) sidebarColor = setupMap["sidebar color"];
      if (setupMap["theme color"]) themeColor = setupMap["theme color"];
      if (setupMap["text color"] || setupMap["text colour"]) textColor = setupMap["text color"] || setupMap["text colour"];
      if (setupMap["button color"] || setupMap["button colour"]) buttonColor = setupMap["button color"] || setupMap["button colour"];
      if (setupMap["hyperlink color"]) {
        hyperlinkUrlColor = setupMap["hyperlink color"];
      } else {
        hyperlinkUrlColor = themeColor;
      }
      if (setupMap["menu button color"] || setupMap["menu button colour"]) menuBtnColor = setupMap["menu button color"] || setupMap["menu button colour"];

      // Expiry Date visibility
      var expiryVal = setupMap["show expiry date"] || setupMap["expiry date"] || (data[26] ? String(data[26][1]).trim() : "");
      if (expiryVal) {
        var cleanExpiry = String(expiryVal).trim().toLowerCase();
        if (cleanExpiry === "hide" || cleanExpiry === "false" || cleanExpiry === "no" || cleanExpiry === "0") {
          showExpiryDate = false;
        } else {
          showExpiryDate = true;
        }
      }

      // Company Tag visibility
      var tagVal = setupMap["show company tag"] || setupMap["company tag"] || setupMap["powered by tag"] || (data[27] ? String(data[27][1]).trim() : "");
      if (tagVal) {
        var cleanTag = String(tagVal).trim().toLowerCase();
        if (cleanTag === "hide" || cleanTag === "false" || cleanTag === "no" || cleanTag === "0") {
          showCompanyTag = false;
        } else {
          showCompanyTag = true;
        }
      }
    }
  } catch (e) {
    // Ignore errors if active spreadsheet is unavailable
  }

  // Fallback to themeColor if hyperlinkUrlColor is empty
  if (!hyperlinkUrlColor) {
    hyperlinkUrlColor = themeColor;
  }
  
  return { 
    companyName: companyName, 
    logoUrl: logoUrl,
    rawLogoUrl: rawLogoUrl,
    navbarColor: navbarColor,
    sidebarColor: sidebarColor,
    themeColor: themeColor,
    textColor: textColor,
    buttonColor: buttonColor,
    hyperlinkUrlColor: hyperlinkUrlColor,
    menuBtnColor: menuBtnColor,
    showExpiryDate: showExpiryDate,
    showCompanyTag: showCompanyTag
  };
}

function saveSiteSetup(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var setupSheet = ss.getSheetByName("SetUP") || ss.getSheetByName("Setup") || ss.getSheetByName("SETUP");
    if (!setupSheet) {
      return { success: false, message: "SetUP sheet not found." };
    }
    
    // Update company name and logo URL
    setupSheet.getRange("A1").setValue("Company Name");
    setupSheet.getRange("B1").setValue(payload.companyName || "");
    
    if (payload.fileData && payload.fileData.content) {
      // Create file in the same folder as profile pictures (B4)
      var folderId = setupSheet.getRange("B4").getValue();
      if (!folderId) {
        return { success: false, message: "Profile Folder ID not set in B4." };
      }
      var folder = DriveApp.getFolderById(folderId);
      
      var blob = Utilities.newBlob(Utilities.base64Decode(payload.fileData.content), payload.fileData.mimeType, "logo_" + new Date().getTime() + "_" + payload.fileData.name);
      var file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      payload.logoUrl = file.getUrl();
    }
    
    setupSheet.getRange("A2").setValue("Logo URL");
    setupSheet.getRange("B2").setValue(payload.logoUrl || "");
    
    // Update colors (A20:B26)
    setupSheet.getRange("A20:B20").setValues([["Navbar color", payload.navbarColor]]);
    setupSheet.getRange("A21:B21").setValues([["Sidebar color", payload.sidebarColor]]);
    setupSheet.getRange("A22:B22").setValues([["Theme Color", payload.themeColor]]);
    setupSheet.getRange("A23:B23").setValues([["Text Colour", payload.textColor]]);
    setupSheet.getRange("A24:B24").setValues([["Button Colour", payload.buttonColor]]);
    setupSheet.getRange("A25:B25").setValues([["Hyperlink Color", payload.hyperlinkUrlColor]]);
    setupSheet.getRange("A26:B26").setValues([["Menu Button color", payload.menuBtnColor]]);
    
    // Update Visibility switches (A27:B28)
    var expiryStr = (payload.showExpiryDate === true || payload.showExpiryDate === "Show" || payload.showExpiryDate === "true") ? "Show" : "Hide";
    var tagStr = (payload.showCompanyTag === true || payload.showCompanyTag === "Show" || payload.showCompanyTag === "true") ? "Show" : "Hide";
    setupSheet.getRange("A27:B27").setValues([["Show Expiry Date", expiryStr]]);
    setupSheet.getRange("A28:B28").setValues([["Show Company Tag", tagStr]]);
    
    return { success: true, message: "Site setup saved successfully!" };
  } catch (e) {
    return { success: false, message: "Error saving setup: " + e.toString() };
  }
}

function doGet(request) {
  try {
    createCelebrationTrigger();
  } catch (e) {
    Logger.log("Failed to create trigger: " + e.toString());
  }
  
  var page = (request && request.parameter && request.parameter.page) ? String(request.parameter.page).toLowerCase() : '';
  var path = (request && request.pathInfo) ? String(request.pathInfo).toLowerCase() : '';
  
  var targetFile = 'main';
  if (page === 'chat' || page === 'internalchat' || path === 'chat' || path === 'internalchat') {
    targetFile = 'internalChat';
  }
  
  var template = HtmlService.createTemplateFromFile(targetFile);
  var setup = getSetupData();
  template.companyName = setup.companyName;
  template.logoUrl = setup.logoUrl;
  template.navbarColor = setup.navbarColor || '#1A7499';
  template.sidebarColor = setup.sidebarColor || '#1A7499';
  template.themeColor = setup.themeColor || '#1A7499';
  template.textColor = setup.textColor || '#ffffff';
  template.buttonColor = setup.buttonColor || '#1A7499';
  template.hyperlinkUrlColor = setup.hyperlinkUrlColor || setup.themeColor || '#1A7499';
  template.menuBtnColor = setup.menuBtnColor || '#527BB1';
  template.showExpiryDate = setup.showExpiryDate !== undefined ? setup.showExpiryDate : true;
  template.showCompanyTag = setup.showCompanyTag !== undefined ? setup.showCompanyTag : true;
  
  return template.evaluate()
      .setTitle(targetFile === 'internalChat' ? "Internal Chat" : "Login Page")
      .setSandboxMode(HtmlService.SandboxMode.IFRAME);
}


// Checks whether the logged‐in user’s project is active
function license_Status() {
  var userInfoId = '1xo40DrkDnkEkWjYJ5-SjJ6sZgI26ZdXYNjZuq_rGciE';
  var now = new Date();
  var timeZone = Session.getScriptTimeZone();
  var currentDate = Utilities.formatDate(now, timeZone, "dd/MM/yyyy");
  var usr = Session.getActiveUser().getEmail();
  var domain = usr.substring(usr.lastIndexOf("@") + 1);
  
  var ss = SpreadsheetApp.openById(userInfoId);
  var sheet = ss.getSheetByName('Demo');
  var lastRow = sheet.getLastRow();
  var data = sheet.getRange(1, 1, lastRow, 4).getValues();
  
  // Find row that matches the domain (skipping header row)
  var matchIndex = data.findIndex((row, idx) => idx > 0 && row[0] === domain);
  if (matchIndex < 0) {
    return HtmlService.createHtmlOutput('Your project is not active. Please contact support.');
  }
  
  var projectStatus = data[matchIndex][2];
  if (projectStatus === 'Active') {
    var template = HtmlService.createTemplateFromFile('main');
    var setup = getSetupData();
    template.companyName = setup.companyName;
    template.logoUrl = setup.logoUrl;
    template.navbarColor = setup.navbarColor || '#1A7499';
    template.sidebarColor = setup.sidebarColor || '#1A7499';
    template.themeColor = setup.themeColor || '#1A7499';
    template.textColor = setup.textColor || '#ffffff';
    template.buttonColor = setup.buttonColor || '#1A7499';
    template.hyperlinkUrlColor = setup.hyperlinkUrlColor || setup.themeColor || '#1A7499';
    template.menuBtnColor = setup.menuBtnColor || '#527BB1';
    template.showExpiryDate = setup.showExpiryDate !== undefined ? setup.showExpiryDate : true;
    template.showCompanyTag = setup.showCompanyTag !== undefined ? setup.showCompanyTag : true;

    return template.evaluate()
      .setSandboxMode(HtmlService.SandboxMode.IFRAME)
      .setTitle("BAIITBOX-ERP Solutions");
  } else {
    return HtmlService.createHtmlOutput('Your project is not active. Please contact support.');
  }
}

// Validates login credentials and retrieves user's metrics visibility setting and hierarchy metadata
function checkLogin(username, password, role) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("User");
  if (!sheet) {
    return { success: false, displayName: null, metricsVisible: false };
  }
  const data = sheet.getDataRange().getValues();
  // Assuming "Metrics Visibility" is the 7th column (index 6)
  const METRICS_VISIBILITY_COLUMN_INDEX = 6; 

  const inputUser = String(username || '').trim().toLowerCase();
  const inputPass = String(password || '').trim();
  const inputRole = String(role || '').trim().toLowerCase();

  for (let i = 1; i < data.length; i++) {
    const rowUser = String(data[i][0] || '').trim().toLowerCase();
    const rowPass = String(data[i][1] || '').trim();
    const rowRole = String(data[i][3] || '').trim().toLowerCase();

    if (rowUser === inputUser && rowPass === inputPass) {
      const hierarchy = getSubordinateHierarchy(data[i][0]);
      const hasSubordinates = hierarchy.subordinates && hierarchy.subordinates.length > 0;

      let roleValid = false;
      if (rowRole === inputRole) {
        roleValid = true;
      } else if (rowRole === 'admin') {
        roleValid = true;
      } else if (inputRole === 'manager' && (rowRole === 'manager' || hasSubordinates)) {
        roleValid = true;
      } else if (inputRole === 'user') {
        roleValid = true;
      }

      if (roleValid) {
        // Check the 'Metrics Visibility' column. Treat "Yes" as true, otherwise false.
        const metricsVisibilityValue = data[i][METRICS_VISIBILITY_COLUMN_INDEX] || '';
        const canViewMetrics = String(metricsVisibilityValue).trim().toLowerCase() === 'yes';

        return { 
          success: true, 
          displayName: data[i][2] || data[i][0],
          metricsVisible: canViewMetrics,
          profilePictureUrl: data[i][7] || '', // Fetching profile picture from column 8
          userRole: rowRole,
          isManager: hasSubordinates || rowRole === 'manager',
          subordinateCount: hierarchy.subordinates ? hierarchy.subordinates.length : 0
        };
      }
    }
  }
  return { success: false, displayName: null, metricsVisible: false };
}

/**
 * Fetch public user details for login page auto-population:
 * Returns role and profile picture for the given userId/username.
 */
function getUserLoginDetails(userId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("User") || ss.getSheetByName("Users") || ss.getSheetByName("USER") || ss.getSheetByName("user");
    if (!sheet) {
      return { success: false, message: "User sheet not found" };
    }
    const data = sheet.getDataRange().getValues();
    const inputUser = String(userId || '').trim().toLowerCase();
    if (!inputUser) {
      return { success: false, message: "Empty user ID" };
    }

    for (let i = 1; i < data.length; i++) {
      const rowUser = String(data[i][0] || '').trim().toLowerCase();
      if (rowUser === inputUser) {
        return {
          success: true,
          userId: data[i][0],
          displayName: data[i][2] || '',
          role: data[i][3] || '',
          profilePicture: data[i][7] || ''
        };
      }
    }
    return { success: false, message: "User not found" };
  } catch (error) {
    Logger.log("Error in getUserLoginDetails: " + error);
    return { success: false, error: error.toString() };
  }
}

// Returns the menu structure (from "Master Sheet" and "Permission" sheets) for the given user
/**
 * Returns the menu structure (from "Master Sheet", "Permission", and "Create Button") for the given user.
 * Also attaches any permitted buttons for each sub-menu.
 */
/**
 * Returns the menu structure (from "Master Sheet", "Permission", and "Create Button")
 * for the given userName. Looks up the user's role from the "User" sheet:
 *   - If role = 'admin', attach ALL buttons for each sub-menu.
 *   - Otherwise, filter by Permission sheet as before.
 */
function getMenuStructure(userName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const masterSheet = ss.getSheetByName("Master Sheet");
  const permissionSheet = ss.getSheetByName("Permission");
  const createButtonSheet = ss.getSheetByName("Create Button");

  // Read the user's role (used later for table data; for menu, we now always filter by Permission)
  const role = getUserRoleByEmail(userName) || 'user';

  // 1) Read the Master Sheet (columns: mainMenu, subMenu, sheetName, dbLink, externalId, rangeSpec, Question, Table)
  const masterData = masterSheet.getRange(2, 1, masterSheet.getLastRow() - 1, 8).getValues();
  const menuStructure = {};
  masterData.forEach(row => {
    const mainMenu = String(row[0]).trim();
    const subMenu = String(row[1]).trim();
    const sheetName = String(row[2]).trim();
    const dbLink = String(row[3]).trim();
    const externalId = String(row[4]).trim();
    const rangeSpec = row[5] ? String(row[5]).trim() : "";
    
    // Combine Question and Table into (Q)(T)
    // Check if row[6] already contains the format ( starts with '(' ) and row[7] is empty
    // If so, use it directly. Otherwise, combine them for backward compatibility.
    let entryViewable = "";
    const colG = row[6] ? String(row[6]).trim() : "";
    const colH = row[7] ? String(row[7]).trim() : "";

    if (colG.startsWith("(") && colH === "") {
        entryViewable = colG;
    } else {
        const q = colG;
        const t = colH;
        entryViewable = (q ? "(" + q + ")" : "") + (t ? "(" + t + ")" : "");
    }
    
    if (!menuStructure[mainMenu]) {
      menuStructure[mainMenu] = [];
    }
    menuStructure[mainMenu].push({
      subMenu: subMenu,
      sheetName: sheetName,
      dbLink: dbLink,
      externalId: externalId,
      rangeSpec: rangeSpec,
      entryViewable: entryViewable,
      buttons: []
    });
  });

  // 2) Read the "Create Button" sheet into a button map.
    const lastRowBtn = createButtonSheet.getLastRow();
    let buttonData = [];
    if (lastRowBtn >= 2) { 
      buttonData = createButtonSheet.getRange(2, 1, lastRowBtn - 1, 4).getValues();
    }
  const buttonMap = {};
  buttonData.forEach(row => {
    const bMenu = String(row[0]).trim();
    const bSub = String(row[1]).trim();
    const bName = String(row[2]).trim();
    const bUrl = String(row[3]).trim();
    if (bMenu && bSub && bName && bUrl) {
      const key = bMenu + "||" + bSub + "||" + bName;
      buttonMap[key] = bUrl;
    }
  });

  // 3) Read the Permission sheet and build a permission map.
  const lastRowPerm = permissionSheet.getLastRow();
  let permData = [];
  if (lastRowPerm >= 2) {
    permData = permissionSheet.getRange(2, 1, lastRowPerm - 1, 5).getValues();
  }
  const userPermissions = [];
  const accessTypeMap = {}; 
  
  permData.forEach(row => {
    let [permUser, permMenu, permSubMenu, permButtonNames, accessType] = row;
    if (!permUser || !permMenu || !permSubMenu) return;
    
    if (String(permUser).toLowerCase() === String(userName).toLowerCase()) {
      if (permButtonNames && typeof permButtonNames === 'string' && permButtonNames.indexOf(',') >= 0) {
        const splitBtns = permButtonNames.split(',').map(s => s.trim()).filter(s => s !== "");
        splitBtns.forEach(bName => {
          userPermissions.push({
            menu: String(permMenu).trim(),
            subMenu: String(permSubMenu).trim(),
            buttonName: bName
          });
        });
      } else {
        userPermissions.push({
          menu: String(permMenu).trim(),
          subMenu: String(permSubMenu).trim(),
          buttonName: permButtonNames ? String(permButtonNames).trim() : ""
        });
      }
      
      if (!accessTypeMap[permMenu]) {
        accessTypeMap[permMenu] = {};
      }
      accessTypeMap[permMenu][permSubMenu] = String(accessType || "").trim();
    }
  });

  // Group permissions by main menu and sub-menu.
  // Always register a permission record, even if the button name is empty.
  const userPermMap = {};
  userPermissions.forEach(({ menu, subMenu, buttonName }) => {
    if (!userPermMap[menu]) {
      userPermMap[menu] = {};
    }
    if (!userPermMap[menu][subMenu]) {
      userPermMap[menu][subMenu] = [];
    }
    userPermMap[menu][subMenu].push(buttonName);
  });

  // Only include sub-menus for which there is a permission record.
  // 4) Filter the master menu based on permissions (SKIP if no userName provided):
  Object.keys(menuStructure).forEach(mainMenu => {
    // If userName is provided, filter sub-menus for this main menu based on the Permission sheet:
    if (userName && userName.trim() !== "") {
      menuStructure[mainMenu] = menuStructure[mainMenu].filter(item => {
        const subName = item.subMenu;
        // Only include the sub-menu if there's a permission record for it
        if (!userPermMap[mainMenu] || !userPermMap[mainMenu][subName]) {
          return false;
        }
        // For permitted sub-menus, attach only the allowed buttons:
        const permBtnNames = userPermMap[mainMenu][subName];
        const buttonObjects = [];
        permBtnNames.forEach(bName => {
          const key = mainMenu + "||" + subName + "||" + bName;
          if (buttonMap[key]) {
            buttonObjects.push({
              name: bName,
              url: buttonMap[key]
            });
          }
        });
        item.buttons = buttonObjects;
        
        // Add the access type from our separate map
        item.accessType = accessTypeMap[mainMenu] && accessTypeMap[mainMenu][subName]
          ? accessTypeMap[mainMenu][subName] 
          : "";
          
        return true;
      });
    } else {
      // IF NEW USER: Attach ALL buttons from the buttonMap for each sub-menu
      menuStructure[mainMenu].forEach(item => {
        const subName = item.subMenu;
        const buttonObjects = [];
        // Loop through all buttons in buttonMap to find those belonging to this menu/submenu
        for (const key in buttonMap) {
          if (key.indexOf(mainMenu + "||" + subName + "||") === 0) {
            const bName = key.split("||")[2];
            buttonObjects.push({
              name: bName,
              url: buttonMap[key]
            });
          }
        }
        item.buttons = buttonObjects;
        item.accessType = ""; // New user has no access types set yet
      });
    }
    
    // If there are no permitted sub-menus for this main menu, remove it:
    if (menuStructure[mainMenu].length === 0) {
      delete menuStructure[mainMenu];
    }
  });

  return menuStructure;
}

// Formats a date to "yyyy-MM-dd" or returns the value if not a date
function formatDate(date) {
  if (date instanceof Date) {
    return Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return date;
}

// Retrieves data from a specified sheet
function getSheetData(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) {
    return { error: `Sheet "${sheetName}" does not exist.` };
  }
  const data = sheet.getDataRange().getValues();
  return { success: true, data: data };
}

// Retrieves the image URL from the "Setup" sheet (cell B2)
function getImageUrl() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("SetUP") || SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Setup");
  return sheet ? sheet.getRange('B2').getValue() : "";
}

// Retrieves the business title from the "SetUP" sheet (cell B1)
function getBusinessTitle() {
  const setup = getSetupData();
  return setup.companyName || "";
}

/**
 * Checks whether a user has been granted "Full" access in the Permission sheet or has an admin role.
 */
function checkUserHasFullAccess(userName) {
  try {
    if (!userName) return false;
    const cleanUser = String(userName).toLowerCase().trim();
    const cleanPrefix = cleanUser.includes('@') ? cleanUser.split('@')[0] : '';
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const permissionSheet = ss.getSheetByName("Permission");
    if (!permissionSheet) return false;
    
    const lastRow = permissionSheet.getLastRow();
    if (lastRow < 2) return false;
    
    const permData = permissionSheet.getRange(2, 1, lastRow - 1, 5).getValues();
    for (let i = 0; i < permData.length; i++) {
      const pUser = String(permData[i][0] || '').toLowerCase().trim();
      const pUserPrefix = pUser.includes('@') ? pUser.split('@')[0] : '';
      if (pUser === cleanUser || (cleanPrefix && pUser === cleanPrefix) || (pUserPrefix && pUserPrefix === cleanPrefix)) {
        const accType = String(permData[i][4] || '').toLowerCase().trim();
        if (accType === 'full' || accType === 'yes') {
          return true;
        }
      }
    }
    return false;
  } catch (err) {
    Logger.log("Error in checkUserHasFullAccess: " + err);
    return false;
  }
}

// Retrieves and formats the data from the "Dashboard" sheet
function getSheetData2(userName, role) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Dashboard");
  const rawData = sheet ? sheet.getDataRange().getDisplayValues() : [];
  if (!userName || rawData.length <= 1) return rawData;
  
  const userRole = String(role || '').toLowerCase().trim();
  if (userRole === 'admin' || checkUserHasFullAccess(userName)) return rawData;
  
  // For manager or user, include all hierarchy allowed emails & names
  const hierarchy = getSubordinateHierarchy(userName);
  const allowedEmails = new Set(hierarchy.allowedEmails.map(e => String(e).toLowerCase().trim()));
  const allowedNames = new Set(hierarchy.allowedNames.map(n => String(n).toLowerCase().trim()));
  const allowedIds = new Set((hierarchy.allowedIdentifiers || []).map(id => String(id).toLowerCase().trim()));
  
  allowedEmails.add(String(userName).toLowerCase().trim());
  allowedNames.add(String(userName).toLowerCase().trim());
  allowedIds.add(String(userName).toLowerCase().trim());
  
  const filtered = [rawData[0]]; // Keep headers
  for (let i = 1; i < rawData.length; i++) {
    const row = rawData[i];
    const rowEmail = String(row[0] || '').toLowerCase().trim();
    const rowDoerName = String(row[1] || '').toLowerCase().trim();
    
    const isMatch = (rowEmail && (allowedEmails.has(rowEmail) || allowedNames.has(rowEmail) || allowedIds.has(rowEmail))) ||
                    (rowDoerName && (allowedNames.has(rowDoerName) || allowedEmails.has(rowDoerName) || allowedIds.has(rowDoerName)));
    
    if (isMatch) {
      filtered.push(row);
    }
  }
  return filtered;
}

/**
 * Recursively fetches all subordinates (direct reportees and users' user reportees)
 * for a given manager (email, display name, or username) from the "User" sheet.
 * Supports multi-key matching by email, display name, and username prefix.
 */
function getSubordinateHierarchy(userEmail) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const userSheet = ss.getSheetByName("User") || ss.getSheetByName("Users") || ss.getSheetByName("USER") || ss.getSheetByName("user");
    if (!userSheet) {
      const cleanEmail = String(userEmail || '').trim();
      return {
        self: { email: cleanEmail, name: cleanEmail, role: 'user', manager: '' },
        allowedEmails: [cleanEmail.toLowerCase()],
        allowedNames: [cleanEmail.toLowerCase()],
        allowedIdentifiers: [cleanEmail.toLowerCase(), cleanEmail.split('@')[0].toLowerCase()],
        subordinates: [],
        directReportees: [],
        hierarchyTree: { email: cleanEmail, name: cleanEmail, role: 'user', level: 0, children: [] },
        allCompanyUsers: []
      };
    }

    const data = userSheet.getDataRange().getValues();
    if (data.length <= 1) {
      const cleanEmail = String(userEmail || '').trim();
      return {
        self: { email: cleanEmail, name: cleanEmail, role: 'user', manager: '' },
        allowedEmails: [cleanEmail.toLowerCase()],
        allowedNames: [cleanEmail.toLowerCase()],
        allowedIdentifiers: [cleanEmail.toLowerCase(), cleanEmail.split('@')[0].toLowerCase()],
        subordinates: [],
        directReportees: [],
        hierarchyTree: { email: cleanEmail, name: cleanEmail, role: 'user', level: 0, children: [] },
        allCompanyUsers: []
      };
    }

    // Determine column indices dynamically from header row
    const headers = data[0].map(h => String(h || '').toLowerCase().trim());
    let colUserId = headers.indexOf('user id');
    if (colUserId === -1) colUserId = headers.indexOf('email');
    if (colUserId === -1) colUserId = 0;

    let colDisplayName = headers.indexOf('display name');
    if (colDisplayName === -1) colDisplayName = headers.indexOf('name');
    if (colDisplayName === -1) colDisplayName = 2;

    let colRole = headers.indexOf('role');
    if (colRole === -1) colRole = 3;

    let colManager = headers.indexOf('manager');
    if (colManager === -1) colManager = headers.indexOf('manager email');
    if (colManager === -1) colManager = headers.indexOf('hod');
    if (colManager === -1) colManager = headers.indexOf('hod email');
    if (colManager === -1) colManager = 4;

    let colProfilePic = headers.indexOf('profile picture');
    if (colProfilePic === -1) colProfilePic = headers.indexOf('profile pic');
    if (colProfilePic === -1) colProfilePic = 7;

    const userLookup = {};
    const allUsersList = [];

    // Parse all user records
    for (let i = 1; i < data.length; i++) {
      const email = String(data[i][colUserId] || '').trim();
      if (!email) continue;
      
      const displayName = String(data[i][colDisplayName] || email).trim();
      const role = String(data[i][colRole] || 'user').trim();
      const managerStr = String(data[i][colManager] || '').trim();
      const profilePic = (colProfilePic >= 0 && data[i][colProfilePic]) ? String(data[i][colProfilePic]).trim() : '';

      const lowerEmail = email.toLowerCase();
      const lowerDisplayName = displayName.toLowerCase();
      const emailPrefix = lowerEmail.split('@')[0];

      const userObj = {
        rowNumber: i,
        email: email,
        lowerEmail: lowerEmail,
        displayName: displayName,
        lowerDisplayName: lowerDisplayName,
        role: role,
        managerStr: managerStr,
        managerLower: managerStr.toLowerCase(),
        profilePic: profilePic,
        directReportees: []
      };

      // Register under all potential identifiers for robust matching
      userLookup[lowerEmail] = userObj;
      userLookup[lowerDisplayName] = userObj;
      userLookup[emailPrefix] = userObj;
      userLookup[email] = userObj;
      userLookup[displayName] = userObj;

      allUsersList.push(userObj);
    }

    // Link reportees to managers using multi-key lookup (support comma/semicolon separated tokens)
    allUsersList.forEach(u => {
      if (u.managerLower) {
        const mgrTokens = u.managerLower.split(/[,;]+/).map(s => s.trim()).filter(Boolean);
        mgrTokens.forEach(token => {
          if (token === 'none' || token === 'na' || token === 'n/a' || token === '-') return;
          const mgrPrefix = token.includes('@') ? token.split('@')[0] : '';
          const mgrObj = userLookup[token] || (mgrPrefix ? userLookup[mgrPrefix] : null);
          
          if (mgrObj && mgrObj !== u) {
            // Avoid duplicate addition
            if (!mgrObj.directReportees.some(existing => existing.lowerEmail === u.lowerEmail)) {
              mgrObj.directReportees.push(u);
            }
          }
        });
      }
    });

    // Find the current logged-in user / manager
    const searchStr = String(userEmail || '').toLowerCase().trim();
    const searchPrefix = searchStr.split('@')[0];
    
    let selfUser = userLookup[searchStr] || userLookup[searchPrefix];
    if (!selfUser) {
      selfUser = allUsersList.find(u => 
        u.lowerEmail === searchStr || 
        u.lowerDisplayName === searchStr ||
        u.lowerEmail.includes(searchStr) ||
        searchStr.includes(u.lowerEmail)
      );
    }

    if (!selfUser) {
      selfUser = {
        rowNumber: -1,
        email: userEmail,
        lowerEmail: searchStr,
        displayName: userEmail,
        lowerDisplayName: searchStr,
        role: 'user',
        managerStr: '',
        managerLower: '',
        profilePic: '',
        directReportees: []
      };
    }

    const allowedEmailsSet = new Set();
    const allowedNamesSet = new Set();
    const allowedIdsSet = new Set();
    const visited = new Set();
    const subordinatesList = [];

    // Helper to add user to allowed sets
    function registerAllowed(uObj) {
      if (!uObj) return;
      if (uObj.email) {
        allowedEmailsSet.add(uObj.email.toLowerCase().trim());
        allowedIdsSet.add(uObj.email.toLowerCase().trim());
        const prefix = uObj.email.toLowerCase().trim().split('@')[0];
        if (prefix) allowedIdsSet.add(prefix);
      }
      if (uObj.displayName) {
        allowedNamesSet.add(uObj.displayName.toLowerCase().trim());
        allowedIdsSet.add(uObj.displayName.toLowerCase().trim());
      }
    }

    registerAllowed(selfUser);
    if (searchStr) {
      allowedEmailsSet.add(searchStr);
      allowedIdsSet.add(searchStr);
      if (searchPrefix) allowedIdsSet.add(searchPrefix);
    }

    // Recursive traversal to build full hierarchy tree (direct and indirect reportees)
    function buildTree(currentObj, currentLevel) {
      if (!currentObj || visited.has(currentObj.lowerEmail || currentObj.email)) {
        return null;
      }
      visited.add(currentObj.lowerEmail || currentObj.email);
      registerAllowed(currentObj);

      const node = {
        email: currentObj.email,
        name: currentObj.displayName,
        role: currentObj.role,
        manager: currentObj.managerStr,
        level: currentLevel,
        children: []
      };

      if ((currentObj.lowerEmail || currentObj.email) !== (selfUser.lowerEmail || selfUser.email)) {
        subordinatesList.push({
          email: currentObj.email,
          name: currentObj.displayName,
          role: currentObj.role,
          manager: currentObj.managerStr,
          level: currentLevel,
          isDirect: currentLevel === 1
        });
      }

      const children = currentObj.directReportees || [];
      children.forEach(child => {
        const childNode = buildTree(child, currentLevel + 1);
        if (childNode) {
          node.children.push(childNode);
        }
      });

      return node;
    }

    const hierarchyTree = buildTree(selfUser, 0) || {
      email: selfUser.email || userEmail,
      name: selfUser.displayName || userEmail,
      role: selfUser.role || 'user',
      level: 0,
      children: []
    };

    const directReportees = (selfUser.directReportees || []).map(r => ({
      email: r.email,
      name: r.displayName,
      role: r.role,
      manager: r.managerStr,
      subordinateCount: r.directReportees ? r.directReportees.length : 0
    }));

    return {
      self: {
        email: selfUser.email,
        name: selfUser.displayName,
        role: selfUser.role,
        manager: selfUser.managerStr
      },
      allowedEmails: Array.from(allowedEmailsSet),
      allowedNames: Array.from(allowedNamesSet),
      allowedIdentifiers: Array.from(allowedIdsSet),
      subordinates: subordinatesList,
      directReportees: directReportees,
      hierarchyTree: hierarchyTree,
      allCompanyUsers: allUsersList.map(u => ({
        email: u.email,
        name: u.displayName,
        role: u.role,
        manager: u.managerStr
      }))
    };
  } catch (err) {
    Logger.log("Error in getSubordinateHierarchy: " + err);
    const cleanEmail = String(userEmail || '').trim();
    return {
      self: { email: cleanEmail, name: cleanEmail, role: 'user', manager: '' },
      allowedEmails: [cleanEmail.toLowerCase()],
      allowedNames: [cleanEmail.toLowerCase()],
      allowedIdentifiers: [cleanEmail.toLowerCase(), cleanEmail.split('@')[0].toLowerCase()],
      subordinates: [],
      directReportees: [],
      hierarchyTree: { email: cleanEmail, name: cleanEmail, role: 'user', level: 0, children: [] },
      allCompanyUsers: []
    };
  }
}

/**
 * Given a target employee identifier (email, name, or id), finds that employee
 * and all their recursive subordinates down the entire organizational tree.
 * Returns: { target, emails: [...], names: [...], ids: [...], count }
 */
function getEmployeeTeamScope(targetIdentifier, allSubordinates, selfUser) {
  const cleanTarget = String(targetIdentifier || '').toLowerCase().trim();
  const cleanPrefix = cleanTarget.split('@')[0];

  let targetObj = null;
  if (selfUser && (
    String(selfUser.email || '').toLowerCase().trim() === cleanTarget ||
    String(selfUser.name || '').toLowerCase().trim() === cleanTarget ||
    String(selfUser.email || '').toLowerCase().trim().split('@')[0] === cleanPrefix
  )) {
    targetObj = selfUser;
  } else {
    targetObj = (allSubordinates || []).find(s => {
      const sEmail = String(s.email || '').toLowerCase().trim();
      const sName = String(s.name || '').toLowerCase().trim();
      return sEmail === cleanTarget || sName === cleanTarget || (sEmail.includes('@') && sEmail.split('@')[0] === cleanPrefix);
    });
  }

  const teamEmails = new Set();
  const teamNames = new Set();
  const teamIds = new Set();

  function addMember(m) {
    if (!m) return;
    const email = String(m.email || '').toLowerCase().trim();
    const name = String(m.name || '').toLowerCase().trim();
    if (email) {
      teamEmails.add(email);
      teamIds.add(email);
      if (email.includes('@')) teamIds.add(email.split('@')[0]);
    }
    if (name) {
      teamNames.add(name);
      teamIds.add(name);
    }
  }

  if (targetObj) {
    addMember(targetObj);
    const visited = new Set();

    function collectTeam(parentEmail, parentName) {
      (allSubordinates || []).forEach(sub => {
        const subEmail = String(sub.email || '').toLowerCase().trim();
        if (!subEmail || visited.has(subEmail)) return;

        const subMgr = String(sub.manager || '').toLowerCase().trim();
        const isReportee = subMgr && (
          subMgr === parentEmail ||
          subMgr === parentName ||
          (parentEmail.includes('@') && subMgr === parentEmail.split('@')[0]) ||
          (parentName && subMgr.includes(parentName))
        );

        if (isReportee) {
          visited.add(subEmail);
          addMember(sub);
          collectTeam(subEmail, String(sub.name || '').toLowerCase().trim());
        }
      });
    }

    collectTeam(
      String(targetObj.email || '').toLowerCase().trim(),
      String(targetObj.name || '').toLowerCase().trim()
    );
  } else {
    teamEmails.add(cleanTarget);
    teamIds.add(cleanTarget);
    if (cleanPrefix) teamIds.add(cleanPrefix);
  }

  return {
    target: targetObj,
    emails: Array.from(teamEmails),
    names: Array.from(teamNames),
    ids: Array.from(teamIds),
    count: teamEmails.size
  };
}

/**
 * Server endpoint to get complete hierarchy data for logged-in user
 */
function getUserHierarchyData(userName, role) {
  try {
    const hierarchy = getSubordinateHierarchy(userName);
    const userRole = String(role || '').toLowerCase().trim();
    const hasFullAccess = checkUserHasFullAccess(userName);
    const isAdmin = userRole === 'admin' || (hierarchy.self && String(hierarchy.self.role).toLowerCase() === 'admin');
    const hasSubordinates = Boolean(hierarchy.subordinates && hierarchy.subordinates.length > 0);
    
    return {
      success: true,
      userName: userName,
      role: role,
      isAdmin: isAdmin,
      hasFullAccess: hasFullAccess,
      isManager: hasSubordinates || isAdmin,
      hierarchy: hierarchy
    };
  } catch (error) {
    Logger.log("Error in getUserHierarchyData: " + error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Returns full team data for the logged-in user:
 * - Each team member's user details (from User sheet)
 * - Their tasks from Dashboard sheet with statuses
 */
function getTeamWithTasks(userName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hierarchy = getSubordinateHierarchy(userName);
    if (!hierarchy || !hierarchy.self) {
      return { success: false, error: 'Could not load hierarchy.' };
    }

    const selfObj = hierarchy.self;
    const isRealAdmin = String(selfObj.role || '').toLowerCase() === 'admin';
    const hasSubordinates = Boolean(hierarchy.subordinates && hierarchy.subordinates.length > 0);

    // If user is NOT admin and NOT someone's manager, reject
    if (!isRealAdmin && !hasSubordinates) {
      return { success: false, error: 'You do not have a team to view. Only managers and administrators can view team details.' };
    }

    const isAdmin = isRealAdmin;
    const allSubs = (isAdmin && hierarchy.allCompanyUsers && hierarchy.allCompanyUsers.length > 0)
      ? hierarchy.allCompanyUsers
      : (hierarchy.subordinates || []);

    // Gather allowed members (self + recursive subordinates)
    const selfEmail = String(selfObj.email || '').toLowerCase().trim();

    // Build set of all team member emails (self + subordinates from subordinatesList)
    const teamMemberEmails = new Set();
    teamMemberEmails.add(selfEmail);
    if (selfEmail.includes('@')) teamMemberEmails.add(selfEmail.split('@')[0]);

    (hierarchy.subordinates || []).forEach(sub => {
      const e = String(sub.email || '').toLowerCase().trim();
      if (e) {
        teamMemberEmails.add(e);
        if (e.includes('@')) teamMemberEmails.add(e.split('@')[0]);
      }
    });

    // Also include allCompanyUsers strictly for admin
    if (isAdmin && allSubs.length > 0) {
      allSubs.forEach(u => {
        const e = String(u.email || '').toLowerCase().trim();
        if (e) {
          teamMemberEmails.add(e);
          if (e.includes('@')) teamMemberEmails.add(e.split('@')[0]);
        }
      });
    }

    // Build member info map from User sheet
    const userSheet = ss.getSheetByName('User') || ss.getSheetByName('Users');
    const userMap = {}; // email -> { name, role, email, manager, profilePic }
    if (userSheet) {
      const uData = userSheet.getDataRange().getValues();
      const uHeaders = uData[0].map(h => String(h || '').toLowerCase().trim());
      let colEmail = uHeaders.indexOf('user id'); if (colEmail === -1) colEmail = uHeaders.indexOf('email'); if (colEmail === -1) colEmail = 0;
      let colName = uHeaders.indexOf('display name'); if (colName === -1) colName = uHeaders.indexOf('name'); if (colName === -1) colName = 2;
      let colRole = uHeaders.indexOf('role'); if (colRole === -1) colRole = 3;
      let colMgr = uHeaders.indexOf('manager'); if (colMgr === -1) colMgr = uHeaders.indexOf('hod'); if (colMgr === -1) colMgr = 4;
      let colPic = uHeaders.indexOf('profile picture');
      if (colPic === -1) colPic = uHeaders.indexOf('profile pic');
      if (colPic === -1) colPic = uHeaders.indexOf('profile_picture');
      if (colPic === -1) colPic = uHeaders.indexOf('profile');
      if (colPic === -1) colPic = uHeaders.indexOf('profilephoto');
      if (colPic === -1) colPic = uHeaders.indexOf('photo');
      if (colPic === -1 && uHeaders.length > 7) colPic = 7;

      for (let i = 1; i < uData.length; i++) {
        const email = String(uData[i][colEmail] || '').toLowerCase().trim();
        if (!email) continue;
        const name = String(uData[i][colName] || email).trim();
        const role = String(uData[i][colRole] || 'user').trim();
        const mgr = String(uData[i][colMgr] || '').trim();
        const pic = (colPic >= 0 && uData[i][colPic]) ? String(uData[i][colPic]).trim() : '';
        const userObj = { email, name, role, manager: mgr, profilePic: pic };
        userMap[email] = userObj;
        if (email.includes('@')) userMap[email.split('@')[0]] = userObj;
        if (name) userMap[name.toLowerCase()] = userObj;
      }
    }

    // Read Dashboard sheet for tasks
    const dashSheet = ss.getSheetByName('Dashboard');
    const dashData = dashSheet ? dashSheet.getDataRange().getDisplayValues() : [];
    const dashHeaders = dashData.length > 0 ? dashData[0] : [];
    const dashRows = dashData.slice(1);

    // Build tasks per email
    const tasksByEmail = {}; // email -> [{ process, frequency, description, link, status, ... }]
    dashRows.forEach(row => {
      const cellEmail = String(row[0] || '').toLowerCase().trim();
      const cellName = String(row[1] || '').toLowerCase().trim();
      if (!cellEmail && !cellName) return;

      // Find matching team member
      let memberEmail = '';
      if (teamMemberEmails.has(cellEmail)) memberEmail = cellEmail;
      else if (cellEmail.includes('@') && teamMemberEmails.has(cellEmail.split('@')[0])) memberEmail = cellEmail;
      else if (cellName && userMap[cellName]) memberEmail = userMap[cellName].email;

      if (!memberEmail) return;

      if (!tasksByEmail[memberEmail]) tasksByEmail[memberEmail] = [];
      tasksByEmail[memberEmail].push({
        doerName: String(row[1] || '').trim(),
        process: String(row[2] || '').trim(),
        frequency: String(row[3] || '').trim(),
        description: String(row[4] || '').trim(),
        link: String(row[5] || '').trim(),
        status: String(row[6] || '').trim(),
      });
    });

    // Build result: ordered list of team members
    const teamList = [];

    // Add self
    const selfInfo = userMap[selfEmail] || { email: selfObj.email, name: selfObj.name, role: selfObj.role, manager: selfObj.manager || '', profilePic: '' };
    teamList.push({
      ...selfInfo,
      isSelf: true,
      tasks: tasksByEmail[selfEmail] || []
    });

    // Add all subordinates in order
    (hierarchy.subordinates || []).forEach(sub => {
      const subEmail = String(sub.email || '').toLowerCase().trim();
      if (subEmail === selfEmail) return;
      const info = userMap[subEmail] || { email: sub.email, name: sub.name, role: sub.role, manager: sub.manager || '', profilePic: '' };
      teamList.push({
        ...info,
        level: sub.level || 1,
        isDirect: sub.isDirect || false,
        tasks: tasksByEmail[subEmail] || []
      });
    });

    // If admin with no subordinates list, show all company users
    if (isAdmin && teamList.length <= 1 && allSubs.length > 0) {
      allSubs.forEach(u => {
        const uEmail = String(u.email || '').toLowerCase().trim();
        if (uEmail === selfEmail) return;
        const info = userMap[uEmail] || { email: u.email, name: u.name, role: u.role, manager: u.manager || '', profilePic: '' };
        teamList.push({ ...info, tasks: tasksByEmail[uEmail] || [] });
      });
    }

    return {
      success: true,
      selfName: selfObj.name || userName,
      isAdmin,
      teamList,
      dashHeaders
    };
  } catch (err) {
    Logger.log('Error in getTeamWithTasks: ' + err);
    return { success: false, error: err.toString() };
  }
}

/**
 * Retrieves dashboard data along with user hierarchy metadata
 * Supports optional selectedEmployee filtering (employee + their recursive team)
 */
function getDashboardData(userName, role, selectedEmployee) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Dashboard");
    const rawData = sheet ? sheet.getDataRange().getDisplayValues() : [];
    const hierarchy = getSubordinateHierarchy(userName);
    const userHasFull = checkUserHasFullAccess(userName);
    const userRole = String(role || '').toLowerCase().trim();
    const isAdmin = userRole === 'admin' || (hierarchy.self && String(hierarchy.self.role).toLowerCase() === 'admin');
    
    if (rawData.length <= 1) {
      return {
        success: true,
        headers: rawData[0] || [],
        rows: [],
        hierarchy: hierarchy,
        isAdmin: isAdmin,
        hasFullAccess: userHasFull
      };
    }

    const headers = rawData[0];
    const rows = rawData.slice(1);

    let filteredRows = rows;
    const selEmp = String(selectedEmployee || '').toLowerCase().trim();
    if (selEmp && selEmp !== 'all') {
      const allowedEmails = new Set();
      const allowedNames = new Set();
      const allowedIds = new Set();
      const availableSubs = (isAdmin && hierarchy && hierarchy.allCompanyUsers && hierarchy.allCompanyUsers.length > 0)
        ? hierarchy.allCompanyUsers
        : (hierarchy ? hierarchy.subordinates : []);
      const teamScope = getEmployeeTeamScope(selEmp, availableSubs, hierarchy ? hierarchy.self : null);
      teamScope.emails.forEach(e => allowedEmails.add(e));
      teamScope.names.forEach(n => allowedNames.add(n));
      teamScope.ids.forEach(id => allowedIds.add(id));

      filteredRows = rows.filter(row => {
        const rowEmail = String(row[0] || '').toLowerCase().trim();
        const rowDoerName = String(row[1] || '').toLowerCase().trim();
        
        return (rowEmail && (allowedEmails.has(rowEmail) || allowedNames.has(rowEmail) || allowedIds.has(rowEmail))) || 
               (rowDoerName && (allowedNames.has(rowDoerName) || allowedEmails.has(rowDoerName) || allowedIds.has(rowDoerName)));
      });
    } else if (!isAdmin) {
      const allowedEmails = new Set();
      const allowedNames = new Set();
      const allowedIds = new Set();
      (hierarchy.allowedEmails || []).forEach(e => allowedEmails.add(String(e).toLowerCase().trim()));
      (hierarchy.allowedNames || []).forEach(n => allowedNames.add(String(n).toLowerCase().trim()));
      (hierarchy.allowedIdentifiers || []).forEach(id => allowedIds.add(String(id).toLowerCase().trim()));
      allowedEmails.add(String(userName).toLowerCase().trim());
      allowedNames.add(String(userName).toLowerCase().trim());
      allowedIds.add(String(userName).toLowerCase().trim());

      filteredRows = rows.filter(row => {
        const rowEmail = String(row[0] || '').toLowerCase().trim();
        const rowDoerName = String(row[1] || '').toLowerCase().trim();
        
        return (rowEmail && (allowedEmails.has(rowEmail) || allowedNames.has(rowEmail) || allowedIds.has(rowEmail))) || 
               (rowDoerName && (allowedNames.has(rowDoerName) || allowedEmails.has(rowDoerName) || allowedIds.has(rowDoerName)));
      });
    }

    return {
      success: true,
      headers: headers,
      rows: filteredRows,
      allRows: isAdmin ? rows : filteredRows,
      hierarchy: hierarchy,
      isAdmin: isAdmin,
      hasFullAccess: userHasFull
    };
  } catch (error) {
    Logger.log("Error in getDashboardData: " + error);
    return { success: false, error: error.toString() };
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename)
      .getContent();
}

// Retrieves the login card image URL from the "SetUP" sheet (cell B3)
function getLoginImageUrl() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("SetUP") || ss.getSheetByName("Setup");
  if (!sheet) {
    return "";
  }
  var value = sheet.getRange("B3").getValue();
  return value;
}

// Retrieves the company logo from the "SetUP" sheet (cell B2) using Drive thumbnail logic
function getCompanyLogo() {
  const setup = getSetupData();
  return setup.logoUrl || "";
}

function extractFileId(fileUrl) {
  if (!fileUrl) return null;
  const str = String(fileUrl);
  const matchD = str.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (matchD && matchD[1]) return matchD[1];
  const matchId = str.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (matchId && matchId[1]) return matchId[1];
  const matchLong = str.match(/[-\w]{25,}/);
  if (matchLong) return matchLong[0];
  return null;
}

function getThumbnailImageUrl(fileId) {
  return `https://drive.google.com/thumbnail?id=${fileId}&sz=200`;
}

/**
 * Given a user email, returns the user's role by looking it up
 * in the "User" sheet. Returns null if the user is not found.
 */
function getUserRoleByEmail(email) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var userSheet = ss.getSheetByName("User");
  if (!userSheet) {
    // No 'User' sheet found
    return null;
  }

  // Read all rows in the 'User' sheet
  var data = userSheet.getDataRange().getValues();
  // data[0] is the header row: ["User ID", "Password", "Display Name", "Role", "Manager", "Profile Picture", ...]
  // We'll loop from row 1 downward
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var userID = row[0];  // "User ID" (the email, presumably)
    var role   = row[3];  // "Role" is in the 4th column (index 3)

    // Compare case-insensitively if the userID matches the login email
    if (String(userID).toLowerCase() === String(email).toLowerCase()) {
      return role; // Return the role
    }
  }

  // If not found, return null (or "user" if you want a default)
  return null;
}


/**
 * getParamHtml(sheetName, pageTitleArg, externalId, rangeSpec, userName, role, buttons)
 *
 * If role = 'admin', show all data and all buttons.
 * If role != 'admin', filter rows by user’s email and show only the buttons that were passed in.
 */
/**
 * SERVER-SIDE: Return the ParamIndex.html for a given sheet, injecting
 * the final array of data. If a column is "DateRange," keep typed date
 * objects; otherwise store the sheet's displayed text.
 * 
 * Also skip creating filters for "DriveImage" in ParamIndex (see Part B below).
 */
function getParamHtml(sheetName, pageTitleArg, externalId, rangeSpec, userName, role, buttons, accessType, selectedEmployee) {
  // 1) Decide which spreadsheet to open
  let ss;
  if (externalId && externalId.trim() !== "") {
    ss = SpreadsheetApp.openById(externalId.trim());
  } else {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  }

  // 2) Get the sheet
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    return "ERROR: Sheet '" + sheetName + "' not found.";
  }

  // 3) Decide which range to read
  let range;
  if (rangeSpec && rangeSpec.trim() !== "") {
    try {
      range = sheet.getRange(rangeSpec.trim());
    } catch (e) {
      return "ERROR: Invalid range '" + rangeSpec + "' for sheet '" + sheetName + "'. " + e;
    }
  } else {
    // fallback: entire sheet
    range = sheet.getDataRange();
  }

  // Read typed values and displayed text
  let typedValues    = range.getValues();
  let displayValues  = range.getDisplayValues();

  // We require at least 3 rows for columnIDs, filterTypes, headers
  if (typedValues.length < 3) {
    return "ERROR: Not enough rows in '" + sheetName + "'.";
  }

  // Pull row0 = columnIdentifiers, row1 = filterTypes, row2 = headers
  var columnIdentifiers = typedValues[0];
  var filterTypes       = typedValues[1];
  var headers           = typedValues[2];

  // NEW: Identify logic columns (columns with headers starting with "Logic")
  var logicColumnIndices = [];
  var dataColumnIndices = [];
  var logicData = {};

  for (var i = 0; i < headers.length; i++) {
    if (String(headers[i]).toLowerCase().startsWith('logic')) {
      logicColumnIndices.push(i);
    } else {
      dataColumnIndices.push(i);
    }
  }

  // NEW: Extract logic data from rows 3 onwards
  for (var r = 3; r < typedValues.length; r++) {
    var rowIsEmpty = typedValues[r].every(function(cell) {
      return String(cell).trim() === "";
    });
    if (rowIsEmpty) continue;

    logicData[r] = {};
    for (var l = 0; l < logicColumnIndices.length; l++) {
      var logicColIndex = logicColumnIndices[l];
      var logicName = headers[logicColIndex];
      var colorValue = displayValues[r][logicColIndex];
      if (colorValue && colorValue.trim() !== "") {
        logicData[r][logicName] = colorValue.trim();
      }
    }
  }

  // Build a data array from row3 onward, excluding logic columns
  let data = [];
  for (var r = 3; r < typedValues.length; r++) {
    // skip any row that is completely blank
    var rowIsEmpty = typedValues[r].every(function(cell) {
      return String(cell).trim() === "";
    });
    if (rowIsEmpty) continue;

    var typedRow   = typedValues[r];
    var dispRow    = displayValues[r];
    var finalRow   = [];

    // Only include data columns, not logic columns
    for (var c = 0; c < dataColumnIndices.length; c++) {
      var colIndex = dataColumnIndices[c];
      if (filterTypes[colIndex] === 'DateRange') {
        // Keep the typed value so it can remain a Date object if the cell was a real date
        finalRow.push(typedRow[colIndex]);
      } else {
        // Keep the raw displayed text for everything else
        finalRow.push(dispRow[colIndex]);
      }
    }
    
    // Add original row index as the last element of the array
    finalRow.push(r);
    data.push(finalRow);
  }

  // Filter column-related arrays to only include data columns
  var dataColumnIdentifiers = dataColumnIndices.map(i => columnIdentifiers[i]);
  var dataFilterTypes = dataColumnIndices.map(i => filterTypes[i]);
  var dataHeaders = dataColumnIndices.map(i => headers[i]);

  // 4) If role not provided, find it from the User sheet
  if (!role) {
    role = getUserRoleByEmail(userName) || 'user';
  }

  const userHasFull = checkUserHasFullAccess(userName);
  if (userHasFull && (!accessType || accessType === '')) {
    accessType = 'Full';
  }
  const hasFullOrAdmin = (role && role.toLowerCase() === 'admin') || (accessType && (String(accessType).toLowerCase() === 'full' || String(accessType).toLowerCase() === 'yes')) || userHasFull;

  // 5) Filter out data based on hierarchy and selectedEmployee
  const hierarchy = getSubordinateHierarchy(userName);
  var cleanSelected = String(selectedEmployee || '').toLowerCase().trim();
  if (cleanSelected && cleanSelected !== 'all') {
    var availableSubs = (hasFullOrAdmin && hierarchy && hierarchy.allCompanyUsers && hierarchy.allCompanyUsers.length > 0)
      ? hierarchy.allCompanyUsers
      : (hierarchy ? hierarchy.subordinates : []);
    var teamScope = getEmployeeTeamScope(cleanSelected, availableSubs, hierarchy ? hierarchy.self : null);
    const allowedEmails = new Set(teamScope.emails.map(e => String(e).toLowerCase().trim()));
    const allowedNames = new Set(teamScope.names.map(n => String(n).toLowerCase().trim()));
    const allowedIds = new Set((teamScope.ids || []).map(id => String(id).toLowerCase().trim()));

    data = data.filter(function(row) {
      var rowCol0 = String(row[0] || '').toLowerCase().trim();
      var rowCol1 = String(row[1] || '').toLowerCase().trim();
      return (rowCol0 && (allowedEmails.has(rowCol0) || allowedNames.has(rowCol0) || allowedIds.has(rowCol0))) ||
             (rowCol1 && (allowedNames.has(rowCol1) || allowedEmails.has(rowCol1) || allowedIds.has(rowCol1)));
    });
  } else if (!hasFullOrAdmin) {
    const allowedEmails = new Set(hierarchy.allowedEmails.map(e => String(e).toLowerCase().trim()));
    const allowedNames = new Set(hierarchy.allowedNames.map(n => String(n).toLowerCase().trim()));
    const allowedIds = new Set((hierarchy.allowedIdentifiers || []).map(id => String(id).toLowerCase().trim()));
    allowedEmails.add(String(userName).toLowerCase().trim());
    allowedNames.add(String(userName).toLowerCase().trim());
    allowedIds.add(String(userName).toLowerCase().trim());

    data = data.filter(function(row) {
      var rowCol0 = String(row[0] || '').toLowerCase().trim();
      var rowCol1 = String(row[1] || '').toLowerCase().trim();
      return (rowCol0 && (allowedEmails.has(rowCol0) || allowedNames.has(rowCol0) || allowedIds.has(rowCol0))) ||
             (rowCol1 && (allowedNames.has(rowCol1) || allowedEmails.has(rowCol1) || allowedIds.has(rowCol1)));
    });
  }
  // If role is admin OR accessType is "Full", and no employee is chosen, we keep all data

  // 6) Build the ParamIndex template
  var template = HtmlService.createTemplateFromFile('ParamIndex');
  template.columnIdentifiers = dataColumnIdentifiers;
  template.filterTypes       = dataFilterTypes;
  template.headers           = dataHeaders;
  template.filteredData      = data;
  template.pageTitle         = pageTitleArg;
  template.timeZone          = ss.getSpreadsheetTimeZone();

  template.entryViewable     = getEntryViewable(sheetName, externalId);

  // 7) Attach buttons
  template.buttons = buttons || [];

  // 8) Add context parameters to the template 
  template.sheetName = sheetName;
  template.externalId = externalId; 
  template.rangeSpec = rangeSpec;
  template.userName = userName;
  template.role = role;
  template.accessType = hasFullOrAdmin ? 'Full' : accessType;
  template.hierarchy = hierarchy;
  template.selectedEmployee = selectedEmployee || "";

  // NEW: Add logic data to template
  template.logicData = logicData;
  template.logicColumnNames = logicColumnIndices.map(i => headers[i]);

  // 9) Return the rendered HTML
  return template.evaluate().getContent();
}

// In Code.gs, ensure the refreshParamData() function is fully refreshing the data:
// In Code.gs, replace the entire refreshParamData function with this:
function refreshParamData(params) {
  // Return the complete HTML with fresh data
  // This will ensure that all columns, including new ones, are included
  
  // If accessType was not provided, look it up from Master Sheet or check full access
  let accessType = params.accessType || "";
  if (!accessType) {
    if (checkUserHasFullAccess(params.userName)) {
      accessType = "Full";
    } else {
      // Get accessType from the Master Sheet (similar to how getMenuStructure does it)
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const permissionSheet = ss.getSheetByName("Permission");
      const lastRowPerm = permissionSheet.getLastRow();
      let permData = [];
      if (lastRowPerm >= 2) {
        permData = permissionSheet.getRange(2, 1, lastRowPerm - 1, 5).getValues();
      }
      
      // Find matching permission for this user and submenu
      for (let i = 0; i < permData.length; i++) {
        let [permUser, permMenu, permSubMenu, permButtonNames, permAccessType] = permData[i];
        if (String(permUser).toLowerCase() === String(params.userName).toLowerCase() &&
            String(permSubMenu).trim() === String(params.pageTitle).trim()) {
          accessType = String(permAccessType || "").trim();
          break;
        }
      }
    }
  }
  
  // Get the buttons for this submenu
  let buttons = [];
  try {
    // Step 1: Get menu structure to retrieve the buttons
    const menuStructure = getMenuStructure(params.userName);
    
    // Step 2: Find buttons for this specific submenu
    for (const mainMenu in menuStructure) {
      for (const item of menuStructure[mainMenu]) {
        if (item.sheetName === params.sheetName && 
            item.subMenu === params.pageTitle && 
            item.externalId === params.externalId) {
          buttons = item.buttons || [];
          break;
        }
      }
    }
  } catch (e) {
    // If there's an error, we'll just use an empty array for buttons
    // but we'll log the error for debugging
    Logger.log("Error retrieving buttons: " + e.toString());
  }
  
  return getParamHtml(
    params.sheetName, 
    params.pageTitle, 
    params.externalId, 
    params.rangeSpec, 
    params.userName, 
    params.role, 
    buttons, // Pass the retrieved buttons here instead of empty array
    accessType, // Use looked-up or provided accessType
    params.selectedEmployee || ""
  );
}

/**
 * Gets the "Entry Viewable" setting for a sheet from the Master Sheet.
 * The format should be: (A,B,D),(C,E) where:
 * - First parenthesis group (A,B,D) contains columns to display in label-data format
 * - Second parenthesis group (C,E) contains columns to display in tabular format
 * - Column references can be single letters (A,B,C...) or multi-letter (AA,AB,AC...)
 * - If empty, no view card will be available
 * - If only one group is provided like (A,B,C), only label-data format will be used
 */
function getEntryViewable(sheetNameToFind, externalIdToFind) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const masterSheet = ss.getSheetByName("Master Sheet");
  const data = masterSheet.getDataRange().getValues();
  
  // Skip header row
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    // Match both sheet name and external ID (or empty external ID)
    if (row[2] === sheetNameToFind && (row[4] === externalIdToFind || (!row[4] && !externalIdToFind))) {
      // Columns G (6) and H (7)
      const colG = row[6] ? String(row[6]).trim() : "";
      const colH = row[7] ? String(row[7]).trim() : "";
      
      if (colG.startsWith("(") && colH === "") {
          return colG;
      }
      
      const q = colG;
      const t = colH;
      return (q ? "(" + q + ")" : "") + (t ? "(" + t + ")" : "");
    }
  }
  return ""; 
}

// MIS Score Backend Functions - Add these to Code.gs

/**
 * Get the external sheet ID from SetUp sheet
 */
function getExternalSheetId() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const setupSheet = ss.getSheetByName("SetUP");
    if (!setupSheet) return null;
    
    return setupSheet.getRange("B3").getValue();
  } catch (error) {
    console.error("Error getting external sheet ID:", error);
    return null;
  }
}

/**
 * Get MIS data from external sheet
 */
function getMISData(userName, role) {
  try {
    const externalSheetId = getExternalSheetId();
    if (!externalSheetId) {
      return { error: "External sheet ID not found in SetUP sheet cell B3" };
    }
    
    const externalSS = SpreadsheetApp.openById(externalSheetId);
    const dataSheet = externalSS.getSheetByName("data");
    
    if (!dataSheet) {
      return { error: "Data sheet not found in external spreadsheet" };
    }
    
    const data = dataSheet.getDataRange().getValues();
    if (data.length <= 1) {
      return { success: true, data: [] };
    }
    
    // Filter data based on user role and hierarchy
    let filteredData = data.slice(1); // Remove header
    
    const checkRole = String(role || '').toLowerCase().trim();
    if (checkRole !== 'admin') {
      const hierarchy = getSubordinateHierarchy(userName);
      const allowedEmails = new Set(hierarchy.allowedEmails.map(e => e.toLowerCase()));
      const allowedNames = new Set(hierarchy.allowedNames.map(n => n.toLowerCase()));

      filteredData = filteredData.filter(row => {
        const rowEmail = String(row[0] || '').toLowerCase().trim();
        const rowName = String(row[1] || '').toLowerCase().trim();
        return (rowEmail && allowedEmails.has(rowEmail)) || 
               (rowName && allowedNames.has(rowName)) || 
               rowEmail === String(userName).toLowerCase().trim();
      });
    }
    
    return { success: true, data: filteredData, headers: data[0] };
  } catch (error) {
    console.error("Error getting MIS data:", error);
    return { error: "Failed to retrieve MIS data: " + error.toString() };
  }
}

/**
 * Get week mapping data
 */
function getWeekMappingData() {
  try {
    const externalSheetId = getExternalSheetId();
    if (!externalSheetId) return [];
    
    const externalSS = SpreadsheetApp.openById(externalSheetId);
    const weekMapSheet = externalSS.getSheetByName("WeekMap");
    
    if (!weekMapSheet) {
      return []; // Return empty array if WeekMap doesn't exist
    }
    
    const data = weekMapSheet.getDataRange().getValues();
    return data.length > 1 ? data.slice(1) : []; // Remove header if exists
  } catch (error) {
    console.error("Error getting week mapping:", error);
    return [];
  }
}

/**
 * Get work commitments data
 */
function getWorkCommitments() {
  try {
    const externalSheetId = getExternalSheetId();
    if (!externalSheetId) return [];
    
    const externalSS = SpreadsheetApp.openById(externalSheetId);
    const commitmentSheet = externalSS.getSheetByName("workCommitments");
    
    if (!commitmentSheet) {
      return []; // Return empty array if sheet doesn't exist
    }
    
    const data = commitmentSheet.getDataRange().getValues();
    return data.length > 1 ? data.slice(1) : []; // Remove header if exists
  } catch (error) {
    console.error("Error getting work commitments:", error);
    return [];
  }
}

/**
 * Calculate MIS scores for dashboard
 */
function calculateMISScores(userName, role, startDate, endDate, assignByFilter) {
  try {
    const misDataResult = getMISData(userName, role);
    if (misDataResult.error) {
      return misDataResult;
    }
    
    const misData = misDataResult.data;
    const workCommitments = getWorkCommitments();
    
    // Parse dates - ensure we include the full day
    const filterStartDate = new Date(startDate);
    filterStartDate.setHours(0, 0, 0, 0);
    
    const filterEndDate = new Date(endDate);
    filterEndDate.setHours(23, 59, 59, 999);
    
    // Filter data by date range (Planned column - index 2)
    const assignByIndex = misDataResult.headers ? misDataResult.headers.findIndex(h => String(h).toLowerCase().trim() === 'assign by') : -1;
    
    const filteredData = misData.filter(row => {
      if (!row[2]) return false; // Skip empty planned dates
      const plannedDate = parseFlexibleDate(row[2]);
      plannedDate.setHours(0, 0, 0, 0);
      const dateInRange = plannedDate >= filterStartDate && plannedDate <= filterEndDate;
      
      let assignByMatch = true;
      if (assignByFilter && assignByIndex !== -1) {
        assignByMatch = String(row[assignByIndex]).trim() === assignByFilter;
      }
      
      return dateInRange && assignByMatch;
    });
    
    // Group by user
    const userGroups = {};
    filteredData.forEach(row => {
      const email = row[0];
      const doerName = row[1];
      
      if (!userGroups[email]) {
        userGroups[email] = {
          email: email,
          name: doerName,
          tasks: []
        };
      }
      userGroups[email].tasks.push(row);
    });
    
    // Calculate scores for each user
    const results = [];
    
    Object.keys(userGroups).forEach(email => {
      const userGroup = userGroups[email];
      const tasks = userGroup.tasks;
      
      // Calculate metrics
      const totalTasks = tasks.length;
      const completedTasks = tasks.filter(task => task[3] && task[3] !== '').length; // Actual column
      const onTimeTasks = tasks.filter(task => {
        if (!task[3] || task[3] === '') return false;
        const actualDate = new Date(parseFlexibleDate(task[3]).getTime());
        const plannedDate = new Date(parseFlexibleDate(task[2]).getTime());
        if (isNaN(actualDate.getTime()) || isNaN(plannedDate.getTime())) return false;
        
        actualDate.setHours(0, 0, 0, 0);
        plannedDate.setHours(0, 0, 0, 0);
        return actualDate <= plannedDate;
      }).length;
      
      // Get the week number for the SELECTED week (not current calendar week)
      const selectedWeekNumber = getWeekNumber(filterStartDate);
      const previousWeekNumber = selectedWeekNumber - 1;
      
      // Get previous week commitments (for "Current Week Score")
      const previousCommitments = workCommitments.find(commitment => 
        commitment[0] === email && commitment[1] === previousWeekNumber
      );
      
      const currentWeekWND = previousCommitments ? (previousCommitments[4] || 0) : 0;
      const currentWeekWNDOT = previousCommitments ? (previousCommitments[5] || 0) : 0;
      
      // Calculate scores
      const wndScore = totalTasks > 0 ? ((completedTasks / totalTasks) * 100) - 100 : -100;
      const wndotScore = completedTasks > 0 ? ((onTimeTasks / completedTasks) * 100) - 100 : -100;
      
      // Get current week commitments (for "Next Commitment" - the week being viewed)
      const currentCommitments = workCommitments.find(commitment => 
        commitment[0] === email && commitment[1] === selectedWeekNumber
      );
      
      results.push({
        userId: email,
        name: userGroup.name,
        currentWeekScoreWND: currentWeekWND,
        totalTasks: totalTasks,
        totalCompletedTasks: completedTasks,
        wndScore: Math.round(wndScore * 100) / 100,
        nextCommitmentWND: currentCommitments ? (currentCommitments[4] || '') : '',
        currentWeekScoreWNDOT: currentWeekWNDOT,
        totalCompleteTasks: completedTasks,
        onTimeDoneTasks: onTimeTasks,
        wndotScore: Math.round(wndotScore * 100) / 100,
        nextCommitmentWNDOT: currentCommitments ? (currentCommitments[5] || '') : '',
        weekNumber: selectedWeekNumber
      });
    });
    
    return { success: true, data: results };
  } catch (error) {
    console.error("Error calculating MIS scores:", error);
    return { error: "Failed to calculate MIS scores: " + error.toString() };
  }
}

/**
 * Get week number for a date
 */
function getWeekNumber(date) {
  const weekMapData = getWeekMappingData();
  
  if (weekMapData.length > 0) {
    // Use custom week mapping
    for (let i = 0; i < weekMapData.length; i++) {
      const startDate = parseFlexibleDate(weekMapData[i][0]);
      const endDate = parseFlexibleDate(weekMapData[i][1]);
      if (date >= startDate && date <= endDate) {
        return weekMapData[i][2];
      }
    }
  }
  
  // Default week calculation (starting from Jan 1)
  const startOfYear = new Date(date.getFullYear(), 0, 1);
  const diffInTime = date.getTime() - startOfYear.getTime();
  const diffInDays = Math.ceil(diffInTime / (1000 * 3600 * 24));
  return Math.ceil(diffInDays / 7);
}

/**
 * Get process details for a specific user and date range
 */
function getProcessDetails(userEmail, startDate, endDate) {
  try {
    const misDataResult = getMISData(userEmail, 'user'); // Always filter to specific user
    if (misDataResult.error) {
      return misDataResult;
    }
    
    const misData = misDataResult.data;
    
    // Filter by date range - ensure we include the full day
    const filterStartDate = new Date(startDate);
    filterStartDate.setHours(0, 0, 0, 0);
    
    const filterEndDate = new Date(endDate);
    filterEndDate.setHours(23, 59, 59, 999);
    
    const filteredData = misData.filter(row => {
      if (!row[2]) return false; // Skip empty planned dates
      const plannedDate = parseFlexibleDate(row[2]);
      plannedDate.setHours(0, 0, 0, 0);
      return plannedDate >= filterStartDate && plannedDate <= filterEndDate;
    });
    
    // Group by process
    const processGroups = {};
    filteredData.forEach(row => {
      const processName = row[5]; // Process Name column
      
      if (!processGroups[processName]) {
        processGroups[processName] = [];
      }
      processGroups[processName].push(row);
    });
    
    // Calculate process metrics
    const results = [];
    Object.keys(processGroups).forEach(processName => {
      const tasks = processGroups[processName];
      const totalTasks = tasks.length;
      const completedTasks = tasks.filter(task => task[3] && task[3] !== '').length;
      const onTimeTasks = tasks.filter(task => {
        if (!task[3] || task[3] === '') return false;
        const actualDate = new Date(parseFlexibleDate(task[3]).getTime());
        const plannedDate = new Date(parseFlexibleDate(task[2]).getTime());
        if (isNaN(actualDate.getTime()) || isNaN(plannedDate.getTime())) return false;
        
        actualDate.setHours(0, 0, 0, 0);
        plannedDate.setHours(0, 0, 0, 0);
        return actualDate <= plannedDate;
      }).length;
      
      const taskScore = totalTasks > 0 ? ((completedTasks / totalTasks) * 100) - 100 : -100;
      const timeScore = completedTasks > 0 ? ((onTimeTasks / completedTasks) * 100) - 100 : -100;
      
      results.push({
        processName: processName,
        totalTasks: totalTasks,
        totalCompleted: completedTasks,
        taskScore: Math.round(taskScore * 100) / 100,
        totalCompleteTasks: completedTasks,
        onTimeDoneTasks: onTimeTasks,
        timeScore: Math.round(timeScore * 100) / 100
      });
    });
    
    return { success: true, data: results };
  } catch (error) {
    console.error("Error getting process details:", error);
    return { error: "Failed to get process details: " + error.toString() };
  }
}

/**
 * Save work commitments
 */
function saveWorkCommitments(userEmail, weekNumber, startDate, endDate, wndCommitment, wndotCommitment) {
  try {
    const externalSheetId = getExternalSheetId();
    if (!externalSheetId) {
      return { error: "External sheet ID not found" };
    }
    
    const externalSS = SpreadsheetApp.openById(externalSheetId);
    let commitmentSheet = externalSS.getSheetByName("workCommitments");
    
    // Create sheet if it doesn't exist
    if (!commitmentSheet) {
      commitmentSheet = externalSS.insertSheet("workCommitments");
      commitmentSheet.getRange(1, 1, 1, 6).setValues([
        ["UserId", "Week Number", "Start Date", "End Date", "Next Commitment (Work not done)", "Next Commitment (Work Done on Time)"]
      ]);
    }
    
    const data = commitmentSheet.getDataRange().getValues();
    
    // Find existing row for this user and week
    let rowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === userEmail && data[i][1] == weekNumber) {
        rowIndex = i + 1; // Convert to 1-based index
        break;
      }
    }
    
    const newRow = [userEmail, parseInt(weekNumber), startDate, endDate, wndCommitment, wndotCommitment];
    
    if (rowIndex > 0) {
      // Update existing row
      commitmentSheet.getRange(rowIndex, 1, 1, 6).setValues([newRow]);
    } else {
      // Add new row
      commitmentSheet.appendRow(newRow);
    }
    
    return { success: true, message: "Commitments saved successfully" };
  } catch (error) {
    console.error("Error saving work commitments:", error);
    return { error: "Failed to save commitments: " + error.toString() };
  }
}

/**
 * Get available options for the "Assign By" dropdown
 * Filter options based on the assignment date (Due Date)
 */
function getAssignByOptions(startDate, endDate) {
  try {
    const externalSheetId = getExternalSheetId();
    if (!externalSheetId) return { error: "External sheet ID not found" };
    
    const externalSS = SpreadsheetApp.openById(externalSheetId);
    let options = new Set();
    
    // Check delegation data only (MIS Score shouldn't use Assign By)
    const delSheet = externalSS.getSheetByName("deligation_data");
    if (delSheet) {
      const data = delSheet.getDataRange().getValues();
      const headers = data[0] || [];
      const assignByIndex = headers.findIndex(h => String(h).toLowerCase().trim() === 'assign by');
      const dueDateIndex = 4; // Due Date column
      
      if (assignByIndex !== -1) {
        let filterStartDate = null;
        let filterEndDate = null;
        
        if (startDate && endDate) {
          filterStartDate = new Date(startDate);
          filterStartDate.setHours(0, 0, 0, 0);
          filterEndDate = new Date(endDate);
          filterEndDate.setHours(23, 59, 59, 999);
        }
        
        for (let i = 1; i < data.length; i++) {
          let dateInRange = true;
          const rawDate = data[i][dueDateIndex];
          
          if (filterStartDate && filterEndDate) {
            if (rawDate && String(rawDate).trim() !== '') {
              const dueDate = parseFlexibleDate(rawDate);
              dueDate.setHours(0, 0, 0, 0);
              if (dueDate < filterStartDate || dueDate > filterEndDate) {
                dateInRange = false;
              }
            } else {
              // Skip empty dates if a date range is provided
              dateInRange = false;
            }
          }
          
          if (dateInRange) {
            const val = data[i][assignByIndex];
            if (val && String(val).trim() !== '') {
              options.add(String(val).trim());
            }
          }
        }
      }
    }
    
    return { success: true, data: Array.from(options).sort() };
  } catch (error) {
    console.error("Error getting Assign By options:", error);
    return { error: error.toString() };
  }
}

/**
 * Get all available weeks for dropdown
 */
function getAvailableWeeks() {
  try {
    const weekMapData = getWeekMappingData();
    
    if (weekMapData.length > 0) {
      // Use custom week mapping
      return weekMapData.map(row => ({
        weekNumber: row[2],
        startDate: formatDateForInput(parseFlexibleDate(row[0])),
        endDate: formatDateForInput(parseFlexibleDate(row[1])),
        label: `Week ${row[2]} (${formatDateForDisplay(parseFlexibleDate(row[0]))} - ${formatDateForDisplay(parseFlexibleDate(row[1]))})`
      }));
    } else {
      // Generate default weeks for current year
      const currentYear = new Date().getFullYear();
      const weeks = [];
      
      // Start from the first Monday of the year
      const jan1 = new Date(currentYear, 0, 1);
      const jan1DayOfWeek = jan1.getDay();
      const firstMonday = new Date(currentYear, 0, 1 + (jan1DayOfWeek === 0 ? 1 : 8 - jan1DayOfWeek));
      
      for (let week = 1; week <= 52; week++) {
        const startDate = new Date(firstMonday);
        startDate.setDate(firstMonday.getDate() + (week - 1) * 7);
        
        const endDate = new Date(startDate);
        endDate.setDate(startDate.getDate() + 6);
        
        weeks.push({
          weekNumber: week,
          startDate: formatDateForInput(startDate),
          endDate: formatDateForInput(endDate),
          label: `Week ${week} (${formatDateForDisplay(startDate)} - ${formatDateForDisplay(endDate)})`
        });
      }
      
      return weeks;
    }
  } catch (error) {
    console.error("Error getting available weeks:", error);
    // Return at least current week as fallback
    const today = new Date();
    const monday = new Date(today);
    const dayOfWeek = today.getDay();
    const mondayOffset = dayOfWeek === 0 ? -6 : 1 - dayOfWeek;
    monday.setDate(today.getDate() + mondayOffset);
    
    const sunday = new Date(monday);
    sunday.setDate(monday.getDate() + 6);
    
    return [{
      weekNumber: 1,
      startDate: formatDateForInput(monday),
      endDate: formatDateForInput(sunday),
      label: `Week 1 (${formatDateForDisplay(monday)} - ${formatDateForDisplay(sunday)})`
    }];
  }
}

/**
 * Helper function to format date for input fields (YYYY-MM-DD)
 */
function formatDateForInput(date) {
  // Use local timezone instead of UTC to avoid date shifts
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

/**
 * Helper function to format date for display (DD/MM/YYYY)
 */
function formatDateForDisplay(date) {
  // Use consistent local date formatting
  const day = String(date.getDate()).padStart(2, '0');
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const year = date.getFullYear();
  return `${day}/${month}/${year}`;
}

/**
 * Get MIS Score page HTML
 */
function getMISScorePageHtml(userName, role) {
  const template = HtmlService.createTemplateFromFile('MISScorePage');
  template.userName = userName;
  template.role = role;
  
  return template.evaluate().getContent();
}

/**
 * Get Internal Chat page HTML
 */
function getInternalChatPageHtml(userName, role) {
  const template = HtmlService.createTemplateFromFile('internalChat');
  const setup = getSetupData();
  template.companyName = setup.companyName;
  template.logoUrl = setup.logoUrl;
  template.navbarColor = setup.navbarColor || '#1A7499';
  template.sidebarColor = setup.sidebarColor || '#1A7499';
  template.themeColor = setup.themeColor || '#1A7499';
  template.textColor = setup.textColor || '#ffffff';
  template.buttonColor = setup.buttonColor || '#1A7499';
  template.hyperlinkUrlColor = setup.hyperlinkUrlColor || setup.themeColor || '#1A7499';
  template.menuBtnColor = setup.menuBtnColor || '#527BB1';
  template.showExpiryDate = setup.showExpiryDate !== undefined ? setup.showExpiryDate : true;
  template.showCompanyTag = setup.showCompanyTag !== undefined ? setup.showCompanyTag : true;
  template.userName = userName;
  template.role = role;
  
  return template.evaluate().getContent();
}

// ============================================
// USER MANAGEMENT FUNCTIONS
// ============================================

/**
 * Get all users from the User sheet
 * Returns user data excluding sensitive password info for display
 */
// ... (previous functions remain unchanged)

/**
 * Get all users from the User sheet
 * Returns user data excluding sensitive password info for display
 */
function getUsersData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const userSheet = ss.getSheetByName("User");
    
    if (!userSheet) {
      return { error: "User sheet not found" };
    }
    
    const data = userSheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      return { success: true, users: [] };
    }
    
    // Skip header row, map to user objects
    // Columns: User ID, Password, Display Name, Role, Manager, Number, Metrics Visibility, Profile Picture, DOB, Joining Date
    const users = data.slice(1).map(row => ({
      userId: row[0] || '',
      password: row[1] || '',
      displayName: row[2] || '',
      role: row[3] || '',
      manager: row[4] || '',
      mobileNumber: row[5] || '',
      metricsVisible: row[6] || '',
      profilePicture: row[7] || '',
      dob: formatDate(row[8]) || '',
      joiningDate: formatDate(row[9]) || ''
    }));
    
    return { success: true, users: users };
  } catch (error) {
    Logger.log("Error in getUsersData: " + error);
    return { error: "Failed to fetch users: " + error.toString() };
  }
}

/**
 * Get all menus and their buttons from Master Sheet and Create Button
 * This will be used to build the permission checkboxes
 */
function getAllMenusAndButtons() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const masterSheet = ss.getSheetByName("Master Sheet");
    const createButtonSheet = ss.getSheetByName("Create Button");
    
    if (!masterSheet) {
      return { error: "Master Sheet not found" };
    }
    
    // Read Master Sheet to get all submenus
    const masterData = masterSheet.getRange(2, 1, masterSheet.getLastRow() - 1, 3).getValues();
    
    // Group by mainMenu -> subMenus
    const menuStructure = {};
    masterData.forEach(row => {
      const mainMenu = String(row[0]).trim();
      const subMenu = String(row[1]).trim();
      
      if (!mainMenu || !subMenu) return;
      
      if (!menuStructure[mainMenu]) {
        menuStructure[mainMenu] = new Set();
      }
      menuStructure[mainMenu].add(subMenu);
    });
    
    // Convert Sets to Arrays for JSON serialization
    const menus = {};
    for (let mainMenu in menuStructure) {
      menus[mainMenu] = Array.from(menuStructure[mainMenu]);
    }
    
    // Read Create Button sheet to get all buttons per submenu
    const buttons = {};
    if (createButtonSheet) {
      const lastRowBtn = createButtonSheet.getLastRow();
      if (lastRowBtn >= 2) {
        const buttonData = createButtonSheet.getRange(2, 1, lastRowBtn - 1, 4).getValues();
        
        buttonData.forEach(row => {
          const bMenu = String(row[0]).trim();
          const bSub = String(row[1]).trim();
          const bName = String(row[2]).trim();
          
          if (!bMenu || !bSub || !bName) return;
          
          const key = bMenu + "||" + bSub;
          if (!buttons[key]) {
            buttons[key] = [];
          }
          buttons[key].push(bName);
        });
      }
    }
    
    return { success: true, menus: menus, buttons: buttons };
  } catch (error) {
    Logger.log("Error in getAllMenusAndButtons: " + error);
    return { error: "Failed to fetch menus and buttons: " + error.toString() };
  }
}

/**
 * Create a new user and set up their permissions
 * @param {Object} userData - User information
 * @param {Array} permissions - Array of permission objects {mainMenu, subMenu, buttons: []}
 */
function createNewUser(userData, permissions) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const userSheet = ss.getSheetByName("User");
    const permissionSheet = ss.getSheetByName("Permission");
    
    if (!userSheet || !permissionSheet) {
      return { error: "Required sheets not found" };
    }
    
    // Check if user already exists
    const existingUsers = userSheet.getDataRange().getValues();
    for (let i = 1; i < existingUsers.length; i++) {
      if (existingUsers[i][0] === userData.userId) {
        return { error: "User with this email already exists" };
      }
    }

    // Handle File Upload to Drive if present
    let profilePictureUrl = '';
    if (userData.fileData && userData.fileData.content) {
      try {
        const contentType = userData.fileData.mimeType || 'application/octet-stream';
        const blob = Utilities.newBlob(
          Utilities.base64Decode(userData.fileData.content), 
          contentType, 
          userData.fileData.name || 'ProfilePicture'
        );
        
        // Create file in specific folder for profile pictures
        const PROFILE_PICTURES_FOLDER_ID = (SpreadsheetApp.getActiveSpreadsheet().getSheetByName("SetUP") || SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Setup")).getRange("B4").getValue();
        const folder = DriveApp.getFolderById(PROFILE_PICTURES_FOLDER_ID);
        const file = folder.createFile(blob);
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        
        // We use getUrl() which returns the preview link. 
        // The frontend 'getThumbnailImageUrl' function extracts the ID from this to convert to a thumbnail.
        profilePictureUrl = file.getUrl(); 
      } catch (fileError) {
        console.error('Error uploading file:', fileError);
        return { error: "Failed to upload profile picture: " + fileError.toString() };
      }
    }
    
    // Add user to User sheet
    // Columns: User ID, Password, Display Name, Role, Manager, Number, Metrics Visibility, Profile Picture, DOB, Joining Date
    userSheet.appendRow([
      userData.userId,
      userData.password,
      userData.displayName,
      userData.role ? String(userData.role).toLowerCase() : 'user',
      userData.manager || '',
      userData.mobileNumber || '',
      userData.metricsVisible || 'No', 
      profilePictureUrl || '',
      userData.dob || '',
      userData.joiningDate || ''
    ]);
    
    // Add permissions to Permission sheet
    permissions.forEach(perm => {
      const buttonNames = perm.buttons && perm.buttons.length > 0 
        ? perm.buttons.join(', ') 
        : '';
      
      permissionSheet.appendRow([
        userData.userId,
        perm.mainMenu,
        perm.subMenu,
        buttonNames,
        perm.accessType || ''
      ]);
    });
    
    // Sync permissions to manager / HOD if specified
    if (userData.manager) {
      syncManagerPermissions(userData.manager, permissions, ss);
    }
    
    return { success: true, message: "User created successfully" };
  } catch (error) {
    Logger.log("Error in createNewUser: " + error);
    return { error: "Failed to create user: " + error.toString() };
  }
}

/**
 * Update an existing user
 */
function updateUser(userData, permissions) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const userSheet = ss.getSheetByName("User");
    const permissionSheet = ss.getSheetByName("Permission");
    
    if (!userSheet || !permissionSheet) {
      return { error: "Required sheets not found" };
    }
    
    const data = userSheet.getDataRange().getValues();
    let rowIndex = -1;
    let existingRow = [];
    
    // Find user row (skip header)
    for (let i = 1; i < data.length; i++) {
        // Compare User ID (Email)
      if (String(data[i][0]).toLowerCase() === String(userData.userId).toLowerCase()) {
        rowIndex = i + 1; // 1-based index
        existingRow = data[i];
        break;
      }
    }
    
    if (rowIndex === -1) {
      return { error: "User not found" };
    }

    // Handle File Upload: 
    // If new file content is provided, upload and get new URL.
    // If NOT provided, keep the existing URL (index 7).
    let profilePictureUrl = existingRow[7]; 
    
    if (userData.fileData && userData.fileData.content) {
      try {
        const contentType = userData.fileData.mimeType || 'application/octet-stream';
        const blob = Utilities.newBlob(
          Utilities.base64Decode(userData.fileData.content), 
          contentType, 
          userData.fileData.name || 'ProfilePicture'
        );
        // Create file in specific folder for profile pictures
        const PROFILE_PICTURES_FOLDER_ID = (SpreadsheetApp.getActiveSpreadsheet().getSheetByName("SetUP") || SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Setup")).getRange("B4").getValue();
        const folder = DriveApp.getFolderById(PROFILE_PICTURES_FOLDER_ID);
        const file = folder.createFile(blob);
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        profilePictureUrl = file.getUrl();
      } catch (fileError) {
        console.error('Error uploading file:', fileError);
        return { error: "Failed to upload new profile picture: " + fileError.toString() };
      }
    }

    // Update User Sheet Row
    // Columns: User ID, Password, Display Name, Role, Manager, Number, Metrics Visibility, Profile Picture, DOB, Joining Date
    // We update all fields except User ID (assuming Email is immutable key for now)
    const updatedRow = [
      userData.userId, 
      userData.password || existingRow[1], // Update password if sent, else keep existing? usually we should probably just update it if it's there. 
      userData.displayName,
      userData.role ? String(userData.role).toLowerCase() : existingRow[3],
      userData.manager,
      userData.mobileNumber,
      userData.metricsVisible,
      profilePictureUrl,
      userData.dob !== undefined ? userData.dob : (existingRow[8] || ''),
      userData.joiningDate !== undefined ? userData.joiningDate : (existingRow[9] || '')
    ];
    
    // Set values for the row (startRow, startCol, numRows, numCols)
    userSheet.getRange(rowIndex, 1, 1, 10).setValues([updatedRow]);
    
    // Update Permissions: Sync instead of Delete/Add (unless deactivating)
    if (userData.role && userData.role.toLowerCase() !== 'deactivate') {
      const permData = permissionSheet.getDataRange().getValues();
      const userEmail = String(userData.userId).toLowerCase();
      
      // Find row indices for existing permissions of this user
      const existingPermIndices = [];
      for (let i = 1; i < permData.length; i++) {
        if (String(permData[i][0]).toLowerCase() === userEmail) {
          existingPermIndices.push(i + 1); // 1-based index
        }
      }
      
      // Synchronize permissions
      const newPerms = permissions || [];
      const countExisting = existingPermIndices.length;
      const countNew = newPerms.length;
      
      // 1. Update existing rows as much as possible
      const updateCount = Math.min(countExisting, countNew);
      for (let i = 0; i < updateCount; i++) {
        const rowInd = existingPermIndices[i];
        const perm = newPerms[i];
        const buttonNames = perm.buttons && perm.buttons.length > 0 ? perm.buttons.join(', ') : '';
        const rowData = [userData.userId, perm.mainMenu, perm.subMenu, buttonNames, perm.accessType || ''];
        permissionSheet.getRange(rowInd, 1, 1, 5).setValues([rowData]);
      }
      
      // 2. Handle mismatch (Delete extras or Add missing)
      if (countExisting > countNew) {
        // Delete extra rows from BOTTOM to TOP to keep indices valid
        for (let i = countExisting - 1; i >= updateCount; i--) {
          permissionSheet.deleteRow(existingPermIndices[i]);
        }
      } else if (countNew > countExisting) {
        // Append missing rows
        for (let i = updateCount; i < countNew; i++) {
          const perm = newPerms[i];
          const buttonNames = perm.buttons && perm.buttons.length > 0 ? perm.buttons.join(', ') : '';
          const rowData = [userData.userId, perm.mainMenu, perm.subMenu, buttonNames, perm.accessType || ''];
          permissionSheet.appendRow(rowData);
        }
      }
    } else {
      // If deactivating, delete all permissions (as per current behavior)
      const permData = permissionSheet.getDataRange().getValues();
      for (let i = permData.length - 1; i >= 1; i--) {
        if (String(permData[i][0]).toLowerCase() === String(userData.userId).toLowerCase()) {
          permissionSheet.deleteRow(i + 1);
        }
      }
    }
    
    // Sync permissions to manager / HOD if specified (and not deactivating)
    if (userData.manager && (!userData.role || userData.role.toLowerCase() !== 'deactivate')) {
      syncManagerPermissions(userData.manager, permissions, ss);
    }
    
    return { success: true, message: "User updated successfully" };
    
  } catch (error) {
    Logger.log("Error in updateUser: " + error);
    return { error: "Failed to update user: " + error.toString() };
  }
}

/**
 * Ensures the manager/HOD has all permissions assigned to the subordinate.
 * If manager doesn't have a permission (menu, submenu, action buttons, or access type),
 * it is added/merged into the manager's permissions in the Permission sheet.
 */
function syncManagerPermissions(managerIdentifier, permissions, ss) {
  try {
    if (!managerIdentifier || !permissions || permissions.length === 0) return;
    
    if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();
    const userSheet = ss.getSheetByName("User");
    const permissionSheet = ss.getSheetByName("Permission");
    
    if (!permissionSheet) return;
    
    // 1. Resolve manager's canonical User ID (email)
    let managerUserId = String(managerIdentifier).trim();
    if (userSheet) {
      const userData = userSheet.getDataRange().getValues();
      for (let i = 1; i < userData.length; i++) {
        const uId = String(userData[i][0] || '').trim();
        const dName = String(userData[i][2] || '').trim();
        if (uId.toLowerCase() === managerUserId.toLowerCase() || (dName && dName.toLowerCase() === managerUserId.toLowerCase())) {
          managerUserId = uId; // Canonical email
          break;
        }
      }
    }
    
    if (!managerUserId) return;
    
    // 2. Load existing permissions for this manager
    const permData = permissionSheet.getDataRange().getValues();
    const managerPermMap = {}; // key: "mainMenu||subMenu" -> { rowIndex, mainMenu, subMenu, buttons: [], accessType }
    
    for (let i = 1; i < permData.length; i++) {
      if (String(permData[i][0]).trim().toLowerCase() === managerUserId.toLowerCase()) {
        const mMenu = String(permData[i][1] || '').trim();
        const sMenu = String(permData[i][2] || '').trim();
        const key = mMenu.toLowerCase() + '||' + sMenu.toLowerCase();
        const btns = permData[i][3] ? String(permData[i][3]).split(',').map(s => s.trim()).filter(Boolean) : [];
        const accType = String(permData[i][4] || '').trim();
        
        managerPermMap[key] = {
          rowIndex: i + 1, // 1-based index in sheet
          mainMenu: mMenu,
          subMenu: sMenu,
          buttons: btns,
          accessType: accType
        };
      }
    }
    
    // 3. For each permission assigned to the user, ensure manager has it
    permissions.forEach(perm => {
      if (!perm.mainMenu || !perm.subMenu) return;
      
      const mMenu = String(perm.mainMenu).trim();
      const sMenu = String(perm.subMenu).trim();
      const key = mMenu.toLowerCase() + '||' + sMenu.toLowerCase();
      const subButtons = Array.isArray(perm.buttons) ? perm.buttons.map(b => String(b).trim()).filter(Boolean) : [];
      const subAccessType = String(perm.accessType || '').trim();
      
      if (!managerPermMap[key]) {
        // Manager does not have this menu/submenu at all -> Append new row
        const buttonStr = subButtons.join(', ');
        permissionSheet.appendRow([
          managerUserId,
          mMenu,
          sMenu,
          buttonStr,
          subAccessType
        ]);
        // Update map so subsequent loop items recognize it
        managerPermMap[key] = {
          rowIndex: permissionSheet.getLastRow(),
          mainMenu: mMenu,
          subMenu: sMenu,
          buttons: subButtons,
          accessType: subAccessType
        };
      } else {
        // Manager already has this menu/submenu -> Check if missing any buttons or accessType
        const existing = managerPermMap[key];
        let hasChanges = false;
        
        const mergedButtons = [...existing.buttons];
        subButtons.forEach(btn => {
          if (!mergedButtons.some(b => b.toLowerCase() === btn.toLowerCase())) {
            mergedButtons.push(btn);
            hasChanges = true;
          }
        });
        
        let mergedAccessType = existing.accessType;
        if (subAccessType.toLowerCase() === 'full' && mergedAccessType.toLowerCase() !== 'full') {
          mergedAccessType = 'Full';
          hasChanges = true;
        }
        
        if (hasChanges) {
          permissionSheet.getRange(existing.rowIndex, 1, 1, 5).setValues([[
            managerUserId,
            existing.mainMenu,
            existing.subMenu,
            mergedButtons.join(', '),
            mergedAccessType
          ]]);
          existing.buttons = mergedButtons;
          existing.accessType = mergedAccessType;
        }
      }
    });
  } catch (err) {
    Logger.log("Error in syncManagerPermissions: " + err);
  }
}

/**
 * Get detailed user information for the profile update section
 * @param {string} email - The email/user ID of the user
 */
function getServerUserData(email) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const userSheet = ss.getSheetByName("User");
    
    if (!userSheet) {
      return { error: "User sheet not found" };
    }
    
    const data = userSheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
        // Match by email
      if (String(data[i][0]).toLowerCase() === String(email).toLowerCase()) {
        const row = data[i];
        return {
          success: true,
          userData: {
            userId: row[0] || '',
            password: row[1] || '',
            displayName: row[2] || '',
            role: row[3] || '',
            manager: row[4] || '',
            mobileNumber: row[5] || '',
            metricsVisible: row[6] || '',
            profilePicture: row[7] || ''
          }
        };
      }
    }
    
    return { error: "User not found" };
  } catch (error) {
    Logger.log("Error in getServerUserData: " + error);
    return { error: "Failed to fetch user data: " + error.toString() };
  }
}

/**
 * Specifically update user profile fields and sync dependencies
 * @param {string} oldEmail - The current email used as a key
 * @param {Object} userData - The new user data fields
 */
function updateProfileData(oldEmail, userData) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const userSheet = ss.getSheetByName("User");
    const permissionSheet = ss.getSheetByName("Permission");
    
    if (!userSheet) return { error: "User sheet not found" };
    
    const data = userSheet.getDataRange().getValues();
    let rowIndex = -1;
    let existingRow = [];
    
    // Find user row
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).toLowerCase() === String(oldEmail).toLowerCase()) {
        rowIndex = i + 1;
        existingRow = data[i];
        break;
      }
    }
    
    if (rowIndex === -1) return { error: "User not found" };

    // Handle profile picture update if content is provided
    let profilePictureUrl = existingRow[7];
    if (userData.fileData && userData.fileData.content) {
      const folderId = (ss.getSheetByName("SetUP") || ss.getSheetByName("Setup")).getRange("B4").getValue();
      const folder = DriveApp.getFolderById(folderId);
      const blob = Utilities.newBlob(
        Utilities.base64Decode(userData.fileData.content),
        userData.fileData.mimeType || 'application/octet-stream',
        userData.fileData.name || 'ProfilePicture'
      );
      const file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      profilePictureUrl = file.getUrl();
    }

    // Update the row
    // Columns: User ID, Password, Display Name, Role, Manager, Number, Metrics Visibility, Profile Picture
    const updatedRow = [
      userData.userId,       // This might be the new email
      userData.password,
      userData.displayName,
      existingRow[3],       // Keep original role
      userData.manager,
      userData.mobileNumber,
      existingRow[6],       // Keep original metrics visibility
      profilePictureUrl
    ];
    
    userSheet.getRange(rowIndex, 1, 1, 8).setValues([updatedRow]);

    // If email changed, we MUST update the Permission sheet as well
    if (String(oldEmail).toLowerCase() !== String(userData.userId).toLowerCase()) {
      if (permissionSheet) {
        const permData = permissionSheet.getDataRange().getValues();
        for (let i = 1; i < permData.length; i++) {
          if (String(permData[i][0]).toLowerCase() === String(oldEmail).toLowerCase()) {
            permissionSheet.getRange(i + 1, 1).setValue(userData.userId);
          }
        }
      }
    }
    
    return { 
      success: true, 
      message: "Profile updated successfully",
      newUserId: userData.userId,
      newDisplayName: userData.displayName,
      newProfilePictureUrl: profilePictureUrl
    };
    
  } catch (error) {
    Logger.log("Error in updateProfileData: " + error);
    return { error: "Failed to update profile: " + error.toString() };
  }
}

/**
 * Get permissions for a specific user
 */
function getUserPermissions(userId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const permissionSheet = ss.getSheetByName("Permission");
    
    if (!permissionSheet) return { success: true, permissions: [] };
    
    const data = permissionSheet.getDataRange().getValues();
    const permissions = [];
    
    // Skip header
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).toLowerCase() === String(userId).toLowerCase()) {
        // Row: User, Main Menu, Sub Menu, Button Names, Access Type
        permissions.push({
          mainMenu: data[i][1],
          subMenu: data[i][2],
          buttons: data[i][3] ? String(data[i][3]).split(',').map(s => s.trim()) : [],
          accessType: data[i][4]
        });
      }
    }
    
    return { success: true, permissions: permissions };
  } catch (error) {
    return { error: "Failed to fetch user permissions: " + error.toString() };
  }
}

/**
 * Delete a user and all their permissions
 * @param {string} userId - The email/user ID to delete
 */
function deleteUser(userId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const userSheet = ss.getSheetByName("User");
    const permissionSheet = ss.getSheetByName("Permission");
    
    if (!userSheet) {
      return { error: "User sheet not found" };
    }
    
    // 1. Find and delete user from User sheet
    const userData = userSheet.getDataRange().getValues();
    let userRowIndex = -1;
    
    for (let i = 1; i < userData.length; i++) {
      if (String(userData[i][0]).toLowerCase() === String(userId).toLowerCase()) {
        userRowIndex = i + 1; // 1-based index
        break;
      }
    }
    
    if (userRowIndex === -1) {
      return { error: "User not found" };
    }
    
    // Delete user row
    userSheet.deleteRow(userRowIndex);
    
    // 2. Delete all permissions for this user
    if (permissionSheet) {
      const permData = permissionSheet.getDataRange().getValues();
      // Iterate backwards to delete rows safely
      for (let i = permData.length - 1; i >= 1; i--) {
        if (String(permData[i][0]).toLowerCase() === String(userId).toLowerCase()) {
          permissionSheet.deleteRow(i + 1);
        }
      }
    }
    
    return { success: true, message: "User deleted successfully" };
  } catch (error) {
    Logger.log("Error in deleteUser: " + error);
    return { error: "Failed to delete user: " + error.toString() };
  }
}
 
// ... (rest of the file)

/**
 * Get User Management page HTML
 */
function getUserManagementPageHtml(userName, role) {
  const template = HtmlService.createTemplateFromFile('UserManagement');
  template.userName = userName;
  template.role = role;
  
  return template.evaluate().getContent();
}

// Add after the existing MIS functions

/**
 * Get delegation data from external sheet
 */
function getDelegationData(userName, role) {
  try {
    const externalSheetId = getExternalSheetId();
    if (!externalSheetId) {
      return { error: "External sheet ID not found in SetUP sheet cell B3" };
    }
    
    const externalSS = SpreadsheetApp.openById(externalSheetId);
    const dataSheet = externalSS.getSheetByName("deligation_data");
    
    if (!dataSheet) {
      return { error: "Delegation data sheet not found in external spreadsheet" };
    }
    
    const data = dataSheet.getDataRange().getValues();
    if (data.length <= 1) {
      return { success: true, data: [] };
    }
    
    // Filter data based on user role and hierarchy
    let filteredData = data.slice(1); // Remove header
    
    const checkRole = String(role || '').toLowerCase().trim();
    if (checkRole !== 'admin') {
      const hierarchy = getSubordinateHierarchy(userName);
      const allowedEmails = new Set(hierarchy.allowedEmails.map(e => e.toLowerCase()));
      const allowedNames = new Set(hierarchy.allowedNames.map(n => n.toLowerCase()));

      filteredData = filteredData.filter(row => {
        const rowEmail = String(row[1] || '').toLowerCase().trim(); // Column B is Email
        const rowAssignTo = String(row[2] || '').toLowerCase().trim(); // Column C is Assign To
        return (rowEmail && allowedEmails.has(rowEmail)) || 
               (rowAssignTo && allowedNames.has(rowAssignTo)) || 
               rowEmail === String(userName).toLowerCase().trim();
      });
    }
    
    return { success: true, data: filteredData, headers: data[0] };
  } catch (error) {
    console.error("Error getting delegation data:", error);
    return { error: "Failed to retrieve delegation data: " + error.toString() };
  }
}

/**
 * Get delegation work commitments data
 */
function getDelegationWorkCommitments() {
  try {
    const externalSheetId = getExternalSheetId();
    if (!externalSheetId) return [];
    
    const externalSS = SpreadsheetApp.openById(externalSheetId);
    const commitmentSheet = externalSS.getSheetByName("deligation_workCommitments");
    
    if (!commitmentSheet) {
      return []; // Return empty array if sheet doesn't exist
    }
    
    const data = commitmentSheet.getDataRange().getValues();
    return data.length > 1 ? data.slice(1) : []; // Remove header if exists
  } catch (error) {
    console.error("Error getting delegation work commitments:", error);
    return [];
  }
}

/**
 * Calculate delegation scores for dashboard
 */
function calculateDelegationScores(userName, role, startDate, endDate, assignByFilter) {
  try {
    const delegationDataResult = getDelegationData(userName, role);
    if (delegationDataResult.error) {
      return delegationDataResult;
    }
    
    const delegationData = delegationDataResult.data;
    const workCommitments = getDelegationWorkCommitments();
    
    // Parse dates
    const filterStartDate = new Date(startDate);
    filterStartDate.setHours(0, 0, 0, 0);
    
    const filterEndDate = new Date(endDate);
    filterEndDate.setHours(23, 59, 59, 999);
    
    // Filter data by date range (Due Date column - index 4)
    const assignByIndex = delegationDataResult.headers ? delegationDataResult.headers.findIndex(h => String(h).toLowerCase().trim() === 'assign by') : -1;
    
    const filteredData = delegationData.filter(row => {
      if (!row[4]) return false; // Skip empty due dates
      const dueDate = parseFlexibleDate(row[4]);
      dueDate.setHours(0, 0, 0, 0);
      const dateInRange = dueDate >= filterStartDate && dueDate <= filterEndDate;
      
      let assignByMatch = true;
      if (assignByFilter && assignByIndex !== -1) {
        assignByMatch = String(row[assignByIndex]).trim() === assignByFilter;
      }
      
      return dateInRange && assignByMatch;
    });
    
    // Group by user
    const userGroups = {};
    filteredData.forEach(row => {
      const email = row[1]; // Email column
      const assignTo = row[2]; // Assign to column
      
      if (!userGroups[email]) {
        userGroups[email] = {
          email: email,
          name: assignTo,
          tasks: []
        };
      }
      userGroups[email].tasks.push(row);
    });
    
    // Calculate scores for each user
    const results = [];
    const selectedWeekNumber = getWeekNumber(filterStartDate);
    const previousWeekNumber = selectedWeekNumber - 1;
    
    Object.keys(userGroups).forEach(email => {
      const userGroup = userGroups[email];
      const tasks = userGroup.tasks;
      
      // Calculate task counts
      const totalTasks = tasks.length;
      const completedTasks = tasks.filter(task => {
        const status = String(task[9] || '').toLowerCase().trim();
        return status === 'complete' || status === 'completed';
      }).length;
      const pendingTasks = tasks.filter(task => String(task[9] || '').toLowerCase().trim() === 'pending').length;
      const shiftedTasks = tasks.filter(task => String(task[9] || '').toLowerCase().trim() === 'shifted').length;
      
      // Calculate scores for completed and shifted tasks only
      const completedAndShiftedTasks = tasks.filter(task => {
        const status = String(task[9] || '').toLowerCase().trim();
        return status === 'complete' || status === 'completed' || status === 'shifted';
      });
      const completedAndShiftedCount = completedAndShiftedTasks.length;
      
      let redScore = 0, yellowScore = 0, greenScore = 0;
      let redCount = 0, yellowCount = 0, greenCount = 0;

      if (completedAndShiftedCount > 0) {
        // Red: both revision 1 and 2 are non-empty
        redCount = completedAndShiftedTasks.filter(task => 
          task[5] && String(task[5]).trim() !== '' && task[6] && String(task[6]).trim() !== ''
        ).length;
        
        // Yellow: revision 1 is non-empty but revision 2 is empty
        yellowCount = completedAndShiftedTasks.filter(task => 
          task[5] && String(task[5]).trim() !== '' && (!task[6] || String(task[6]).trim() === '')
        ).length;
        
        // Green: both revision 1 and 2 are empty
        greenCount = completedAndShiftedTasks.filter(task => 
          (!task[5] || String(task[5]).trim() === '') && (!task[6] || String(task[6]).trim() === '')
        ).length;
        
        redScore = Math.round((redCount / completedAndShiftedCount) * 100 * 100) / 100;
        yellowScore = Math.round((yellowCount / completedAndShiftedCount) * 100 * 100) / 100;
        greenScore = Math.round((greenCount / completedAndShiftedCount) * 100 * 100) / 100;
      }
      
      // Get previous week commitments (for "Current Planned")
      const previousCommitments = workCommitments.find(commitment => 
        commitment[0] === email && commitment[1] === previousWeekNumber
      );
      
      const currentPlannedRed = previousCommitments ? (previousCommitments[4] || 0) : 0;
      const currentPlannedYellow = previousCommitments ? (previousCommitments[5] || 0) : 0;
      const currentPlannedGreen = previousCommitments ? (previousCommitments[6] || 0) : 0;
      
      // Get current week commitments (for "Next Committed")
      const currentCommitments = workCommitments.find(commitment => 
        commitment[0] === email && commitment[1] === selectedWeekNumber
      );
      
      results.push({
        userId: email,
        name: userGroup.name,
        currentPlannedRed: currentPlannedRed,
        currentPlannedYellow: currentPlannedYellow,
        currentPlannedGreen: currentPlannedGreen,
        currentScoreRed: redScore,
        currentScoreYellow: yellowScore,
        currentScoreGreen: greenScore,
        currentScoreRedCount: redCount,
        currentScoreYellowCount: yellowCount,
        currentScoreGreenCount: greenCount,
        totalTasks: totalTasks,
        completedTasks: completedTasks,
        pendingTasks: pendingTasks,
        shiftedTasks: shiftedTasks,
        nextCommittedRed: currentCommitments ? (currentCommitments[4] || '') : '',
        nextCommittedYellow: currentCommitments ? (currentCommitments[5] || '') : '',
        nextCommittedGreen: currentCommitments ? (currentCommitments[6] || '') : '',
        weekNumber: selectedWeekNumber
      });
    });
    
    return { success: true, data: results };
  } catch (error) {
    console.error("Error calculating delegation scores:", error);
    return { error: "Failed to calculate delegation scores: " + error.toString() };
  }
}

/**
 * Save delegation work commitments
 */
function saveDelegationWorkCommitments(userEmail, weekNumber, startDate, endDate, redCommitment, yellowCommitment, greenCommitment) {
  try {
    console.log('saveDelegationWorkCommitments called with:', {
      userEmail, weekNumber, startDate, endDate, redCommitment, yellowCommitment, greenCommitment
    });
    
    const externalSheetId = getExternalSheetId();
    if (!externalSheetId) {
      console.error('External sheet ID not found');
      return { error: "External sheet ID not found" };
    }
    
    console.log('External sheet ID:', externalSheetId);
    
    const externalSS = SpreadsheetApp.openById(externalSheetId);
    let commitmentSheet = externalSS.getSheetByName("deligation_workCommitments");
    
    // Create sheet if it doesn't exist
    if (!commitmentSheet) {
      console.log('Creating deligation_workCommitments sheet');
      commitmentSheet = externalSS.insertSheet("deligation_workCommitments");
      commitmentSheet.getRange(1, 1, 1, 7).setValues([
        ["UserId", "Week Number", "Start Date", "End Date", "Red Score", "Yellow Score", "Green Score"]
      ]);
    }
    
    const data = commitmentSheet.getDataRange().getValues();
    console.log('Existing data rows:', data.length);
    
    // Find existing row for this user and week
    let rowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === userEmail && data[i][1] == weekNumber) {
        rowIndex = i + 1; // Convert to 1-based index
        console.log('Found existing row at index:', rowIndex);
        break;
      }
    }
    
    const newRow = [userEmail, parseInt(weekNumber), startDate, endDate, redCommitment, yellowCommitment, greenCommitment];
    console.log('New row data:', newRow);
    
    if (rowIndex > 0) {
      // Update existing row
      console.log('Updating existing row');
      commitmentSheet.getRange(rowIndex, 1, 1, 7).setValues([newRow]);
    } else {
      // Add new row
      console.log('Adding new row');
      commitmentSheet.appendRow(newRow);
    }
    
    console.log('Save completed successfully');
    return { success: true, message: "Delegation commitments saved successfully" };
  } catch (error) {
    console.error("Error saving delegation work commitments:", error);
    return { error: "Failed to save delegation commitments: " + error.toString() };
  }
}
/**
 * Master Sheet Management Functions (Create Button)
 */

function getMasterSheetData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Master Sheet");
    if (!sheet) return { error: "Master Sheet not found" };
    
    if (sheet.getLastRow() < 2) return { success: true, data: [] };
    
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
    return { success: true, data: data };
  } catch (e) {
    return { error: e.toString() };
  }
}

function saveMasterSheetEntry(entryData) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Master Sheet");
    if (!sheet) return { error: "Master Sheet not found" };

    // const split = parseEntryViewable(entryData.entryViewable); 
    // No longer splitting. Save full string to col 6 (G), empty to col 7 (H).
    
    const newRow = [
      entryData.mainMenu,
      entryData.subMenu,
      entryData.sheetName,
      entryData.dbLink,
      entryData.externalId,
      entryData.rangeSpec,
      entryData.entryViewable, // Column G
      ""                       // Column H
    ];
    
    sheet.appendRow(newRow);
    return { success: true };
  } catch (e) {
    return { error: e.toString() };
  }
}

function updateMasterSheetEntry(entryData) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Master Sheet");
    if (!sheet) return { error: "Master Sheet not found" };

    const rowIndex = entryData.index + 2; // +1 for 0-indexing, +1 for header
    // const split = parseEntryViewable(entryData.entryViewable);
    
    const updatedRow = [
      entryData.mainMenu,
      entryData.subMenu,
      entryData.sheetName,
      entryData.dbLink,
      entryData.externalId,
      entryData.rangeSpec,
      entryData.entryViewable, // Column G
      ""                       // Column H
    ];
    
    sheet.getRange(rowIndex, 1, 1, 8).setValues([updatedRow]);
    return { success: true };
  } catch (e) {
    return { error: e.toString() };
  }
}

function deleteMasterSheetEntry(index) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Master Sheet");
    if (!sheet) return { error: "Master Sheet not found" };

    const rowIndex = index + 2;
    sheet.deleteRow(rowIndex);
    return { success: true };
  } catch (e) {
    return { error: e.toString() };
  }
}

/**
 * Helper to parse (a,b)(c,d) into {question: "a,b", table: "c,d"}
 */
function parseEntryViewable(str) {
  const result = { question: "", table: "" };
  if (!str) return result;
  
  // Look for parenthesis groups
  const matches = str.match(/\(([^)]+)\)/g);
  if (matches) {
    if (matches[0]) result.question = matches[0].replace(/[()]/g, '');
    if (matches[1]) result.table = matches[1].replace(/[()]/g, '');
  } else {
    // Fallback if no parenthesis, just put everything in question
    result.question = str;
  }
  return result;
}
/**
 * Create Button Sheet Management Functions
 */

function getCreateButtonData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Create Button");
    if (!sheet) return { error: "Create Button sheet not found" };
    
    if (sheet.getLastRow() < 2) return { success: true, data: [] };
    
    // Fetching 4 columns as seen in getAllMenusAndButtons
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
    return { success: true, data: data };
  } catch (e) {
    return { error: e.toString() };
  }
}

function saveCreateButtonEntry(entryData) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Create Button");
    if (!sheet) return { error: "Create Button sheet not found" };

    const newRow = [
      entryData.mainMenu,
      entryData.subMenu,
      entryData.buttonName,
      entryData.extra || "" // Column 4 placeholder
    ];
    
    sheet.appendRow(newRow);
    return { success: true };
  } catch (e) {
    return { error: e.toString() };
  }
}

function updateCreateButtonEntry(entryData) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Create Button");
    if (!sheet) return { error: "Create Button sheet not found" };

    const rowIndex = entryData.index + 2; 
    const updatedRow = [
      entryData.mainMenu,
      entryData.subMenu,
      entryData.buttonName,
      entryData.extra || ""
    ];
    
    sheet.getRange(rowIndex, 1, 1, 4).setValues([updatedRow]);
    return { success: true };
  } catch (e) {
    return { error: e.toString() };
  }
}

function deleteCreateButtonEntry(index) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Create Button");
    if (!sheet) return { error: "Create Button sheet not found" };

    const rowIndex = index + 2;
    sheet.deleteRow(rowIndex);
    return { success: true };
  } catch (e) {
    return { error: e.toString() };
  }
}

/**
 * Bulk Save Master Sheet Entries
 */
function saveBulkMasterSheetEntries(entries) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Master Sheet");
    if (!sheet) return { error: "Master Sheet not found" };

    const rowsToAdd = entries.map(entry => {
      // const split = parseEntryViewable(entry.entryViewable);
      return [
        entry.mainMenu,
        entry.subMenu,
        entry.sheetName,
        entry.dbLink,
        entry.externalId,
        entry.rangeSpec,
        entry.entryViewable, // Column G
        ""                   // Column H
      ];
    });

    if (rowsToAdd.length > 0) {
      const lastRow = sheet.getLastRow();
      sheet.getRange(lastRow + 1, 1, rowsToAdd.length, 8).setValues(rowsToAdd);
    }
    
    return { success: true };
  } catch (e) {
    return { error: e.toString() };
  }
}

/**
 * Bulk Save Create Button Entries
 */
function saveBulkCreateButtonEntries(entries) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Create Button");
    if (!sheet) return { error: "Create Button sheet not found" };

    const rowsToAdd = entries.map(entry => [
      entry.mainMenu,
      entry.subMenu,
      entry.buttonName,
      entry.extra || ""
    ]);

    if (rowsToAdd.length > 0) {
      const lastRow = sheet.getLastRow();
      sheet.getRange(lastRow + 1, 1, rowsToAdd.length, 4).setValues(rowsToAdd);
    }
    
    return { success: true };
  } catch (e) {
    return { error: e.toString() };
  }
}
function getDoerSheetDetails(userName, startDate, endDate, processName) {
    try {
      const externalSheetId = getExternalSheetId();
      if (!externalSheetId) return { error: "External sheet ID not found" };
      const externalSS = SpreadsheetApp.openById(externalSheetId);
      const dataSheet = externalSS.getSheetByName("data");
      if (!dataSheet) return { error: "Data sheet not found" };
      const sheetData = dataSheet.getDataRange().getDisplayValues();
      if (sheetData.length <= 1) return { success: true, data: {} };
      const headers = sheetData[0];
      let doerIdx = -1, emailIdx = -1, plannedIdx = -1, actualIdx = -1, delayIdx = -1, processIdx = -1, statusIdx = -1, taskIdIdx = -1, taskNameIdx = -1;
      headers.forEach((h, idx) => {
        const hStr = String(h).trim().toLowerCase();
        if (hStr === 'email') emailIdx = idx;
        else if (hStr === 'doer name') doerIdx = idx;
        else if (hStr === 'planned') plannedIdx = idx;
        else if (hStr === 'actual') actualIdx = idx;
        else if (hStr === 'delay') delayIdx = idx;
        else if (hStr === 'process name') processIdx = idx;
        else if (hStr === 'status') statusIdx = idx;
        else if (hStr === 'task id') taskIdIdx = idx;
        else if (hStr === 'task name') taskNameIdx = idx;
      });
      if (doerIdx === -1) doerIdx = emailIdx;
      if (doerIdx === -1) doerIdx = 1;
      const targetHeaders = ["Planned", "Actual", "Delay", "Process Name", "Task Id", "Task Name", "Status"];
      const results = {
        "All Task": { headers: targetHeaders, data: [] },
        "On Time Done": { headers: targetHeaders, data: [] },
        "Pending Task": { headers: targetHeaders, data: [] },
        "Delay Completed": { headers: targetHeaders, data: [] },
        "Pending Task till Last week": { headers: targetHeaders, data: [] }
      };
      const searchName = String(userName).toLowerCase().trim();
      let filterStartDate = null, filterEndDate = null;
      if (startDate && endDate) {
        filterStartDate = new Date(startDate);
        filterStartDate.setHours(0, 0, 0, 0);
        filterEndDate = new Date(endDate);
        filterEndDate.setHours(23, 59, 59, 999);
      }
      for (let i = 1; i < sheetData.length; i++) {
        const row = sheetData[i];
        const cellName = String(row[doerIdx]).toLowerCase().trim();
        const isUserMatch = cellName === searchName || cellName.includes(searchName) || searchName.includes(cellName);
        let isProcessMatch = true;
        if (processName) {
          const processValStr = processIdx !== -1 ? String(row[processIdx]).toLowerCase().trim() : "";
          const searchProcess = String(processName).toLowerCase().trim();
          isProcessMatch = processValStr === searchProcess;
        }
        if (!isUserMatch || !isProcessMatch) continue;
        const plannedVal = plannedIdx !== -1 ? row[plannedIdx] : "";
        let isDateMatch = true, isBeforeStartDate = false;
        if (filterStartDate && filterEndDate) {
          if (!plannedVal) isDateMatch = false;
          else {
            const plannedDate = parseFlexibleDate(plannedVal);
            if (!isNaN(plannedDate.getTime())) {
              plannedDate.setHours(0, 0, 0, 0);
              if (plannedDate < filterStartDate) {
                isDateMatch = false;
                isBeforeStartDate = true;
              } else if (plannedDate > filterEndDate) {
                isDateMatch = false;
              }
            } else isDateMatch = false;
          }
        }
        const actualVal = actualIdx !== -1 ? row[actualIdx] : "";
        const delayValStr = delayIdx !== -1 ? String(row[delayIdx]).trim() : "";
        const processVal = processIdx !== -1 ? row[processIdx] : "";
        const statusVal = statusIdx !== -1 ? row[statusIdx] : "";
        const taskIdVal = taskIdIdx !== -1 ? row[taskIdIdx] : "";
        const taskNameVal = taskNameIdx !== -1 ? row[taskNameIdx] : "";
        const rowData = [plannedVal, actualVal, delayValStr, processVal, taskIdVal, taskNameVal, statusVal];
        const statusStr = String(statusVal).toLowerCase().trim();
        const isPending = statusStr === 'pending task' || statusStr.includes('pending') || (!actualVal && !statusStr.includes('done') && !statusStr.includes('completed'));
        
        if (isBeforeStartDate && isPending) {
            results["Pending Task till Last week"].data.push(rowData);
        }
        
        // If a task is pending but has no planned date, include it in Pending Task
        if (!isDateMatch && isPending && !plannedVal) {
            results["Pending Task"].data.push(rowData);
            continue;
        }
        
        if (!isDateMatch) continue;
        
        results["All Task"].data.push(rowData);
        
        if (isPending) {
            results["Pending Task"].data.push(rowData);
        } else if (statusStr === 'delay completed' || statusStr.includes('delay')) {
            results["Delay Completed"].data.push(rowData);
        } else if (statusStr === 'on-time completed' || statusStr.includes('time') || statusStr.includes('done')) {
            results["On Time Done"].data.push(rowData);
        }
      }
      return { success: true, data: results };
    } catch (error) { return { error: "Failed: " + error.toString() }; }
}

function getDelegationDetailsData(targetName, startDate, endDate) {
    try {
      const externalSheetId = getExternalSheetId();
      if (!externalSheetId) return { error: "External sheet ID not found" };
      const externalSS = SpreadsheetApp.openById(externalSheetId);
      const dataSheet = externalSS.getSheetByName("deligation_data");
      if (!dataSheet) return { error: "Delegation data sheet not found" };
      const sheetData = dataSheet.getDataRange().getDisplayValues();
      if (sheetData.length <= 1) return { success: true, data: {} };
      const targetHeaders = ["Task Id", "Assign to", "Task Name", "Due Date", "Revision 1", "Revision 2", "Final Date", "Revisions", "Status", "Assign By"];
      const results = {
        "All Task": { headers: targetHeaders, data: [] },
        "Pending": { headers: targetHeaders, data: [] },
        "Shifted": { headers: targetHeaders, data: [] },
        "Completed": { headers: targetHeaders, data: [] }
      };
      let filterStartDate = null, filterEndDate = null;
      if (startDate && endDate) {
        filterStartDate = new Date(startDate);
        filterStartDate.setHours(0, 0, 0, 0);
        filterEndDate = new Date(endDate);
        filterEndDate.setHours(23, 59, 59, 999);
      }
      for (let i = 1; i < sheetData.length; i++) {
        const row = sheetData[i];
        if (row.length < 9) continue; // Ensure we at least have up to Status column
        const assignToVal = row[2] ? String(row[2]).trim() : "";
        if (targetName && targetName.toLowerCase() !== 'all') {
          if (assignToVal.toLowerCase() !== targetName.toLowerCase()) continue;
        }
        let isDateMatch = true;
        if (filterStartDate && filterEndDate) {
          if (!row[4]) isDateMatch = false;
          else {
            const dueDate = parseFlexibleDate(row[4]);
            if (isNaN(dueDate.getTime())) isDateMatch = false;
            else {
              dueDate.setHours(0, 0, 0, 0);
              if (dueDate < filterStartDate || dueDate > filterEndDate) isDateMatch = false;
            }
          }
        }
        if (!isDateMatch) continue;
        const rowData = [
          row[0] || "", row[2] || "", row[3] || "", row[4] || "", 
          row[5] || "", row[6] || "", row[7] || "", row[8] || "", 
          row[9] || "", row[10] || ""
        ];
        results["All Task"].data.push(rowData);
        const statusStr = String(row[9] || "").toLowerCase().trim();
        if (statusStr === 'pending') results["Pending"].data.push(rowData);
        else if (statusStr === 'shifted') results["Shifted"].data.push(rowData);
        else if (statusStr === 'completed') results["Completed"].data.push(rowData);
      }
      return { success: true, data: results };
    } catch (error) { return { error: "Failed: " + error.toString() }; }
}
function parseFlexibleDate(dateInput) {
  if (!dateInput) return new Date(NaN);
  if (dateInput instanceof Date) return dateInput;
  const str = String(dateInput).trim();
  
  // Custom parsing for DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY
  const parts = str.split(' ');
  const datePart = parts[0];
  const timePart = parts[1] || '00:00:00';
  
  let dateParts = [];
  if (datePart.includes('/')) dateParts = datePart.split('/');
  else if (datePart.includes('-')) dateParts = datePart.split('-');
  else if (datePart.includes('.')) dateParts = datePart.split('.');
  
  if (dateParts.length === 3) {
      let part1 = parseInt(dateParts[0], 10);
      let part2 = parseInt(dateParts[1], 10);
      let year = parseInt(dateParts[2], 10);
      
      let day, month;
      
      // If year is in the first position (YYYY-MM-DD)
      if (year < 100 && part1 > 1000) {
          year = part1;
          month = part2 - 1;
          day = parseInt(dateParts[2], 10);
      } else {
          if (part1 > 12) {
              // Definitely DD/MM/YYYY
              day = part1;
              month = part2 - 1;
          } else if (part2 > 12) {
              // Definitely MM/DD/YYYY
              month = part1 - 1;
              day = part2;
          } else {
              // Ambiguous (e.g. 05/12/2023). Default to DD/MM/YYYY based on locale.
              day = part1;
              month = part2 - 1;
          }
      }
      
      if (year < 100) year += 2000; // handle 2 digit years
      
      const timeParts = timePart.split(':');
      const hours = parseInt(timeParts[0] || '0', 10);
      const minutes = parseInt(timeParts[1] || '0', 10);
      const seconds = parseInt(timeParts[2] || '0', 10);
      
      const parsedDate = new Date(year, month, day, hours, minutes, seconds);
      // Ensure we didn't overflow (e.g. invalid day for the month)
      if (!isNaN(parsedDate.getTime()) && parsedDate.getMonth() === month) {
          return parsedDate;
      }
  }
  
  // Fallback to Date.parse
  const timestamp = Date.parse(str);
  if (!isNaN(timestamp)) return new Date(timestamp);
  
  return new Date(str);
}

/**
 * Forgot Password: Send OTP to the user's email.
 */
function sendForgotPasswordOTP(email) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("Users");
    if (!sheet) sheet = ss.getSheetByName("User"); // Fallback check
    if (!sheet) return { success: false, message: "System error: User database not found." };
    
    const data = sheet.getDataRange().getValues();
    let userFound = false;
    let userName = "";
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).toLowerCase().trim() === String(email).toLowerCase().trim()) {
        userFound = true;
        userName = data[i][2] || "User"; // Assuming column 3 is Display Name
        break;
      }
    }
    
    if (!userFound) {
      return { success: false, message: "This email address is not registered." };
    }
    
    // Generate 6-digit OTP
    const otp = Math.floor(100000 + Math.random() * 900000).toString();
    
    // Store in CacheService for 600 seconds (10 mins)
    const cache = CacheService.getScriptCache();
    cache.put(String(email).toLowerCase().trim() + "_otp", otp, 600);
    
    // Modern HTML Email Template
    const htmlBody = `
    <div style="font-family: 'Inter', 'Helvetica Neue', Helvetica, Arial, sans-serif; background-color: #f4f7f6; padding: 40px 0; text-align: center;">
      <div style="max-width: 500px; margin: 0 auto; background-color: #ffffff; border-radius: 12px; padding: 40px; box-shadow: 0 8px 24px rgba(0,0,0,0.05); text-align: left;">
        <h2 style="color: #1A7499; margin-top: 0; font-size: 24px; font-weight: 700;">Password Reset Request</h2>
        <p style="color: #444; font-size: 16px; line-height: 1.5; margin-bottom: 30px;">
          Hi ${userName},<br><br>
          We received a request to reset the password for your account. Use the verification code below to complete the process.
        </p>
        <div style="background: linear-gradient(135deg, #1A7499, #135570); border-radius: 8px; padding: 25px; text-align: center; margin-bottom: 30px;">
          <span style="display: block; font-size: 36px; font-weight: bold; color: #ffffff; letter-spacing: 12px;">${otp}</span>
        </div>
        <p style="color: #888; font-size: 14px; text-align: center; margin-bottom: 0;">
          This code will expire in <strong>10 minutes</strong>.<br>
          If you did not request this, please ignore this email.
        </p>
      </div>
      <div style="max-width: 500px; margin: 20px auto 0 auto; text-align: center;">
        <p style="color: #999; font-size: 12px;">
          &copy; ${new Date().getFullYear()} Business Automations Solutions LLP. All rights reserved.
        </p>
      </div>
    </div>`;

    MailApp.sendEmail({
      to: email,
      subject: "Your Password Reset Code",
      htmlBody: htmlBody
    });
    
    return { success: true, message: "A 6-digit verification code has been sent to your email." };
    
  } catch (error) {
    return { success: false, message: "Failed to send code: " + error.toString() };
  }
}

/**
 * Forgot Password: Verify OTP and reset the password in the sheet.
 */
function verifyOtpAndResetPassword(email, userOTP, newPassword) {
  try {
    const cleanEmail = String(email).toLowerCase().trim();
    const cache = CacheService.getScriptCache();
    const cachedOtp = cache.get(cleanEmail + "_otp");
    
    if (!cachedOtp) {
      return { success: false, message: "Your code has expired. Please request a new one." };
    }
    
    if (String(userOTP).trim() !== cachedOtp) {
      return { success: false, message: "Invalid verification code. Please check your email and try again." };
    }
    
    // Update Password
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("Users");
    if (!sheet) sheet = ss.getSheetByName("User");
    if (!sheet) return { success: false, message: "System error: User database not found." };
    
    const data = sheet.getDataRange().getValues();
    let updated = false;
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).toLowerCase().trim() === cleanEmail) {
        // Column B is index 1 (1-indexed getRange means column 2)
        sheet.getRange(i + 1, 2).setValue(newPassword);
        updated = true;
        break;
      }
    }
    
    if (updated) {
      cache.remove(cleanEmail + "_otp"); // Clear code
      return { success: true, message: "Your password has been successfully updated! You can now log in." };
    } else {
      return { success: false, message: "User not found during update." };
    }
    
  } catch (error) {
    return { success: false, message: "Failed to reset password: " + error.toString() };
  }
}

/**
 * Daily Time-Driven Trigger Function to check for employee birthdays 
 * and joining anniversaries, and send email notifications to everyone.
 */
function checkAndSendCelebrations() {
  try {
    const today = new Date();
    const todayMonth = today.getMonth();
    const todayDay = today.getDate();
    
    const activeUsers = [];
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const userSheet = ss.getSheetByName("User");
    if (!userSheet) {
      Logger.log("User sheet not found.");
      return { success: false, error: "User sheet not found" };
    }
    
    const data = userSheet.getDataRange().getValues();
    if (data.length <= 1) {
      Logger.log("No users found in sheet.");
      return { success: true, message: "No users found" };
    }
    
    // Collect all active users
    // Columns: User ID (0), Display Name (2), Role (3), DOB (8), Joining Date (9)
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const email = String(row[0]).trim();
      const displayName = String(row[2]).trim();
      const role = String(row[3]).trim().toLowerCase();
      const dob = row[8];
      const joiningDate = row[9];
      
      if (email && role !== 'deactivate' && role !== 'deactivated') {
        activeUsers.push({
          email: email,
          name: displayName,
          dob: dob,
          joiningDate: joiningDate
        });
      }
    }
    
    const birthdaysToday = [];
    const anniversariesToday = [];
    
    activeUsers.forEach(user => {
      // Check Birthdays
      if (user.dob) {
        const dobDate = parseFlexibleDate(user.dob);
        if (dobDate && !isNaN(dobDate.getTime())) {
          if (dobDate.getMonth() === todayMonth && dobDate.getDate() === todayDay) {
            birthdaysToday.push(user);
          }
        }
      }
      
      // Check Work Anniversaries
      if (user.joiningDate) {
        const joiningDate = parseFlexibleDate(user.joiningDate);
        if (joiningDate && !isNaN(joiningDate.getTime())) {
          if (joiningDate.getMonth() === todayMonth && joiningDate.getDate() === todayDay) {
            const years = today.getFullYear() - joiningDate.getFullYear();
            if (years > 0) {
              anniversariesToday.push({
                name: user.name,
                email: user.email,
                years: years
              });
            }
          }
        }
      }
    });
    
    // If no celebrations, return early
    if (birthdaysToday.length === 0 && anniversariesToday.length === 0) {
      Logger.log("No birthdays or work anniversaries today.");
      return { success: true, message: "No celebrations today" };
    }
    
    // Construct Email Content
    let birthdaySectionHtml = '';
    if (birthdaysToday.length > 0) {
      birthdaySectionHtml = `
        <div style="margin-bottom: 30px; padding: 25px; background-color: #ebf7fc; border-radius: 8px; border-left: 4px solid #1A7499; text-align: left;">
          <h3 style="color: #1A7499; margin-top: 0; font-size: 18px; font-weight: bold; margin-bottom: 12px; text-align: left;">🎂 Happy Birthday!</h3>
          <p style="color: #444; font-size: 15px; margin-bottom: 15px; line-height: 1.4; text-align: left;">
            Wishing a very Happy Birthday and a wonderful year ahead to:
          </p>
          <ul style="margin: 0; padding-left: 20px; color: #333; font-size: 16px; font-weight: bold; line-height: 1.6; text-align: left;">
            ${birthdaysToday.map(user => `<li>${user.name} (${user.email})</li>`).join('')}
          </ul>
        </div>
      `;
    }
    
    let anniversarySectionHtml = '';
    if (anniversariesToday.length > 0) {
      anniversarySectionHtml = `
        <div style="margin-bottom: 30px; padding: 25px; background-color: #fbf5e6; border-radius: 8px; border-left: 4px solid #fd7e14; text-align: left;">
          <h3 style="color: #fd7e14; margin-top: 0; font-size: 18px; font-weight: bold; margin-bottom: 12px; text-align: left;">🌟 Work Anniversary!</h3>
          <p style="color: #444; font-size: 15px; margin-bottom: 15px; line-height: 1.4; text-align: left;">
            Congratulations to our team members celebrating their joining anniversaries today:
          </p>
          <ul style="margin: 0; padding-left: 20px; color: #333; font-size: 16px; font-weight: bold; line-height: 1.6; text-align: left;">
            ${anniversariesToday.map(user => `<li>${user.name} (${user.email}) - Celebrating <strong>${user.years} Year${user.years > 1 ? 's' : ''}</strong> of dedication!</li>`).join('')}
          </ul>
        </div>
      `;
    }
    
    const htmlBody = `
    <div style="font-family: 'Inter', 'Helvetica Neue', Helvetica, Arial, sans-serif; background-color: #f4f7f6; padding: 40px 0; text-align: center;">
      <div style="max-width: 600px; margin: 0 auto; background-color: #ffffff; border-radius: 12px; padding: 40px; box-shadow: 0 8px 24px rgba(0,0,0,0.05); text-align: center;">
        <div style="text-align: center; margin-bottom: 30px;">
          <span style="font-size: 50px;">🎉</span>
          <h2 style="color: #1A7499; margin: 10px 0 5px 0; font-size: 28px; font-weight: 700;">Daily Celebrations!</h2>
          <p style="color: #666; font-size: 14px; margin: 0;">Business Automations Solutions LLP</p>
        </div>
        
        ${birthdaySectionHtml}
        
        ${anniversarySectionHtml}
        
        <div style="border-top: 1px solid #eee; margin-top: 30px; padding-top: 20px; text-align: center; color: #666; font-size: 15px; font-weight: bold;">
          Join us in wishing them a wonderful day! 🎈
        </div>
      </div>
      <div style="max-width: 600px; margin: 20px auto 0 auto; text-align: center;">
        <p style="color: #999; font-size: 12px;">
          &copy; ${today.getFullYear()} Business Automations Solutions LLP. All rights reserved.
        </p>
      </div>
    </div>`;
    
    // Prepare recipient list
    const recipientList = activeUsers.map(u => u.email).filter(e => e && e.includes('@'));
    
    if (recipientList.length > 0) {
      MailApp.sendEmail({
        to: recipientList[0],
        bcc: recipientList.slice(1).join(','),
        subject: "🎉 Daily Celebrations - Birthday & Anniversary Wishes!",
        htmlBody: htmlBody
      });
      Logger.log("Celebration notification email sent to: " + recipientList.join(', '));
      return { success: true, message: "Notifications sent to " + recipientList.length + " users." };
    } else {
      Logger.log("No recipient emails found.");
      return { success: true, message: "No recipients" };
    }
  } catch (error) {
    Logger.log("Error in checkAndSendCelebrations: " + error.toString());
    return { success: false, error: error.toString() };
  }
}

/**
 * Programmatically creates a daily Time-Driven trigger for checkAndSendCelebrations if it doesn't already exist.
 */
function createCelebrationTrigger() {
  const triggerName = "checkAndSendCelebrations";
  const triggers = ScriptApp.getProjectTriggers();
  
  // Check if trigger already exists
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === triggerName) {
      return { success: true, message: "Trigger already exists." };
    }
  }
  
  // Create daily trigger at 9 AM
  ScriptApp.newTrigger(triggerName)
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .create();
    
  return { success: true, message: "Daily celebration check trigger created successfully for 9:00 AM." };
}

function getApiSetupData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var setupSheet = ss.getSheetByName("SetUP") || ss.getSheetByName("Setup") || ss.getSheetByName("SETUP");
  if (!setupSheet) return null;
  
  var companyName = setupSheet.getRange("B1").getValue() || "";
  var rawLogoUrl = setupSheet.getRange("B2").getValue() || "";
  
  var logoUrl = rawLogoUrl;
  var match = String(rawLogoUrl).match(/[-\w]{25,}/);
  if (match) {
    logoUrl = "https://drive.google.com/thumbnail?id=" + match[0] + "&sz=200";
  }
  
  var dateOfEntry = setupSheet.getRange("B6").getValue();
  if (dateOfEntry instanceof Date) {
    dateOfEntry = Utilities.formatDate(dateOfEntry, Session.getScriptTimeZone(), "dd-MM-yyyy HH:mm:ss");
  } else {
    dateOfEntry = dateOfEntry || "";
  }
  
  var instanceId = setupSheet.getRange("B7").getValue() || "";
  var accessToken = setupSheet.getRange("B8").getValue() || "";
  var apiSiteUrl = setupSheet.getRange("B9").getValue() || "https://whatsappapi.businessautomations.in/";
  
  return {
    companyName: companyName,
    logoUrl: logoUrl,
    dateOfEntry: dateOfEntry,
    instanceId: instanceId,
    accessToken: accessToken,
    apiSiteUrl: apiSiteUrl
  };
}

function saveApiSetupData(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var setupSheet = ss.getSheetByName("SetUP");
    if (!setupSheet) {
      return { success: false, message: "SetUP sheet not found." };
    }
    
    setupSheet.getRange("A6").setValue("Date of Entry");
    setupSheet.getRange("A7").setValue("Instance ID");
    setupSheet.getRange("A8").setValue("Access Token");
    
    var currentDate = new Date();
    setupSheet.getRange("B6").setValue(currentDate);
    setupSheet.getRange("B7").setValue(payload.instanceId || "");
    setupSheet.getRange("B8").setValue(payload.accessToken || "");
    
    return { success: true, message: "API Setup saved successfully!" };
  } catch (e) {
    return { success: false, message: "Error saving setup: " + e.toString() };
  }
}

// ==========================================
// INTERNAL CHAT SYSTEM BACKEND
// ==========================================

function uploadChatFile(fileName, mimeType, base64Content) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const setupSheet = ss.getSheetByName("SetUP");
    let folderId = "";
    if (setupSheet) {
      folderId = setupSheet.getRange("B4").getValue();
    }
    
    let folder;
    if (folderId) {
      try {
        folder = DriveApp.getFolderById(folderId);
      } catch (err) {
        folder = DriveApp.getRootFolder();
      }
    } else {
      folder = DriveApp.getRootFolder();
    }
    
    const blob = Utilities.newBlob(Utilities.base64Decode(base64Content), mimeType, "chat_" + new Date().getTime() + "_" + fileName);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    const url = file.getUrl();
    const fileId = file.getId();
    
    return {
      success: true,
      url: url,
      fileId: fileId,
      mimeType: mimeType,
      name: fileName
    };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function initChatSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. ChatMessages
  let chatSheet = ss.getSheetByName("ChatMessages");
  if (!chatSheet) {
    chatSheet = ss.insertSheet("ChatMessages");
    chatSheet.appendRow(["Message ID", "Sender ID", "Receiver ID", "Timestamp", "Message", "Status"]);
    chatSheet.setFrozenRows(1);
  }
  
  // 2. ChatGroups
  let groupsSheet = ss.getSheetByName("ChatGroups");
  if (!groupsSheet) {
    groupsSheet = ss.insertSheet("ChatGroups");
    groupsSheet.appendRow(["Group ID", "Group Name", "Created By", "Members", "Timestamp", "Profile Picture"]);
    groupsSheet.setFrozenRows(1);
  } else {
    // Check if Profile Picture header exists, if not set it
    const header = groupsSheet.getRange(1, 1, 1, 6).getValues()[0];
    if (!header[5] || header[5].toString().trim() === "") {
      groupsSheet.getRange(1, 6).setValue("Profile Picture");
    }
  }
  
  // 3. ChatGroupRead
  let groupReadSheet = ss.getSheetByName("ChatGroupRead");
  if (!groupReadSheet) {
    groupReadSheet = ss.insertSheet("ChatGroupRead");
    groupReadSheet.appendRow(["User ID", "Group ID", "Last Read Timestamp"]);
    groupReadSheet.setFrozenRows(1);
  }
  
  return { success: true };
}

function createChatGroup(groupName, createdBy, membersList, profilePicture) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Verify that the creator is an admin
    const userSheet = ss.getSheetByName("User");
    if (!userSheet) return { success: false, error: "User sheet not found" };
    
    const userData = userSheet.getDataRange().getValues();
    let isAdmin = false;
    const creatorLower = String(createdBy).trim().toLowerCase();
    
    for (let i = 1; i < userData.length; i++) {
      if (String(userData[i][0]).trim().toLowerCase() === creatorLower) {
        const role = String(userData[i][3]).trim().toLowerCase();
        if (role === "admin") {
          isAdmin = true;
        }
        break;
      }
    }
    
    if (!isAdmin) {
      return { success: false, error: "Unauthorized: Only administrators can create groups." };
    }
    
    // Ensure all chat sheets exist
    initChatSystem();
    
    let groupsSheet = ss.getSheetByName("ChatGroups");
    const groupId = "group-" + Utilities.getUuid();
    const timestamp = new Date().getTime();
    const picUrl = profilePicture || "";
    
    // Ensure creator is in the members list
    if (membersList.indexOf(createdBy) === -1) {
      membersList.push(createdBy);
    }
    
    // Filter and clean members list (unique, non-empty values)
    const cleanedMembers = [];
    const seenMembers = {};
    membersList.forEach(m => {
      const cleaned = String(m).trim();
      const lower = cleaned.toLowerCase();
      if (cleaned && !seenMembers[lower]) {
        cleanedMembers.push(cleaned);
        seenMembers[lower] = true;
      }
    });
    
    const membersStr = cleanedMembers.join(",");
    groupsSheet.appendRow([groupId, groupName, createdBy, membersStr, timestamp, picUrl]);
    
    // Add default read status for members as of group creation timestamp
    let groupReadSheet = ss.getSheetByName("ChatGroupRead");
    cleanedMembers.forEach(member => {
      groupReadSheet.appendRow([member, groupId, timestamp]);
    });
    
    // Send a system message indicating the group was created
    let chatSheet = ss.getSheetByName("ChatMessages");
    if (chatSheet) {
      const messageId = Utilities.getUuid();
      const sysMsg = "Group created: " + groupName;
      chatSheet.appendRow([messageId, "system", groupId, timestamp, sysMsg, "unread"]);
    }
    
    return { success: true, groupId: groupId, groupName: groupName, profilePicture: picUrl };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function getChatContacts(currentUserId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const userSheet = ss.getSheetByName("User");
    if (!userSheet) return { success: false, error: "User sheet not found" };
    
    initChatSystem(); // Ensure sheets exist
    
    const userData = userSheet.getDataRange().getValues();
    if (userData.length <= 1) return { success: true, contacts: [] };
    
    const currentLower = String(currentUserId).trim().toLowerCase();
    let currentUserProfilePic = "";
    for (let i = 1; i < userData.length; i++) {
      if (String(userData[i][0]).trim().toLowerCase() === currentLower) {
        currentUserProfilePic = String(userData[i][7]).trim() || "";
        break;
      }
    }
    
    // Load ChatMessages
    let lastMessages = {}; // key: contactId or groupId (lowercase) -> { content: string, timestamp: number, senderId: string }
    let unreadCounts = {}; // key: contactId (lowercase) -> count
    
    const chatSheet = ss.getSheetByName("ChatMessages");
    let chatData = [];
    if (chatSheet) {
      chatData = chatSheet.getDataRange().getValues();
    }
    
    // Load ChatGroups
    const groupsSheet = ss.getSheetByName("ChatGroups");
    let groupsData = [];
    if (groupsSheet) {
      groupsData = groupsSheet.getDataRange().getValues();
    }
    
    // Load ChatGroupRead
    const groupReadSheet = ss.getSheetByName("ChatGroupRead");
    let groupReadMap = {}; // key: groupId (lowercase) -> lastReadTimestamp
    if (groupReadSheet) {
      const readData = groupReadSheet.getDataRange().getValues();
      for (let i = 1; i < readData.length; i++) {
        const rUser = String(readData[i][0]).trim().toLowerCase();
        const rGroup = String(readData[i][1]).trim().toLowerCase();
        const rTime = parseInt(readData[i][2], 10) || 0;
        if (rUser === currentLower) {
          groupReadMap[rGroup] = rTime;
        }
      }
    }
    
    // Identify groups current user is a member of
    let userGroups = []; // array of { groupId: string, groupName: string, profilePicture: string }
    for (let i = 1; i < groupsData.length; i++) {
      const groupId = String(groupsData[i][0]).trim();
      const groupName = String(groupsData[i][1]).trim();
      const members = String(groupsData[i][3]).split(",");
      const profilePic = groupsData[i][5] ? String(groupsData[i][5]).trim() : '';
      
      const isMember = members.some(m => m.trim().toLowerCase() === currentLower);
      if (isMember) {
        userGroups.push({
          groupId: groupId,
          groupName: groupName,
          profilePicture: profilePic
        });
      }
    }
    
    // Scan ChatMessages to track last message and unread count for individual contacts and groups
    for (let i = 1; i < chatData.length; i++) {
      const row = chatData[i];
      if (row.length < 6) continue;
      const mSender = String(row[1]).trim();
      const mSenderLower = mSender.toLowerCase();
      const mReceiver = String(row[2]).trim();
      const mReceiverLower = mReceiver.toLowerCase();
      const timestamp = parseInt(row[3], 10);
      if (isNaN(timestamp)) continue;
      let content = String(row[4]);
      if (content.startsWith("'")) {
        content = content.substring(1);
      }
      const status = String(row[5]).trim();
      
      // Check if it's a group message
      if (mReceiverLower.startsWith("group-")) {
        // Is current user in this group?
        const isInGroup = userGroups.some(g => g.groupId.toLowerCase() === mReceiverLower);
        if (isInGroup) {
          // Track last message for the group
          if (!lastMessages[mReceiverLower] || timestamp > lastMessages[mReceiverLower].timestamp) {
            lastMessages[mReceiverLower] = {
              content: content,
              timestamp: timestamp,
              senderId: mSender
            };
          }
          
          // Track unread counts for groups
          if (mSenderLower !== currentLower) {
            const lastRead = groupReadMap[mReceiverLower] || 0;
            if (timestamp > lastRead) {
              unreadCounts[mReceiverLower] = (unreadCounts[mReceiverLower] || 0) + 1;
            }
          }
        }
      } else {
        // Individual message
        let otherUser = null;
        if (mSenderLower === currentLower && mReceiverLower === currentLower) {
          otherUser = currentLower;
        } else if (mSenderLower === currentLower) {
          otherUser = mReceiverLower;
        } else if (mReceiverLower === currentLower) {
          otherUser = mSenderLower;
        }
        
        if (otherUser) {
          // Track last message for user contact
          if (!lastMessages[otherUser] || timestamp > lastMessages[otherUser].timestamp) {
            lastMessages[otherUser] = {
              content: content,
              timestamp: timestamp,
              senderId: mSender
            };
          }
          
          // Track unread count for user contact (self messages never count as unread)
          if (mReceiverLower === currentLower && mSenderLower !== currentLower && status === "unread") {
            unreadCounts[mSenderLower] = (unreadCounts[mSenderLower] || 0) + 1;
          }
        }
      }
    }
    
    let contacts = [];
    let selfContact = null;
    
    // Add individual user contacts
    for (let i = 1; i < userData.length; i++) {
      const userId = String(userData[i][0]).trim();
      const displayName = String(userData[i][2]).trim() || userId;
      const profilePic = String(userData[i][7]).trim() || '';
      
      if (userId) {
        const uLower = userId.toLowerCase();
        const isSelf = (uLower === currentLower);
        const lastMsg = lastMessages[uLower] || null;
        const unreadCount = isSelf ? 0 : (unreadCounts[uLower] || 0);
        
        const contactObj = {
          userId: userId,
          displayName: isSelf ? `${displayName} (You)` : displayName,
          profilePicture: profilePic,
          lastMessage: lastMsg ? lastMsg.content : '',
          lastMessageTimestamp: lastMsg ? lastMsg.timestamp : 0,
          lastMessageSenderId: lastMsg ? lastMsg.senderId : '',
          unreadCount: unreadCount,
          isGroup: false,
          isSelf: isSelf
        };
        
        if (isSelf) {
          selfContact = contactObj;
        } else {
          contacts.push(contactObj);
        }
      }
    }
    
    // Add self contact to the contacts list
    if (selfContact) {
      contacts.push(selfContact);
    }
    
    // Add group contacts
    userGroups.forEach(group => {
      const gIdLower = group.groupId.toLowerCase();
      const lastMsg = lastMessages[gIdLower] || null;
      const unreadCount = unreadCounts[gIdLower] || 0;
      
      contacts.push({
        userId: group.groupId,
        displayName: group.groupName,
        profilePicture: group.profilePicture || '',
        lastMessage: lastMsg ? lastMsg.content : '',
        lastMessageTimestamp: lastMsg ? lastMsg.timestamp : 0,
        lastMessageSenderId: lastMsg ? lastMsg.senderId : '',
        unreadCount: unreadCount,
        isGroup: true,
        isSelf: false
      });
    });
    
    // Sort contacts: contacts with recent messages first, others sorted alphabetically
    contacts.sort((a, b) => {
      if (a.lastMessageTimestamp !== b.lastMessageTimestamp) {
        return b.lastMessageTimestamp - a.lastMessageTimestamp;
      }
      if (a.isSelf) return -1;
      if (b.isSelf) return 1;
      return a.displayName.localeCompare(b.displayName);
    });
    
    return { success: true, contacts: contacts, currentUserProfilePic: currentUserProfilePic };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function sendChatMessage(senderId, receiverId, message) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let chatSheet = ss.getSheetByName("ChatMessages");
    if (!chatSheet) {
      initChatSystem();
      chatSheet = ss.getSheetByName("ChatMessages");
    }
    
    const isSelf = String(senderId).trim().toLowerCase() === String(receiverId).trim().toLowerCase();
    const messageId = Utilities.getUuid();
    const timestamp = new Date().getTime(); 
    const status = isSelf ? "read" : "unread";
    
    // Prefix only if the message looks like a formula or a phone number starting with +
    let formattedMessage = message;
    if (typeof message === "string") {
      const trimmed = message.trim();
      if (trimmed.startsWith("+") || trimmed.startsWith("=")) {
        formattedMessage = "'" + message;
      }
    }
    
    chatSheet.appendRow([messageId, senderId, receiverId, timestamp, formattedMessage, status]);
    
    // If receiver is a group, update read status for sender immediately
    if (String(receiverId).trim().toLowerCase().startsWith("group-")) {
      markGroupMessagesAsRead(senderId, receiverId);
    }
    
    return { 
      success: true, 
      message: {
        id: messageId,
        senderId: senderId,
        receiverId: receiverId,
        timestamp: timestamp,
        content: message,
        status: status
      }
    };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function forwardChatMessageToMultiple(senderId, receiverIds, message) {
  try {
    let recipients = receiverIds;
    if (typeof recipients === "string") {
      try {
        recipients = JSON.parse(recipients);
      } catch (e) {
        recipients = [recipients];
      }
    }
    if (!recipients || !recipients.length) {
      return { success: false, error: "No recipients selected." };
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let chatSheet = ss.getSheetByName("ChatMessages");
    if (!chatSheet) {
      initChatSystem();
      chatSheet = ss.getSheetByName("ChatMessages");
    }

    let formattedMessage = message;
    if (typeof message === "string") {
      const trimmed = message.trim();
      if (trimmed.startsWith("+") || trimmed.startsWith("=")) {
        formattedMessage = "'" + message;
      }
    }

    const rowsToAdd = [];
    const baseTimestamp = new Date().getTime();
    const sentMessages = [];

    for (let i = 0; i < receiverIds.length; i++) {
      const recId = String(receiverIds[i]).trim();
      if (!recId) continue;
      const mId = Utilities.getUuid();
      const curTime = baseTimestamp + i;
      const isSelf = String(senderId).trim().toLowerCase() === recId.toLowerCase();
      const status = isSelf ? "read" : "unread";

      rowsToAdd.push([mId, senderId, recId, curTime, formattedMessage, status]);
      sentMessages.push({
        id: mId,
        senderId: senderId,
        receiverId: recId,
        timestamp: curTime,
        content: message,
        status: status
      });

      if (recId.toLowerCase().startsWith("group-")) {
        markGroupMessagesAsRead(senderId, recId);
      }
    }

    if (rowsToAdd.length > 0) {
      const startRow = chatSheet.getLastRow() + 1;
      chatSheet.getRange(startRow, 1, rowsToAdd.length, 6).setValues(rowsToAdd);
    }

    return { success: true, count: rowsToAdd.length, sentMessages: sentMessages };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function getChatMessages(userId, contactId, lastTimestamp) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const chatSheet = ss.getSheetByName("ChatMessages");
    if (!chatSheet) return { success: true, messages: [] };
    
    const data = chatSheet.getDataRange().getValues();
    if (data.length <= 1) return { success: true, messages: [] };
    
    // Build a map of userId (lowercase) and email (lowercase) -> displayName
    let userNamesMap = {};
    const userSheet = ss.getSheetByName("User");
    if (userSheet) {
      const userData = userSheet.getDataRange().getValues();
      if (userData.length > 0) {
        const uHeaders = userData[0].map(h => String(h || '').toLowerCase().trim());
        let colId = uHeaders.indexOf('user id'); if (colId === -1) colId = uHeaders.indexOf('email'); if (colId === -1) colId = 0;
        let colName = uHeaders.indexOf('display name'); if (colName === -1) colName = uHeaders.indexOf('name'); if (colName === -1) colName = 2;

        for (let i = 1; i < userData.length; i++) {
          const uId = String(userData[i][colId] || '').trim().toLowerCase();
          const uName = String(userData[i][colName] || '').trim();
          if (uId && uName) {
            userNamesMap[uId] = uName;
            // Also map username before '@' if email
            if (uId.includes('@')) {
              userNamesMap[uId.split('@')[0]] = uName;
            }
          }
        }
      }
    }
    
    let messages = [];
    const lastTimeMs = lastTimestamp ? parseInt(lastTimestamp, 10) : 0;
    const contactIdLower = String(contactId).trim().toLowerCase();
    const userIdLower = String(userId).trim().toLowerCase();
    const isGroupChat = contactIdLower.startsWith("group-");
    
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const mId = row[0];
      const mSender = String(row[1]).trim();
      const mSenderLower = mSender.toLowerCase();
      const mReceiver = String(row[2]).trim();
      const mReceiverLower = mReceiver.toLowerCase();
      const mTimeStr = row[3];
      let mContent = String(row[4]);
      if (mContent.startsWith("'")) {
        mContent = mContent.substring(1);
      }
      const mStatus = row[5];
      
      const mTimeMs = parseInt(mTimeStr, 10);
      
      const isRelevant = isGroupChat
        ? (mReceiverLower === contactIdLower)
        : (
            (mSenderLower === userIdLower && mReceiverLower === contactIdLower) ||
            (mSenderLower === contactIdLower && mReceiverLower === userIdLower)
          );
        
      if (isRelevant && (!lastTimestamp || mTimeMs > lastTimeMs)) {
        messages.push({
          id: mId,
          senderId: mSender,
          senderName: userNamesMap[mSenderLower] || mSender,
          receiverId: mReceiver,
          timestamp: mTimeMs,
          content: mContent,
          status: mStatus
        });
      }
    }
    
    return { success: true, messages: messages };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function getUnreadMessageCount(userId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const chatSheet = ss.getSheetByName("ChatMessages");
    let count = 0;
    let bySender = {};
    const userLower = String(userId).trim().toLowerCase();
    
    // 1. One-on-one unread count
    if (chatSheet) {
      const data = chatSheet.getDataRange().getValues();
      if (data.length > 1) {
        for (let i = 1; i < data.length; i++) {
          const row = data[i];
          const mSender = String(row[1]).trim();
          const mReceiver = String(row[2]).trim();
          const mStatus = String(row[5]).trim();
          
          if (mReceiver.toLowerCase() === userLower && mSender.toLowerCase() !== userLower && mStatus === "unread" && !mReceiver.toLowerCase().startsWith("group-")) {
            count++;
            bySender[mSender.toLowerCase()] = (bySender[mSender.toLowerCase()] || 0) + 1;
          }
        }
      }
    }
    
    // 2. Group unread count
    const groupsSheet = ss.getSheetByName("ChatGroups");
    if (groupsSheet) {
      const groupsData = groupsSheet.getDataRange().getValues();
      let userGroups = []; // list of group IDs user is in
      for (let i = 1; i < groupsData.length; i++) {
        const groupId = String(groupsData[i][0]).trim();
        const members = String(groupsData[i][3]).split(",");
        const isMember = members.some(m => m.trim().toLowerCase() === userLower);
        if (isMember) {
          userGroups.push(groupId.toLowerCase());
        }
      }
      
      if (userGroups.length > 0) {
        // Get last read timestamps for each group
        let lastReadMap = {}; // groupId -> timestamp
        const groupReadSheet = ss.getSheetByName("ChatGroupRead");
        if (groupReadSheet) {
          const readData = groupReadSheet.getDataRange().getValues();
          for (let i = 1; i < readData.length; i++) {
            const rUser = String(readData[i][0]).trim().toLowerCase();
            const rGroup = String(readData[i][1]).trim().toLowerCase();
            const rTime = parseInt(readData[i][2], 10) || 0;
            if (rUser === userLower) {
              lastReadMap[rGroup] = rTime;
            }
          }
        }
        
        if (chatSheet) {
          const chatData = chatSheet.getDataRange().getValues();
          for (let i = 1; i < chatData.length; i++) {
            const row = chatData[i];
            const mSender = String(row[1]).trim().toLowerCase();
            const mReceiver = String(row[2]).trim().toLowerCase();
            const timestamp = parseInt(row[3], 10);
            
            if (userGroups.indexOf(mReceiver) !== -1 && mSender !== userLower) {
              const lastRead = lastReadMap[mReceiver] || 0;
              if (timestamp > lastRead) {
                count++;
                bySender[mReceiver] = (bySender[mReceiver] || 0) + 1;
              }
            }
          }
        }
      }
    }
    
    return { success: true, count: count, bySender: bySender };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function markGroupMessagesAsRead(userId, groupId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let groupReadSheet = ss.getSheetByName("ChatGroupRead");
    if (!groupReadSheet) {
      initChatSystem();
      groupReadSheet = ss.getSheetByName("ChatGroupRead");
    }
    
    const data = groupReadSheet.getDataRange().getValues();
    const userLower = String(userId).trim().toLowerCase();
    const groupLower = String(groupId).trim().toLowerCase();
    const now = new Date().getTime();
    
    let found = false;
    for (let i = 1; i < data.length; i++) {
      const rUser = String(data[i][0]).trim().toLowerCase();
      const rGroup = String(data[i][1]).trim().toLowerCase();
      if (rUser === userLower && rGroup === groupLower) {
        groupReadSheet.getRange(i + 1, 3).setValue(now);
        found = true;
        break;
      }
    }
    
    if (!found) {
      groupReadSheet.appendRow([userId, groupId, now]);
    }
    return { success: true };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function markMessagesAsRead(userId, contactId) {
  try {
    const contactIdLower = String(contactId).trim().toLowerCase();
    if (contactIdLower.startsWith("group-")) {
      return markGroupMessagesAsRead(userId, contactId);
    }
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const chatSheet = ss.getSheetByName("ChatMessages");
    if (!chatSheet) return { success: true };
    
    const data = chatSheet.getDataRange().getValues();
    let updated = false;
    const userLower = String(userId).trim().toLowerCase();
    
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const mSender = String(row[1]).trim().toLowerCase();
      const mReceiver = String(row[2]).trim().toLowerCase();
      const mStatus = String(row[5]).trim();
      
      if (mReceiver === userLower && 
          mSender === contactIdLower && 
          mStatus === "unread") {
        chatSheet.getRange(i + 1, 6).setValue("read");
        updated = true;
      }
    }
    return { success: true, updated: updated };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function getGroupDetails(groupId, currentUserId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const groupsSheet = ss.getSheetByName("ChatGroups");
    if (!groupsSheet) return { success: false, error: "ChatGroups sheet not found" };
    
    const groupsData = groupsSheet.getDataRange().getValues();
    const gIdLower = String(groupId).trim().toLowerCase();
    
    let groupRow = null;
    let groupRowIndex = -1;
    for (let i = 1; i < groupsData.length; i++) {
      if (String(groupsData[i][0]).trim().toLowerCase() === gIdLower) {
        groupRow = groupsData[i];
        groupRowIndex = i + 1;
        break;
      }
    }
    
    if (!groupRow) return { success: false, error: "Group not found" };
    
    const groupName = String(groupRow[1]).trim();
    const createdBy = String(groupRow[2]).trim();
    const membersRaw = String(groupRow[3]).split(",");
    const profilePic = groupRow[5] ? String(groupRow[5]).trim() : "";
    
    // User details map
    const userSheet = ss.getSheetByName("User");
    let userMap = {};
    if (userSheet) {
      const userData = userSheet.getDataRange().getValues();
      for (let i = 1; i < userData.length; i++) {
        const uId = String(userData[i][0]).trim();
        const uIdLower = uId.toLowerCase();
        const uName = String(userData[i][2]).trim() || uId;
        const uRole = String(userData[i][3]).trim();
        const uPic = String(userData[i][7]).trim() || "";
        userMap[uIdLower] = {
          userId: uId,
          displayName: uName,
          role: uRole,
          profilePicture: uPic
        };
      }
    }
    
    const membersList = [];
    membersRaw.forEach(m => {
      const mTrimmed = String(m).trim();
      if (mTrimmed) {
        const mLower = mTrimmed.toLowerCase();
        if (userMap[mLower]) {
          membersList.push({
            userId: userMap[mLower].userId,
            displayName: userMap[mLower].displayName,
            profilePicture: userMap[mLower].profilePicture,
            isCreator: userMap[mLower].userId.toLowerCase() === createdBy.toLowerCase(),
            isAdmin: userMap[mLower].role.toLowerCase() === "admin"
          });
        } else {
          membersList.push({
            userId: mTrimmed,
            displayName: mTrimmed,
            profilePicture: "",
            isCreator: mTrimmed.toLowerCase() === createdBy.toLowerCase(),
            isAdmin: false
          });
        }
      }
    });
    
    return {
      success: true,
      group: {
        groupId: String(groupRow[0]).trim(),
        groupName: groupName,
        createdBy: createdBy,
        profilePicture: profilePic,
        members: membersList
      }
    };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function updateChatGroupDetails(groupId, newName, newProfilePicture, requesterId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const groupsSheet = ss.getSheetByName("ChatGroups");
    if (!groupsSheet) return { success: false, error: "ChatGroups sheet not found" };
    
    const groupsData = groupsSheet.getDataRange().getValues();
    const gIdLower = String(groupId).trim().toLowerCase();
    
    let rowIndex = -1;
    let oldName = "";
    let oldPic = "";
    let createdBy = "";
    let membersStr = "";
    
    for (let i = 1; i < groupsData.length; i++) {
      if (String(groupsData[i][0]).trim().toLowerCase() === gIdLower) {
        rowIndex = i + 1;
        oldName = String(groupsData[i][1]).trim();
        createdBy = String(groupsData[i][2]).trim();
        membersStr = String(groupsData[i][3]).trim();
        oldPic = groupsData[i][5] ? String(groupsData[i][5]).trim() : "";
        break;
      }
    }
    
    if (rowIndex === -1) return { success: false, error: "Group not found" };
    
    // Check permission: Requester must be a member of the group
    const membersList = membersStr.split(",").map(m => m.trim().toLowerCase());
    const reqLower = String(requesterId).trim().toLowerCase();
    if (membersList.indexOf(reqLower) === -1) {
      return { success: false, error: "Unauthorized: You are not a member of this group." };
    }
    
    let sysMsgs = [];
    if (newName && newName.trim() !== oldName) {
      groupsSheet.getRange(rowIndex, 2).setValue(newName.trim());
      sysMsgs.push("Group name changed to: " + newName.trim());
    }
    
    if (newProfilePicture !== undefined && newProfilePicture !== oldPic) {
      groupsSheet.getRange(rowIndex, 6).setValue(newProfilePicture);
      sysMsgs.push("Group icon updated.");
    }
    
    if (sysMsgs.length > 0) {
      let chatSheet = ss.getSheetByName("ChatMessages");
      if (chatSheet) {
        const timestamp = new Date().getTime();
        sysMsgs.forEach(msg => {
          chatSheet.appendRow([Utilities.getUuid(), "system", groupId, timestamp, msg, "unread"]);
        });
      }
    }
    
    return { success: true, groupName: newName || oldName, profilePicture: newProfilePicture !== undefined ? newProfilePicture : oldPic };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function addGroupMembers(groupId, newMembersList, requesterId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const groupsSheet = ss.getSheetByName("ChatGroups");
    if (!groupsSheet) return { success: false, error: "ChatGroups sheet not found" };
    
    const groupsData = groupsSheet.getDataRange().getValues();
    const gIdLower = String(groupId).trim().toLowerCase();
    
    let rowIndex = -1;
    let existingMembersStr = "";
    let groupName = "";
    
    for (let i = 1; i < groupsData.length; i++) {
      if (String(groupsData[i][0]).trim().toLowerCase() === gIdLower) {
        rowIndex = i + 1;
        groupName = String(groupsData[i][1]).trim();
        existingMembersStr = String(groupsData[i][3]).trim();
        break;
      }
    }
    
    if (rowIndex === -1) return { success: false, error: "Group not found" };
    
    const currentMembers = existingMembersStr ? existingMembersStr.split(",").map(m => m.trim()) : [];
    const seen = {};
    currentMembers.forEach(m => { seen[m.toLowerCase()] = true; });
    
    const addedMembers = [];
    newMembersList.forEach(m => {
      const cleaned = String(m).trim();
      if (cleaned && !seen[cleaned.toLowerCase()]) {
        currentMembers.push(cleaned);
        addedMembers.push(cleaned);
        seen[cleaned.toLowerCase()] = true;
      }
    });
    
    if (addedMembers.length === 0) {
      return { success: false, error: "No new members to add." };
    }
    
    // Update group members column
    groupsSheet.getRange(rowIndex, 4).setValue(currentMembers.join(","));
    
    // Add default read status for new members
    const timestamp = new Date().getTime();
    let groupReadSheet = ss.getSheetByName("ChatGroupRead");
    if (groupReadSheet) {
      addedMembers.forEach(m => {
        groupReadSheet.appendRow([m, groupId, timestamp]);
      });
    }
    
    // Get user names for system message
    let userNamesMap = {};
    const userSheet = ss.getSheetByName("User");
    if (userSheet) {
      const userData = userSheet.getDataRange().getValues();
      for (let i = 1; i < userData.length; i++) {
        userNamesMap[String(userData[i][0]).trim().toLowerCase()] = String(userData[i][2]).trim();
      }
    }
    
    const addedNames = addedMembers.map(m => userNamesMap[m.toLowerCase()] || m).join(", ");
    const reqName = userNamesMap[String(requesterId).trim().toLowerCase()] || requesterId;
    
    let chatSheet = ss.getSheetByName("ChatMessages");
    if (chatSheet) {
      const sysMsg = reqName + " added " + addedNames;
      chatSheet.appendRow([Utilities.getUuid(), "system", groupId, timestamp, sysMsg, "unread"]);
    }
    
    return { success: true, addedMembers: addedMembers };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function removeGroupMember(groupId, memberToRemove, requesterId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const groupsSheet = ss.getSheetByName("ChatGroups");
    if (!groupsSheet) return { success: false, error: "ChatGroups sheet not found" };
    
    const groupsData = groupsSheet.getDataRange().getValues();
    const gIdLower = String(groupId).trim().toLowerCase();
    
    let rowIndex = -1;
    let existingMembersStr = "";
    let createdBy = "";
    
    for (let i = 1; i < groupsData.length; i++) {
      if (String(groupsData[i][0]).trim().toLowerCase() === gIdLower) {
        rowIndex = i + 1;
        createdBy = String(groupsData[i][2]).trim();
        existingMembersStr = String(groupsData[i][3]).trim();
        break;
      }
    }
    
    if (rowIndex === -1) return { success: false, error: "Group not found" };
    
    const targetLower = String(memberToRemove).trim().toLowerCase();
    const reqLower = String(requesterId).trim().toLowerCase();
    const creatorLower = createdBy.toLowerCase();
    
    // Check permission: Requester must be admin, group creator, or the user removing themselves
    const userSheet = ss.getSheetByName("User");
    let isReqAdmin = false;
    let userNamesMap = {};
    if (userSheet) {
      const userData = userSheet.getDataRange().getValues();
      for (let i = 1; i < userData.length; i++) {
        const uId = String(userData[i][0]).trim();
        const uIdLower = uId.toLowerCase();
        userNamesMap[uIdLower] = String(userData[i][2]).trim();
        if (uIdLower === reqLower && String(userData[i][3]).trim().toLowerCase() === "admin") {
          isReqAdmin = true;
        }
      }
    }
    
    if (!isReqAdmin && reqLower !== creatorLower && reqLower !== targetLower) {
      return { success: false, error: "Unauthorized: You do not have permission to remove this member." };
    }
    
    const currentMembers = existingMembersStr ? existingMembersStr.split(",").map(m => m.trim()) : [];
    const updatedMembers = currentMembers.filter(m => m.toLowerCase() !== targetLower);
    
    if (updatedMembers.length === currentMembers.length) {
      return { success: false, error: "User is not in group." };
    }
    
    groupsSheet.getRange(rowIndex, 4).setValue(updatedMembers.join(","));
    
    const targetName = userNamesMap[targetLower] || memberToRemove;
    const reqName = userNamesMap[reqLower] || requesterId;
    const timestamp = new Date().getTime();
    
    let sysMsg = "";
    if (reqLower === targetLower) {
      sysMsg = targetName + " left the group";
    } else {
      sysMsg = reqName + " removed " + targetName;
    }
    
    let chatSheet = ss.getSheetByName("ChatMessages");
    if (chatSheet) {
      chatSheet.appendRow([Utilities.getUuid(), "system", groupId, timestamp, sysMsg, "unread"]);
    }
    
    return { success: true };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function authenticateChatUser(userId, password, role) {
  try {
    if (!userId || !password) {
      return { success: false, error: "Please enter both User ID and Password." };
    }
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const userSheet = ss.getSheetByName("User");
    if (!userSheet) {
      return { success: false, error: "User database sheet not found." };
    }
    
    const userData = userSheet.getDataRange().getValues();
    if (userData.length <= 1) {
      return { success: false, error: "No user accounts found." };
    }
    
    const targetIdLower = String(userId).trim().toLowerCase();
    const targetPassword = String(password).trim();
    const targetRoleLower = role ? String(role).trim().toLowerCase() : "";
    
    let matchedUser = null;
    
    for (let i = 1; i < userData.length; i++) {
      const row = userData[i];
      const uId = String(row[0]).trim();
      const uPwd = String(row[1]).trim();
      const uName = String(row[2]).trim() || uId;
      const uRole = String(row[3]).trim();
      const uPic = row[7] ? String(row[7]).trim() : "";
      
      if (uId.toLowerCase() === targetIdLower) {
        if (uPwd === targetPassword) {
          if (targetRoleLower && uRole && uRole.toLowerCase() !== targetRoleLower) {
            return { success: false, error: "Role mismatch. Selected role '" + role + "' does not match assigned user role '" + uRole + "'." };
          }
          matchedUser = {
            userId: uId,
            userName: uId,
            displayName: uName,
            role: uRole || role || "User",
            profilePicture: uPic
          };
          break;
        } else {
          return { success: false, error: "Incorrect password entered." };
        }
      }
    }
    
    if (!matchedUser) {
      return { success: false, error: "User ID '" + userId + "' was not found." };
    }
    
    return {
      success: true,
      userId: matchedUser.userId,
      userName: matchedUser.userName,
      displayName: matchedUser.displayName,
      role: matchedUser.role,
      profilePicture: matchedUser.profilePicture
    };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function getAvailableUserRoles() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const userSheet = ss.getSheetByName("User");
    const rolesMap = {};
    
    if (userSheet) {
      const userData = userSheet.getDataRange().getValues();
      for (let i = 1; i < userData.length; i++) {
        const r = String(userData[i][3]).trim();
        if (r) {
          rolesMap[r] = true;
        }
      }
    }
    
    const rolesList = Object.keys(rolesMap);
    if (rolesList.length === 0) {
      return { success: true, roles: ["Admin", "Manager", "User"] };
    }
    return { success: true, roles: rolesList };
  } catch (e) {
    return { success: false, error: e.toString(), roles: ["Admin", "Manager", "User"] };
  }
}

/**
 * Fetches company license status from external Google Sheet for the deployer email.
 * Sheet URL: https://docs.google.com/spreadsheets/d/1SMmZ0sYuFY4Wm7b2ZvdRYj42sEZWPldgGEzxq0hrLA8/edit#gid=275125967
 * Tab: All_Sheet
 * Column A: Final Email, Column B: Validity Date, Column C: Final Status
 */
/**
 * Helper function to retrieve the Apps Script Project Owner / Deployer Email.
 * Tries Session.getEffectiveUser(), Session.getActiveUser(), Spreadsheet Owner, Drive Script Owner, and ScriptProperties.
 */
function getAppsScriptOwnerEmail() {
  var ownerEmail = "";
  
  // 1. Session.getEffectiveUser() - Primary identity when Web App executes as "Me"
  try {
    var effUser = Session.getEffectiveUser();
    if (effUser && effUser.getEmail()) {
      ownerEmail = effUser.getEmail();
    }
  } catch (e) {
    Logger.log("getEffectiveUser error: " + e);
  }
  
  // 2. Session.getActiveUser() - Fallback if effective user is null
  if (!ownerEmail) {
    try {
      var actUser = Session.getActiveUser();
      if (actUser && actUser.getEmail()) {
        ownerEmail = actUser.getEmail();
      }
    } catch (e) {
      Logger.log("getActiveUser error: " + e);
    }
  }
  
  // 3. Active Spreadsheet Owner
  if (!ownerEmail) {
    try {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      if (ss && ss.getOwner() && ss.getOwner().getEmail()) {
        ownerEmail = ss.getOwner().getEmail();
      }
    } catch (e) {
      Logger.log("Spreadsheet owner error: " + e);
    }
  }
  
  // 4. DriveApp Script File Owner
  if (!ownerEmail) {
    try {
      var scriptId = ScriptApp.getScriptId();
      if (scriptId) {
        var file = DriveApp.getFileById(scriptId);
        if (file && file.getOwner() && file.getOwner().getEmail()) {
          ownerEmail = file.getOwner().getEmail();
        }
      }
    } catch (e) {
      Logger.log("DriveApp file owner error: " + e);
    }
  }
  
  // 5. ScriptProperties persistence
  var props = PropertiesService.getScriptProperties();
  if (ownerEmail) {
    try {
      // Only set if not already set to prevent overwriting with a guest user's email
      if (!props.getProperty("DEPLOYMENT_EMAIL")) {
        props.setProperty("DEPLOYMENT_EMAIL", ownerEmail);
      }
    } catch (e) {}
  } else {
    try {
      ownerEmail = props.getProperty("DEPLOYMENT_EMAIL") || "";
    } catch (e) {}
  }
  
  return ownerEmail ? ownerEmail.trim().toLowerCase() : "";
}

/**
 * Fetches company license status from external Google Sheet for the deployer/owner email.
 * Sheet URL: https://docs.google.com/spreadsheets/d/1SMmZ0sYuFY4Wm7b2ZvdRYj42sEZWPldgGEzxq0hrLA8/edit#gid=275125967
 * Tab: All_Sheet
 * Column A: Final Email, Column B: Validity Date, Column C: Final Status
 */
function getLicenseStatus() {
  try {
    var deployerEmail = getAppsScriptOwnerEmail();
    var cleanDeployerEmail = deployerEmail ? deployerEmail.trim().toLowerCase() : "";
    var deployerDomain = cleanDeployerEmail.indexOf("@") !== -1 ? cleanDeployerEmail.substring(cleanDeployerEmail.lastIndexOf("@") + 1) : "";
    
    // Read live directly from Google Sheet (No CacheService to ensure real-time date/status updates)
    var licenseSsId = "1SMmZ0sYuFY4Wm7b2ZvdRYj42sEZWPldgGEzxq0hrLA8";
    var ss = SpreadsheetApp.openById(licenseSsId);
    var sheet = ss.getSheetByName("All_Sheet");
    if (!sheet) {
      var sheets = ss.getSheets();
      sheet = sheets[0];
    }
    
    var data = sheet.getDataRange().getValues();
    var foundRecord = null;
    
    if (data && data.length > 1) {
      // 1. Search for matching deployer email or domain in Column A
      if (cleanDeployerEmail) {
        for (var i = 1; i < data.length; i++) {
          var rowVal = String(data[i][0]).trim().toLowerCase();
          if (!rowVal) continue;

          // Match exact email or domain
          if (rowVal === cleanDeployerEmail || (deployerDomain && rowVal === deployerDomain)) {
            foundRecord = {
              email: String(data[i][0]).trim(),
              rawValidity: data[i][1],
              status: String(data[i][2]).trim()
            };
            break;
          }
        }
      }
    }
    
    var result = {
      deployerEmail: deployerEmail || "Unknown",
      isMatched: false,
      status: "In-Active",
      daysRemaining: 0,
      validityDateFormatted: "N/A"
    };
    
    if (foundRecord) {
      result.isMatched = true;
      result.status = foundRecord.status || "In-Active";
      
      var validityDate = null;
      var formattedDateStr = "";

      if (foundRecord.rawValidity instanceof Date) {
        validityDate = foundRecord.rawValidity;
        try {
          var tz = Session.getScriptTimeZone() || "GMT";
          formattedDateStr = Utilities.formatDate(validityDate, tz, "dd-MM-yyyy");
        } catch(e) {}
      } else if (foundRecord.rawValidity) {
        var str = String(foundRecord.rawValidity).trim();
        var parts = str.split(/[-/]/);
        if (parts.length === 3) {
          if (parts[0].length === 4) {
            // YYYY-MM-DD
            validityDate = new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10));
          } else {
            // DD-MM-YYYY
            validityDate = new Date(parseInt(parts[2], 10), parseInt(parts[1], 10) - 1, parseInt(parts[0], 10));
          }
        } else {
          validityDate = new Date(str);
        }
      }
      
      if (validityDate && !isNaN(validityDate.getTime())) {
        var today = new Date();
        today.setHours(0, 0, 0, 0);
        var target = new Date(validityDate.getTime());
        target.setHours(0, 0, 0, 0);
        
        var diffTime = target.getTime() - today.getTime();
        var diffDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24));
        
        result.daysRemaining = diffDays;
        
        if (!formattedDateStr) {
          var dd = String(target.getDate()).padStart(2, '0');
          var mm = String(target.getMonth() + 1).padStart(2, '0');
          var yyyy = target.getFullYear();
          formattedDateStr = dd + "-" + mm + "-" + yyyy;
        }
        
        result.validityDateFormatted = formattedDateStr;
        
        if (diffDays <= 0 && result.status.toLowerCase() === 'active') {
          result.status = 'Expired';
        }
      }
    }
    
    return result;
  } catch(err) {
    return {
      deployerEmail: getAppsScriptOwnerEmail() || "Unknown",
      isMatched: false,
      status: "Error",
      daysRemaining: 0,
      validityDateFormatted: "N/A",
      error: err.toString()
    };
  }
}

// ==========================================
// SUPPORT TICKET SYSTEM BACKEND
// ==========================================

function getUserTicketDetails(userName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. Get Company Name from SetUP sheet
    let companyName = "";
    const setupSheet = ss.getSheetByName("SetUP") || ss.getSheetByName("Setup") || ss.getSheetByName("SETUP");
    if (setupSheet) {
      const data = setupSheet.getDataRange().getValues();
      for (let i = 0; i < data.length; i++) {
        const key = String(data[i][0] || '').trim().toLowerCase();
        if (key === "company name") {
          companyName = String(data[i][1] || '').trim();
          break;
        }
      }
      if (!companyName && data.length > 0 && data[0] && data[0][1]) {
        companyName = String(data[0][1]).trim();
      }
    }

    // 2. Get User Details from User sheet
    let userDetails = {
      companyName: companyName,
      userName: userName || "",
      displayName: userName || "",
      email: userName || "",
      manager: "",
      mobileNumber: "",
      role: ""
    };

    const userSheet = ss.getSheetByName("User") || ss.getSheetByName("Users") || ss.getSheetByName("user");
    if (userSheet && userName) {
      const data = userSheet.getDataRange().getValues();
      const targetUser = String(userName).trim().toLowerCase();
      for (let i = 1; i < data.length; i++) {
        const rowUser = String(data[i][0] || '').trim().toLowerCase();
        if (rowUser === targetUser) {
          userDetails.userName = String(data[i][0] || '');
          userDetails.displayName = String(data[i][2] || data[i][0] || '');
          userDetails.role = String(data[i][3] || '');
          userDetails.manager = String(data[i][4] || '');
          userDetails.mobileNumber = String(data[i][5] || '');
          userDetails.email = String(data[i][0] || '');
          break;
        }
      }
    }

    // 3. Build Menu & Sub Menu Mapping from Permission Sheet for the specific user
    const menuMap = {};
    const permSheet = ss.getSheetByName("Permission") || ss.getSheetByName("permission") || ss.getSheetByName("PERMISSIONS") || ss.getSheetByName("Permissions");
    const targetUser = String(userName || '').trim().toLowerCase();

    if (permSheet && permSheet.getLastRow() >= 2) {
      const permData = permSheet.getDataRange().getValues();
      const headers = (permData[0] || []).map(h => String(h || '').trim().toLowerCase());
      
      const userColIdx = headers.findIndex(h => h.includes("user") || h.includes("email"));
      const menuColIdx = headers.findIndex(h => h === "menu" || h === "main menu");
      const subMenuColIdx = headers.findIndex(h => h.includes("sub menu") || h.includes("submenu"));

      const uIdx = userColIdx !== -1 ? userColIdx : 0;
      const mIdx = menuColIdx !== -1 ? menuColIdx : 1;
      const smIdx = subMenuColIdx !== -1 ? subMenuColIdx : 2;

      for (let i = 1; i < permData.length; i++) {
        const row = permData[i];
        const rowUser = String(row[uIdx] || '').trim().toLowerCase();
        
        if (targetUser && rowUser === targetUser) {
          const menu = String(row[mIdx] || '').trim();
          const subMenu = String(row[smIdx] || '').trim();
          
          if (menu) {
            if (!menuMap[menu]) {
              menuMap[menu] = [];
            }
            if (subMenu && !menuMap[menu].includes(subMenu)) {
              menuMap[menu].push(subMenu);
            }
          }
        }
      }
    }

    // Fallback: If no permissions found for this user in Permission sheet, check Master Sheet
    if (Object.keys(menuMap).length === 0) {
      const masterSheet = ss.getSheetByName("Master Sheet");
      if (masterSheet && masterSheet.getLastRow() >= 2) {
        const masterData = masterSheet.getRange(2, 1, masterSheet.getLastRow() - 1, 2).getValues();
        masterData.forEach(row => {
          const menu = String(row[0] || '').trim();
          const subMenu = String(row[1] || '').trim();
          if (menu) {
            if (!menuMap[menu]) {
              menuMap[menu] = [];
            }
            if (subMenu && !menuMap[menu].includes(subMenu)) {
              menuMap[menu].push(subMenu);
            }
          }
        });
      }
    }

    return {
      success: true,
      userDetails: userDetails,
      menuMap: menuMap
    };
  } catch (err) {
    Logger.log("Error in getUserTicketDetails: " + err);
    return { success: false, error: err.toString() };
  }
}

/**
 * Saves raised support tickets to external Google Sheet:
 * Spreadsheet ID: "1vQIh0aIGbumT7gJm4P2dCv9rx3de-Wrjlq_e0ZGRwxs"
 * Sheet Name: "Ticket_Raised"
 * Uploads attached files to Google Drive folder: "1Zl5SaWoo5rpu20HiHz4HFHdA6mKeMmKK"
 */
function saveSupportTickets(payload) {
  try {
    if (!payload || !payload.tickets || !payload.tickets.length) {
      return { success: false, error: "No tickets provided to save." };
    }

    const TARGET_SPREADSHEET_ID = "1vQIh0aIGbumT7gJm4P2dCv9rx3de-Wrjlq_e0ZGRwxs";
    const TARGET_SHEET_NAME = "Ticket_Raised";
    const ATTACHMENT_FOLDER_ID = "1Zl5SaWoo5rpu20HiHz4HFHdA6mKeMmKK";

    const targetSs = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
    if (!targetSs) {
      return { success: false, error: "Could not open target spreadsheet. Please check permissions." };
    }

    let sheet = targetSs.getSheetByName(TARGET_SHEET_NAME);
    if (!sheet) {
      sheet = targetSs.insertSheet(TARGET_SHEET_NAME);
    }

    let attachmentFolder = null;
    try {
      attachmentFolder = DriveApp.getFolderById(ATTACHMENT_FOLDER_ID);
    } catch (fErr) {
      Logger.log("Could not open attachment folder by ID: " + fErr);
    }

    const standardHeaders = [
      "Ticket ID",
      "Timestamp",
      "Company Name",
      "User Name",
      "Display Name",
      "Role",
      "Email",
      "Contact Number",
      "Manager Name",
      "Menu",
      "Sub Menu",
      "Issue Description",
      "Attachment",
      "Status"
    ];

    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    const colIndexMap = {};

    if (lastRow === 0 || lastCol === 0) {
      sheet.appendRow(standardHeaders);
      sheet.getRange(1, 1, 1, standardHeaders.length).setFontWeight("bold").setBackground("#f3f4f6");
      standardHeaders.forEach((h, idx) => {
        colIndexMap[h.toLowerCase()] = idx;
      });
    } else {
      const existingHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
      let hasValidHeader = false;
      existingHeaders.forEach((h, idx) => {
        const cleanH = String(h || '').trim().toLowerCase();
        if (cleanH) {
          colIndexMap[cleanH] = idx;
          hasValidHeader = true;
        }
      });
      if (!hasValidHeader) {
        sheet.getRange(1, 1, 1, standardHeaders.length).setValues([standardHeaders]);
        sheet.getRange(1, 1, 1, standardHeaders.length).setFontWeight("bold").setBackground("#f3f4f6");
        standardHeaders.forEach((h, idx) => {
          colIndexMap[h.toLowerCase()] = idx;
        });
      } else if (colIndexMap["attachment"] === undefined && colIndexMap["file attachment"] === undefined && colIndexMap["file"] === undefined) {
        const newColIdx = lastCol + 1;
        sheet.getRange(1, newColIdx).setValue("Attachment").setFontWeight("bold").setBackground("#f3f4f6");
        colIndexMap["attachment"] = newColIdx - 1;
      }
    }

    const now = new Date();
    const timeZone = Session.getScriptTimeZone() || "GMT+5:30";
    const formattedDate = Utilities.formatDate(now, timeZone, "yyyy-MM-dd HH:mm:ss");
    const datePrefix = Utilities.formatDate(now, timeZone, "yyMMdd");

    const savedTicketIds = [];
    const totalCols = Math.max(sheet.getLastColumn(), standardHeaders.length);
    const rowsToAppend = [];

    payload.tickets.forEach((t, i) => {
      const randomSuffix = Math.floor(1000 + Math.random() * 9000);
      const ticketId = "TKT-" + datePrefix + "-" + randomSuffix + (i > 0 ? "-" + (i + 1) : "");
      savedTicketIds.push(ticketId);

      let fileUrl = "";
      if (t.fileData && t.fileData.content && attachmentFolder) {
        try {
          const contentType = t.fileData.mimeType || 'application/octet-stream';
          const originalName = t.fileData.name || 'attachment';
          const safeName = ticketId + "_" + originalName.replace(/[^a-zA-Z0-9._-]/g, '_');
          const blob = Utilities.newBlob(
            Utilities.base64Decode(t.fileData.content),
            contentType,
            safeName
          );
          const driveFile = attachmentFolder.createFile(blob);
          driveFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
          fileUrl = driveFile.getUrl();
        } catch (uploadErr) {
          Logger.log("Error uploading attachment for " + ticketId + ": " + uploadErr);
        }
      }

      let currentComp = (payload.companyName || "").toString().trim();
      if (!currentComp) {
        try {
          const setup = getSetupData();
          if (setup && setup.companyName) {
            currentComp = String(setup.companyName).trim();
          }
        } catch (sErr) {
          Logger.log("Error getting setup company name: " + sErr);
        }
      }

      const fieldValues = {
        ticketId: ticketId,
        timestamp: formattedDate,
        companyName: currentComp,
        userName: payload.userName || "",
        displayName: payload.displayName || payload.userName || "",
        role: payload.role || "",
        email: payload.email || payload.userName || "",
        contactNumber: payload.mobileNumber || "",
        managerName: payload.manager || "",
        menu: t.menu || "",
        subMenu: t.subMenu || "",
        issue: t.issue || "",
        attachment: fileUrl,
        status: "Open"
      };

      const row = new Array(totalCols).fill("");

      const setCol = function(keys, val) {
        for (let k = 0; k < keys.length; k++) {
          if (colIndexMap[keys[k]] !== undefined) {
            row[colIndexMap[keys[k]]] = val;
            return true;
          }
        }
        return false;
      };

      if (Object.keys(colIndexMap).length > 0) {
        setCol(["ticket id", "ticketid", "ticket_id", "id"], fieldValues.ticketId);
        setCol(["timestamp", "date time", "datetime", "date", "time"], fieldValues.timestamp);
        setCol(["company name", "company", "companyname"], fieldValues.companyName);
        setCol(["user name", "username", "user id", "userid"], fieldValues.userName);
        setCol(["display name", "displayname", "name"], fieldValues.displayName);
        setCol(["role", "user role", "userrole"], fieldValues.role);
        setCol(["email", "user email", "email id", "email address"], fieldValues.email);
        setCol(["contact number", "mobile number", "mobile", "number", "phone", "phone number"], fieldValues.contactNumber);
        setCol(["manager name", "manager", "managername"], fieldValues.managerName);
        setCol(["menu", "main menu"], fieldValues.menu);
        setCol(["sub menu", "submenu"], fieldValues.subMenu);
        setCol(["issue description", "issue", "problem", "description", "details"], fieldValues.issue);
        setCol(["attachment", "file attachment", "file", "drive link", "file url", "attachment url"], fieldValues.attachment);
        setCol(["status", "ticket status"], fieldValues.status);
      } else {
        row[0] = fieldValues.ticketId;
        row[1] = fieldValues.timestamp;
        row[2] = fieldValues.companyName;
        row[3] = fieldValues.userName;
        row[4] = fieldValues.displayName;
        row[5] = fieldValues.role;
        row[6] = fieldValues.email;
        row[7] = fieldValues.contactNumber;
        row[8] = fieldValues.managerName;
        row[9] = fieldValues.menu;
        row[10] = fieldValues.subMenu;
        row[11] = fieldValues.issue;
        row[12] = fieldValues.attachment;
        row[13] = fieldValues.status;
      }

      rowsToAppend.push(row);
    });

    if (rowsToAppend.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAppend.length, totalCols).setValues(rowsToAppend);
    }

    return {
      success: true,
      count: rowsToAppend.length,
      ticketIds: savedTicketIds,
      message: rowsToAppend.length + " ticket(s) submitted successfully!"
    };
  } catch (err) {
    Logger.log("Error in saveSupportTickets: " + err);
    return { success: false, error: err.toString() };
  }
}

/**
 * Fetches tickets from "Ticket_Raised" sheet to track their status.
 * Filter logic:
 * - Company Name: ONLY tickets belonging to that particular company are shown.
 * - Admin: can see all tickets of their company.
 * - Manager: can see tickets raised by users working under them (subordinates) + their own tickets in their company.
 * - User: can ONLY see their own tickets in their company.
 */
function getSupportTicketsStatus(userIdentifier, companyNameFilter) {
  try {
    const TARGET_SPREADSHEET_ID = "1vQIh0aIGbumT7gJm4P2dCv9rx3de-Wrjlq_e0ZGRwxs";
    const TARGET_SHEET_NAME = "Ticket_Raised";

    const targetSs = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
    if (!targetSs) {
      return { success: false, error: "Could not open target spreadsheet." };
    }

    const sheet = targetSs.getSheetByName(TARGET_SHEET_NAME);
    if (!sheet || sheet.getLastRow() <= 1) {
      return { success: true, tickets: [] };
    }

    const cleanUser = String(userIdentifier || '').trim();
    if (!cleanUser) {
      return { success: true, tickets: [] };
    }

    // Determine target company name for this system
    let targetCompany = String(companyNameFilter || '').trim();
    if (!targetCompany) {
      try {
        const setup = getSetupData();
        if (setup && setup.companyName) {
          targetCompany = String(setup.companyName).trim();
        }
      } catch (e) {
        Logger.log("Could not get setup company in getSupportTicketsStatus: " + e);
      }
    }
    if (!targetCompany) {
      try {
        const uDetails = getUserTicketDetails(cleanUser);
        if (uDetails && uDetails.userDetails && uDetails.userDetails.companyName) {
          targetCompany = String(uDetails.userDetails.companyName).trim();
        }
      } catch (e) {
        Logger.log("Could not get user details company: " + e);
      }
    }
    if (!targetCompany) {
      try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        if (ss) targetCompany = ss.getName().trim();
      } catch (e) {}
    }

    const cleanTargetComp = targetCompany.toLowerCase().trim();
    const normTarget = cleanTargetComp.replace(/\s+/g, ' ');

    const hierarchy = getSubordinateHierarchy(cleanUser);
    const userRole = (hierarchy && hierarchy.self && hierarchy.self.role) ? String(hierarchy.self.role).toLowerCase() : (getUserRoleByEmail(cleanUser) || 'user');
    const isAdmin = userRole === 'admin';
    const isManager = userRole === 'manager' || (hierarchy.subordinates && hierarchy.subordinates.length > 0);

    const allowedEmails = new Set();
    const allowedNames = new Set();
    const allowedIds = new Set();

    if (hierarchy.allowedEmails) {
      hierarchy.allowedEmails.forEach(e => allowedEmails.add(String(e || '').toLowerCase().trim()));
    }
    allowedEmails.add(cleanUser.toLowerCase());

    if (hierarchy.allowedNames) {
      hierarchy.allowedNames.forEach(n => allowedNames.add(String(n || '').toLowerCase().trim()));
    }
    if (hierarchy.self && hierarchy.self.name) {
      allowedNames.add(String(hierarchy.self.name || '').toLowerCase().trim());
    }

    if (hierarchy.allowedIdentifiers) {
      hierarchy.allowedIdentifiers.forEach(id => allowedIds.add(String(id || '').toLowerCase().trim()));
    }
    allowedIds.add(cleanUser.toLowerCase());

    const data = sheet.getDataRange().getValues();
    const headers = data[0].map(h => String(h || '').trim().toLowerCase());

    const findIndex = function(keys) {
      for (let k = 0; k < keys.length; k++) {
        const idx = headers.indexOf(keys[k]);
        if (idx !== -1) return idx;
      }
      return -1;
    };

    const idIdx = findIndex(["ticket id", "ticketid", "ticket_id", "id"]);
    const timeIdx = findIndex(["timestamp", "date time", "datetime", "date", "time"]);
    const compIdx = findIndex(["company name", "company", "companyname"]);
    const userIdx = findIndex(["user name", "username", "user id", "userid"]);
    const nameIdx = findIndex(["display name", "displayname", "name"]);
    const roleIdx = findIndex(["role", "user role", "userrole"]);
    const emailIdx = findIndex(["email", "user email", "email id"]);
    const phoneIdx = findIndex(["contact number", "mobile number", "mobile", "number", "phone"]);
    const mgrIdx = findIndex(["manager name", "manager", "managername"]);
    const menuIdx = findIndex(["menu", "main menu"]);
    const subIdx = findIndex(["sub menu", "submenu"]);
    const issueIdx = findIndex(["issue description", "issue", "problem", "description"]);
    const attachIdx = findIndex(["attachment", "file attachment", "file", "drive link", "file url", "attachment url"]);
    const statusIdx = findIndex(["status", "ticket status"]);

    const tickets = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const rComp = compIdx !== -1 ? String(row[compIdx] || '').trim().toLowerCase() : '';
      const rUser = userIdx !== -1 ? String(row[userIdx] || '').trim().toLowerCase() : '';
      const rEmail = emailIdx !== -1 ? String(row[emailIdx] || '').trim().toLowerCase() : '';
      const rName = nameIdx !== -1 ? String(row[nameIdx] || '').trim().toLowerCase() : '';
      const rMgr = mgrIdx !== -1 ? String(row[mgrIdx] || '').trim().toLowerCase() : '';

      // 1. Strict Company Filter: Ticket MUST belong to that particular company
      if (normTarget) {
        const normRow = rComp.replace(/\s+/g, ' ');
        if (normRow !== normTarget) {
          continue;
        }
      } else {
        // If company cannot be identified, never show tickets that have another company's name
        if (rComp !== '') {
          continue;
        }
      }

      // 2. Role-based visibility within the company
      let canView = false;
      if (isAdmin) {
        canView = true;
      } else if (isManager) {
        if (allowedEmails.has(rUser) || allowedEmails.has(rEmail) || allowedNames.has(rName) || allowedNames.has(rUser) || allowedIds.has(rUser)) {
          canView = true;
        } else if (allowedNames.has(rMgr) || allowedEmails.has(rMgr)) {
          canView = true;
        }
      } else {
        if (rUser === cleanUser.toLowerCase() || rEmail === cleanUser.toLowerCase() || (cleanUser.includes('@') && rEmail === cleanUser.toLowerCase())) {
          canView = true;
        } else if (allowedNames.has(rName) && rName !== '') {
          canView = true;
        }
      }

      if (!canView) continue;

      let timeFormatted = "";
      if (timeIdx !== -1 && row[timeIdx]) {
        if (row[timeIdx] instanceof Date) {
          timeFormatted = Utilities.formatDate(row[timeIdx], Session.getScriptTimeZone() || "GMT+5:30", "yyyy-MM-dd HH:mm");
        } else {
          timeFormatted = String(row[timeIdx]);
        }
      }

      tickets.push({
        ticketId: idIdx !== -1 ? String(row[idIdx] || '') : ("TKT-" + i),
        timestamp: timeFormatted,
        companyName: compIdx !== -1 ? String(row[compIdx] || '') : '',
        userName: userIdx !== -1 ? String(row[userIdx] || '') : '',
        displayName: nameIdx !== -1 ? String(row[nameIdx] || '') : '',
        role: roleIdx !== -1 ? String(row[roleIdx] || '') : '',
        email: emailIdx !== -1 ? String(row[emailIdx] || '') : '',
        mobileNumber: phoneIdx !== -1 ? String(row[phoneIdx] || '') : '',
        manager: mgrIdx !== -1 ? String(row[mgrIdx] || '') : '',
        menu: menuIdx !== -1 ? String(row[menuIdx] || '') : '',
        subMenu: subIdx !== -1 ? String(row[subIdx] || '') : '',
        issue: issueIdx !== -1 ? String(row[issueIdx] || '') : '',
        attachment: attachIdx !== -1 ? String(row[attachIdx] || '') : '',
        status: statusIdx !== -1 ? (String(row[statusIdx] || '').trim() || 'Open') : 'Open',
        raisedBy: (nameIdx !== -1 && row[nameIdx]) ? String(row[nameIdx]) : (userIdx !== -1 ? String(row[userIdx]) : '')
      });
    }

    tickets.reverse();

    return { 
      success: true, 
      tickets: tickets,
      isManager: isManager,
      isAdmin: isAdmin,
      currentUser: cleanUser,
      companyName: targetCompany
    };
  } catch (err) {
    Logger.log("Error in getSupportTicketsStatus: " + err);
    return { success: false, error: err.toString() };
  }
}



