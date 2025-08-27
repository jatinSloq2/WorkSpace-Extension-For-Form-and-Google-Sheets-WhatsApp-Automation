// ========== CONFIGURATION ==========
const CONFIG = {
  API_BASE_URL: "https://aigreentick.com/api/v1",
  BROADCAST_API_URL: "https://aigreentick.com/api/v1/broadcast",
  ADDON_NAME: "Ai Green Tick",
  BRAND_COLOR: "#0B8043",
  LOGO_URL: "https://lh3.googleusercontent.com/ogw/AF2bZygXrG5Y4Hf2RRF6V2JunFv5uUahiM9MkDMXJZnfTTcyxQ=s32-c-mo"
};

// ========== UTILITY FUNCTIONS ==========
class PropertyManager {
  static getDocProps() {
    try {
      return PropertiesService.getDocumentProperties();
    } catch (error) {
      Logger.log(`getDocumentProperties failed: ${error}`);
      return null;
    }
  }

  static safeGetDocProperty(key) {
    try {
      const props = this.getDocProps();
      return props ? props.getProperty(key) : null;
    } catch (error) {
      Logger.log(`Failed to get document property ${key}: ${error}`);
      return null;
    }
  }

  static safeSetDocProperty(key, value) {
    try {
      const props = this.getDocProps();
      if (props) {
        props.setProperty(key, value);
        return true;
      }
      return false;
    } catch (error) {
      Logger.log(`Failed to set document property ${key}: ${error}`);
      return false;
    }
  }
}

class AuthManager {
  static detectAuthStatus() {
    try {
      const token = PropertiesService.getUserProperties().getProperty("API_TOKEN");
      return {
        authorized: true,
        loggedIn: !!token,
        token: token
      };
    } catch (error) {
      return {
        authorized: false,
        loggedIn: false,
        token: null
      };
    }
  }

  static fetchUserProfile() {
    try {
      const token = PropertiesService.getUserProperties().getProperty("API_TOKEN");
      if (!token) return null;

      const response = APIClient.callApi("/dashboard", "get", null, token);
      if (response.success && response.data?.data?.user) {
        PropertiesService.getUserProperties().setProperty("USER_PROFILE_DATA", JSON.stringify(response.data.data.user));
        return response.data.data.user;
      }
      return null;
    } catch (error) {
      Logger.log(`Error in fetchUserProfile: ${error}`);
      return null;
    }
  }

  static handleLogin(email, password) {
    try {
      const response = APIClient.callApi("/login", "post", { email, password });
      if (response.success && response.data.success?.api_token) {
        const token = response.data.success.api_token;
        const user = response.data.success;

        const props = PropertiesService.getUserProperties();
        props.setProperty("API_TOKEN", token);
        props.setProperty("USER_PROFILE_DATA", JSON.stringify(user));
        SpreadsheetApp.flush();

        MenuManager.autoSetupMenu();
        SpreadsheetApp.getUi().alert("✅ Login successful!");
        return { success: true };
      } else {
        return { success: false, message: response.message || "Login failed." };
      }
    } catch (error) {
      Logger.log(`Error in handleLogin: ${error}`);
      return { success: false, message: error.toString() };
    }
  }

  static handleLogout() {
    try {
      PropertiesService.getUserProperties().deleteAllProperties();
      MenuManager.autoSetupMenu();
      SpreadsheetApp.getUi().alert("✅ Logged out successfully.");
    } catch (error) {
      Logger.log(`Error in handleLogout: ${error}`);
      SpreadsheetApp.getUi().alert(`❌ Logout error: ${error}`);
    }
  }
}

class APIClient {
  static callApi(endpoint, method = "get", payload = null, token = null) {
    const headers = token ? { Authorization: "Bearer " + token } : {};
    const options = {
      method,
      contentType: "application/json",
      headers,
      muteHttpExceptions: true,
    };

    if (payload) {
      options.payload = JSON.stringify(payload);
      Logger.log(`Payload after stringify: ${options.payload}`);
    }

    try {
      const response = UrlFetchApp.fetch(CONFIG.API_BASE_URL + endpoint, options);
      const code = response.getResponseCode();
      const result = JSON.parse(response.getContentText());

      if (code >= 200 && code < 300) {
        return { success: true, data: result };
      } else {
        Logger.log(`API Error ${code}: ${response.getContentText()}`);
        return { success: false, message: result.message || "Unknown API error", code };
      }
    } catch (e) {
      Logger.log(`API Call Exception: ${e.message}`);
      return { success: false, message: e.message };
    }
  }

  static callBroadcastApi(payload, token) {
    const payloadString = JSON.stringify(payload);
    Logger.log(`📤 Broadcast API Payload: ${payloadString}`);

    try {
      const options = {
        method: "POST",
        contentType: "application/json",
        headers: { Authorization: "Bearer " + token },
        payload: payloadString,
        muteHttpExceptions: true
      };

      const response = UrlFetchApp.fetch(CONFIG.BROADCAST_API_URL, options);
      const code = response.getResponseCode();
      const responseText = response.getContentText();

      Logger.log(`📥 Broadcast API Response Code: ${code}`);
      Logger.log(`📥 Broadcast API Response Body: ${responseText}`);

      if (code >= 200 && code < 300) {
        Logger.log('✅ WhatsApp message sent successfully');
        return { success: true };
      } else {
        Logger.log(`❌ Failed to send WhatsApp message: ${code}`);
        return { success: false };
      }
    } catch (error) {
      Logger.log(`❌ Broadcast API Exception: ${error}`);
      return { success: false };
    }
  }
}

class MenuManager {
  static autoSetupMenu() {
    try {
      const status = AuthManager.detectAuthStatus();
      const ui = SpreadsheetApp.getUi();

      if (status.loggedIn) {
        ui.createAddonMenu()
          .addItem("Profile & Balance", "showUserProfile")
          .addItem("Compose & Send WhatsApp", "showWhatsappComposer")
          .addItem("Form Integration Settings", "showFormIntegrationFromMenu")
          .addToUi();
      } else if (status.authorized) {
        ui.createAddonMenu()
          .addItem("Login", "showLoginPopup")
          .addToUi();
      } else {
        ui.createAddonMenu()
          .addItem("🔧 Setup & Login", "showLoginPopup")
          .addToUi();
      }

      Logger.log(`Auto-setup menu completed for status: ${JSON.stringify(status)}`);
      return true;
    } catch (error) {
      Logger.log(`Error in autoSetupMenu: ${error}`);
      return false;
    }
  }
}

class CardBuilder {
  static createWelcomeCard() {
    return CardService.newCardBuilder()
      .setHeader(CardService.newCardHeader()
        .setTitle(CONFIG.ADDON_NAME)
        .setSubtitle('WhatsApp Automation Tool')
        .setImageUrl(CONFIG.LOGO_URL))
      .addSection(CardService.newCardSection()
        .addWidget(CardService.newTextParagraph()
          .setText('🚀 Welcome to Ai Green Tick!'))
        .addWidget(CardService.newTextParagraph()
          .setText('WhatsApp automation tool for Google Sheets. Get started by setting up the menu and logging in.'))
        .addWidget(CardService.newTextButton()
          .setText('🔧 Setup & Authorize')
          .setBackgroundColor(CONFIG.BRAND_COLOR)
          .setOnClickAction(CardService.newAction()
            .setFunctionName('setupAndAuthorize')))
        .addWidget(CardService.newTextParagraph()
          .setText('💡 After setup, find more options in Extensions → Ai Green Tick menu.')))
      .build();
  }

  static createAuthorizedCard() {
    return CardService.newCardBuilder()
      .setHeader(CardService.newCardHeader().setTitle('Ai Green Tick - Authorized'))
      .addSection(CardService.newCardSection()
        .addWidget(CardService.newTextParagraph()
          .setText('✅ Authorization completed!'))
        .addWidget(CardService.newTextParagraph()
          .setText('Please login to start using WhatsApp automation.'))
        .addWidget(CardService.newTextButton()
          .setText('Login Now')
          .setBackgroundColor(CONFIG.BRAND_COLOR)
          .setOnClickAction(CardService.newAction()
            .setFunctionName('showLoginCard')))
        .addWidget(CardService.newTextParagraph()
          .setText('You can also login via Extensions → Ai Green Tick → Login')))
      .build();
  }

  static createLoggedInCard() {
    return CardService.newCardBuilder()
      .setHeader(CardService.newCardHeader().setTitle('Ai Green Tick - Ready'))
      .addSection(CardService.newCardSection()
        .addWidget(CardService.newTextParagraph()
          .setText('You are logged in and ready to go!'))
        .addWidget(CardService.newButtonSet()
          .addButton(CardService.newTextButton()
            .setText('Profile & Balance')
            .setOnClickAction(CardService.newAction()
              .setFunctionName('showUserProfileCard')))
          .addButton(CardService.newTextButton()
            .setText('Send WhatsApp')
            .setOnClickAction(CardService.newAction()
              .setFunctionName('showWhatsappComposerCard'))))
        .addWidget(CardService.newButtonSet()
          .addButton(CardService.newTextButton()
            .setText('Form Integration')
            .setOnClickAction(CardService.newAction()
              .setFunctionName('showFormIntegrationCard')))
          .addButton(CardService.newTextButton()
            .setText('Refresh Data')
            .setOnClickAction(CardService.newAction()
              .setFunctionName('refreshUserData'))))
        .addWidget(CardService.newTextButton()
          .setText('Logout')
          .setOnClickAction(CardService.newAction()
            .setFunctionName('handleLogoutCard'))))
      .build();
  }

  static createErrorCard(error) {
    return CardService.newCardBuilder()
      .setHeader(CardService.newCardHeader().setTitle(CONFIG.ADDON_NAME))
      .addSection(CardService.newCardSection()
        .addWidget(CardService.newTextParagraph()
          .setText(`❌ Error loading add-on: ${error}`)))
      .build();
  }
}

// ========== MAIN ADD-ON FUNCTIONS ==========

function onHomepage(e) {
  try {
    Logger.log("=== ON HOMEPAGE TRIGGERED ===");
    Logger.log(`Event: ${JSON.stringify(e, null, 2)}`);

    const status = AuthManager.detectAuthStatus();
    Logger.log(`Auto-detected status: ${JSON.stringify(status, null, 2)}`);

    let card;
    if (status.loggedIn) {
      card = CardBuilder.createLoggedInCard();
    } else if (status.authorized) {
      card = CardBuilder.createAuthorizedCard();
    } else {
      card = CardBuilder.createWelcomeCard();
    }

    Logger.log("Homepage card created successfully");
    return card;

  } catch (error) {
    Logger.log("=== ON HOMEPAGE ERROR ===");
    Logger.log(`Error in onHomepage: ${error}`);
    return CardBuilder.createErrorCard(error.toString());
  }
}

function setupAndAuthorize() {
  try {
    Logger.log("=== SETUP AND AUTHORIZE ===");

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    Logger.log(`Spreadsheet access OK: ${spreadsheet.getName()}`);

    const props = PropertiesService.getDocumentProperties();
    props.setProperty("ADDON_SETUP", new Date().toISOString());
    Logger.log("Document properties access OK");

    const userProps = PropertiesService.getUserProperties();
    const existingToken = userProps.getProperty("API_TOKEN");
    Logger.log(`User properties access OK, has token: ${!!existingToken}`);

    MenuManager.autoSetupMenu();

    if (existingToken) {
      return CardService.newActionResponseBuilder()
        .setNotification(CardService.newNotification()
          .setText('✅ Already authorized and logged in! Menu ready.'))
        .setNavigation(CardService.newNavigation().updateCard(CardBuilder.createLoggedInCard()))
        .build();
    } else {
      return CardService.newActionResponseBuilder()
        .setNotification(CardService.newNotification()
          .setText('✅ Authorized! You can now login via the menu or card.'))
        .setNavigation(CardService.newNavigation().updateCard(CardBuilder.createAuthorizedCard()))
        .build();
    }

  } catch (error) {
    Logger.log(`Setup and authorize failed: ${error}`);

    if (error.toString().includes("authorization")) {
      return CardService.newActionResponseBuilder()
        .setNotification(CardService.newNotification()
          .setText('❌ Authorization required. Please click "Authorize" when prompted by Google.'))
        .build();
    } else {
      return CardService.newActionResponseBuilder()
        .setNotification(CardService.newNotification()
          .setText(`❌ Setup failed: ${error}`))
        .build();
    }
  }
}

function onOpen() {
  try {
    Logger.log("=== ON OPEN TRIGGERED ===");
    MenuManager.autoSetupMenu();
    Logger.log("Auto-setup menu completed in onOpen");
  } catch (error) {
    Logger.log(`Error in onOpen: ${error}`);
    // Fallback to basic menu
    try {
      const ui = SpreadsheetApp.getUi();
      ui.createAddonMenu()
        .addItem("🔧 Setup & Login", "showLoginPopup")
        .addToUi();
    } catch (fallbackError) {
      Logger.log(`Fallback menu creation also failed: ${fallbackError}`);
    }
  }
}

function onInstall(e) {
  try {
    Logger.log("=== ON INSTALL TRIGGERED ===");
    Logger.log(`Install event: ${JSON.stringify(e, null, 2)}`);
    onOpen();
    Logger.log("Add-on installed and auto-configured successfully");
  } catch (error) {
    Logger.log(`Error in onInstall: ${error}`);
  }
}

// ========== CARD ACTION HANDLERS ==========

function showLoginCard() {
  try {
    const card = CardService.newCardBuilder()
      .setHeader(CardService.newCardHeader().setTitle('Login to Ai Green Tick'))
      .addSection(CardService.newCardSection()
        .addWidget(CardService.newTextParagraph()
          .setText('Please login using your Ai Green Tick credentials.'))
        .addWidget(CardService.newTextButton()
          .setText('🔓 Open Login Dialog')
          .setBackgroundColor(CONFIG.BRAND_COLOR)
          .setOnClickAction(CardService.newAction()
            .setFunctionName('triggerLoginDialog')))
        .addWidget(CardService.newTextParagraph()
          .setText('Or use Extensions → Ai Green Tick → Login from the sheet menu.')))
      .build();

    return CardService.newActionResponseBuilder()
      .setNavigation(CardService.newNavigation().pushCard(card))
      .build();
  } catch (error) {
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText(`❌ Error: ${error}`))
      .build();
  }
}

function triggerLoginDialog() {
  try {
    showLoginPopup();
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText('Login dialog opened'))
      .build();
  } catch (error) {
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText(`❌ Could not open login dialog: ${error}`))
      .build();
  }
}

function refreshUserData() {
  try {
    const user = AuthManager.fetchUserProfile();
    if (user) {
      return CardService.newActionResponseBuilder()
        .setNotification(CardService.newNotification()
          .setText('User data refreshed!'))
        .setNavigation(CardService.newNavigation().updateCard(CardBuilder.createLoggedInCard()))
        .build();
    } else {
      return CardService.newActionResponseBuilder()
        .setNotification(CardService.newNotification()
          .setText('❌ Please login first'))
        .setNavigation(CardService.newNavigation().updateCard(CardBuilder.createAuthorizedCard()))
        .build();
    }
  } catch (error) {
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText(`❌ Refresh failed: ${error}`))
      .build();
  }
}

function showUserProfileCard() {
  try {
    const status = AuthManager.detectAuthStatus();
    if (!status.loggedIn) {
      return CardService.newActionResponseBuilder()
        .setNotification(CardService.newNotification()
          .setText('❌ Please login first'))
        .setNavigation(CardService.newNavigation().updateCard(CardBuilder.createAuthorizedCard()))
        .build();
    }

    const user = AuthManager.fetchUserProfile();
    if (!user) {
      return CardService.newActionResponseBuilder()
        .setNotification(CardService.newNotification()
          .setText('❌ Could not load profile data'))
        .build();
    }

    const card = CardService.newCardBuilder()
      .setHeader(CardService.newCardHeader().setTitle('User Profile'))
      .addSection(CardService.newCardSection()
        .addWidget(CardService.newKeyValue()
          .setTopLabel('Name')
          .setContent(user.name || 'N/A'))
        .addWidget(CardService.newKeyValue()
          .setTopLabel('Email')
          .setContent(user.email || 'N/A'))
        .addWidget(CardService.newKeyValue()
          .setTopLabel('Balance')
          .setContent(user.balance || '0'))
        .addWidget(CardService.newTextButton()
          .setText('📊 Open Full Profile')
          .setOnClickAction(CardService.newAction()
            .setFunctionName('showUserProfileSheet'))))
      .build();

    return CardService.newActionResponseBuilder()
      .setNavigation(CardService.newNavigation().pushCard(card))
      .build();
  } catch (error) {
    Logger.log(`Error in showUserProfileCard: ${error}`);
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText(`❌ Error: ${error}`))
      .build();
  }
}

function showWhatsappComposerCard() {
  try {
    const status = AuthManager.detectAuthStatus();
    if (!status.loggedIn) {
      return CardService.newActionResponseBuilder()
        .setNotification(CardService.newNotification()
          .setText('❌ Please login first'))
        .setNavigation(CardService.newNavigation().updateCard(CardBuilder.createAuthorizedCard()))
        .build();
    }

    showWhatsappComposer();
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText('✅ WhatsApp composer opened'))
      .build();
  } catch (error) {
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText(`❌ Error: ${error}`))
      .build();
  }
}

function showUserProfileSheet() {
  try {
    showUserProfile();
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText('✅ Profile opened in sheet'))
      .build();
  } catch (error) {
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText(`❌ Error: ${error}`))
      .build();
  }
}

function handleLogoutCard() {
  try {
    AuthManager.handleLogout();
    return CardService.newActionResponseBuilder()
      .setNavigation(CardService.newNavigation().updateCard(CardBuilder.createAuthorizedCard()))
      .build();
  } catch (error) {
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText(`❌ Error: ${error}`))
      .build();
  }
}

// ========== LOGIN & USER FUNCTIONS ==========

function showLoginPopup() {
  try {
    const status = AuthManager.detectAuthStatus();
    if (status.loggedIn) {
      SpreadsheetApp.getUi().alert("✅ Already logged in!");
      MenuManager.autoSetupMenu();
      return;
    }

    const html = HtmlService.createHtmlOutputFromFile("login").setWidth(400).setHeight(300);
    SpreadsheetApp.getUi().showModalDialog(html, "Login");
  } catch (error) {
    Logger.log(`HTML login file not found, using fallback: ${error}`);
    // Fallback dialog
    const ui = SpreadsheetApp.getUi();
    const emailResponse = ui.prompt('Login to Ai Green Tick', 'Enter your email:', ui.ButtonSet.OK_CANCEL);
    if (emailResponse.getSelectedButton() === ui.Button.OK) {
      const email = emailResponse.getResponseText();
      const passwordResponse = ui.prompt('Login', 'Enter your password:', ui.ButtonSet.OK_CANCEL);
      if (passwordResponse.getSelectedButton() === ui.Button.OK) {
        const password = passwordResponse.getResponseText();
        const result = AuthManager.handleLogin(email, password);
        if (!result.success) {
          ui.alert(`❌ Login failed: ${result.message}`);
        }
      }
    }
  }
}

function handleLogin(email, password) {
  return AuthManager.handleLogin(email, password);
}

function handleLogout() {
  return AuthManager.handleLogout();
}

function showUserProfile() {
  const user = AuthManager.fetchUserProfile();
  if (!user) {
    SpreadsheetApp.getUi().alert("❌ Failed to load user profile. Please login first.");
    return;
  }

  try {
    const htmlTemplate = HtmlService.createTemplateFromFile("userProfile");
    htmlTemplate.user = user;
    const html = htmlTemplate.evaluate().setWidth(500).setHeight(500);
    SpreadsheetApp.getUi().showModalDialog(html, "User Profile");
  } catch (error) {
    Logger.log(`HTML userProfile file not found, using fallback: ${error}`);
    const ui = SpreadsheetApp.getUi();
    const message = `📊 User Profile\n\nName: ${user.name || 'N/A'}\nEmail: ${user.email || 'N/A'}\nBalance: ${user.balance || '0'}\nCountry: ${user.country || 'N/A'}`;
    ui.alert(message);
  }
}

// ========== WHATSAPP MESSAGING FUNCTIONS ==========

function fetchMsgTemplate() {
  try {
    const token = PropertiesService.getUserProperties().getProperty("API_TOKEN");
    if (!token) return { success: false, message: "Login required." };
    return APIClient.callApi("/wa-templates?type=list", "get", null, token);
  } catch (error) {
    Logger.log(`Error in fetchMsgTemplate: ${error}`);
    return { success: false, message: error.toString() };
  }
}

function getTemplateById(templateId) {
  const token = PropertiesService.getUserProperties().getProperty("API_TOKEN");
  if (!token) throw new Error("Login required.");
  const response = APIClient.callApi(`/wa-templates/${templateId}`, "get", null, token);
  Logger.log(response);
  if (!response.success) throw new Error(response.message);
  return response.data;
}

function showWhatsappComposer() {
  try {
    const response = fetchMsgTemplate();
    if (!response.success) {
      SpreadsheetApp.getUi().alert(`❌ ${response.message}`);
      return;
    }

    const templates = response.data?.data || [];
    if (!templates.length) {
      SpreadsheetApp.getUi().alert("❌ No templates found.");
      return;
    }

    const user = AuthManager.fetchUserProfile();

    const htmlTemplate = HtmlService.createTemplateFromFile("whatsappComposer");
    htmlTemplate.templates = templates;
    htmlTemplate.user = user;
    const html = htmlTemplate.evaluate().setWidth(600).setHeight(650);
    SpreadsheetApp.getUi().showModalDialog(html, "Send WhatsApp Messages");
  } catch (error) {
    Logger.log(`Error in showWhatsappComposer: ${error}`);
    SpreadsheetApp.getUi().alert(`❌ Error: ${error}`);
  }
}

function sendWhatsappMessagesFromColumnRange(data) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const token = PropertiesService.getUserProperties().getProperty("API_TOKEN");

    if (!token) return { success: false, message: "Login required." };

    const profile = JSON.parse(PropertiesService.getUserProperties().getProperty("USER_PROFILE_DATA") || '{}');
    const countryId = profile.country_id || "91";

    let mobileRange;
    try {
      mobileRange = sheet.getRange(data.mobileRange);
    } catch (e) {
      return { success: false, message: "Invalid mobile range." };
    }

    const startRow = mobileRange.getRow();
    const numRows = mobileRange.getNumRows();
    const mobileCol = mobileRange.getColumn();
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const dataRows = sheet.getRange(startRow, 1, numRows, sheet.getLastColumn()).getValues();

    const variableCols = (data.variableHeaders || []).map(h => {
      const idx = headers.findIndex(col => col.toLowerCase() === h.toLowerCase());
      if (idx === -1) throw new Error(`Variable column '${h}' not found.`);
      return { name: h, index: idx };
    });

    const variablesArray = [];
    const validNumbers = [];

    for (let i = 0; i < dataRows.length; i++) {
      let mobile = String(dataRows[i][mobileCol - 1]).replace(/\D/g, "");

      if (/^91\d{10}$/.test(mobile)) {
        mobile = mobile.slice(-10);
      }

      if (!/^\d{10}$/.test(mobile)) continue;

      const mobileNum = Number(mobile);
      validNumbers.push(mobileNum);
      variablesArray.push({
        mobile: mobileNum,
        variable: variableCols.map((col, idx) => ({
          variable: (idx + 1).toString(),
          value: dataRows[i][col.index]
        }))
      });
    }

    if (!validNumbers.length) {
      SpreadsheetApp.getUi().alert("❌ No valid mobile numbers found.");
      return { success: false, message: "No valid numbers" };
    }

    if (variableCols.length > 0) {
      variablesArray.push({
        variable: variableCols.map((col, idx) => ({
          variable: (idx + 1).toString()
        }))
      });
    }

    const payload = {
      template_id: String(data.templateId),
      col_name: "0",
      country_id: countryId,
      camp_name: data.campName || "Default Campaign",
      is_media: data.isMedia || false,
      media_type: data.mediaType || "",
      media_url: data.mediaUrl || "",
      mobile_numbers: validNumbers,
      schedule_date: data.scheduleDate || "",
      variables: variablesArray
    };

    const response = APIClient.callApi("/csv", "post", payload, token);
    Logger.log(`Response: ${JSON.stringify(response, null, 2)}`);

    if (response.success) {
      SpreadsheetApp.getUi().alert(`✅ Broadcast sent to ${validNumbers.length} numbers!`);
      return { success: true };
    } else {
      SpreadsheetApp.getUi().alert(`❌ ${response.message}`);
      return { success: false, message: response.message };
    }
  } catch (error) {
    Logger.log(`Error in sendWhatsappMessagesFromColumnRange: ${error}`);
    SpreadsheetApp.getUi().alert(`❌ Error: ${error}`);
    return { success: false, message: error.toString() };
  }
}

function getSelectedRangeA1Notation() {
  try {
    const range = SpreadsheetApp.getActiveRange();
    return range ? range.getA1Notation() : "";
  } catch (error) {
    Logger.log(`Error in getSelectedRangeA1Notation: ${error}`);
    return "";
  }
}

// ========== FORM INTEGRATION FUNCTIONS ==========

class FormIntegration {
  static checkIfSheetLinkedToForm() {
    try {
      const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
      const formUrl = spreadsheet.getFormUrl();

      if (!formUrl) {
        return { isLinked: false, reason: 'No form URL found' };
      }

      try {
        const form = FormApp.openByUrl(formUrl);
        const destinationId = form.getDestinationId();

        if (destinationId !== spreadsheet.getId()) {
          return { isLinked: false, reason: 'Form links to different spreadsheet' };
        }

        return {
          isLinked: true,
          formTitle: form.getTitle(),
          formId: form.getId(),
          formUrl: formUrl
        };
      } catch (formError) {
        return { isLinked: false, reason: 'Form not accessible' };
      }
    } catch (error) {
      return { isLinked: false, reason: `Error checking form: ${error.message}` };
    }
  }

  static getFormIntegrationSettings() {
    try {
      const settings = PropertyManager.safeGetDocProperty("FORM_INTEGRATION_SETTINGS");
      return settings ? JSON.parse(settings) : null;
    } catch (error) {
      Logger.log(`Error getting form integration settings: ${error}`);
      return null;
    }
  }

  static saveFormIntegrationSettings(settings) {
    try {
      Logger.log(`Saving form integration settings: ${JSON.stringify(settings)}`);
      const success = PropertyManager.safeSetDocProperty("FORM_INTEGRATION_SETTINGS", JSON.stringify(settings));

      if (success) {
        if (settings.enabled) {
          this.setupFormSubmitTrigger();
        } else {
          this.removeFormSubmitTrigger();
        }
        return { success: true };
      } else {
        return { success: false, message: "Failed to save settings" };
      }
    } catch (error) {
      Logger.log(`Error saving form integration settings: ${error}`);
      return { success: false, message: error.toString() };
    }
  }

  static setupFormSubmitTrigger() {
    try {
      this.removeFormSubmitTrigger();
      const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

      ScriptApp.newTrigger('onFormSubmit')
        .forSpreadsheet(spreadsheet)
        .onFormSubmit()
        .create();

      Logger.log('✅ Form submit trigger created');
      return true;
    } catch (error) {
      Logger.log(`Error setting up form submit trigger: ${error}`);
      return false;
    }
  }

  static removeFormSubmitTrigger() {
    try {
      const triggers = ScriptApp.getProjectTriggers();
      triggers.forEach(trigger => {
        if (trigger.getHandlerFunction() === 'onFormSubmit') {
          ScriptApp.deleteTrigger(trigger);
        }
      });
      return true;
    } catch (error) {
      Logger.log(`Error removing form submit triggers: ${error}`);
      return false;
    }
  }

 static processFormSubmission(rowIndex) {
  try {
    const settings = this.getFormIntegrationSettings();
    if (!settings) return;

    const token = PropertiesService.getUserProperties().getProperty("API_TOKEN");
    if (!token) return;

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const dataRow = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getValues()[0];

    // Find phone column
    const phoneColIndex = headers.findIndex(h =>
      h.toString().toLowerCase() === settings.phoneColumn.toLowerCase()
    );

    if (phoneColIndex === -1) return;

    // Clean phone number
    let mobile = String(dataRow[phoneColIndex] || '').replace(/\D/g, "");
    if (/^91\d{10}$/.test(mobile)) mobile = mobile.slice(-10);
    if (!/^\d{10}$/.test(mobile)) return;

    // Prepare variables
    let variables = "";
    if (settings.variableHeaders?.length > 0) {
      const variableValues = [];
      settings.variableHeaders.forEach(varHeader => {
        const colIndex = headers.findIndex(h =>
          h.toString().toLowerCase() === varHeader.toLowerCase()
        );
        if (colIndex !== -1) {
          variableValues.push(String(dataRow[colIndex] || ""));
        }
      });
      
      // Always join with comma - API expects a comma-separated string
      variables = variableValues.join(",");
    }

    // Get user profile
    const profile = JSON.parse(
      PropertiesService.getUserProperties().getProperty("USER_PROFILE_DATA") || '{}'
    );
    const countryId = profile.country_id || "91";

    // Prepare payload
    const payload = {
      template_id: String(settings.templateId),
      country_id: parseInt(countryId),
      camp_name: settings.campName || "Form Integration",
      mobile_numbers: [mobile],
      is_media: false,
      media_type: "",
      media_url: "",
      schedule_date: "",
      variables: variables
    };

    // Call broadcast API
    APIClient.callBroadcastApi(payload, token);
  } catch (error) {
    Logger.log(`Error in processFormSubmission: ${error}`);
  }
}
}

function showFormIntegrationCard() {
  try {
    const status = AuthManager.detectAuthStatus();
    if (!status.loggedIn) {
      return CardService.newActionResponseBuilder()
        .setNotification(CardService.newNotification()
          .setText('❌ Please login first'))
        .build();
    }

    const formCheck = FormIntegration.checkIfSheetLinkedToForm();

    if (!formCheck.isLinked) {
      const card = CardService.newCardBuilder()
        .setHeader(CardService.newCardHeader().setTitle('⚠️ Form Setup Required'))
        .addSection(CardService.newCardSection()
          .addWidget(CardService.newTextParagraph()
            .setText('This spreadsheet is not connected to a Google Form.\n\nTo enable form integration:\n• Go to Tools → Create a form\n• OR link existing form from form\'s Responses tab'))
          .addWidget(CardService.newButtonSet()
            .addButton(CardService.newTextButton()
              .setText('🔄 Check Again')
              .setOnClickAction(CardService.newAction()
                .setFunctionName('showFormIntegrationCard')))
            .addButton(CardService.newTextButton()
              .setText('⚙️ Setup Form')
              .setOnClickAction(CardService.newAction()
                .setFunctionName('showFormSetupDialog')))))
        .build();

      return CardService.newActionResponseBuilder()
        .setNavigation(CardService.newNavigation().pushCard(card))
        .build();
    }

    const settings = FormIntegration.getFormIntegrationSettings();
    const statusText = settings?.enabled ? 'Enabled ✅' : 'Disabled ❌';

    const card = CardService.newCardBuilder()
      .setHeader(CardService.newCardHeader().setTitle('Form Integration'))
      .addSection(CardService.newCardSection()
        .addWidget(CardService.newTextParagraph()
          .setText('🔗 Auto-send WhatsApp messages for new form submissions'))
        .addWidget(CardService.newKeyValue()
          .setTopLabel('Status')
          .setContent(statusText))
        .addWidget(CardService.newKeyValue()
          .setTopLabel('Form')
          .setContent(formCheck.formTitle || 'Connected'))
        .addWidget(CardService.newButtonSet()
          .addButton(CardService.newTextButton()
            .setText('⚙️ Settings')
            .setOnClickAction(CardService.newAction()
              .setFunctionName('triggerFormIntegrationDialog')))
          .addButton(CardService.newTextButton()
            .setText(settings?.enabled ? '⏸️ Disable' : '▶️ Enable')
            .setOnClickAction(CardService.newAction()
              .setFunctionName('toggleFormIntegration')))))
      .build();

    return CardService.newActionResponseBuilder()
      .setNavigation(CardService.newNavigation().pushCard(card))
      .build();
  } catch (error) {
    Logger.log(`Error in showFormIntegrationCard: ${error}`);
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText(`❌ Error: ${error}`))
      .build();
  }
}

function showFormIntegrationFromMenu() {
  try {
    const status = AuthManager.detectAuthStatus();
    if (!status.loggedIn) {
      SpreadsheetApp.getUi().alert('❌ Please login first');
      return;
    }

    const formCheck = FormIntegration.checkIfSheetLinkedToForm();
    if (!formCheck.isLinked) {
      showFormSetupDialog();
      return;
    }

    showFormIntegrationDialog();
  } catch (error) {
    Logger.log(`Error in showFormIntegrationFromMenu: ${error}`);
    SpreadsheetApp.getUi().alert(`❌ Error: ${error}`);
  }
}

function showFormSetupDialog() {
  try {
    const htmlTemplate = HtmlService.createTemplateFromFile("formIntegrationSetup");
    const html = htmlTemplate.evaluate().setWidth(650).setHeight(700);
    SpreadsheetApp.getUi().showModalDialog(html, "Form Integration Setup");
  } catch (error) {
    Logger.log(`Error in showFormSetupDialog: ${error}`);
    SpreadsheetApp.getUi().alert(`❌ Error opening setup dialog: ${error}`);
  }
}

function triggerFormSetupDialog() {
  try {
    showFormSetupDialog();
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText('✅ Form setup dialog opened'))
      .build();
  } catch (error) {
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText(`❌ Could not open setup dialog: ${error}`))
      .build();
  }
}

function triggerFormIntegrationDialog() {
  try {
    const formCheck = FormIntegration.checkIfSheetLinkedToForm();
    if (!formCheck.isLinked) {
      return CardService.newActionResponseBuilder()
        .setNotification(CardService.newNotification()
          .setText(`❌ ${formCheck.reason}`))
        .build();
    }

    showFormIntegrationDialog();
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText('✅ Form integration dialog opened'))
      .build();
  } catch (error) {
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText(`❌ Could not open dialog: ${error}`))
      .build();
  }
}

function showFormIntegrationDialog() {
  try {
    const response = fetchMsgTemplate();
    if (!response.success) {
      SpreadsheetApp.getUi().alert(`❌ ${response.message}`);
      return;
    }

    const templates = response.data?.data || [];
    if (!templates.length) {
      SpreadsheetApp.getUi().alert("❌ No templates found.");
      return;
    }

    const settings = FormIntegration.getFormIntegrationSettings();
    const htmlTemplate = HtmlService.createTemplateFromFile("formIntegration");
    htmlTemplate.templates = templates;
    htmlTemplate.settings = settings;

    const html = htmlTemplate.evaluate().setWidth(600).setHeight(650);
    SpreadsheetApp.getUi().showModalDialog(html, "Form Integration Settings");
  } catch (error) {
    Logger.log(`Error in showFormIntegrationDialog: ${error}`);
    SpreadsheetApp.getUi().alert(`❌ Error: ${error}`);
  }
}

function getFormIntegrationSettings() {
  return FormIntegration.getFormIntegrationSettings();
}

function saveFormIntegrationSettings(settings) {
  return FormIntegration.saveFormIntegrationSettings(settings);
}

function toggleFormIntegration() {
  try {
    const formCheck = FormIntegration.checkIfSheetLinkedToForm();
    if (!formCheck.isLinked) {
      return CardService.newActionResponseBuilder()
        .setNotification(CardService.newNotification()
          .setText('❌ Form not connected'))
        .build();
    }

    const settings = FormIntegration.getFormIntegrationSettings();
    if (!settings) {
      return CardService.newActionResponseBuilder()
        .setNotification(CardService.newNotification()
          .setText('❌ Please configure settings first'))
        .build();
    }

    settings.enabled = !settings.enabled;
    FormIntegration.saveFormIntegrationSettings(settings);

    const statusText = settings.enabled ? 'enabled' : 'disabled';
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText(`✅ Form integration ${statusText}`))
      .setNavigation(CardService.newNavigation().updateCard(showFormIntegrationCard().getNavigation().getPushCard()))
      .build();
  } catch (error) {
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification()
        .setText(`❌ Error: ${error}`))
      .build();
  }
}

function onFormSubmit(e) {
  try {
    const settings = FormIntegration.getFormIntegrationSettings();
    if (!settings?.enabled) {
      Logger.log("Form integration is disabled");
      return;
    }

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const rowIndex = sheet.getLastRow();

    FormIntegration.processFormSubmission(rowIndex);
  } catch (error) {
    Logger.log(`Error in onFormSubmit: ${error}`);
  }
}

function getSheetHeaders() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    if (sheet.getLastRow() === 0) return [];

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    return headers.filter(h => h && h.toString().trim() !== "");
  } catch (error) {
    Logger.log(`Error getting sheet headers: ${error}`);
    return [];
  }
}