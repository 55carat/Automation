function openLabelGeneratorUI() {
  const html = HtmlService.createHtmlOutputFromFile('4ShipGlobalANDrockethtml')
    .setWidth(420)
    .setHeight(300);
  SpreadsheetApp.getUi().showModalDialog(html, 'Generating Labels');
}

function sanitizeText(value) {
  if (!value) return "";

  let text = String(value);

  const charMap = {
    // German
    'ß':'ss','ẞ':'SS',
    'ä':'ae','Ä':'Ae',
    'ö':'oe','Ö':'Oe',
    'ü':'ue','Ü':'Ue',

    // Scandinavian
    'æ':'ae','Æ':'AE',
    'ø':'o','Ø':'O',
    'å':'a','Å':'A',

    // French
    'œ':'oe','Œ':'OE',
    'ç':'c','Ç':'C',

    // Spanish
    'ñ':'n','Ñ':'N',

    // Polish
    'ł':'l','Ł':'L',
    'ą':'a','Ą':'A',
    'ę':'e','Ę':'E',
    'ś':'s','Ś':'S',
    'ć':'c','Ć':'C',
    'ń':'n','Ń':'N',
    'ż':'z','Ż':'Z',
    'ź':'z','Ź':'Z',

    // Czech / Slovak
    'č':'c','Č':'C',
    'ď':'d','Ď':'D',
    'ě':'e','Ě':'E',
    'ň':'n','Ň':'N',
    'ř':'r','Ř':'R',
    'š':'s','Š':'S',
    'ť':'t','Ť':'T',
    'ž':'z','Ž':'Z',

    // Turkish
    'ğ':'g','Ğ':'G',
    'ş':'s','Ş':'S',
    'ı':'i','İ':'I',

    // Romanian
    'ș':'s','Ș':'S',
    'ț':'t','Ț':'T',
    'ă':'a','Ă':'A',
    'â':'a','Â':'A',
    'î':'i','Î':'I',

    // Icelandic
    'ð':'d','Ð':'D',
    'þ':'th','Þ':'TH',

    // Croatian / Serbian
    'đ':'d','Đ':'D',

    // Vietnamese
    'đ':'d','Đ':'D'
  };

  // Replace mapped characters
  text = text.replace(/[^\u0000-\u007E]/g, function(c) {
    return charMap[c] || c;
  });

  // Remove accents (é → e, á → a etc.)
  text = text.normalize("NFD").replace(/[\u0300-\u036f]/g, "");

  // Remove all special characters
  text = text.replace(/[^a-zA-Z0-9]/g, " ");

  // Remove extra spaces
  text = text.replace(/\s+/g, " ").trim();

  return text;
}


// 🔥 MAIN FUNCTION
function generateAllFiles() {

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("ReadyToShip");
  const data = sheet.getDataRange().getValues();

  const today1 = Utilities.formatDate(new Date(), "GMT+5:30", "yyyy-MM-dd");
  const today2 = Utilities.formatDate(new Date(), "GMT+5:30", "yyyy-MM-dd");

  const configSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Configuration");
  if (!configSheet) throw new Error("Configuration sheet not found.");

  const configLastRow = Math.max(configSheet.getLastRow(), 2);
  const configValues = configSheet.getRange(2, 11, configLastRow - 1, 4).getValues(); // K:L:M:N

  const shipglobalCountries = new Set();
  const shipglobalCodeMap = {};
  const shiprocketCountries = new Set();
  const shiprocketCodeMap = {};

  for (let j = 0; j < configValues.length; j++) {
    const [shipglobalCountry, shipglobalCode, shiprocketCountry, shiprocketCode] = configValues[j];
    const normalizedGlobal = String(shipglobalCountry || "").toLowerCase().trim();
    const normalizedRocket = String(shiprocketCountry || "").toLowerCase().trim();

    if (normalizedGlobal) {
      shipglobalCountries.add(normalizedGlobal);
      if (shipglobalCode) shipglobalCodeMap[normalizedGlobal] = String(shipglobalCode).trim();
    }

    if (normalizedRocket) {
      shiprocketCountries.add(normalizedRocket);
      if (shiprocketCode) shiprocketCodeMap[normalizedRocket] = String(shiprocketCode).trim();
    }
  }

  let shiprocketData = [[
    "Order ID","Channel","Order Date","Purpose","Currency","First Name","Last Name",
    "Email","Mobile","Address 1","Address 2","Country","Postcode","City","State",
    "Master SKU","Product Name","HSN Code","Quantity","Tax","VAT","Unit Price",
    "Invoice Date","Length","Breadth","Height","Weight","IOSS","EORI","Terms",
    "Franchise","Seller ID","Courier ID"
  ]];

  let shipglobalData = [[
    "invoice_no","invoice_date","order_reference","service","package_weight",
    "package_length","package_breadth","package_height","currency_code","csb5_status",
    "customer_shipping_firstname","customer_shipping_lastname","customer_shipping_mobile",
    "customer_shipping_email","customer_shipping_company","customer_shipping_address",
    "customer_shipping_address_2","customer_shipping_address_3","customer_shipping_city",
    "customer_shipping_postcode","customer_shipping_country_code","customer_shipping_state",
    "vendor_order_item_name","vendor_order_item_sku","vendor_order_item_quantity",
    "vendor_order_item_unit_price","vendor_order_item_hsn","vendor_order_item_tax_rate",
    "ioss_number","csbv5_limit_comfirmation"
  ]];

  for (let i = 1; i < data.length; i++) {

    const row = data[i];
    if (!row[6]) continue;

    const country = String(row[23] || "").toLowerCase().trim();
    const isShiprocketCountry = shiprocketCountries.has(country);
    const isShipglobalCountry = shipglobalCountries.has(country);

    // Shiprocket
    if (isShiprocketCountry) {
      let r = new Array(33).fill("");

      r[0] = row[6];
      r[1] = "Custom";
      r[2] = "=\"" + today1 + "\"";
      r[3] = "Sample";
      r[4] = "USD";

      // Name Logic
      const fullName = String(row[17] || "").trim();
      if (fullName) {
        const nameParts = fullName.split(/\s+/);
        r[5] = sanitizeText(nameParts[0]); 
        r[6] = nameParts.length > 1 ? sanitizeText(nameParts.slice(1).join(" ")) : ".";
      }

      r[7] = "uttarahomes@gmail.com";

      // --- MOBILE LOGIC (Cleaned & Padded) ---
      let rawPhone = String(row[24] || "").trim();
      if (rawPhone !== "") {
        let cleanPhone = rawPhone.toLowerCase().split("ext")[0].replace(/\D/g, "");
        // Ensure exactly 10 digits
        r[8] = cleanPhone.length > 10 ? cleanPhone.slice(-10) : cleanPhone.padStart(10, '0');
      } else {
        r[8] = ""; // Keep empty if source is empty
      }

      r[9]  = sanitizeText(row[18]);   
      r[10] = sanitizeText(row[19]);   
      r[11] = sanitizeText(row[23]);   
      r[12] = row[22] || "";   
      r[13] = sanitizeText(row[20]);   
      r[14] = sanitizeText(row[21]);   
      r[15] = sanitizeText(row[9]);   
      r[16] = "Fashion Jewellry"; 
      r[17] = "71179010";         
      r[18] = "1";                
      r[21] = "12";               
      r[22] = "=\"" + today1 + "\"";          
      r[23] = "10";               
      r[24] = "3";                
      r[25] = "2";                
      r[26] = "0.05";             
      r[29] = "CIF";              

      shiprocketData.push(r);
    }

    // Shipglobal
    if (isShipglobalCountry) {
      let r = new Array(30).fill("");

      r[0] = row[6];
      r[1] = "=\"" + today2 + "\"";
      r[2] = row[6];
      r[3] = country === "usa" || country === "united states" ? "ShipGlobal Super Saver" : "ShipGlobal Direct";
      r[4] = "0.05";
      r[5] = "10";
      r[6] = "3";
      r[7] = "2";
      r[8] = "USD";

      // Name Logic
      const fullName = String(row[17] || "").trim();
      if (fullName) {
        const nameParts = fullName.split(/\s+/);
        r[10] = sanitizeText(nameParts[0]); 
        r[11] = nameParts.length > 1 ? sanitizeText(nameParts.slice(1).join(" ")) : ".";
      }

      let rawPhone = String(row[24] || "").trim();
      if (rawPhone !== "") {
        let cleanPhone = rawPhone.toLowerCase().split("ext")[0].replace(/\D/g, "");
        r[12] = '="' + (cleanPhone.length > 10 ? cleanPhone.slice(-10) : cleanPhone.padStart(10, '0')) + '"';
      } else {
        r[12] = "";
      }

      r[13] = "uttarahomes@gmail.com";
      r[15] = sanitizeText(row[18]);
      r[16] = sanitizeText(row[19]);
      r[18] = sanitizeText(row[20]);
      r[19] = row[22] || "";
      r[20] = shipglobalCodeMap[country] || "";
      r[21] = sanitizeText(row[21]);
      r[22] = "Jewellry Fashion";
      r[23] = row[9];
      r[24] = "1";
      r[25] = "6";
      r[26] = "71179010";

      shipglobalData.push(r);
    }
  }

  let shiprocketCsv = "";
  let shipglobalCsv = "";

  if (shiprocketData.length > 1) {
    const rocketCsv = shiprocketData.map(r => r.map(c => `"${String(c).replace(/"/g,'""')}"`).join(",")).join("\n");
    shiprocketCsv = "data:text/csv;charset=utf-8," + encodeURIComponent(rocketCsv);
  }

  if (shipglobalData.length > 1) {
    const globalCsv = shipglobalData.map(r => r.map(c => `"${String(c).replace(/"/g,'""')}"`).join(",")).join("\n");
    shipglobalCsv = "data:text/csv;charset=utf-8," + encodeURIComponent(globalCsv);
  }

  return {
    shiprocketCsv: shiprocketCsv,
    shipglobalCsv: shipglobalCsv
  };
}