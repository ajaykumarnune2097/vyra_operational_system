/**
 * VYRA Recipe Controller — Stage 1
 * Bound to the VYRA Recipe Controller Google Sheet.
 * Initial working modules: Dashboard + Ingredient Master.
 * Other tabs are created as empty structures for later stages.
 */

const VYRA_CONFIG = {
  APP_NAME: 'VYRA Recipe Controller',
  INGREDIENT_SHEET: 'Ingredient Master',
  HEADERS: {
    'Ingredient Master': ['Ingredient ID','Ingredient Name','Category','Brand','Pack Size','Pack Unit','Price per Pack (₹)','Base Unit','Conversion Factor','Quantity per Pack (Base Unit)','Cost per Base Unit (₹)','Data Status','Notes','Updated At'],
    'Unit Conversions': ['Conversion ID','Ingredient / Group','Measure','Equivalent Weight','Unit','Basis / Status','Notes'],
    'Batch Recipes': ['Batch ID','Batch Name','Recipe Version','Stated Yield','Yield Unit','Net Yield','Net Yield Unit','Preparation Method','Storage / Handling Notes','Data Status','Last Updated'],
    'Batch Recipe Lines': ['Line ID','Batch ID','Ingredient ID','Ingredient Name','Recipe Quantity','Recipe Unit','Converted Quantity','Converted Unit','Unit Cost','Line Cost','Conversion Basis','Data Status','Notes'],
    'Menu Master': ['Menu Item ID','Category','Menu Item Name','Menu Variant / Size','Selling Price (₹)','Status','Notes'],
    'Menu Portion Lines': ['Portion Line ID','Menu Item ID','Component Type','Ingredient / Batch ID','Standard Quantity','Unit','Unit Cost','Line Cost','Standard Status','Notes'],
    'Sales Import': ['Sales Date','Source','Order / Item Reference','Menu Item ID','Menu Item Name','Quantity Sold','Net Sales (₹)','Import Status','Notes'],
    'Stock Movements': ['Movement ID','Date','Ingredient ID','Movement Type','Quantity','Unit','Reference','Notes'],
    'Consumption Summary': ['Period Start','Period End','Ingredient ID','Ingredient Name','Theoretical Consumption','Actual Consumption','Variance','Variance %','Review Status'],
    'Change Log': ['Timestamp','User','Module','Record ID','Action','Old Value / Summary','New Value / Summary','Notes']
  }
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(VYRA_CONFIG.APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('VYRA Controller')
    .addItem('Check / Initialise database tabs', 'setupVYRAController')
    .addItem('Open setup information', 'showVYRASetupInfo')
    .addSeparator()
    .addItem('Load Stage 2 batch recipes', 'openVYRAStage2Setup')
    .addItem('Refresh batch costing', 'refreshVYRAStage2Costing')
    .addSeparator()
    .addItem('Initialise Stage 4 Sales & Shawarma', 'setupVYRAStage4')
    .addToUi();
}

/** Creates missing tabs only. It never clears existing data. */
function setupVYRAController() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(VYRA_CONFIG.HEADERS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, VYRA_CONFIG.HEADERS[name].length)
        .setValues([VYRA_CONFIG.HEADERS[name]]);
      sh.setFrozenRows(1);
      sh.getRange(1,1,1,VYRA_CONFIG.HEADERS[name].length)
        .setFontWeight('bold').setBackground('#17324D').setFontColor('#FFFFFF');
    }
  });
  return {ok:true, message:'Database tabs checked. Existing records were not cleared.'};
}

function showVYRASetupInfo() {
  SpreadsheetApp.getUi().alert(
    'VYRA Recipe Controller',
    'Database tabs checked. Deploy this bound Apps Script as a Web App to open the interface.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function getDashboardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(VYRA_CONFIG.INGREDIENT_SHEET);
  if (!sh || sh.getLastRow() < 2) {
    return {ingredientCount:0, pendingCount:0, verifyCount:0, batchCount:0, menuCount:0};
  }
  const data = sh.getDataRange().getValues();
  const h = data[0].map(String);
  const statusCol = h.indexOf('Data Status');
  const pendingCount = data.slice(1).filter(r => String(r[statusCol]) === 'Pending').length;
  const verifyCount = data.slice(1).filter(r => String(r[statusCol]) === 'Verify Rate').length;
  const batch = ss.getSheetByName('Batch Recipes');
  const menu = ss.getSheetByName('Menu Master');
  return {
    ingredientCount:data.length-1,
    pendingCount,
    verifyCount,
    batchCount:batch ? Math.max(0,batch.getLastRow()-1) : 0,
    menuCount:menu ? Math.max(0,menu.getLastRow()-1) : 0
  };
}

function getIngredients() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(VYRA_CONFIG.INGREDIENT_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getDataRange().getValues();
  const headers = values.shift().map(String);
  return values.filter(r => r[0] || r[1]).map(r => {
    const o = {};
    headers.forEach((h,i) => {
      let v = r[i];
      if (v instanceof Date) v = Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
      o[h] = v === null ? '' : v;
    });
    return o;
  });
}

function saveIngredient(payload) {
  if (!payload || !payload.name || !payload.category) {
    throw new Error('Ingredient name and category are required.');
  }
  const lock = LockService.getDocumentLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(VYRA_CONFIG.INGREDIENT_SHEET);
    if (!sh) throw new Error('Ingredient Master sheet not found.');
    const data = sh.getDataRange().getValues();
    const headers = data[0].map(String);
    const col = name => headers.indexOf(name);
    let id = String(payload.id || '').trim();
    let rowIndex = -1;
    if (id) {
      for (let i=1;i<data.length;i++) if (String(data[i][col('Ingredient ID')]) === id) { rowIndex=i+1; break; }
    }
    if (!id) {
      const maxId = data.slice(1).reduce((m,r) => {
        const n = parseInt(String(r[col('Ingredient ID')]).replace('ING',''),10);
        return isNaN(n) ? m : Math.max(m,n);
      },0);
      id = 'ING' + String(maxId+1).padStart(3,'0');
    }
    const packSize = payload.packSize === '' ? '' : Number(payload.packSize);
    const price = payload.price === '' ? '' : Number(payload.price);
    const factor = payload.factor === '' ? '' : Number(payload.factor);
    const packQty = packSize !== '' && factor !== '' && !isNaN(packSize) && !isNaN(factor) ? packSize*factor : '';
    const unitCost = price !== '' && packQty !== '' && packQty > 0 ? price/packQty : '';
    const status = payload.status || ((!price || !packQty) ? 'Pending' : 'Confirmed');
    const row = [
      id, payload.name, payload.category, payload.brand || '', packSize,
      payload.packUnit || '', price, payload.baseUnit || '', factor,
      packQty, unitCost, status, payload.notes || '', new Date()
    ];
    if (rowIndex > 0) sh.getRange(rowIndex,1,1,row.length).setValues([row]);
    else sh.appendRow(row);
    logChange_('Ingredient Master', id, rowIndex > 0 ? 'UPDATE' : 'CREATE', '', payload.name, 'Saved from web app');
    return {ok:true,id,unitCost};
  } finally {
    lock.releaseLock();
  }
}

function logChange_(module, recordId, action, oldValue, newValue, notes) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Change Log');
  if (sh) sh.appendRow([new Date(), Session.getActiveUser().getEmail(), module, recordId, action, oldValue, newValue, notes]);
}


/* ========================= STAGE 2: BATCH RECIPES & COSTING ========================= */
const VYRA_STAGE2_BATCHES = [{"id":"BAT001","name":"Garlic Mayo","statedYield":1600,"yieldUnit":"ml","netYield":1433.333333,"netUnit":"g","method":"Blend the base ingredients briefly. Chill in the fridge. Add oil slowly through a small hole, alternating oil with a little water until emulsified. One full glass of water is used. Keep consistency slightly loose while pouring in oil.","handling":"Source recipe uses 2 raw eggs. Do not treat as approved for commercial production. Raw-egg mayonnaise is prohibited in Telangana from 30 Oct 2026 to 29 Oct 2027; reformulate with a compliant alternative and verify current requirements before use.","status":"Verify Rate","lines":[["Eggs",2,"pcs",2,"pcs","Confirmed","Source: 2 raw eggs."],["Salt",2,"tsp",18,"g","Confirmed","Source notation: 1 teaspoon : 2, interpreted as 2 teaspoons; user-confirmed 1 tsp = 9 g."],["Garlic Raw",40,"g",40,"g","Confirmed",""],["Sugar",30,"ml",34.5,"g","Derived","User-confirmed 30 ml = 34.5 g."],["Pepper Powder",0.25,"tsp",1,"g","Derived","User-confirmed black pepper 1 tsp = 4 g; 1/4 tsp = 1 g."],["Cooking Oil (type not specified)",1000,"ml",1000,"ml","Pending","Source says 1 L oil. Ingredient type not specified; do not assume Palm Oil or Sunflower Oil."],["Water",1,"glass",285,"g","Confirmed","User-confirmed 1 glass = 285 g; no water ingredient rate in Ingredient Master."]]},{"id":"BAT002","name":"VYRA Special Mayo","statedYield":1600,"yieldUnit":"ml","netYield":1433.333333,"netUnit":"g","method":"Mix Garlic Mayo, eggs and seasonings with a little water. Add oil gradually with the mixer running and enough water to emulsify. Blend again.","handling":"Source recipe contains 2 raw eggs and a Garlic Mayo component made with raw eggs. Raw-egg mayonnaise is prohibited in Telangana from 30 Oct 2026 to 29 Oct 2027. Keep as historical recipe data only until reformulated and compliance is verified.","status":"Verify Rate","lines":[["BAT001",300,"ml",268.75,"g","Derived","Batch component: Garlic Mayo. User-confirmed general mayo conversion 240 ml = 215 g; 300 ml = 268.75 g."],["Eggs",2,"pcs",2,"pcs","Confirmed","Source: 2 raw eggs."],["Chilli Powder",120,"ml",70,"g","Confirmed","User-confirmed 120 ml = 70 g."],["Chaat Masala",120,"ml",70,"g","User-defined","User instructed same 120 ml to 70 g ratio as chilli powder."],["Garlic Powder",120,"ml",100,"g","Derived","User-confirmed 30 ml = 25 g; scaled to 120 ml = 100 g."],["Tomato Sauce",300,"ml",328.75,"g","Derived","240 ml = 263 g plus 60 ml = 65.75 g."],["Green Chilli Sauce",60,"ml",65.75,"g","Derived","User-confirmed sauce conversion 60 ml = 65.75 g."],["Sugar",120,"ml",138,"g","Confirmed","User-confirmed 120 ml = 138 g."],["Cooking Oil (type not specified)",250,"ml",250,"ml","Pending","User corrected original contradiction to 250 ml; oil type not specified."],["Water",1,"glass",285,"g","Confirmed","User-confirmed 1 glass = 285 g; no water ingredient rate in Ingredient Master."]]},{"id":"BAT003","name":"Shawarma Marination","statedYield":2542,"yieldUnit":"g","netYield":2542,"netUnit":"g","method":"Batch 1: wash mint, coriander, garlic and dry chilli; blend with very little water to a thick paste. Batch 2: combine chicken masala, chilli powder, chaat masala, special garam masala, ketchup, green chilli sauce, curd, salt and oil. Mix Batch 1 and Batch 2 thoroughly. For marination use 3 kg chicken (1.5 kg breast + 1.5 kg thigh), 411 g marinade and 60 ml oil.","handling":"Source describes freezer storage for minimum 2 weeks; this storage duration has not been validated. Keep raw chicken separate from ready-to-eat foods and validate cold-chain, thawing and cooking controls. Marination-use quantities are operating instructions, not additional ingredients in the 2,542 g batch yield.","status":"Pending","lines":[["Mint Leaves",55,"g",55,"g","Confirmed","Batch 1."],["Fresh Coriander Leaves",85,"g",85,"g","Pending","Batch 1; Ingredient Master has no confirmed pack rate for fresh coriander leaves. Do not use Coriander Gutta (seeds) rate."],["Garlic Raw",142,"g",142,"g","Confirmed","Batch 1."],["Red Dry Chilli",132,"g",132,"g","Pending","Batch 1; no matching confirmed ingredient record. Do not substitute fresh green chilli."],["Chicken Masala",240,"ml",96,"g","Confirmed","Batch 2; user-confirmed 240 ml = 96 g."],["Chilli Powder",240,"ml",140,"g","Derived","User-confirmed 240 ml = 140 g."],["Chaat Masala",120,"ml",70,"g","User-defined","User instructed same ratio as chilli powder."],["BAT004",30,"ml",15.5,"g","Derived","Batch component: Shawarma Garam Masala; 30 ml = 15.5 g."],["Tomato Sauce",240,"ml",263,"g","Confirmed","Batch 2; user-confirmed 240 ml = 263 g."],["Green Chilli Sauce",240,"ml",263,"g","Confirmed","Batch 2; user-confirmed 240 ml = 263 g."],["Curd",500,"g",500,"g","Confirmed","Source: one 500 g packet."],["Salt",30,"ml",73,"g","Confirmed","User-confirmed 30 ml = 73 g."],["Salt",1,"tbsp",27,"g","Derived","User-confirmed 1 tbsp = 3 tsp = 27 g."],["Cooking Oil (type not specified)",240,"ml",240,"ml","Pending","Source says 240 ml oil; oil type not specified."]]},{"id":"BAT004","name":"Shawarma Garam Masala","statedYield":328,"yieldUnit":"g","netYield":328,"netUnit":"g","method":"Grind cinnamon, Badi Elaichi, Elaichi and cloves sequentially into a powder.","handling":"Source total input 350 g and finished yield 328 g; process loss 22 g.","status":"Confirmed","lines":[["Cinnamon",100,"g",100,"g","Confirmed",""],["Badi Elaichi",100,"g",100,"g","Confirmed",""],["Elaichi",50,"g",50,"g","Confirmed",""],["Cloves",100,"g",100,"g","Confirmed",""]]},{"id":"BAT005","name":"Sada Chicken","statedYield":"","yieldUnit":"","netYield":"","netUnit":"","method":"Mix chicken with egg, salt, ginger-garlic paste, corn flour and maida. Source method says fry for 4 minutes at 200°C and describes this as 90% cooked.","handling":"This is a pre-fry step, not a validated final cooking standard. Do not serve as partially cooked chicken. Validate cooling/refrigeration and subsequent cooking; chicken must reach a safe core temperature before service.","status":"Verify Rate","lines":[["Boneless Chicken",500,"g",500,"g","Confirmed",""],["Eggs",1,"pcs",1,"pcs","Confirmed",""],["Salt",1,"tsp",9,"g","Confirmed","User-confirmed 1 tsp = 9 g."],["Ginger-Garlic Paste",2,"tsp",30,"g","Pending","User-confirmed 1 tsp = 15 g; no composite paste rate in Ingredient Master."],["Corn Flour",60,"ml",60,"g","Confirmed","User-confirmed 60 ml = 60 g."],["Maida",30,"ml",42,"g","Confirmed","User-confirmed 30 ml = 42 g."]]},{"id":"BAT006","name":"Peri Peri Masala","statedYield":473,"yieldUnit":"g","netYield":473,"netUnit":"g","method":"Mix all ingredients into a uniform powder.","handling":"Source total input 474 g and stated finished yield 473 g; 1 g process loss.","status":"Confirmed","lines":[["Chilli Powder",100,"g",100,"g","Confirmed",""],["Chaat Masala",120,"g",120,"g","Confirmed",""],["Salt",80,"g",80,"g","Confirmed",""],["Garlic Powder",50,"g",50,"g","Confirmed",""],["Sugar",100,"g",100,"g","Confirmed",""],["Maggie Masala",24,"g",24,"g","Confirmed","4 packets × 6 g = 24 g."]]},{"id":"BAT007","name":"Peri Peri Mayo","statedYield":750,"yieldUnit":"ml","netYield":1031.25,"netUnit":"g","method":"Mix Garlic Mayo, Peri Peri Masala, vinegar and lemon juice. Add chilli powder to adjust spice.","handling":"User measured Peri Peri Mayo at 120 ml = 165 g; 750 ml corresponds to 1,031.25 g for mass-based calculations. Keep stated finished yield as 750 ml. Lemon juice cost is pending because the master rate is for whole lemons, not extracted juice.","status":"Verify Rate","lines":[["BAT001",636,"g",636,"g","Derived","Batch component: Garlic Mayo; source quantity is explicitly 636 g."],["BAT006",100,"g",100,"g","Derived","Batch component: Peri Peri Masala."],["Vinegar",1,"tbsp","","","Pending","User-confirmed 1 tbsp = 9 g, but the Ingredient Master cost unit is ml and this tablespoon volume has not been verified. Cost remains pending until the measure is confirmed in ml."],["Lemon Juice",1,"tbsp",9,"g","Pending","User-confirmed 1 tbsp lemon juice = 9 g; whole lemon master rate is not a validated extracted-juice cost."],["Chilli Powder",18,"g",18,"g","Confirmed",""]]},{"id":"BAT008","name":"Paneer Momo Stuffing","statedYield":959,"yieldUnit":"g (with tray)","netYield":777,"netUnit":"g","method":"Cut paneer into cubes. Add onion, salt, chaat masala, Peri Peri Masala, garlic powder and coriander; mix.","handling":"Gross stated weight 959 g includes a 182 g tray; net stuffing yield 777 g. Sum of listed ingredient weights is 752 g, so net-yield reconciliation differs by 25 g. Preserve measured yield and flag for verification.","status":"Pending","lines":[["Paneer",500,"g",500,"g","Confirmed","Raw paneer."],["Onion",152,"g",152,"g","Confirmed",""],["Salt",2,"tsp",18,"g","Confirmed","User-confirmed 1 tsp = 9 g."],["Chaat Masala",1,"tsp",5,"g","Confirmed","User-confirmed 1 tsp = 5 g."],["BAT006",30,"ml",30,"g","Confirmed","Batch component: Peri Peri Masala; user-confirmed 30 ml = 30 g."],["Garlic Powder",30,"ml",25,"g","Confirmed","User-confirmed 30 ml = 25 g."],["Fresh Coriander Leaves",22,"g",22,"g","Pending","No confirmed fresh coriander leaves rate; do not use coriander seeds rate."]]},{"id":"BAT009","name":"Chicken Momo Stuffing","statedYield":965,"yieldUnit":"g (with tray)","netYield":783,"netUnit":"g","method":"Put chicken in the mixer and make a rough paste; add a tiny amount of water if needed. Add remaining ingredients and mix.","handling":"Gross stated weight 965 g includes a 182 g tray; net stuffing yield 783 g. Sum of listed ingredient weights is 983 g, which is 200 g above net yield; preserve measured yield and flag for verification.","status":"Pending","lines":[["Boneless Chicken",545,"g",545,"g","Confirmed",""],["Onion",234,"g",234,"g","Confirmed",""],["Chicken Masala",30,"ml",12,"g","Confirmed","User-confirmed 30 ml = 12 g."],["Chaat Masala",1,"tbsp",15,"g","Derived","User-confirmed 1 tbsp = 3 tsp = 15 g."],["Salt",1,"tbsp",27,"g","Derived",""],["Salt",1,"tsp",9,"g","Confirmed",""],["Pepper Powder",1,"tsp",4,"g","Confirmed","User-confirmed black pepper 1 tsp = 4 g."],["Ginger-Garlic Paste",2,"tbsp",90,"g","Pending","User-confirmed 1 tbsp = 45 g; no composite paste rate in Ingredient Master."],["Cooking Oil (type not specified)",30,"ml",30,"ml","Pending","User-confirmed 30 ml = 27 g; costing keeps volume because oil master units are ml; oil type unspecified."],["Fresh Coriander Leaves",20,"g",20,"g","Pending","No confirmed fresh coriander leaves rate."]]},{"id":"BAT010","name":"Momo Chutney","statedYield":1353,"yieldUnit":"g","netYield":1353,"netUnit":"g","method":"Stage 1: boil raw dry chilli, onion and water for 8–10 minutes; blend in batches. Stage 2: heat oil, add ginger-garlic paste, then Stage 1 paste. Rinse blender with a little water and add. Cook 2–3 minutes. Add sauces, vinegar, chaat masala and salt; boil 3–4 minutes. Add corn-flour slurry and cook 2–3 minutes until slightly thick. Add coriander, cook 1 minute and rest 10–15 minutes.","handling":"Source yield 1,353 g. Raw dry chilli and ginger-garlic paste do not have matching confirmed cost records. Oil type is unspecified.","status":"Pending","lines":[["Raw Dry Chilli",100,"g",100,"g","Pending","Stage 1; no matching ingredient master record."],["Onion",110,"g",110,"g","Confirmed","Stage 1."],["Water",1.5,"glass",427.5,"g","Confirmed","User-confirmed 1 glass = 285 g; 1.5 glass = 427.5 g. No water cost record."],["Cooking Oil (type not specified)",42,"ml",42,"ml","Pending","60 ml at 70% = 42 ml; oil type not specified."],["Ginger-Garlic Paste",1,"tbsp",45,"g","Pending","User-confirmed 1 tbsp = 45 g; no composite paste rate."],["Tomato Sauce",240,"ml",263,"g","Confirmed","User-confirmed 240 ml = 263 g."],["Green Chilli Sauce",60,"ml",65.75,"g","Derived","User-confirmed 60 ml = 65.75 g."],["Vinegar",30,"ml",30,"ml","Verify Rate","Recipe quantity is 30 ml; master rate ₹0.08/ml is marked Verify Rate. User also measured 30 ml = 55 g."],["Chaat Masala",2,"tbsp",30,"g","Derived","User-confirmed 1 tbsp = 15 g."],["Salt",2,"tbsp",54,"g","Derived","User-confirmed 1 tbsp = 27 g."],["Corn Flour",30,"ml",30,"g","Confirmed","User-confirmed 30 ml = 30 g."],["Fresh Coriander Leaves",8,"g",8,"g","Pending","No confirmed fresh coriander leaves rate."]]},{"id":"BAT011","name":"Momo Maida / Dough","statedYield":"","yieldUnit":"","netYield":"","netUnit":"","method":"Add water slowly to maida and knead to make dough.","handling":"Source water quantity is 1 mojito glass; exact volume is not stated. Source notes: paneer stuffing gross 959 g including tray → 48 momos; chicken stuffing gross 965 g → 49 momos. From 1,000 g maida mix, 332 g batter/dough was left; what was weighed is unconfirmed. Do not infer per-momo dough or filling weight.","status":"Pending","lines":[["Maida",1000,"g",1000,"g","Confirmed",""],["Water",1,"mojito glass","","","Pending","Exact glass volume not stated; user measurement conversion unavailable."]]}];

function seedVYRAStage2Batches() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const batchSh = ss.getSheetByName('Batch Recipes');
  const lineSh = ss.getSheetByName('Batch Recipe Lines');
  if (!batchSh || !lineSh) throw new Error('Batch Recipes or Batch Recipe Lines sheet is missing. Run setupVYRAController first.');
  const batchHeaders = batchSh.getRange(1,1,1,batchSh.getLastColumn()).getValues()[0].map(String);
  const lineHeaders = lineSh.getRange(1,1,1,lineSh.getLastColumn()).getValues()[0].map(String);
  const existingBatches = batchSh.getLastRow() > 1 ? batchSh.getRange(2,1,batchSh.getLastRow()-1,1).getValues().flat().map(String) : [];
  const existingLines = lineSh.getLastRow() > 1 ? lineSh.getRange(2,1,lineSh.getLastRow()-1,1).getValues().flat().map(String) : [];
  let batchAdded = 0, lineAdded = 0;
  VYRA_STAGE2_BATCHES.forEach(b => {
    if (existingBatches.indexOf(b.id) === -1) {
      const row = [b.id,b.name,'V1',b.statedYield,b.yieldUnit,b.netYield,b.netUnit,b.method,b.handling,b.status,new Date()];
      batchSh.appendRow(row); batchAdded++;
    }
    b.lines.forEach((ln,i) => {
      const lineId = b.id + '-L' + String(i+1).padStart(3,'0');
      if (existingLines.indexOf(lineId) !== -1) return;
      const isBatch = /^BAT\d+$/.test(String(ln[0]));
      const ingredientName = isBatch ? (VYRA_STAGE2_BATCHES.find(x=>x.id===ln[0])?.name || ln[0]) + ' (Batch Component)' : ln[0];
      const ingredientId = isBatch ? ln[0] : findIngredientIdByName_(ln[0]);
      const lineStatus = ln[5] === 'Pending' ? 'Pending' : (ln[5] === 'Verify Rate' ? 'Verify Rate' : 'Confirmed');
      const row = [lineId,b.id,ingredientId,ingredientName,ln[1],ln[2],ln[3],ln[4],'', '',ln[5],lineStatus,ln[6] || ''];
      lineSh.appendRow(row); lineAdded++;
    });
  });
  refreshVYRAStage2Costing();
  logChange_('Batch Recipes','STAGE2','SEED','',batchAdded+' batches / '+lineAdded+' lines','Stage 2 batch recipes seeded without overwriting existing records.');
  return {ok:true,batchesAdded:batchAdded,linesAdded:lineAdded,message:'Stage 2 batch recipes added. Existing batch records were not overwritten.'};
}

function findIngredientIdByName_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Ingredient Master');
  if (!sh || sh.getLastRow()<2) return '';
  const vals = sh.getDataRange().getValues(); const h=vals[0].map(String);
  const ni=h.indexOf('Ingredient Name'), ii=h.indexOf('Ingredient ID');
  const norm=s=>String(s||'').toLowerCase().replace(/[^a-z0-9]/g,'');
  const aliases = {'maggimasala':'maggie masala','tomatosauce':'tomato sauce','garlicraw':'garlic raw','pepperpowder':'pepper powder','curd':'curd','freshcorianderleaves':'fresh coriander leaves'};
  const target=aliases[norm(name)] || name;
  for(let i=1;i<vals.length;i++) if(norm(vals[i][ni])===norm(target)) return String(vals[i][ii]||'');
  return '';
}

function refreshVYRAStage2Costing() {
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const batchSh=ss.getSheetByName('Batch Recipes'), lineSh=ss.getSheetByName('Batch Recipe Lines'), ingSh=ss.getSheetByName('Ingredient Master');
  if(!batchSh||!lineSh||!ingSh) throw new Error('Required costing sheets are missing.');
  const bh=batchSh.getRange(1,1,1,batchSh.getLastColumn()).getValues()[0].map(String);
  const lh=lineSh.getRange(1,1,1,lineSh.getLastColumn()).getValues()[0].map(String);
  const ih=ingSh.getRange(1,1,1,ingSh.getLastColumn()).getValues()[0].map(String);
  const bRows=batchSh.getLastRow()>1?batchSh.getRange(2,1,batchSh.getLastRow()-1,batchSh.getLastColumn()).getValues():[];
  const lRows=lineSh.getLastRow()>1?lineSh.getRange(2,1,lineSh.getLastRow()-1,lineSh.getLastColumn()).getValues():[];
  const iRows=ingSh.getLastRow()>1?ingSh.getRange(2,1,ingSh.getLastRow()-1,ingSh.getLastColumn()).getValues():[];
  const ix=h=>h.indexOf(h);
  const get=(row,headers,name)=>row[headers.indexOf(name)];
  const ingMap={}; iRows.forEach(r=>ingMap[String(get(r,ih,'Ingredient ID'))]={name:get(r,ih,'Ingredient Name'),unit:get(r,ih,'Base Unit'),cost:Number(get(r,ih,'Cost per Base Unit (₹)')),status:String(get(r,ih,'Data Status')||'Pending')});
  const batchMeta={}; bRows.forEach(r=>{const id=String(get(r,bh,'Batch ID'));batchMeta[id]={name:get(r,bh,'Batch Name'),yield:Number(get(r,bh,'Net Yield')),unit:String(get(r,bh,'Net Yield Unit')||''),manualStatus:String(get(r,bh,'Data Status')||'Pending')};});
  const totals={}; Object.keys(batchMeta).forEach(id=>totals[id]={cost:0,missing:false,verify:false});
  const unitCosts={};
  // Repeated passes resolve nested batch components independent of sheet order.
  for(let pass=0;pass<6;pass++){
    Object.keys(totals).forEach(id=>{totals[id]={cost:0,missing:false,verify:false};});
    lRows.forEach(r=>{
      const bid=String(get(r,lh,'Batch ID')); const ref=String(get(r,lh,'Ingredient ID')||'');
      const qty=Number(get(r,lh,'Converted Quantity')); const unit=String(get(r,lh,'Converted Unit')||'');
      let unitCost=''; const basisStatus=String(get(r,lh,'Conversion Basis')||'Confirmed'); let status=(basisStatus==='Pending'||basisStatus==='Verify Rate')?basisStatus:'Confirmed';
      if(/^BAT\d+$/.test(ref)){
        const target=unitCosts[ref];
        if(target && target.unit===unit && target.cost!==null){unitCost=target.cost;status=target.status;}
        else status='Pending';
      } else if(ref && ingMap[ref]){
        const ing=ingMap[ref];
        if(ing.unit===unit && isFinite(ing.cost) && ing.cost>0){unitCost=ing.cost; if(ing.status==='Verify Rate')status='Verify Rate'; else if(ing.status==='Pending')status='Pending';}
        else status='Pending';
      } else status='Pending';
      const lineCost=(unitCost!=='' && isFinite(qty))?Number(unitCost)*qty:'';
      const rowIndex=lRows.indexOf(r);
      r[lh.indexOf('Unit Cost')]=unitCost;
      r[lh.indexOf('Line Cost')]=lineCost;
      r[lh.indexOf('Data Status')]=status;
      if(totals[bid]){
        if(lineCost===''){totals[bid].missing=true;} else totals[bid].cost+=lineCost;
        if(status==='Verify Rate')totals[bid].verify=true;
        if(status==='Pending')totals[bid].missing=true;
      }
    });
    Object.keys(batchMeta).forEach(id=>{
      const meta=batchMeta[id], t=totals[id];
      const status=t.missing?'Pending':(t.verify || meta.manualStatus==='Verify Rate'?'Verify Rate':'Confirmed');
      const yieldQty=meta.yield;
      unitCosts[id]={cost:(!t.missing && yieldQty>0?t.cost/yieldQty:null),unit:meta.unit,status:status,totalCost:t.cost,missing:t.missing};
    });
  }
  if(lRows.length) lineSh.getRange(2,1,lRows.length,lineSh.getLastColumn()).setValues(lRows);
  bRows.forEach((r,i)=>{
    const id=String(get(r,bh,'Batch ID')); const t=totals[id]||{cost:0,missing:true,verify:false};
    const meta=batchMeta[id]||{};
    const status=t.missing?'Pending':(t.verify || meta.manualStatus==='Verify Rate'?'Verify Rate':'Confirmed');
    const statusCol=bh.indexOf('Data Status'); if(statusCol>=0)r[statusCol]=status;
  });
  if(bRows.length) batchSh.getRange(2,1,bRows.length,batchSh.getLastColumn()).setValues(bRows);
  return {ok:true,batchCount:bRows.length,lineCount:lRows.length};
}

// function getBatchRecipes() {
//   refreshVYRAStage2Costing();
//   const ss=SpreadsheetApp.getActiveSpreadsheet(), b=ss.getSheetByName('Batch Recipes'), l=ss.getSheetByName('Batch Recipe Lines');
//   if(!b||b.getLastRow()<2)return [];
//   const bh=b.getRange(1,1,1,b.getLastColumn()).getValues()[0].map(String), br=b.getRange(2,1,b.getLastRow()-1,b.getLastColumn()).getValues();
//   const lh=l.getRange(1,1,1,l.getLastColumn()).getValues()[0].map(String), lr=l.getLastRow()>1?l.getRange(2,1,l.getLastRow()-1,l.getLastColumn()).getValues():[];
//   return br.map(r=>{
//     const o={};bh.forEach((h,i)=>o[h]=r[i]);
//     const lines=lr.filter(x=>String(x[lh.indexOf('Batch ID')])===String(o['Batch ID']));
//     o['Ingredient Line Count']=lines.length;
//     o['Calculated Batch Cost']=lines.reduce((s,x)=>s+(x[lh.indexOf('Line Cost')]===''?0:Number(x[lh.indexOf('Line Cost')]||0)),0);
//     o['Uncosted Line Count']=lines.filter(x=>x[lh.indexOf('Line Cost')]==='').length;
//     o['Verify Line Count']=lines.filter(x=>String(x[lh.indexOf('Data Status')])==='Verify Rate').length;
//     return o;
//   });
// }


function getBatchRecipes() {
  refreshVYRAStage2Costing();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const b = ss.getSheetByName('Batch Recipes');
  const l = ss.getSheetByName('Batch Recipe Lines');

  if (!b || b.getLastRow() < 2) return [];

  const bh = b.getRange(1, 1, 1, b.getLastColumn())
    .getValues()[0].map(String);

  const br = b.getRange(
    2, 1, b.getLastRow() - 1, b.getLastColumn()
  ).getValues();

  const lh = l.getRange(1, 1, 1, l.getLastColumn())
    .getValues()[0].map(String);

  const lr = l.getLastRow() > 1
    ? l.getRange(2, 1, l.getLastRow() - 1, l.getLastColumn()).getValues()
    : [];

  return br.map(r => {
    const o = {};

    bh.forEach((h, i) => {
      const value = r[i];

      // Convert Date objects into frontend-safe strings.
      o[h] = value instanceof Date
        ? Utilities.formatDate(
            value,
            Session.getScriptTimeZone(),
            'yyyy-MM-dd HH:mm:ss'
          )
        : value;
    });

    const lines = lr.filter(
      x => String(x[lh.indexOf('Batch ID')]) === String(o['Batch ID'])
    );

    o['Ingredient Line Count'] = lines.length;

    o['Calculated Batch Cost'] = lines.reduce(
      (s, x) => s + (
        x[lh.indexOf('Line Cost')] === ''
          ? 0
          : Number(x[lh.indexOf('Line Cost')] || 0)
      ),
      0
    );

    o['Uncosted Line Count'] = lines.filter(
      x => x[lh.indexOf('Line Cost')] === ''
    ).length;

    o['Verify Line Count'] = lines.filter(
      x => String(x[lh.indexOf('Data Status')]) === 'Verify Rate'
    ).length;

    return o;
  });
}




// function getBatchRecipeDetails(batchId) {
//   refreshVYRAStage2Costing();
//   const all=getBatchRecipes(), batch=all.find(x=>String(x['Batch ID'])===String(batchId));
//   if(!batch)throw new Error('Batch recipe not found: '+batchId);
//   const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Batch Recipe Lines');
//   const vals=sh.getDataRange().getValues(), headers=vals.shift().map(String);
//   const lines=vals.filter(r=>String(r[headers.indexOf('Batch ID')])===String(batchId)).map(r=>{const o={};headers.forEach((h,i)=>o[h]=r[i]);return o;});
//   return {batch:batch,lines:lines};
// }


function getBatchRecipeDetails(batchId) {
  refreshVYRAStage2Costing();

  const all = getBatchRecipes();

  const batch = all.find(
    x => String(x['Batch ID']) === String(batchId)
  );

  if (!batch) {
    throw new Error('Batch recipe not found: ' + batchId);
  }

  const sh = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName('Batch Recipe Lines');

  const vals = sh.getDataRange().getValues();
  const headers = vals.shift().map(String);

  const lines = vals
    .filter(r => String(r[headers.indexOf('Batch ID')]) === String(batchId))
    .map(r => {
      const o = {};

      headers.forEach((h, i) => {
        const value = r[i];

        o[h] = value instanceof Date
          ? Utilities.formatDate(
              value,
              Session.getScriptTimeZone(),
              'yyyy-MM-dd HH:mm:ss'
            )
          : value;
      });

      return o;
    });

  return { batch: batch, lines: lines };
}


function openVYRAStage2Setup() {
  const result=seedVYRAStage2Batches();
  SpreadsheetApp.getUi().alert('VYRA Stage 2',result.message+'\nBatches added: '+result.batchesAdded+'\nRecipe lines added: '+result.linesAdded,SpreadsheetApp.getUi().ButtonSet.OK);
}


function diagnoseVYRAStage2() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const result = {
    spreadsheetName: ss.getName(),
    spreadsheetId: ss.getId(),
    sheets: {}
  };

  ['Batch Recipes', 'Batch Recipe Lines', 'Ingredient Master']
    .forEach(name => {
      const sh = ss.getSheetByName(name);

      if (!sh) {
        result.sheets[name] = 'SHEET NOT FOUND';
        return;
      }

      result.sheets[name] = {
        lastRow: sh.getLastRow(),
        lastColumn: sh.getLastColumn(),
        headers: sh.getRange(
          1, 1, 1, sh.getLastColumn()
        ).getDisplayValues()[0],
        firstThreeRows: sh.getLastRow() > 1
          ? sh.getRange(
              2, 1,
              Math.min(3, sh.getLastRow() - 1),
              sh.getLastColumn()
            ).getDisplayValues()
          : []
      };
    });

  Logger.log(JSON.stringify(result, null, 2));
}


function testVYRAStage2Read() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const batches = getBatchRecipes();

  Logger.log('Spreadsheet: ' + ss.getName());
  Logger.log('Spreadsheet ID: ' + ss.getId());
  Logger.log('Returned batch count: ' + batches.length);
  Logger.log(
    'Batch names: ' +
    JSON.stringify(batches.map(b => b['Batch Name']))
  );

  Logger.log(
    'First batch response: ' +
    JSON.stringify(batches[0] || null)
  );
}

/* ========================= STAGE 2.1: BATCH RECIPE EDITOR ========================= */
function getBatchEditorData(batchId) {
  const detail = getBatchRecipeDetails(batchId);
  const ingredients = getIngredients().map(x => ({
    id: String(x['Ingredient ID'] || ''),
    name: String(x['Ingredient Name'] || ''),
    brand: String(x['Brand'] || ''),
    unit: String(x['Base Unit'] || ''),
    cost: x['Cost per Base Unit (₹)'] === '' ? '' : Number(x['Cost per Base Unit (₹)']),
    status: String(x['Data Status'] || 'Pending')
  }));
  const batches = getBatchRecipes().map(x => ({
    id: String(x['Batch ID'] || ''), name: String(x['Batch Name'] || ''),
    unit: String(x['Net Yield Unit'] || '')
  }));
  return {batch: detail.batch, lines: detail.lines, ingredients: ingredients, batches: batches};
}

function saveBatchRecipeEdits(payload) {
  if (!payload || !payload.batchId) throw new Error('Missing batch ID.');
  const lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const batchSh = ss.getSheetByName('Batch Recipes');
    const lineSh = ss.getSheetByName('Batch Recipe Lines');
    const ingSh = ss.getSheetByName('Ingredient Master');
    if (!batchSh || !lineSh || !ingSh) throw new Error('One or more database tabs are missing.');
    const bh = batchSh.getRange(1,1,1,batchSh.getLastColumn()).getValues()[0].map(String);
    const lh = lineSh.getRange(1,1,1,lineSh.getLastColumn()).getValues()[0].map(String);
    const ih = ingSh.getRange(1,1,1,ingSh.getLastColumn()).getValues()[0].map(String);
    const bRows = batchSh.getLastRow()>1 ? batchSh.getRange(2,1,batchSh.getLastRow()-1,batchSh.getLastColumn()).getValues() : [];
    const lRows = lineSh.getLastRow()>1 ? lineSh.getRange(2,1,lineSh.getLastRow()-1,lineSh.getLastColumn()).getValues() : [];
    const bCol = n => bh.indexOf(n), lCol = n => lh.indexOf(n), iCol = n => ih.indexOf(n);
    const batchIndex = bRows.findIndex(r => String(r[bCol('Batch ID')]) === String(payload.batchId));
    if (batchIndex < 0) throw new Error('Batch not found: ' + payload.batchId);
    const oldBatch = bRows[batchIndex].slice();
    const oldLines = lRows.filter(r => String(r[lCol('Batch ID')]) === String(payload.batchId));
    const meta = payload.batch || {};
    const required = ['Batch Name','Stated Yield','Yield Unit','Net Yield','Net Yield Unit'];
    required.forEach(k => { if (meta[k] === undefined || String(meta[k]).trim() === '') throw new Error(k + ' is required.'); });
    if (!isFinite(Number(meta['Stated Yield'])) || Number(meta['Stated Yield']) <= 0 || !isFinite(Number(meta['Net Yield'])) || Number(meta['Net Yield']) <= 0) throw new Error('Yield values must be positive numbers.');
    const newBatch = oldBatch.slice();
    const setB = (name, value) => { const i=bCol(name); if(i>=0)newBatch[i]=value; };
    setB('Batch Name', String(meta['Batch Name']).trim());
    setB('Recipe Version', String(meta['Recipe Version'] || oldBatch[bCol('Recipe Version')] || 'V1'));
    setB('Stated Yield', Number(meta['Stated Yield']));
    setB('Yield Unit', String(meta['Yield Unit']).trim());
    setB('Net Yield', Number(meta['Net Yield']));
    setB('Net Yield Unit', String(meta['Net Yield Unit']).trim());
    setB('Preparation Method', String(meta['Preparation Method'] || ''));
    setB('Storage / Handling Notes', String(meta['Storage / Handling Notes'] || ''));
    setB('Last Updated', new Date());

    const ingredientRows = ingSh.getLastRow()>1 ? ingSh.getRange(2,1,ingSh.getLastRow()-1,ingSh.getLastColumn()).getValues() : [];
    const ingredientMap = {};
    ingredientRows.forEach(r => ingredientMap[String(r[iCol('Ingredient ID')])] = {
      name:String(r[iCol('Ingredient Name')]), unit:String(r[iCol('Base Unit')] || '')
    });
    const allBatchMap = {};
    bRows.forEach(r => allBatchMap[String(r[bCol('Batch ID')])] = String(r[bCol('Batch Name')]));
    const inputLines = Array.isArray(payload.lines) ? payload.lines : [];
    if (!inputLines.length) throw new Error('A batch must contain at least one recipe line.');
    const existingIds = oldLines.map(r => String(r[lCol('Line ID')]));
    const newRows = inputLines.map((line, idx) => {
      const ref = String(line.ref || '').trim();
      const isBatch = ref.indexOf('BAT') === 0;
      if (isBatch) {
        if (ref === String(payload.batchId)) throw new Error('A batch cannot contain itself as a component.');
        if (!allBatchMap[ref]) throw new Error('Selected batch component does not exist: ' + ref);
      } else if (!ingredientMap[ref]) {
        throw new Error('Select a valid ingredient from Ingredient Master for recipe line ' + (idx+1) + '.');
      }
      const qty = Number(line.quantity), converted = Number(line.convertedQuantity);
      if (!isFinite(qty) || qty <= 0 || !isFinite(converted) || converted <= 0) throw new Error('Recipe and converted quantities must be positive numbers (line ' + (idx+1) + ').');
      const recipeUnit = String(line.recipeUnit || '').trim(), convertedUnit = String(line.convertedUnit || '').trim();
      if (!recipeUnit || !convertedUnit) throw new Error('Both recipe unit and costing unit are required (line ' + (idx+1) + ').');
      const ingredientName = isBatch ? allBatchMap[ref] + ' (Batch)' : ingredientMap[ref].name;
      const id = String(line.lineId || '') || (String(payload.batchId) + '-L' + String(idx+1).padStart(3,'0'));
      const row = new Array(lh.length).fill('');
      const put = (name,val) => { const i=lCol(name); if(i>=0)row[i]=val; };
      put('Line ID', id); put('Batch ID', String(payload.batchId));
      put('Ingredient ID', ref); put('Ingredient Name', ingredientName);
      put('Recipe Quantity', qty); put('Recipe Unit', recipeUnit);
      put('Converted Quantity', converted); put('Converted Unit', convertedUnit);
      put('Unit Cost', ''); put('Line Cost', '');
      put('Conversion Basis', String(line.conversionBasis || 'Confirmed'));
      put('Data Status', String(line.status || 'Pending'));
      put('Notes', String(line.notes || ''));
      return row;
    });
    const oldSummary = JSON.stringify({batch: oldBatch, lines: oldLines});
    batchSh.getRange(batchIndex+2,1,1,newBatch.length).setValues([newBatch]);
    // Replace only this batch's lines; preserve every other batch's rows.
    const otherRows = lRows.filter(r => String(r[lCol('Batch ID')]) !== String(payload.batchId));
    const finalRows = otherRows.concat(newRows);
    if (lineSh.getLastRow()>1) lineSh.getRange(2,1,lineSh.getLastRow()-1,lineSh.getLastColumn()).clearContent();
    if (finalRows.length) lineSh.getRange(2,1,finalRows.length,lh.length).setValues(finalRows);
    refreshVYRAStage2Costing();
    const refreshed = getBatchRecipeDetails(payload.batchId);
    logChange_('Batch Recipes', String(payload.batchId), 'UPDATE RECIPE', oldSummary,
      JSON.stringify({batch: refreshed.batch, lines: refreshed.lines}),
      'Saved through Batch Recipe Editor. Original batch ID retained; ingredient lines replaced for this batch only.');
    return {ok:true, message:'Batch recipe saved and costing refreshed.', batch:refreshed.batch, lines:refreshed.lines};
  } finally {
    lock.releaseLock();
  }
}

// Append these two overrides to the bottom of your existing Code.gs.

/* ================= STAGE 2.1.1: NON-COSTED RECIPE LINES =================
 * Non-costed is an explicit cost treatment, distinct from Pending.
 * It preserves the recipe line, contributes ₹0 to direct ingredient cost,
 * and does not count as an unresolved cost line.
 */
function refreshVYRAStage2Costing() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const batchSh = ss.getSheetByName('Batch Recipes');
  const lineSh = ss.getSheetByName('Batch Recipe Lines');
  const ingSh = ss.getSheetByName('Ingredient Master');
  if (!batchSh || !lineSh || !ingSh) throw new Error('Required costing sheets are missing.');

  const bh = batchSh.getRange(1,1,1,batchSh.getLastColumn()).getValues()[0].map(String);
  const lh = lineSh.getRange(1,1,1,lineSh.getLastColumn()).getValues()[0].map(String);
  const ih = ingSh.getRange(1,1,1,ingSh.getLastColumn()).getValues()[0].map(String);
  const bRows = batchSh.getLastRow()>1 ? batchSh.getRange(2,1,batchSh.getLastRow()-1,batchSh.getLastColumn()).getValues() : [];
  const lRows = lineSh.getLastRow()>1 ? lineSh.getRange(2,1,lineSh.getLastRow()-1,lineSh.getLastColumn()).getValues() : [];
  const iRows = ingSh.getLastRow()>1 ? ingSh.getRange(2,1,ingSh.getLastRow()-1,ingSh.getLastColumn()).getValues() : [];
  const get = (row, headers, name) => row[headers.indexOf(name)];
  const col = (headers, name) => headers.indexOf(name);

  const ingMap = {};
  iRows.forEach(r => {
    ingMap[String(get(r,ih,'Ingredient ID'))] = {
      name:get(r,ih,'Ingredient Name'), unit:get(r,ih,'Base Unit'),
      cost:Number(get(r,ih,'Cost per Base Unit (₹)')),
      status:String(get(r,ih,'Data Status') || 'Pending')
    };
  });
  const batchMeta = {};
  bRows.forEach(r => {
    const id=String(get(r,bh,'Batch ID'));
    batchMeta[id]={name:get(r,bh,'Batch Name'),yield:Number(get(r,bh,'Net Yield')),
      unit:String(get(r,bh,'Net Yield Unit')||''),manualStatus:String(get(r,bh,'Data Status')||'Pending')};
  });
  const totals={}; Object.keys(batchMeta).forEach(id=>totals[id]={cost:0,missing:false,verify:false});
  const unitCosts={};

  for (let pass=0; pass<6; pass++) {
    Object.keys(totals).forEach(id=>totals[id]={cost:0,missing:false,verify:false});
    lRows.forEach(r=>{
      const bid=String(get(r,lh,'Batch ID'));
      const ref=String(get(r,lh,'Ingredient ID')||'');
      const qty=Number(get(r,lh,'Converted Quantity'));
      const unit=String(get(r,lh,'Converted Unit')||'');
      const basis=String(get(r,lh,'Conversion Basis')||'Confirmed');
      let unitCost='', status='Confirmed';

      if (basis === 'Non-costed') {
        // Explicitly approved zero direct-cost line; retain it, do not mark Pending.
        unitCost=0;
        status='Non-costed';
      } else if (/^BAT\d+$/.test(ref)) {
        const target=unitCosts[ref];
        if (target && target.unit===unit && target.cost!==null) { unitCost=target.cost; status=target.status; }
        else status='Pending';
      } else if (ref && ingMap[ref]) {
        const ing=ingMap[ref];
        if (ing.unit===unit && isFinite(ing.cost) && ing.cost>0) {
          unitCost=ing.cost;
          if (ing.status==='Verify Rate') status='Verify Rate';
          else if (ing.status==='Pending') status='Pending';
        } else status='Pending';
      } else status='Pending';

      const lineCost=(unitCost!=='' && isFinite(qty)) ? Number(unitCost)*qty : '';
      r[col(lh,'Unit Cost')]=unitCost;
      r[col(lh,'Line Cost')]=lineCost;
      r[col(lh,'Data Status')]=status;
      if (totals[bid]) {
        if (lineCost==='') totals[bid].missing=true;
        else totals[bid].cost += lineCost;
        if (status==='Verify Rate') totals[bid].verify=true;
        if (status==='Pending') totals[bid].missing=true;
      }
    });
    Object.keys(batchMeta).forEach(id=>{
      const meta=batchMeta[id], t=totals[id];
      const status=t.missing?'Pending':(t.verify || meta.manualStatus==='Verify Rate'?'Verify Rate':'Confirmed');
      unitCosts[id]={cost:(!t.missing && meta.yield>0 ? t.cost/meta.yield : null),unit:meta.unit,
        status:status,totalCost:t.cost,missing:t.missing};
    });
  }

  if (lRows.length) lineSh.getRange(2,1,lRows.length,lineSh.getLastColumn()).setValues(lRows);
  bRows.forEach(r=>{
    const id=String(get(r,bh,'Batch ID'));
    const t=totals[id] || {cost:0,missing:true,verify:false};
    const meta=batchMeta[id] || {};
    const status=t.missing?'Pending':(t.verify || meta.manualStatus==='Verify Rate'?'Verify Rate':'Confirmed');
    const statusCol=col(bh,'Data Status');
    if(statusCol>=0) r[statusCol]=status;
  });
  if (bRows.length) batchSh.getRange(2,1,bRows.length,batchSh.getLastColumn()).setValues(bRows);
  return {ok:true,batchCount:bRows.length,lineCount:lRows.length};
}

// Override editor save so Non-costed is a first-class cost treatment.
function saveBatchRecipeEdits(payload) {
  if (!payload || !payload.batchId) throw new Error('Missing batch ID.');
  const lock=LockService.getDocumentLock(); lock.waitLock(15000);
  try {
    const ss=SpreadsheetApp.getActiveSpreadsheet();
    const batchSh=ss.getSheetByName('Batch Recipes'), lineSh=ss.getSheetByName('Batch Recipe Lines'), ingSh=ss.getSheetByName('Ingredient Master');
    if(!batchSh||!lineSh||!ingSh) throw new Error('One or more database tabs are missing.');
    const bh=batchSh.getRange(1,1,1,batchSh.getLastColumn()).getValues()[0].map(String);
    const lh=lineSh.getRange(1,1,1,lineSh.getLastColumn()).getValues()[0].map(String);
    const ih=ingSh.getRange(1,1,1,ingSh.getLastColumn()).getValues()[0].map(String);
    const bRows=batchSh.getLastRow()>1?batchSh.getRange(2,1,batchSh.getLastRow()-1,batchSh.getLastColumn()).getValues():[];
    const lRows=lineSh.getLastRow()>1?lineSh.getRange(2,1,lineSh.getLastRow()-1,lineSh.getLastColumn()).getValues():[];
    const bc=n=>bh.indexOf(n), lc=n=>lh.indexOf(n), ic=n=>ih.indexOf(n);
    const bi=bRows.findIndex(r=>String(r[bc('Batch ID')])===String(payload.batchId));
    if(bi<0) throw new Error('Batch not found: '+payload.batchId);
    const oldBatch=bRows[bi].slice();
    const oldLines=lRows.filter(r=>String(r[lc('Batch ID')])===String(payload.batchId));
    const meta=payload.batch||{};
    ['Batch Name','Stated Yield','Yield Unit','Net Yield','Net Yield Unit'].forEach(k=>{
      if(meta[k]===undefined || String(meta[k]).trim()==='') throw new Error(k+' is required.');
    });
    if(!isFinite(Number(meta['Stated Yield']))||Number(meta['Stated Yield'])<=0||!isFinite(Number(meta['Net Yield']))||Number(meta['Net Yield'])<=0) throw new Error('Yield values must be positive numbers.');
    const newBatch=oldBatch.slice();
    const setB=(n,v)=>{if(bc(n)>=0)newBatch[bc(n)]=v;};
    setB('Batch Name',String(meta['Batch Name']).trim());
    setB('Recipe Version',String(meta['Recipe Version']||oldBatch[bc('Recipe Version')]||'V1'));
    setB('Stated Yield',Number(meta['Stated Yield'])); setB('Yield Unit',String(meta['Yield Unit']).trim());
    setB('Net Yield',Number(meta['Net Yield'])); setB('Net Yield Unit',String(meta['Net Yield Unit']).trim());
    setB('Preparation Method',String(meta['Preparation Method']||''));
    setB('Storage / Handling Notes',String(meta['Storage / Handling Notes']||'')); setB('Last Updated',new Date());

    const iRows=ingSh.getLastRow()>1?ingSh.getRange(2,1,ingSh.getLastRow()-1,ingSh.getLastColumn()).getValues():[];
    const im={}; iRows.forEach(r=>im[String(r[ic('Ingredient ID')])]={name:String(r[ic('Ingredient Name')]),unit:String(r[ic('Base Unit')]||'')});
    const bm={}; bRows.forEach(r=>bm[String(r[bc('Batch ID')])]=String(r[bc('Batch Name')]));
    const inputs=Array.isArray(payload.lines)?payload.lines:[];
    if(!inputs.length) throw new Error('A batch must contain at least one recipe line.');
    const newRows=inputs.map((line,idx)=>{
      const ref=String(line.ref||'').trim(), isBatch=ref.indexOf('BAT')===0;
      if(isBatch){if(ref===String(payload.batchId))throw new Error('A batch cannot contain itself as a component.');if(!bm[ref])throw new Error('Selected batch component does not exist: '+ref);}
      else if(!im[ref]) throw new Error('Select a valid ingredient from Ingredient Master for recipe line '+(idx+1)+'.');
      const qty=Number(line.quantity), converted=Number(line.convertedQuantity);
      if(!isFinite(qty)||qty<=0) throw new Error('Recipe quantity must be positive (line '+(idx+1)+').');
      const treatment=String(line.status||line.conversionBasis||'Pending');
      if(treatment!=='Non-costed' && (!isFinite(converted)||converted<=0)) throw new Error('Costing quantity must be positive for costed/pending lines (line '+(idx+1)+').');
      const ru=String(line.recipeUnit||'').trim(), cu=String(line.convertedUnit||'').trim();
      if(!ru) throw new Error('Recipe unit is required (line '+(idx+1)+').');
      if(treatment!=='Non-costed' && !cu) throw new Error('Costing unit is required (line '+(idx+1)+').');
      const row=new Array(lh.length).fill(''); const put=(n,v)=>{if(lc(n)>=0)row[lc(n)]=v;};
      put('Line ID',String(line.lineId||'')||String(payload.batchId)+'-L'+String(idx+1).padStart(3,'0'));
      put('Batch ID',String(payload.batchId)); put('Ingredient ID',ref);
      put('Ingredient Name',isBatch?bm[ref]+' (Batch)':im[ref].name);
      put('Recipe Quantity',qty); put('Recipe Unit',ru);
      put('Converted Quantity',treatment==='Non-costed'?(isFinite(converted)?converted:''):converted);
      put('Converted Unit',cu); put('Unit Cost',''); put('Line Cost','');
      put('Conversion Basis',treatment); put('Data Status',treatment);
      put('Notes',String(line.notes||'')); return row;
    });
    const oldSummary=JSON.stringify({batch:oldBatch,lines:oldLines});
    batchSh.getRange(bi+2,1,1,newBatch.length).setValues([newBatch]);
    const finalRows=lRows.filter(r=>String(r[lc('Batch ID')])!==String(payload.batchId)).concat(newRows);
    if(lineSh.getLastRow()>1) lineSh.getRange(2,1,lineSh.getLastRow()-1,lineSh.getLastColumn()).clearContent();
    if(finalRows.length) lineSh.getRange(2,1,finalRows.length,lh.length).setValues(finalRows);
    refreshVYRAStage2Costing();
    const refreshed=getBatchRecipeDetails(payload.batchId);
    logChange_('Batch Recipes',String(payload.batchId),'UPDATE RECIPE',oldSummary,
      JSON.stringify({batch:refreshed.batch,lines:refreshed.lines}),
      'Saved through Batch Recipe Editor; Non-costed lines are explicitly excluded from direct ingredient cost.');
    return {ok:true,message:'Batch recipe saved and costing refreshed.',batch:refreshed.batch,lines:refreshed.lines};
  } finally { lock.releaseLock(); }
}

/* ========================= STAGE 3: MENU MASTER + MENU PORTION COSTING ========================= */
const VYRA_MENU_SEED = [
['Fusion Fries','Classic Salted Fries','',89],['Fusion Fries','Spicy Peri Peri Fries','',99],['Fusion Fries','Cheesy Loaded Fries','',119],['Fusion Fries','Crispy Paneer Loaded Fries','',149],['Fusion Fries','Crispy Chicken Loaded Fries','',149],
['Burgers','Veg Classic Cheese Burger','',99],['Burgers','Peri Peri Veg Crunch Burger','',109],['Burgers','Classic Chicken Burger','',119],['Burgers','Peri Peri Chicken Burger','',129],['Burgers','BBQ Chicken Burger','',129],
['Sandwiches','Corn Cheese Sandwich','',99],['Sandwiches','Grilled Paneer Sandwich','',109],['Sandwiches','Peri Peri Paneer Sandwich','',119],['Sandwiches','Grilled Chicken Sandwich','',119],['Sandwiches','Peri Peri Chicken Sandwich','',129],
['Momos','Steamed Paneer','5 PC',89],['Momos','Steamed Paneer','8 PC',129],['Momos','Steamed Chicken','5 PC',99],['Momos','Steamed Chicken','8 PC',139],['Momos','Fried Paneer','5 PC',99],['Momos','Fried Paneer','8 PC',139],['Momos','Fried Chicken','5 PC',109],['Momos','Fried Chicken','8 PC',149],['Momos','Creamy Paneer','5 PC',119],['Momos','Creamy Paneer','8 PC',169],['Momos','Creamy Chicken','5 PC',129],['Momos','Creamy Chicken','8 PC',179],['Momos','Tandoori Paneer','5 PC',119],['Momos','Tandoori Paneer','8 PC',169],['Momos','Tandoori Chicken','5 PC',129],['Momos','Tandoori Chicken','8 PC',179],['Momos','Kurkure Paneer','5 PC',129],['Momos','Kurkure Paneer','8 PC',189],['Momos','Kurkure Chicken','5 PC',139],['Momos','Kurkure Chicken','8 PC',199],
['Kathi Rolls & Wraps','Veg Kathi Roll','',99],['Kathi Rolls & Wraps','Paneer Kathi Roll','',129],['Kathi Rolls & Wraps','Chicken Kathi Roll','',149],['Kathi Rolls & Wraps','Paneer Sizzle Wrap','',109],['Kathi Rolls & Wraps','Roasted Chicken Wrap','',119],['Kathi Rolls & Wraps','Crispy Paneer Crunch Wrap','',109],['Kathi Rolls & Wraps','Crispy Chicken Crunch Wrap','',119],['Kathi Rolls & Wraps','VYRA Fusion Paneer Wrap','',139],['Kathi Rolls & Wraps','VYRA Fusion Chicken Wrap','',149],
['Salads','Creamy Corn Crunch Salad','',119],['Salads','Peri Peri / BBQ Paneer Salad','',139],['Salads','Peri Peri / BBQ Chicken Salad','',149],
['Combos','Burger Boss Combo','',239],['Combos','Snack Break Combo','',179],['Combos','Triple Momo Feast','',189],['Combos','Signature Dessert Feast','',259],['Combos','Wrap Attack Combo','',279],['Combos','Crunch Monster Combo','',299],
['Starters & Sides','Crispy Corn','',99],['Starters & Sides','Crispy Paneer','',129],['Starters & Sides','Chicken Popcorn','',129],['Starters & Sides','Chicken Nuggets','',129],['Starters & Sides','Chicken Strips','',139],['Starters & Sides','Chicken Wings','',139],['Starters & Sides','Chicken Lollipop','',139],['Starters & Sides','Paneer Majestic','',129],['Starters & Sides','Butter Garlic Chicken','',129],['Starters & Sides','Chicken Majestic','',129],['Starters & Sides','Hong Kong Crispy Chicken','',129],['Starters & Sides','Dry Pepper Chicken Fry','',139],
['Pasta','Creamy White Veg Pasta','',149],['Pasta','Creamy White Paneer Pasta','',169],['Pasta','Creamy White Chicken Pasta','',189],
['Quick Bites','Lemon Coriander Maggie','',79],['Quick Bites','Creamy Cheesy Maggie','',129],
['Dips','Garlic Mayo','',15],['Dips','Momo Chutney','',15],['Dips','VYRA Special Mayo','',20],['Dips','Peri Peri Mayo','',20],['Dips','BBQ Mayo','',20],
['Desserts','Brownie with Ice Cream','',99],['Desserts','Apricot Delight','',119],
['Kunafa','Royal Cream Kunafa','',199],['Kunafa','Chocolate Drizzle Kunafa','',229],['Kunafa','Nuts Delight Kunafa','',239],['Kunafa','Lotus Biscoff Kunafa','',259],
['Beverages','Mint Refresher Mojito','',79],['Beverages','Tropical Mango Mojito','',89],['Beverages','Cranberry Splash Mojito','',89],['Beverages','Blueberry Blast Mojito','',89],['Beverages','Soft drink','',20],['Beverages','Water bottle','500ml',10],['Beverages','Water bottle','1L',20],['Beverages','Softy','Vanilla',30],['Beverages','Softy','Mix',30],['Beverages','Softy','Chocolate',30],['Beverages','Softy','Mint',30],
['Add-ons','Make any item a MEAL (Small Fries + Soft Drink)','Upgrade',69],['Add-ons','Extra Cheese','Upgrade',19],['Pasta Upgrades','Peri Peri','Add-on',19],['Pasta Upgrades','BBQ','Add-on',19],['Pasta Upgrades','Extra Cheese','Add-on',19]
];

/**
 * Repairs empty Stage 3 sheets without clearing or rewriting existing records.
 * Earlier deployments could create Menu Portion Lines as a blank tab before
 * its header row was initialised. That made refreshVYRAMenuCosting read p[0]
 * as undefined and fail with: Cannot read properties of undefined (reading 'map').
 */
function ensureVYRAMenuSheets_(){
  const ss=SpreadsheetApp.getActive();
  const required={
    'Menu Master':VYRA_CONFIG.HEADERS['Menu Master'],
    'Menu Portion Lines':VYRA_CONFIG.HEADERS['Menu Portion Lines']
  };
  Object.keys(required).forEach(name=>{
    let sh=ss.getSheetByName(name);
    if(!sh) sh=ss.insertSheet(name);
    const lastRow=sh.getLastRow(), lastCol=sh.getLastColumn();
    if(lastRow===0 || lastCol===0){
      const headers=required[name];
      sh.getRange(1,1,1,headers.length).setValues([headers]);
      sh.setFrozenRows(1);
      sh.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#17324D').setFontColor('#FFFFFF');
    }
  });
}

/** Adds the manual recipe-approval column safely; existing menu rows are preserved. */
function ensureVYRAMenuApprovalColumn_(){
  ensureVYRAMenuSheets_();
  const sh=SpreadsheetApp.getActive().getSheetByName('Menu Master');
  if(!sh) throw new Error('Menu Master sheet not found.');
  const lastCol=Math.max(1,sh.getLastColumn());
  const headers=sh.getRange(1,1,1,lastCol).getValues()[0].map(String);
  if(headers.indexOf('Recipe Approval Status')<0){
    sh.getRange(1,lastCol+1).setValue('Recipe Approval Status').setFontWeight('bold').setBackground('#17324D').setFontColor('#FFFFFF');
    sh.getRange(1,lastCol+1).setNote('Manual approval set only when the user explicitly selects Save & confirm recipe.');
  }
}

function seedVYRAStage3Menu(){
  setupVYRAController(); const sh=SpreadsheetApp.getActive().getSheetByName('Menu Master');
  const vals=sh.getDataRange().getValues(), h=vals[0].map(String), ix=n=>h.indexOf(n);
  const seen=new Set(vals.slice(1).map(r=>String(r[ix('Menu Item Name')]).trim().toLowerCase()+'|'+String(r[ix('Menu Variant / Size')]).trim().toLowerCase()));
  let added=0, max=vals.slice(1).reduce((m,r)=>{const n=parseInt(String(r[ix('Menu Item ID')]).replace(/\D/g,''),10);return isNaN(n)?m:Math.max(m,n);},0);
  VYRA_MENU_SEED.forEach(x=>{const key=x[1].toLowerCase()+'|'+x[2].toLowerCase();if(seen.has(key))return;max++;sh.appendRow(['MENU'+String(max).padStart(4,'0'),x[0],x[1],x[2],x[3],'Active',menuSeedNote_(x[1])]);seen.add(key);added++;});
  logChange_('Menu Master','STAGE3','SEED','',added+' menu items','Imported exact listed names, variants and prices from VYRA MENU V1.1.1 PDF; existing rows preserved.');
  return {ok:true,added:added,total:sh.getLastRow()-1,message:'Menu items imported. Existing menu records and edits were not overwritten.'};
}
function getMenuItems(){ensureVYRAMenuApprovalColumn_();const sh=SpreadsheetApp.getActive().getSheetByName('Menu Master');if(!sh||sh.getLastRow()<2)return [];const a=sh.getDataRange().getValues(),h=a.shift().map(String);return a.filter(r=>r[0]||r[2]).map(r=>{const o={};h.forEach((k,i)=>o[k]=r[i] instanceof Date?Utilities.formatDate(r[i],Session.getScriptTimeZone(),'yyyy-MM-dd'):r[i]);return o;});}
function saveMenuItem(p){if(!p||!p.name||!p.category)throw new Error('Category and menu item name are required.');const sh=SpreadsheetApp.getActive().getSheetByName('Menu Master'),a=sh.getDataRange().getValues(),h=a[0].map(String),c=n=>h.indexOf(n);let id=String(p.id||''),ri=a.findIndex((r,i)=>i>0&&String(r[c('Menu Item ID')])===id);if(!id){let mx=a.slice(1).reduce((m,r)=>Math.max(m,parseInt(String(r[c('Menu Item ID')]).replace(/\D/g,''),10)||0),0);id='MENU'+String(mx+1).padStart(4,'0');}const row=[id,p.category,p.name,p.variant||'',Number(p.price)||0,p.status||'Active',p.notes||''];if(ri>0)sh.getRange(ri+1,1,1,row.length).setValues([row]);else sh.appendRow(row);logChange_('Menu Master',id,ri>0?'UPDATE':'CREATE','',JSON.stringify(row),'Menu item saved.');return {ok:true,id};}
function getMenuRecipeEditorData(menuId){ensureVYRAMenuSheets_();const ss=SpreadsheetApp.getActive(),m=ss.getSheetByName('Menu Master'),p=ss.getSheetByName('Menu Portion Lines');const items=getMenuItems(),menu=items.find(x=>String(x['Menu Item ID'])===String(menuId));if(!menu)throw new Error('Menu item not found.');const rows=p.getLastRow()>1?p.getDataRange().getValues():[],h=rows.length?rows.shift().map(String):[];const lines=rows.filter(r=>String(r[h.indexOf('Menu Item ID')])===String(menuId)).map(r=>{const o={};h.forEach((k,i)=>o[k]=r[i]);return o;});const ingredients=getIngredients().map(x=>({id:String(x['Ingredient ID']),name:String(x['Ingredient Name']),unit:String(x['Base Unit']||''),cost:x['Cost per Base Unit (₹)'],status:x['Data Status']}));const b=getBatchRecipes().map(x=>({id:String(x['Batch ID']),name:String(x['Batch Name']),unit:String(x['Net Yield Unit']||''),cost:(x['Data Status']==='Confirmed'&&Number(x['Net Yield'])>0?Number(x['Calculated Batch Cost'])/Number(x['Net Yield']):''),status:x['Data Status']}));return {menu,lines,ingredients,batches:b};}
function saveMenuRecipe(p){
  ensureVYRAMenuSheets_();
  if(!p||!p.menuId) throw new Error('Menu item ID missing.');
  ensureVYRAMenuApprovalColumn_();
  const ss=SpreadsheetApp.getActive(), sh=ss.getSheetByName('Menu Portion Lines'), mh=ss.getSheetByName('Menu Master');
  const headers=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String), c=n=>headers.indexOf(n);
  const m=mh.getDataRange().getValues(), mH=m[0].map(String), mc=n=>mH.indexOf(n);
  const mi=m.findIndex((r,i)=>i>0&&String(r[mc('Menu Item ID')])===String(p.menuId));
  if(mi<1) throw new Error('Menu item does not exist.');
  const ingredients=getIngredients(), batches=getBatchRecipes(), lines=Array.isArray(p.lines)?p.lines:[];
  if(p.confirm===true && !lines.length) throw new Error('Cannot confirm an empty recipe. Add all required components first.');
  const newRows=lines.map((l,i)=>{
    const type=String(l.type||'Ingredient'), ref=String(l.ref||'');
    if(!['Ingredient','Batch','Non-costed'].includes(type)) throw new Error('Invalid component type.');
    let name='', unit='', cost=null, componentStatus='Pending';
    if(type==='Ingredient'){
      const x=ingredients.find(z=>String(z['Ingredient ID'])===ref);
      if(!x) throw new Error('Select a valid ingredient on line '+(i+1));
      name=x['Ingredient Name']; unit=String(x['Base Unit']||'');
      cost=Number(x['Cost per Base Unit (₹)']); componentStatus=String(x['Data Status']||'Pending');
    } else if(type==='Batch'){
      const x=batches.find(z=>String(z.id)===ref);
      if(!x) throw new Error('Select a valid batch on line '+(i+1));
      name=x.name; unit=String(x.unit||''); cost=Number(x.cost); componentStatus=String(x.status||'Pending');
    } else {
      name=String(l.name||'Non-costed component'); unit=String(l.unit||''); cost=0; componentStatus='Non-costed';
      if(!name.trim()) throw new Error('Enter a name for the non-costed component on line '+(i+1));
    }
    const qty=Number(l.qty);
    if(!isFinite(qty)||qty<=0) throw new Error('Quantity must be greater than zero (line '+(i+1)+').');
    const chosenUnit=String(l.unit||unit);
    if(type!=='Non-costed' && chosenUnit!==unit) throw new Error('Unit mismatch on '+name+': component uses '+unit+'. No automatic conversion is assumed.');
    if(type!=='Non-costed' && !ref) throw new Error('Choose a component on line '+(i+1)+'.');
    const lineCost=type==='Non-costed'?0:(isFinite(cost)&&cost>0?cost*qty:'');
    let costingStatus=componentStatus;
    if(type!=='Non-costed' && lineCost==='') costingStatus='Pending';
    if(type!=='Non-costed' && !['Confirmed','Derived','Verify Rate'].includes(costingStatus)) costingStatus='Pending';
    const row=new Array(headers.length).fill(''); const put=(k,v)=>{if(c(k)>=0)row[c(k)]=v;};
    put('Portion Line ID',String(p.menuId)+'-L'+String(i+1).padStart(3,'0'));
    put('Menu Item ID',String(p.menuId)); put('Component Type',type); put('Ingredient / Batch ID',ref);
    put('Standard Quantity',qty); put('Unit',chosenUnit); put('Unit Cost',type==='Non-costed'?0:(lineCost===''?'':cost));
    put('Line Cost',lineCost); put('Standard Status',costingStatus); put('Notes',String(l.notes||''));
    return row;
  });
  const approval=p.confirm===true?'Confirmed':'Pending';
  const approvalCol=mc('Recipe Approval Status')+1;
  mh.getRange(mi+1,approvalCol).setValue(approval);
  const old=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getValues():[];
  const menuName=m[mi][mc('Menu Item Name')];
  const kept=old.filter(r=>String(r[c('Menu Item ID')])!==String(p.menuId));
  const final=kept.concat(newRows);
  if(sh.getLastRow()>1) sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).clearContent();
  if(final.length) sh.getRange(2,1,final.length,headers.length).setValues(final);
  refreshVYRAMenuCosting();
  logChange_('Menu Portion Lines',p.menuId,approval==='Confirmed'?'CONFIRM RECIPE':'SAVE RECIPE AS PENDING','',JSON.stringify(newRows),'Menu recipe saved for '+menuName+'; manual recipe approval: '+approval+'.');
  return {ok:true,approvalStatus:approval};
}
function refreshVYRAMenuCosting(){
  ensureVYRAMenuApprovalColumn_();
  const ss=SpreadsheetApp.getActive(),m=ss.getSheetByName('Menu Master'),p=ss.getSheetByName('Menu Portion Lines');
  if(!m||!p) throw new Error('Menu Master or Menu Portion Lines sheet is missing. Run setupVYRAController() once.');
  const mv=m.getDataRange().getValues();
  const pv=p.getLastRow()>0?p.getDataRange().getValues():[VYRA_CONFIG.HEADERS['Menu Portion Lines']];
  if(!mv.length || !mv[0].length) throw new Error('Menu Master header row is missing.');
  if(!pv.length || !pv[0].length) throw new Error('Menu Portion Lines header row could not be initialised.');
  const mh=mv[0].map(String),ph=pv[0].map(String),mc=n=>mh.indexOf(n),pc=n=>ph.indexOf(n);
  const result={};
  pv.slice(1).forEach(r=>{
    const id=String(r[pc('Menu Item ID')]); if(!result[id])result[id]={cost:0,pending:false,verify:false,count:0};
    const x=result[id],s=String(r[pc('Standard Status')]||'Pending'),v=r[pc('Line Cost')]; x.count++;
    if(v===''||v===null||s==='Pending'){x.pending=true;}else{x.cost+=Number(v)||0;if(s==='Verify Rate')x.verify=true;}
  });
  return mv.slice(1).map(r=>{
    const id=String(r[mc('Menu Item ID')]),x=result[id],price=Number(r[mc('Selling Price (₹)')])||0;
    const recipeStatus=String(r[mc('Recipe Approval Status')]||'Pending');
    if(!x||!x.count)return {id,cost:'',status:'Pending',recipeStatus:'Pending',foodCostPct:'',contribution:'',lineCount:0};
    const costingStatus=x.pending?'Pending':x.verify?'Verify Rate':'Confirmed';
    return {id,cost:x.cost,status:costingStatus,recipeStatus,foodCostPct:price?x.cost/price*100:'',contribution:price-x.cost,lineCount:x.count};
  });
}

function menuSeedNote_(name){const notes={'Snack Break Combo':'Source menu description: Lemon Coriander Maggie + 4 Nuggets + Any Mojito.','Triple Momo Feast':'Source menu description: 2 Fried Momo + 2 Creamy Momo + 2 Kurkure Momo + Any Mojito; chicken/paneer.','Burger Boss Combo':'Source menu description: Classic Chicken/Veg Burger + 4 Nuggets + Any Mojito.','Signature Dessert Feast':'Source menu description: Royal Cream Kunafa + Apricot Delight.','Wrap Attack Combo':'Source menu description: Classic Chicken/Paneer Wrap + 4 Nuggets + Any Mojito + Garlic Dip.','Crunch Monster Combo':'Source menu description: 2 Chicken Strips + 3 Nuggets + 2 Wings + Small Fries + Garlic Dip + Any Mojito.'};return (notes[name]||'')+' Imported from VYRA MENU V1.1.1 PDF; portion recipe pending.';}


function setVYRAMenuItemStatus(menuId, status){
  status=String(status||'').trim();
  if(!['Active','Inactive'].includes(status)) throw new Error('Status must be Active or Inactive.');
  const sh=SpreadsheetApp.getActive().getSheetByName('Menu Master');
  if(!sh||sh.getLastRow()<2) throw new Error('Menu Master is empty.');
  const values=sh.getDataRange().getValues(), headers=values[0].map(String);
  const idCol=headers.indexOf('Menu Item ID'), statusCol=headers.indexOf('Status');
  const row=values.findIndex((r,i)=>i>0&&String(r[idCol])===String(menuId));
  if(row<1) throw new Error('Menu item not found.');
  const old=String(values[row][statusCol]||'Active');
  sh.getRange(row+1,statusCol+1).setValue(status);
  logChange_('Menu Master',menuId,'STATUS CHANGE',old,status,'Menu item status changed.');
  return {ok:true,status};
}

/* ========================= STAGE 4: DAILY SALES & CASH ========================= */
const VYRA_STAGE4_HEADERS = {
  'Sales Import History':['Import ID','Uploaded At','File Name','File ID','Report Date Text','Business Date','Source','Item Count','Total Quantity','Gross Value (₹)','Discount (₹)','Net Sales (₹)','Import Status','Fingerprint','Notes'],
  'Daily Item Sales':['Sales Row ID','Import ID','Business Date','POS Item Name','Menu Item ID','Mapped Menu Item','Quantity','Rate (₹)','Gross Value (₹)','Discount (₹)','Net Item Total (₹)','Mapping Status','Source'],
  'Daily Cash UPI Closing':['Business Date','POS Net Sales (₹)','Actual Cash (₹)','Actual UPI (₹)','Total Actual Collection (₹)','Difference (₹)','Reconciliation Status','Notes','Entered At','Updated At'],
  'Sold Out Log':['Sold Out ID','Business Date','Menu Item ID','Menu Item Name','Status','Unavailable From','Available Again At','Reason','Notes','Updated At'],
  'POS Item Mapping':['Mapping ID','POS Item Name','Normalized POS Name','Menu Item ID','Menu Item Name','Mapping Rule','Approved','Last Seen','Notes']
};

function ensureVYRAStage4Sheets_(){
  const ss=SpreadsheetApp.getActive();
  Object.keys(VYRA_STAGE4_HEADERS).forEach(n=>{
    let sh=ss.getSheetByName(n); if(!sh) sh=ss.insertSheet(n);
    const hdr=VYRA_STAGE4_HEADERS[n], last=sh.getLastRow(), cols=sh.getLastColumn();
    if(!last||!cols){sh.getRange(1,1,1,hdr.length).setValues([hdr]);sh.setFrozenRows(1);sh.getRange(1,1,1,hdr.length).setFontWeight('bold').setBackground('#17324D').setFontColor('#FFFFFF');}
    else {
      const existing=sh.getRange(1,1,1,cols).getValues()[0].map(String);
      hdr.forEach(h=>{if(existing.indexOf(h)<0){sh.getRange(1,sh.getLastColumn()+1).setValue(h).setFontWeight('bold').setBackground('#17324D').setFontColor('#FFFFFF');}});
    }
  });
}
function stage4HeaderMap_(sh){const h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String);const m={};h.forEach((x,i)=>m[x]=i);return m;}
function stage4Append_(sh,headers,obj){sh.appendRow(headers.map(h=>obj[h]===undefined?'':obj[h]));}
function stage4Norm_(s){return String(s||'').toLowerCase().replace(/\u00a0/g,' ').replace(/[^a-z0-9]+/g,' ').trim().replace(/\s+/g,' ');}
function stage4FindMenu_(name){
  const n=stage4Norm_(name), items=getMenuItems();
  // User-approved fallback: generic Shawarma means Rumali unless Kubboos is explicit.
  if(n.indexOf('shawarma')>=0){
    const bread=n.indexOf('kubboos')>=0||n.indexOf('kubus')>=0?'kubboos':'rumali';
    const salad=n.indexOf('without salad')>=0||n.indexOf('no salad')>=0?'without salad':(n.indexOf('with salad')>=0?'with salad':'');
    const special=n.indexOf('special')>=0||n.indexOf('vyra')>=0;
    let found=items.find(x=>{const nm=stage4Norm_(x['Menu Item Name']),v=stage4Norm_(x['Menu Variant / Size']);return nm.indexOf('shawarma')>=0&&(special?nm.indexOf('special')>=0:(nm.indexOf('special')<0&&v.indexOf(bread)>=0&&(!salad||v.indexOf(salad)>=0)));});
    if(found)return {item:found,rule:special?'Explicit VYRA Special Shawarma':(bread==='kubboos'?'Explicit Kubboos':'Rumali default')};
  }
  const mapSh=SpreadsheetApp.getActive().getSheetByName('POS Item Mapping');
  if(mapSh&&mapSh.getLastRow()>1){const a=mapSh.getDataRange().getValues(),h=a.shift().map(String),ix=k=>h.indexOf(k);const m=a.find(r=>stage4Norm_(r[ix('Normalized POS Name')])===n&&String(r[ix('Approved')]).toLowerCase()==='true');if(m){const item=items.find(x=>String(x['Menu Item ID'])===String(m[ix('Menu Item ID')]));if(item)return {item,rule:'Approved saved mapping'};}}
  const exact=items.filter(x=>stage4Norm_(x['Menu Item Name']+' '+(x['Menu Variant / Size']||''))===n||stage4Norm_(x['Menu Item Name'])===n);
  if(exact.length===1)return {item:exact[0],rule:'Exact menu name'};
  return {item:null,rule:'Needs mapping'};
}
function seedVYRAStage4Shawarma(){
  ensureVYRAMenuSheets_();const sh=SpreadsheetApp.getActive().getSheetByName('Menu Master');const items=getMenuItems();
  const records=[
    ['Shawarma','Chicken Shawarma','Rumali (With Salad)',129,'Active'],
    ['Shawarma','Chicken Shawarma','Rumali (Without Salad)',139,'Active'],
    ['Shawarma','Chicken Shawarma','Kubboos (With Salad)',129,'Inactive'],
    ['Shawarma','Chicken Shawarma','Kubboos (Without Salad)',139,'Inactive'],
    ['Shawarma','VYRA Special Chicken Shawarma','Rumali / Kubboos · Salad optional',170,'Active'],
    ['Add-ons','Extra Chicken','Shawarma add-on',40,'Active'],
    ['Add-ons','Extra Mayonnaise','Shawarma add-on',15,'Active']
  ];
  let added=0;records.forEach(r=>{const exists=items.some(x=>stage4Norm_(x.Category)===stage4Norm_(r[0])&&stage4Norm_(x['Menu Item Name'])===stage4Norm_(r[1])&&stage4Norm_(x['Menu Variant / Size'])===stage4Norm_(r[2]));if(!exists){saveMenuItem({category:r[0],name:r[1],variant:r[2],price:r[3],status:r[4],notes:'Added from VYRA Shawarma menu artwork. Recipe portions pending measurement.'});added++;}});
  logChange_('Menu Master','SHAWARMA','SEED','',added+' Shawarma records','Added Shawarma menu items and add-ons; existing menu rows preserved. Kubboos initially inactive.');
  return {ok:true,added:added,message:'Shawarma items checked and added without overwriting existing records.'};
}
// function stage4ReadPosFile_(payload){
//   if(!payload||!payload.base64||!payload.fileName)throw new Error('Choose a POS Excel or CSV file first.');
//   const bytes=Utilities.base64Decode(payload.base64), blob=Utilities.newBlob(bytes,payload.mimeType||'application/octet-stream',payload.fileName);
//   const folder=DriveApp.createFolder('VYRA POS Upload Temp');
//   let file=null, converted=null;
//   try{
//     file=folder.createFile(blob);
//     let values=[];
//     if(/\.csv$/i.test(payload.fileName)){values=Utilities.parseCsv(blob.getDataAsString('UTF-8'));}
//     else {
//       if(typeof Drive==='undefined'||!Drive.Files||!Drive.Files.insert)throw new Error('Excel import requires the Advanced Google service "Drive API". In Apps Script: Services (+) → Drive API → Add, then retry. CSV files can be imported without this service.');
//       converted=Drive.Files.insert({title:'VYRA_POS_TEMP_'+Date.now(),mimeType:'application/vnd.google-apps.spreadsheet',parents:[{id:folder.getId()}]},blob,{convert:true});
//       const ss=SpreadsheetApp.openById(converted.id);const sheet=ss.getSheets()[0];values=sheet.getDataRange().getDisplayValues();
//     }
//     return {values:values,fileId:file.getId(),fileName:payload.fileName,folderId:folder.getId(),convertedId:converted?converted.id:''};
//   }catch(e){try{if(file)file.setTrashed(true);if(converted)DriveApp.getFileById(converted.id).setTrashed(true);folder.setTrashed(true);}catch(ignore){}throw e;}
// }


function stage4ReadPosFile_(payload) {
  if (!payload || !payload.base64 || !payload.fileName) {
    throw new Error('Choose a POS Excel or CSV file first.');
  }

  const bytes = Utilities.base64Decode(payload.base64);
  const blob = Utilities.newBlob(
    bytes,
    payload.mimeType || 'application/octet-stream',
    payload.fileName
  );

  const folder = DriveApp.createFolder('VYRA POS Upload Temp');
  let file = null;
  let converted = null;

  try {
    file = folder.createFile(blob);
    let values = [];

    if (/\.csv$/i.test(payload.fileName)) {
      values = Utilities.parseCsv(blob.getDataAsString('UTF-8'));
    } else {
      if (typeof Drive === 'undefined' || !Drive.Files) {
        throw new Error(
          'Drive API is not available. Add Drive API under Apps Script Services.'
        );
      }

      const resource = {
        name: 'VYRA_POS_TEMP_' + Date.now(),
        mimeType: 'application/vnd.google-apps.spreadsheet',
        parents: [folder.getId()]
      };

      if (typeof Drive.Files.create === 'function') {
        // Drive API v3
        converted = Drive.Files.create(resource, blob);
      } else if (typeof Drive.Files.insert === 'function') {
        // Drive API v2 compatibility
        converted = Drive.Files.insert(
          {
            title: resource.name,
            mimeType: resource.mimeType,
            parents: [{ id: folder.getId() }]
          },
          blob,
          { convert: true }
        );
      } else {
        throw new Error(
          'Drive API is present, but neither Files.create nor Files.insert is available. Check the Drive API service version.'
        );
      }

      const convertedId = converted.id;
      if (!convertedId) {
        throw new Error('Drive API did not return the converted spreadsheet ID.');
      }

      const convertedSS = SpreadsheetApp.openById(convertedId);
      const sheet = convertedSS.getSheets()[0];
      values = sheet.getDataRange().getDisplayValues();
    }

    return {
      values: values,
      fileId: file.getId(),
      fileName: payload.fileName,
      folderId: folder.getId(),
      convertedId: converted ? converted.id : ''
    };

  } catch (e) {
    try {
      if (file) file.setTrashed(true);
      if (converted && converted.id) {
        DriveApp.getFileById(converted.id).setTrashed(true);
      }
      folder.setTrashed(true);
    } catch (cleanupError) {}

    throw e;
  }
}

function previewVYRAStage4Sales(payload){
  ensureVYRAStage4Sheets_();const raw=stage4ReadPosFile_(payload), rows=raw.values;
  let reportText='';for(let i=0;i<Math.min(rows.length,8);i++){const row=(rows[i]||[]).join(' ');if(/date\s*:/i.test(row))reportText=row.match(/date\s*:\s*(.*)/i)?.[1]||row;}
  let headerAt=-1,idx={};for(let i=0;i<Math.min(rows.length,30);i++){const a=(rows[i]||[]).map(x=>stage4Norm_(x));const find=(...names)=>a.findIndex(x=>names.includes(x));const item=find('order item','item name','item'),qty=find('quantity','qty'),rate=find('rate','price'),value=find('value','gross value'),disc=find('discount'),total=find('item total','net amount','net sales');if(item>=0&&qty>=0&&rate>=0&&total>=0){headerAt=i;idx={item,qty,rate,value,disc,total};break;}}
  if(headerAt<0)throw new Error('Could not identify the POS item table. Expected columns similar to Order Item, Quantity, Rate, Value, Discount and Item Total.');
  const parsed=[];for(let i=headerAt+1;i<rows.length;i++){const r=rows[i]||[],name=String(r[idx.item]||'').trim();if(!name)continue;if(/^total\b/i.test(name))continue;const qty=Number(String(r[idx.qty]||'').replace(/,/g,'')),rate=Number(String(r[idx.rate]||'').replace(/[₹,]/g,'')),gross=idx.value>=0?Number(String(r[idx.value]||'').replace(/[₹,]/g,'')):qty*rate,discount=idx.disc>=0?Number(String(r[idx.disc]||'0').replace(/[₹,]/g,'')):0,net=Number(String(r[idx.total]||'').replace(/[₹,]/g,''));if(!isFinite(qty)||qty<=0||!isFinite(rate)||!isFinite(net))continue;const match=stage4FindMenu_(name);parsed.push({posName:name,menuId:match.item?match.item['Menu Item ID']:'',menuName:match.item?match.item['Menu Item Name']+' '+(match.item['Menu Variant / Size']||''):'',qty,rate,gross:isFinite(gross)?gross:qty*rate,discount:isFinite(discount)?discount:0,net,rule:match.rule,status:match.item?'Mapped':'Needs Mapping'});}
  if(!parsed.length)throw new Error('No valid item rows found in the POS report.');
  const totals=parsed.reduce((a,x)=>({qty:a.qty+x.qty,gross:a.gross+x.gross,discount:a.discount+x.discount,net:a.net+x.net}),{qty:0,gross:0,discount:0,net:0});
  const fingerprint=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,Utilities.newBlob(raw.values.map(r=>r.join('\t')).join('\n')).getBytes()).map(b=>(b+256).toString(16).slice(-2)).join('');
  const props=PropertiesService.getUserProperties();const token='S4_'+Utilities.getUuid();props.setProperty(token,JSON.stringify({rows:parsed,totals,reportText,fileId:raw.fileId,fileName:raw.fileName,folderId:raw.folderId,convertedId:raw.convertedId,fingerprint,created:Date.now()}));
  return {token,fileName:raw.fileName,reportText,rows:parsed,totals,allMapped:parsed.every(x=>x.status==='Mapped'),unmapped:parsed.filter(x=>x.status!=='Mapped').length};
}
function getVYRAStage4MenuOptions(){return getMenuItems().map(x=>({id:x['Menu Item ID'],name:x['Menu Item Name'],variant:x['Menu Variant / Size'],category:x.Category,status:x.Status}));}
function importVYRAStage4Sales(payload){
  ensureVYRAStage4Sheets_();if(!payload||!payload.token||!/^\d{4}-\d{2}-\d{2}$/.test(payload.businessDate||''))throw new Error('Select a valid business date before importing.');
  const props=PropertiesService.getUserProperties(),key=payload.token,raw=props.getProperty(key);if(!raw)throw new Error('Import preview expired. Upload the file again.');const data=JSON.parse(raw);if(Date.now()-data.created>6*60*60*1000)throw new Error('Import preview expired. Upload the file again.');
  const history=SpreadsheetApp.getActive().getSheetByName('Sales Import History');const existing=history.getLastRow()>1?history.getDataRange().getValues():[];if(existing.slice(1).some(r=>String(r[13])===data.fingerprint)){throw new Error('This exact POS report has already been imported. Duplicate import blocked.');}
  const items=getMenuItems(),mapSheet=SpreadsheetApp.getActive().getSheetByName('POS Item Mapping'),mapH=stage4HeaderMap_(mapSheet);
  (payload.mappings||[]).forEach(m=>{const item=items.find(x=>String(x['Menu Item ID'])===String(m.menuId));if(!item)throw new Error('Invalid menu mapping selected for '+m.posName);const norm=stage4Norm_(m.posName);const all=mapSheet.getLastRow()>1?mapSheet.getDataRange().getValues():[];const rowIndex=all.findIndex((r,i)=>i>0&&stage4Norm_(r[mapH['Normalized POS Name']])===norm);const obj={'Mapping ID':'MAP_'+Utilities.getUuid(),'POS Item Name':m.posName,'Normalized POS Name':norm,'Menu Item ID':item['Menu Item ID'],'Menu Item Name':item['Menu Item Name'],'Mapping Rule':'User approved during import','Approved':true,'Last Seen':new Date(),'Notes':''};if(rowIndex>0)mapSheet.getRange(rowIndex+1,1,mapSheet.getLastColumn()).setValues([VYRA_STAGE4_HEADERS['POS Item Mapping'].map(h=>obj[h]===undefined?'':obj[h])]);else stage4Append_(mapSheet,VYRA_STAGE4_HEADERS['POS Item Mapping'],obj);});
  const finalRows=data.rows.map(x=>{let id=x.menuId,name=x.menuName,status=x.status;if(!id){const m=(payload.mappings||[]).find(y=>stage4Norm_(y.posName)===stage4Norm_(x.posName));if(m){const it=items.find(z=>String(z['Menu Item ID'])===String(m.menuId));id=it['Menu Item ID'];name=it['Menu Item Name']+' '+(it['Menu Variant / Size']||'');status='Mapped';}}if(!id)throw new Error('Unmapped POS item remains: '+x.posName);return Object.assign({},x,{menuId:id,menuName:name,status});});
  const importId='IMP_'+Utilities.getUuid(),businessDate=payload.businessDate,source='POS';const sales=SpreadsheetApp.getActive().getSheetByName('Daily Item Sales');
  finalRows.forEach((x,i)=>stage4Append_(sales,VYRA_STAGE4_HEADERS['Daily Item Sales'],{'Sales Row ID':importId+'_R'+(i+1),'Import ID':importId,'Business Date':businessDate,'POS Item Name':x.posName,'Menu Item ID':x.menuId,'Mapped Menu Item':x.menuName,'Quantity':x.qty,'Rate (₹)':x.rate,'Gross Value (₹)':x.gross,'Discount (₹)':x.discount,'Net Item Total (₹)':x.net,'Mapping Status':'Mapped','Source':source}));
  stage4Append_(history,VYRA_STAGE4_HEADERS['Sales Import History'],{'Import ID':importId,'Uploaded At':new Date(),'File Name':data.fileName,'File ID':data.fileId,'Report Date Text':data.reportText,'Business Date':businessDate,'Source':source,'Item Count':finalRows.length,'Total Quantity':data.totals.qty,'Gross Value (₹)':data.totals.gross,'Discount (₹)':data.totals.discount,'Net Sales (₹)':data.totals.net,'Import Status':'Imported','Fingerprint':data.fingerprint,'Notes':'Original POS upload retained in Drive temp folder '+data.folderId});
  const close=SpreadsheetApp.getActive().getSheetByName('Daily Cash UPI Closing'),h=stage4HeaderMap_(close),all=close.getLastRow()>1?close.getDataRange().getValues():[],found=all.findIndex((r,i)=>i>0&&stage4DateKey_(r[h['Business Date']])===businessDate);const current={ 'Business Date':businessDate,'POS Net Sales (₹)':data.totals.net,'Actual Cash (₹)':'','Actual UPI (₹)':'','Total Actual Collection (₹)':'','Difference (₹)':'','Reconciliation Status':'Awaiting cash/UPI','Notes':'','Entered At':'','Updated At':new Date()};if(found>0)close.getRange(found+1,1,1,close.getLastColumn()).setValues([VYRA_STAGE4_HEADERS['Daily Cash UPI Closing'].map(k=>current[k]===undefined?'':current[k])]);else stage4Append_(close,VYRA_STAGE4_HEADERS['Daily Cash UPI Closing'],current);
  props.deleteProperty(key);logChange_('Daily Sales',importId,'IMPORT','',finalRows.length+' item lines; ₹'+data.totals.net,'POS report imported for '+businessDate);return {ok:true,importId,count:finalRows.length,quantity:data.totals.qty,net:data.totals.net};
}
function stage4NumericValue_(v){
  if(v===null||v===undefined||v==='')return 0;
  if(typeof v==='number')return isFinite(v)?v:0;
  if(typeof v==='object')return 0;
  const n=Number(String(v).replace(/[₹,\\s]/g,''));
  return isFinite(n)?n:0;
}
function stage4DateKey_(v){
  if(v instanceof Date && !isNaN(v.getTime())) return Utilities.formatDate(v,'Asia/Kolkata','yyyy-MM-dd');
  const s=String(v==null?'':v).trim();
  if(/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const m=s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/);
  if(m) return m[3]+'-'+('0'+m[2]).slice(-2)+'-'+('0'+m[1]).slice(-2);
  const d=new Date(s);return !isNaN(d.getTime())?Utilities.formatDate(d,'Asia/Kolkata','yyyy-MM-dd'):s;
}
function getVYRAOperatingDay(){
  const now=new Date(),local=Utilities.formatDate(now,'Asia/Kolkata','yyyy-MM-dd'),hour=Number(Utilities.formatDate(now,'Asia/Kolkata','H'));
  let d=new Date(local+'T00:00:00+05:30');if(hour<15)d.setDate(d.getDate()-1);
  return {businessDate:Utilities.formatDate(d,'Asia/Kolkata','yyyy-MM-dd'),cutoff:'15:00',timeZone:'Asia/Kolkata',now:Utilities.formatDate(now,'Asia/Kolkata','yyyy-MM-dd HH:mm')};
}
function getVYRAStage4Dashboard(date){
  ensureVYRAStage4Sheets_();
  const ss=SpreadsheetApp.getActive();
  const sales=ss.getSheetByName('Daily Item Sales');
  const closing=ss.getSheetByName('Daily Cash UPI Closing');
  const sold=ss.getSheetByName('Sold Out Log');
  const target=stage4DateKey_(date);
  const values=sales.getLastRow()>1?sales.getDataRange().getValues():[];
  const headers=values.length?values.shift().map(x=>String(x).trim()):[];
  const col={}; headers.forEach((name,i)=>col[name]=i);
  const required=['Business Date','Quantity','Net Item Total (₹)','Mapped Menu Item'];
  const missing=required.filter(name=>col[name]===undefined);
  if(missing.length) throw new Error('Daily Item Sales sheet is missing expected column(s): '+missing.join(', '));
  const rows=values.filter(r=>stage4DateKey_(r[col['Business Date']])===target);
  let totalQty=0,totalNet=0;
  const grouped={};
  rows.forEach(r=>{
    const qty=stage4NumericValue_(r[col['Quantity']]);
    const net=stage4NumericValue_(r[col['Net Item Total (₹)']]);
    totalQty+=qty; totalNet+=net;
    const name=String(r[col['Mapped Menu Item']]||'Unmapped item');
    if(!grouped[name])grouped[name]={name:name,qty:0,net:0};
    grouped[name].qty+=qty; grouped[name].net+=net;
  });
  const ch=stage4HeaderMap_(closing),ca=closing.getLastRow()>1?closing.getDataRange().getValues():[];
  const cr=ca.slice(1).find(r=>stage4DateKey_(r[ch['Business Date']])===target);
  const sh=stage4HeaderMap_(sold),sa=sold.getLastRow()>1?sold.getDataRange().getValues():[];
  const out=sa.slice(1).filter(r=>stage4DateKey_(r[sh['Business Date']])===target&&String(r[sh['Status']])==='Unavailable');
  const cash=cr?cr[ch['Actual Cash (₹)']]:'',upi=cr?cr[ch['Actual UPI (₹)']]:'';
  const collection=cr?cr[ch['Total Actual Collection (₹)']]:'',difference=cr?cr[ch['Difference (₹)']]:'';
  return {
    date:target,total:{qty:totalQty,net:totalNet},totalQty:totalQty,totalNet:totalNet,
    items:Object.values(grouped).sort((a,b)=>b.qty-a.qty),cash:cash,upi:upi,
    collection:collection,difference:difference,
    reconciliation:cr?cr[ch['Reconciliation Status']]:'Not entered',
    soldOut:out.map(r=>({name:r[sh['Menu Item Name']],reason:r[sh['Reason']]}))
  };
}
function getVYRAHomeDashboard(){
  const base=getDashboardData(),ss=SpreadsheetApp.getActive(),menu=getMenuItems(),costs=refreshVYRAMenuCosting()||[],today=getVYRAOperatingDay();
  const recipeConfirmed=menu.filter(x=>(costs.find(c=>c&&c.id===x['Menu Item ID'])||{}).recipeStatus==='Confirmed').length;
  const active=menu.filter(x=>(x.Status||'Active')==='Active').length;
  const pendingMenu=menu.length-recipeConfirmed;
  const sales=getVYRAStage4Dashboard(today.businessDate);
  const alerts=[];
  if(base.pendingCount)alerts.push({level:'warning',text:base.pendingCount+' ingredient record(s) still pending.'});
  if(base.verifyCount)alerts.push({level:'warning',text:base.verifyCount+' ingredient rate(s) need verification.'});
  if(pendingMenu)alerts.push({level:'info',text:pendingMenu+' menu recipe(s) are not confirmed. Do not use them for consumption deduction.'});
  if(sales.reconciliation==='Not entered'||sales.reconciliation==='Awaiting cash/UPI')alerts.push({level:'info',text:'Daily cash/UPI closing is incomplete for '+today.businessDate+'.'});
  if(!sales.total.qty)alerts.push({level:'info',text:'No POS sales imported for the active business day yet.'});
  return {base,menuCount:menu.length,activeMenu:active,recipeConfirmed,pendingMenu,today,sales,salesNet:Number(sales.totalNet||0),salesQty:Number(sales.totalQty||0),alerts};
}
function saveVYRAStage4Closing(p){
  ensureVYRAStage4Sheets_();if(!p||!/^\d{4}-\d{2}-\d{2}$/.test(p.date||''))throw new Error('Select a valid business date.');
  const sh=SpreadsheetApp.getActive().getSheetByName('Daily Cash UPI Closing'),h=stage4HeaderMap_(sh),a=sh.getLastRow()>1?sh.getDataRange().getValues():[],i=a.findIndex((r,n)=>n>0&&stage4DateKey_(r[h['Business Date']])===p.date);
  const existing=i>0?a[i]:null,blank=x=>x===undefined||x===null||String(x).trim()==='';
  const oldCash=existing?existing[h['Actual Cash (₹)']]: '',oldUpi=existing?existing[h['Actual UPI (₹)']]: '';
  const cash=blank(p.cash)?oldCash:Number(p.cash),upi=blank(p.upi)?oldUpi:Number(p.upi);
  if((!blank(cash)&&(!isFinite(Number(cash))||Number(cash)<0))||(!blank(upi)&&(!isFinite(Number(upi))||Number(upi)<0)))throw new Error('Cash and UPI must be valid non-negative amounts.');
  const pos=existing?Number(existing[h['POS Net Sales (₹)']]||0):0,hasCash=!blank(cash),hasUpi=!blank(upi),total=(hasCash?Number(cash):0)+(hasUpi?Number(upi):0);
  const complete=hasCash&&hasUpi,diff=complete?total-pos:'',status=complete?(Math.abs(diff)<0.01?'Matched':'Difference to review'):'Awaiting cash/UPI';
  const o={'Business Date':p.date,'POS Net Sales (₹)':pos,'Actual Cash (₹)':hasCash?Number(cash):'','Actual UPI (₹)':hasUpi?Number(upi):'','Total Actual Collection (₹)':(hasCash||hasUpi)?total:'','Difference (₹)':diff,'Reconciliation Status':status,'Notes':p.notes|| (existing?existing[h['Notes']]||'':''),'Entered At':existing?(existing[h['Entered At']]||new Date()):new Date(),'Updated At':new Date()};
  const row=VYRA_STAGE4_HEADERS['Daily Cash UPI Closing'].map(k=>o[k]===undefined?'':o[k]);if(i>0)sh.getRange(i+1,1,1,row.length).setValues([row]);else stage4Append_(sh,VYRA_STAGE4_HEADERS['Daily Cash UPI Closing'],o);
  logChange_('Cash UPI Closing',p.date,'SAVE','',JSON.stringify(o),'Manual actual collections entered; blank collection fields remain pending.');
  return {ok:true,total,diff,status,cash:o['Actual Cash (₹)'],upi:o['Actual UPI (₹)'],complete};
}
function saveVYRAStage4SoldOut(p){
  ensureVYRAStage4Sheets_();if(!p||!p.date||!p.menuId)throw new Error('Business date and menu item are required.');
  const item=getMenuItems().find(x=>String(x['Menu Item ID'])===String(p.menuId));if(!item)throw new Error('Menu item not found.');
  const sh=SpreadsheetApp.getActive().getSheetByName('Sold Out Log'),h=stage4HeaderMap_(sh),a=sh.getLastRow()>1?sh.getDataRange().getValues():[],idx=k=>h[k],status=p.status||'Unavailable';
  let found=-1;for(let i=a.length-1;i>=1;i--){if(stage4DateKey_(a[i][idx('Business Date')])===String(p.date)&&String(a[i][idx('Menu Item ID')])===String(p.menuId)&&String(a[i][idx('Status')])==='Unavailable'){found=i;break;}}
  if(status==='Unavailable'&&found>0)throw new Error('This item is already marked unavailable for this business date.');
  if(status==='Available'){
    if(found<1)throw new Error('No open sold-out record exists for this item on this business date.');
    const row=a[found].slice();row[idx('Status')]='Available';row[idx('Available Again At')]=p.time||new Date();row[idx('Notes')]=[row[idx('Notes')],p.notes].filter(Boolean).join(' | ');row[idx('Updated At')]=new Date();
    sh.getRange(found+1,1,1,row.length).setValues([row]);logChange_('Sold Out Log',row[idx('Sold Out ID')],'AVAILABLE AGAIN','Unavailable','Available','Manual availability update.');return {ok:true};
  }
  const obj={'Sold Out ID':'SO_'+Utilities.getUuid(),'Business Date':p.date,'Menu Item ID':p.menuId,'Menu Item Name':item['Menu Item Name']+' '+(item['Menu Variant / Size']||''),'Status':'Unavailable','Unavailable From':p.time||'','Available Again At':'','Reason':p.reason||'','Notes':p.notes||'','Updated At':new Date()};
  stage4Append_(sh,VYRA_STAGE4_HEADERS['Sold Out Log'],obj);logChange_('Sold Out Log',obj['Sold Out ID'],'CREATE','',JSON.stringify(obj),'Manual availability log.');return {ok:true};
}
function getVYRAStage4RecentImports(){ensureVYRAStage4Sheets_();const sh=SpreadsheetApp.getActive().getSheetByName('Sales Import History');if(sh.getLastRow()<2)return [];const a=sh.getDataRange().getValues(),h=a.shift().map(String);return a.slice(-30).reverse().map(r=>{const o={};h.forEach((k,i)=>o[k]=k==='Business Date'?stage4DateKey_(r[i]):(r[i] instanceof Date?Utilities.formatDate(r[i],'Asia/Kolkata','yyyy-MM-dd HH:mm'):r[i]));return o;});}
function setupVYRAStage4(){ensureVYRAStage4Sheets_();seedVYRAStage4Shawarma();return {ok:true,message:'Stage 4 sheets initialised and Shawarma menu records checked.'};}
