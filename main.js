function copyGiftCardNumbersByNameWithFallback() {
  const sourceSpreadsheetId = '1Tk2v9yBQao43Xy9cGSxK2ZmCmh04OImCPXfoFOgfego';
  const sourceSheetName = '2025 Gift Cards';
  const targetSpreadsheetId = '1w8GLQRKXJFCcB3-CPUC5yf8T7wgavo6zXlL80s_JDi8';
  const targetSheetName = 'GiftCard Orders';
  
  const sourceSheet = SpreadsheetApp.openById(sourceSpreadsheetId).getSheetByName(sourceSheetName);
  const targetSheet = SpreadsheetApp.openById(targetSpreadsheetId).getSheetByName(targetSheetName);
  
  // Read data from source sheet
  const sourceData = sourceSheet.getRange(2, 1, sourceSheet.getLastRow()-1, 11).getValues(); 
  // Columns: A=Date, B=PMNT TYPE, C=Buyer, D=Recipient, E=Card Number, ...
  
  // Build maps: buyer name → card number, recipient name → card number
  const buyerMap = {};
  const recipientMap = {};
  
  sourceData.forEach(row => {
    const buyer = ((row[2] || '').toString().trim().toLowerCase());
    const recipient = ((row[3] || '').toString().trim().toLowerCase());
    const cardNumber = row[4] || '';
    if (buyer) buyerMap[buyer] = cardNumber;
    if (recipient) recipientMap[recipient] = cardNumber;
  });
  
  // Read target sheet names
  const targetData = targetSheet.getRange(2, 4, targetSheet.getLastRow()-1, 4).getValues(); 
  // Columns: D=Purchaser First, E=Purchaser Last, F=Recipient First, G=Recipient Last
  const targetCardRange = targetSheet.getRange(2, 17, targetData.length, 1); // Column Q
  const cardValues = [];
  
  targetData.forEach(row => {
    const purchaserFull = `${(row[0] || '').toString().trim().toLowerCase()} ${(row[1] || '').toString().trim().toLowerCase()}`;
    const recipientFull = `${(row[2] || '').toString().trim().toLowerCase()} ${(row[3] || '').toString().trim().toLowerCase()}`;
    
    let cardNumber = buyerMap[purchaserFull] || recipientMap[recipientFull] || '';
    cardValues.push([cardNumber]);
  });
  
  // Write card numbers to Column Q
  targetCardRange.setValues(cardValues);
  
  Logger.log('Gift card numbers matched by purchaser name, with fallback to recipient name!');
}
