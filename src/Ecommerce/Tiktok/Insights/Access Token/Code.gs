
function getTiktokShortTermToken() {
  var url = 'https://business-api.tiktok.com/open_api/v1.3/tt_user/oauth2/token/';
  
  var payload = {
    client_id: '7579866372591583249',
    client_secret: '0509befa4ca15178e6d0ac43dabdc32507b0c085',
    grant_type: 'authorization_code',      // theo tài liệu
    auth_code: 'UQPKFMu5q-nO2DmhX1zOgz3km0ntxpU_esi4Tf5Gkz0S7M_xmpi4UJ2GeOMVy11b9jSAU0gCWXgXXhwlm_lBhaD8unps7t_aEmM6bke9oTnOrEj05zRm6Mdd-FqPBB4kpRlI2sADZBmM95eUvQ9sH6UOq0CidsPoAUsN3-vMP9cM2gIPuwaquO0SSKl8RW_q7GbQDnX0RPgRxUftV5BTdCeBjLSxa08JJz-cTrMuiJr89tnq3St8YE6pF42UXGu7BaB9SwQ_19hm8OcvRS-rWERli5Y2dIDAgYs4PeoAluyAk9LiPbwDTTdfKrcidsyjuMivFPYfSwq2h9QQA-gSlCVBvq9Xn8ihj8n8lOmK8T4W5YAWJdjnqnjKmD1uYnA2ZMkRrTop-lI_bOz1MAyHrl_qjMriyKpWM2ZPEA%2Av%216527.va',
    redirect_uri: 'https://arkopharmavietnam.com/tiktok/callback'
  };
  
  var options = {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    payload: JSON.stringify(payload)
  };
  
  var response = UrlFetchApp.fetch(url, options);
  var body = JSON.parse(response.getContentText());
  
  Logger.log(body);
  
  if (body.code === 0 && body.data) {
    var data = body.data;
    var accessToken = data.access_token;
    var openId = data.open_id;
    var refreshToken = data.refresh_token;
    var scope = data.scope;
    var expiresIn = data.expires_in;
    var refreshTokenExpiresIn = data.refresh_token_expires_in;
    var tokenType = data.token_type;
    
    // Ví dụ: ghi ra log từng field
    Logger.log('access_token: ' + accessToken);
    Logger.log('open_id: ' + openId);
    Logger.log('refresh_token: ' + refreshToken);
    Logger.log('scope: ' + scope);
    Logger.log('expires_in: ' + expiresIn);
    Logger.log('refresh_token_expires_in: ' + refreshTokenExpiresIn);
    Logger.log('token_type: ' + tokenType);
  } else {
    Logger.log('Error code: ' + body.code + ' message: ' + body.message);
  }
}
