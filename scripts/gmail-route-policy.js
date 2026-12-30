// Preparation only: Production routes stay disabled unless explicitly enabled.
module.exports = function gmailRoutesEnabled({ developmentHosting, productionHosting, apiHost, appHost, publicUrl, enableProduction }) {
  if (!productionHosting && developmentHosting && apiHost === 'https://testapi.tracktalents.com/api/' && appHost === 'https://newtest.tracktalents.com') return true;
  if (!productionHosting || enableProduction !== 'true') return false;
  if (apiHost !== 'https://api.tracktalents.com/api/' || appHost !== 'https://www.tracktalents.com' ||
      publicUrl !== 'https://tracktalents-outlook-production-production.up.railway.app') {
    throw new Error('Production Gmail requires the verified Production ATS, API, and public backend origin.');
  }
  return true;
};
