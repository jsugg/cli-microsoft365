async page => {
  const tab = page.getByRole('tab', { name: 'Access token' });
  await tab.click();
  await page.waitForTimeout(1500);
  const token = await page.evaluate(() => {
    const m = document.body.innerText.match(/eyJ[\w-]+\.[\w-]+\.[\w-]+/);
    return m ? m[0] : null;
  });
  if (!token) {
    return JSON.stringify({ error: 'No access token shown. Sign in to Graph Explorer first.' });
  }
  return JSON.stringify({ tokens: [{ resource: 'https://graph.microsoft.com', accessToken: token }] });
}
