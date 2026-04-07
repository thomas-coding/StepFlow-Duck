// content/signup-page.js — Content script for OpenAI auth pages (steps 2, 3, 4-receive, 5)
// Injected on: auth0.openai.com, auth.openai.com, accounts.openai.com

console.log('[MultiPage:signup-page] Content script loaded on', location.href);

// Listen for commands from Background
chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (message.type === 'EXECUTE_STEP' || message.type === 'FILL_CODE') {
    handleCommand(message).then(() => {
      sendResponse({ ok: true });
    }).catch(err => {
      // Retryable errors: don't reportError (which marks step as failed)
      const retryable = err.message === 'PHONE_PAGE_DETECTED' || err.message === 'ERROR_PAGE_DETECTED';
      if (!retryable) {
        reportError(message.step, err.message);
      }
      sendResponse({ error: err.message });
    });
    return true;
  }
});

reportReady();

async function handleCommand(message) {
  switch (message.type) {
    case 'EXECUTE_STEP':
      switch (message.step) {
        case 2: return await step2_clickRegister();
        case 3: return await step3_fillEmailPassword(message.payload);
        case 5: return await step5_fillNameBirthday(message.payload);
        case 6: return await step6_login(message.payload);
        case 8: return await step8_clickContinue();
        default: throw new Error(`signup-page.js does not handle step ${message.step}`);
      }
    case 'FILL_CODE':
      // Step 4 = signup code, Step 7 = login code (same handler)
      return await fillVerificationCode(message.step, message.payload);
  }
}

// ============================================================
// Step 2: Click Register
// ============================================================

async function step2_clickRegister() {
  log('Step 2: Looking for Register/Sign up button...');

  let registerBtn = null;
  try {
    registerBtn = await waitForElementByText(
      'a, button, [role="button"], [role="link"]',
      /sign\s*up|register|create\s*account|注册/i,
      10000
    );
  } catch {
    // Some pages may have a direct link
    try {
      registerBtn = await waitForElement('a[href*="signup"], a[href*="register"]', 5000);
    } catch {
      throw new Error(
        'Could not find Register/Sign up button. ' +
        'Check auth page DOM in DevTools. URL: ' + location.href
      );
    }
  }

  log('Step 2: Found Register button, waiting before click...');
  await sleep(2500);
  reportComplete(2);
  simulateClick(registerBtn);
  log('Step 2: Clicked Register button');
}

// ============================================================
// Step 3: Fill Email & Password
// ============================================================

const SIGNUP_EMAIL_SELECTOR = 'input[type="email"], input[name="email"], input[name="username"], input[id*="email"], input[placeholder*="email"], input[placeholder*="Email"]';
const SIGNUP_PASSWORD_SELECTOR = 'input[type="password"]';
const STEP3_MAX_OOPS_RECOVERY_ATTEMPTS = 5;
const STEP3_RECOVERY_WAIT_BASE_MS = 12000;
const STEP3_PASSWORD_WAIT_BASE_MS = 15000;
const STEP3_RETRY_INCREMENT_MS = 1000;

function findSignupEmailInput() {
  return document.querySelector(SIGNUP_EMAIL_SELECTOR);
}

function findSignupPasswordInput() {
  return document.querySelector(SIGNUP_PASSWORD_SELECTOR);
}

function getCreateAccountErrorState() {
  const bodyText = (document.body?.innerText || '').trim();
  const heading = Array.from(document.querySelectorAll('h1, h2, [role="heading"]'))
    .map(el => (el.textContent || '').trim())
    .find(text => /oops|error occurred|something went wrong|出错|错误/i.test(text));

  const timeoutText = /operation timed out|timed out|请求超时|超时/i.test(bodyText)
    ? 'Operation timed out'
    : '';
  const tryAgainButton = Array.from(document.querySelectorAll('button, a, [role="button"]'))
    .find(el => /try again|retry|重试/i.test((el.textContent || '').trim()));

  if (!heading && !timeoutText && !tryAgainButton) {
    return null;
  }

  return {
    heading: heading || 'OpenAI auth error page',
    detail: timeoutText || '',
    tryAgainButton: tryAgainButton || null,
  };
}

async function recoverCreateAccountErrorPage(recoveryAttempt = 1) {
  const errorState = getCreateAccountErrorState();
  if (!errorState) {
    return null;
  }

  const summary = [errorState.heading, errorState.detail].filter(Boolean).join(' - ');
  log(`Step 3: Detected OpenAI error page: ${summary}`, 'warn');

  if (!errorState.tryAgainButton) {
    return { kind: 'failed', message: summary || 'OpenAI create-account error page' };
  }

  simulateClick(errorState.tryAgainButton);
  const extraWaitMs = Math.max(0, recoveryAttempt - 1) * STEP3_RETRY_INCREMENT_MS;
  const waitMs = STEP3_RECOVERY_WAIT_BASE_MS + extraWaitMs;
  log(`Step 3: Clicked "Try again", waiting ${Math.round(waitMs / 1000)}s for create-account form to recover (attempt ${recoveryAttempt}/${STEP3_MAX_OOPS_RECOVERY_ATTEMPTS})...`, 'warn');

  const deadline = Date.now() + waitMs;
  while (Date.now() < deadline) {
    const passwordInput = findSignupPasswordInput();
    if (passwordInput) {
      return { kind: 'password', element: passwordInput };
    }
    const emailInput = findSignupEmailInput();
    if (emailInput) {
      return { kind: 'email', element: emailInput };
    }
    await sleep(500);
  }

  return {
    kind: 'failed',
    message: summary || 'OpenAI create-account error page did not recover after clicking Try again',
  };
}

async function waitForPasswordOrError(timeoutMs = 15000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    const passwordInput = findSignupPasswordInput();
    if (passwordInput) {
      return { kind: 'password', element: passwordInput };
    }

    const errorState = getCreateAccountErrorState();
    if (errorState) {
      return {
        kind: 'error',
        message: [errorState.heading, errorState.detail].filter(Boolean).join(' - '),
      };
    }

    await sleep(500);
  }

  const lateError = getCreateAccountErrorState();
  if (lateError) {
    return {
      kind: 'error',
      message: [lateError.heading, lateError.detail].filter(Boolean).join(' - '),
    };
  }

  return { kind: 'timeout' };
}

async function fillEmailInputValue(email, existingInput = null, options = {}) {
  const {
    notFoundMessage = 'Could not find email input field. URL: ',
    reusedLog = 'Email already filled, reusing current value.',
    filledLog = 'Email filled',
  } = options;
  let emailInput = existingInput;
  if (!emailInput) {
    try {
      emailInput = await waitForElement(SIGNUP_EMAIL_SELECTOR, 10000);
    } catch {
      throw new Error(notFoundMessage + location.href);
    }
  }

  const currentValue = String(emailInput.value || '').trim().toLowerCase();
  if (currentValue === email.toLowerCase()) {
    log(reusedLog);
    return emailInput;
  }

  fillInput(emailInput, '');
  await sleep(100);
  await slowType(emailInput, email, 60);
  log(filledLog);
  await sleep(800);
  return emailInput;
}

async function fillPasswordInputValue(passwordInput, password, filledLog) {
  fillInput(passwordInput, '');
  await sleep(100);
  await slowType(passwordInput, password, 80);
  if (filledLog) {
    log(filledLog);
  }
}

async function findRequiredSubmitButton(textPattern, errorMessage) {
  const submitBtn = document.querySelector('button[type="submit"]')
    || await waitForElementByText('button', textPattern, 5000).catch(() => null);
  if (!submitBtn) {
    throw new Error(`${errorMessage} URL: ${location.href}`);
  }
  return submitBtn;
}

function getMonthLabels(month) {
  const monthIndex = Number(month) - 1;
  const shortNames = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  const longNames = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];
  return {
    numeric: [String(month), String(month).padStart(2, '0')],
    short: shortNames[monthIndex] || '',
    long: longNames[monthIndex] || '',
  };
}

function findMatchingOptionValue(selectEl, expectedValues, expectedTextPatterns) {
  const options = Array.from(selectEl.options || []);
  for (const option of options) {
    const value = String(option.value || '').trim().toLowerCase();
    const text = String(option.textContent || '').trim().toLowerCase();
    if (expectedValues.some(expected => expected && value === expected)) {
      return option.value;
    }
    if (expectedTextPatterns.some(pattern => pattern.test(text))) {
      return option.value;
    }
  }
  return null;
}

function findBirthdayControlsBySelectors(selectors) {
  return selectors.map(selector => document.querySelector(selector)).filter(Boolean);
}

function findBirthdayControlsNearHiddenInput() {
  const hiddenBirthday = document.querySelector('input[name="birthday"]');
  if (!hiddenBirthday) return [];
  const root = hiddenBirthday.closest('form, fieldset, section, main, body') || document;
  const controls = Array.from(root.querySelectorAll('select, [role="combobox"], button[aria-haspopup="listbox"]'));
  return controls.slice(0, 3);
}

function findBirthdayControls() {
  const labeledSelects = findBirthdayControlsBySelectors([
    'select[name*="month" i], select[aria-label*="month" i]',
    'select[name*="day" i], select[aria-label*="day" i]',
    'select[name*="year" i], select[aria-label*="year" i]',
  ]);
  if (labeledSelects.length === 3) {
    return { kind: 'select', controls: labeledSelects };
  }

  const fallbackSelects = Array.from(document.querySelectorAll('select'));
  if (fallbackSelects.length >= 3) {
    return { kind: 'select', controls: fallbackSelects.slice(0, 3) };
  }

  const labeledComboboxes = findBirthdayControlsBySelectors([
    '[role="combobox"][aria-label*="month" i], button[aria-haspopup="listbox"][aria-label*="month" i]',
    '[role="combobox"][aria-label*="day" i], button[aria-haspopup="listbox"][aria-label*="day" i]',
    '[role="combobox"][aria-label*="year" i], button[aria-haspopup="listbox"][aria-label*="year" i]',
  ]);
  if (labeledComboboxes.length === 3) {
    return { kind: 'combobox', controls: labeledComboboxes };
  }

  const nearbyControls = findBirthdayControlsNearHiddenInput();
  if (nearbyControls.length >= 3) {
    const firstTag = nearbyControls[0]?.tagName?.toLowerCase();
    return {
      kind: firstTag === 'select' ? 'select' : 'combobox',
      controls: nearbyControls.slice(0, 3),
    };
  }

  return null;
}

async function fillBirthdayWithSelects(selects, year, month, day) {
  const [monthSelect, daySelect, yearSelect] = selects;
  const monthLabels = getMonthLabels(month);
  const monthValue = findMatchingOptionValue(
    monthSelect,
    monthLabels.numeric.map(value => value.toLowerCase()),
    [
      new RegExp(`^${monthLabels.short}\\b`, 'i'),
      new RegExp(`^${monthLabels.long}\\b`, 'i'),
    ]
  );
  if (monthValue == null) {
    throw new Error(`Could not find month option for ${month} on birthday selector. URL: ${location.href}`);
  }
  fillSelect(monthSelect, monthValue);
  log(`Step 5: Month set via select: ${month}`);
  await sleep(150);

  const dayValue = findMatchingOptionValue(
    daySelect,
    [String(day), String(day).padStart(2, '0')].map(value => value.toLowerCase()),
    [new RegExp(`^${Number(day)}$`), new RegExp(`^${String(day).padStart(2, '0')}$`)]
  );
  if (dayValue == null) {
    throw new Error(`Could not find day option for ${day} on birthday selector. URL: ${location.href}`);
  }
  fillSelect(daySelect, dayValue);
  log(`Step 5: Day set via select: ${day}`);
  await sleep(150);

  const yearValue = findMatchingOptionValue(
    yearSelect,
    [String(year).toLowerCase()],
    [new RegExp(`^${year}$`)]
  );
  if (yearValue == null) {
    throw new Error(`Could not find year option for ${year} on birthday selector. URL: ${location.href}`);
  }
  fillSelect(yearSelect, yearValue);
  log(`Step 5: Year set via select: ${year}`);
  await sleep(150);
}

async function selectComboboxOption(control, pattern, description) {
  simulateClick(control);
  await sleep(200);
  const option = await waitForElementByText('[role="option"], [role="listbox"] [id], li, button', pattern, 5000).catch(() => null);
  if (!option) {
    throw new Error(`Could not find ${description} option in birthday combobox. URL: ${location.href}`);
  }
  simulateClick(option);
  await sleep(200);
}

async function fillBirthdayWithComboboxes(controls, year, month, day) {
  const [monthControl, dayControl, yearControl] = controls;
  const monthLabels = getMonthLabels(month);
  await selectComboboxOption(
    monthControl,
    new RegExp(`^(${monthLabels.short}|${monthLabels.long}|${monthLabels.numeric.join('|')})\\b`, 'i'),
    `month ${month}`
  );
  log(`Step 5: Month set via combobox: ${month}`);

  await selectComboboxOption(dayControl, new RegExp(`^${Number(day)}$`), `day ${day}`);
  log(`Step 5: Day set via combobox: ${day}`);

  await selectComboboxOption(yearControl, new RegExp(`^${year}$`), `year ${year}`);
  log(`Step 5: Year set via combobox: ${year}`);
}

async function setHiddenBirthdayValue(year, month, day, logLabel = 'Step 5: Hidden birthday input set') {
  const hiddenBirthday = document.querySelector('input[name="birthday"]');
  if (!hiddenBirthday) {
    return false;
  }
  const dateStr = `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
  fillInput(hiddenBirthday, dateStr);
  hiddenBirthday.dispatchEvent(new Event('input', { bubbles: true }));
  hiddenBirthday.dispatchEvent(new Event('blur', { bubbles: true }));
  log(`${logLabel}: ${dateStr}`);
  return true;
}

async function waitForButtonEnabled(button, timeoutMs = 4000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    const ariaDisabled = String(button.getAttribute('aria-disabled') || '').toLowerCase() === 'true';
    if (!button.disabled && !ariaDisabled) {
      return true;
    }
    await sleep(200);
  }
  return false;
}

async function step3_fillEmailPassword(payload) {
  const { email } = payload;
  if (!email) throw new Error('No email provided. Paste email in Side Panel first.');
  if (!payload.password) throw new Error('No password provided. Step 3 requires a generated password.');

  log(`Step 3: Filling email: ${email}`);

  let passwordInput = findSignupPasswordInput();

  for (let attempt = 1; attempt <= STEP3_MAX_OOPS_RECOVERY_ATTEMPTS && !passwordInput; attempt++) {
    const immediateRecovery = await recoverCreateAccountErrorPage(attempt);
    if (immediateRecovery?.kind === 'password') {
      passwordInput = immediateRecovery.element;
      break;
    }

    const emailInput = await fillEmailInputValue(email, immediateRecovery?.kind === 'email' ? immediateRecovery.element : null, {
      notFoundMessage: 'Could not find email input field on signup page. URL: ',
      reusedLog: 'Step 3: Email already filled, reusing current value.',
      filledLog: 'Step 3: Email filled',
    });

    log(`Step 3: No password field yet, submitting email first (attempt ${attempt}/${STEP3_MAX_OOPS_RECOVERY_ATTEMPTS})...`);
    const submitBtn = document.querySelector('button[type="submit"]')
      || await waitForElementByText('button', /continue|next|submit|继续|下一步/i, 5000).catch(() => null);

    if (!submitBtn) {
      throw new Error('Could not find Continue button after filling email. URL: ' + location.href);
    }

    simulateClick(submitBtn);
    log('Step 3: Submitted email, waiting for password field...');
    await sleep(2000);

    const outcome = await waitForPasswordOrError(
      STEP3_PASSWORD_WAIT_BASE_MS + ((attempt - 1) * STEP3_RETRY_INCREMENT_MS)
    );
    if (outcome.kind === 'password') {
      passwordInput = outcome.element;
      break;
    }

    if (outcome.kind === 'error') {
      log(`Step 3: OpenAI create-account page returned an error after email submit: ${outcome.message}`, 'warn');
      const recovered = await recoverCreateAccountErrorPage(attempt);
      if (recovered?.kind === 'password') {
        passwordInput = recovered.element;
        break;
      }
      if (recovered?.kind === 'email' && attempt < STEP3_MAX_OOPS_RECOVERY_ATTEMPTS) {
        log(`Step 3: Recovered back to email form. Retrying email submission (${attempt + 1}/${STEP3_MAX_OOPS_RECOVERY_ATTEMPTS})...`, 'warn');
        continue;
      }
      throw new Error(`OpenAI create-account page returned an error: ${outcome.message}.`);
    }
  }

  if (!passwordInput) {
    throw new Error('Could not find password input after submitting email. URL: ' + location.href);
  }

  await fillPasswordInputValue(passwordInput, payload.password, 'Step 3: Password filled');

  const submitBtn = await findRequiredSubmitButton(
    /continue|sign\s*up|submit|注册|创建|create/i,
    'Could not find final sign-up submit button after filling password.'
  );

  // Report complete BEFORE submit, because submit causes page navigation
  // which kills the content script connection
  log('Step 3: Form filled, pausing to show result...');
  await sleep(2500);
  reportComplete(3, { email });

  // Submit the form (page will navigate away after this)
  await sleep(500);
  simulateClick(submitBtn);
  log('Step 3: Form submitted');
}

// ============================================================
// Fill Verification Code (used by step 4 and step 7)
// ============================================================

async function fillVerificationCode(step, payload) {
  const { code } = payload;
  if (!code) throw new Error('No verification code provided.');

  log(`Step ${step}: Filling verification code: ${code}`);

  // Find code input — could be a single input or multiple separate inputs
  let codeInput = null;
  try {
    codeInput = await waitForElement(
      'input[name="code"], input[name="otp"], input[type="text"][maxlength="6"], input[aria-label*="code"], input[placeholder*="code"], input[placeholder*="Code"], input[inputmode="numeric"]',
      10000
    );
  } catch {
    // Check for multiple single-digit inputs (common pattern)
    const singleInputs = document.querySelectorAll('input[maxlength="1"]');
    if (singleInputs.length >= 6) {
      log(`Step ${step}: Found single-digit code inputs, filling individually...`);
      for (let i = 0; i < 6 && i < singleInputs.length; i++) {
        fillInput(singleInputs[i], code[i]);
        await sleep(100);
      }
      log(`Step ${step}: Code filled in single-digit inputs, pausing...`);
      await sleep(2500);
      reportComplete(step);
      return;
    }
    throw new Error('Could not find verification code input. URL: ' + location.href);
  }

  await slowType(codeInput, code, 150);
  log(`Step ${step}: Code filled, pausing to show result...`);

  // Report complete BEFORE submit (page may navigate away)
  await sleep(2500);
  reportComplete(step);

  // Submit
  await sleep(500);
  const submitBtn = document.querySelector('button[type="submit"]')
    || await waitForElementByText('button', /verify|confirm|submit|continue|确认|验证/i, 5000).catch(() => null);

  if (submitBtn) {
    simulateClick(submitBtn);
    log(`Step ${step}: Verification submitted`);
  }
}

// ============================================================
// Step 6: Login with registered account (on OAuth auth page)
// ============================================================

async function step6_login(payload) {
  const { email, password, phase } = payload;

  // Phase 2: password page (after page navigation from email submit)
  if (phase === 'password') {
    log('Step 6: On password page, looking for password field...');
    let passwordInput = null;
    try {
      passwordInput = await waitForElement('input[type="password"]', 15000);
    } catch {
      throw new Error('Could not find password input on password page. URL: ' + location.href);
    }

    log('Step 6: Password field found, filling password...');
    await fillPasswordInputValue(passwordInput, password, 'Step 6: Password filled');
    const submitBtn = await findRequiredSubmitButton(
      /continue|log\s*in|submit|sign\s*in|登录|继续/i,
      'Could not find login submit button on password page after filling password.'
    );
    log('Step 6: Password filled, pausing to show result...');
    await sleep(2500);
    reportComplete(6, { needsOTP: true });

    await sleep(500);
    simulateClick(submitBtn);
    log('Step 6: Submitted password, may need verification code (step 7)');
    return;
  }

  // Phase 1 (default): email page
  if (!email) throw new Error('No email provided for login.');
  log(`Step 6: Logging in with ${email}...`);

  // Wait for email input on the auth page
  let emailInput = null;
  try {
    emailInput = await waitForElement(
      'input[type="email"], input[name="email"], input[name="username"], input[id*="email"], input[placeholder*="email" i], input[placeholder*="Email"]',
      15000
    );
  } catch {
    throw new Error('Could not find email input on login page. URL: ' + location.href);
  }

  await fillEmailInputValue(email, emailInput, {
    notFoundMessage: 'Could not find email input on login page. URL: ',
    reusedLog: 'Step 6: Email already filled, reusing current value.',
    filledLog: 'Step 6: Email filled',
  });

  // Submit email
  const submitBtn1 = document.querySelector('button[type="submit"]')
    || await waitForElementByText('button', /continue|next|submit|继续|下一步/i, 5000).catch(() => null);
  if (submitBtn1) {
    simulateClick(submitBtn1);
    log('Step 6: Submitted email');
  } else if (!document.querySelector('input[type="password"]')) {
    throw new Error('Could not find Continue button on login page after filling email. URL: ' + location.href);
  }

  await sleep(2000);

  // Check if password field appeared on the same page (SPA, no navigation)
  const passwordInput = document.querySelector('input[type="password"]');
  if (passwordInput) {
    log('Step 6: Password field found on same page, filling password...');
    await fillPasswordInputValue(passwordInput, password, 'Step 6: Password filled');
    const submitBtn2 = await findRequiredSubmitButton(
      /continue|log\s*in|submit|sign\s*in|登录|继续/i,
      'Could not find login submit button after filling password on the combined login page.'
    );
    log('Step 6: Credentials filled, pausing to show result...');
    await sleep(2500);
    reportComplete(6, { needsOTP: true });

    await sleep(500);
    simulateClick(submitBtn2);
    log('Step 6: Submitted password, may need verification code (step 7)');
    return;
  }

  // No password field — page likely navigating to a separate password page
  // Do NOT call reportComplete here. Background will detect the navigation
  // and send a phase 2 command to the new content script on the password page.
  log('Step 6: No password field on this page. Email submitted, waiting for page navigation...');
}

// ============================================================
// Step 8: Click "继续" on OAuth consent page
// ============================================================
// After login + verification, page shows:
// "使用 ChatGPT 登录到 Codex" with a "继续" submit button.
// Clicking it triggers redirect to localhost URL.

async function step8_clickContinue() {
  log('Step 8: Checking page state...');

  // Check if we hit the "电话号码是必填项" page
  const phonePageDetected = document.querySelector('input[autocomplete="tel"], input[type="tel"]')
    || document.querySelector('form[action*="add-phone"]');
  const phoneHeading = document.querySelector('h1');
  const isPhonePage = phonePageDetected || (phoneHeading && /电话号码|phone\s*number/i.test(phoneHeading.textContent));

  if (isPhonePage) {
    log('Step 8: Detected phone number required page! Will retry login...', 'warn');
    throw new Error('PHONE_PAGE_DETECTED');
  }

  // Check if we hit the "糟糕，出错了！" error page (invalid_state etc.)
  const errorHeading = document.querySelector('h1');
  const isErrorPage = errorHeading && /糟糕|出错|error|something went wrong/i.test(errorHeading.textContent);
  const hasInvalidState = document.body.textContent.includes('invalid_state');
  if (isErrorPage || hasInvalidState) {
    log('Step 8: Detected error page (invalid_state)! Will retry login...', 'warn');
    throw new Error('ERROR_PAGE_DETECTED');
  }

  // Wait for the consent page to be ready
  // Look for the submit button with text "继续" or data-dd-action-name="Continue"
  let continueBtn = null;
  try {
    continueBtn = await waitForElement(
      'button[type="submit"][data-dd-action-name="Continue"], button[type="submit"]._primary_3rdp0_107',
      10000
    );
  } catch {
    // Double-check: maybe phone page appeared after waiting
    const latePhoneCheck = document.querySelector('form[action*="add-phone"]')
      || document.querySelector('input[type="tel"]');
    if (latePhoneCheck) {
      log('Step 8: Phone number page appeared while waiting! Will retry login...', 'warn');
      throw new Error('PHONE_PAGE_DETECTED');
    }
    // Double-check: maybe error page appeared after waiting
    const lateErrorCheck = document.querySelector('h1');
    const lateIsError = (lateErrorCheck && /糟糕|出错|error|something went wrong/i.test(lateErrorCheck.textContent))
      || document.body.textContent.includes('invalid_state');
    if (lateIsError) {
      log('Step 8: Error page appeared while waiting! Will retry login...', 'warn');
      throw new Error('ERROR_PAGE_DETECTED');
    }
    try {
      continueBtn = await waitForElementByText('button', /继续|Continue/, 5000);
    } catch {
      throw new Error('Could not find "继续" button on OAuth consent page. URL: ' + location.href);
    }
  }

  // Try clicking "继续" up to 3 times with different methods
  for (let clickAttempt = 1; clickAttempt <= 3; clickAttempt++) {
    log(`Step 8: Clicking "继续" (attempt ${clickAttempt})...`);

    // Method 1: native .click()
    continueBtn.click();
    log('Step 8: Clicked via .click()');

    await sleep(500);

    // Method 2: form.requestSubmit()
    const form = continueBtn.closest('form');
    if (form) {
      try {
        form.requestSubmit(continueBtn);
        log('Step 8: Triggered form.requestSubmit()');
      } catch { /* some pages don't support requestSubmit */ }
    }

    // Method 3: simulateClick (dispatchEvent) as fallback
    if (clickAttempt >= 2) {
      simulateClick(continueBtn);
      log('Step 8: Triggered simulateClick()');
    }

    log('Step 8: Waiting to check for redirect or error...');
    await sleep(3000);

    // Check for error pages
    const postClickHeading = document.querySelector('h1');
    const postClickIsError = postClickHeading && /糟糕|出错|error|something went wrong/i.test(postClickHeading.textContent);
    const postClickInvalidState = document.body.textContent.includes('invalid_state')
      || document.body.textContent.includes('Invalid workspace');
    if (postClickIsError || postClickInvalidState) {
      log('Step 8: Error page appeared after clicking "继续"! Will retry login...', 'warn');
      throw new Error('ERROR_PAGE_DETECTED');
    }

    // Check if the button is still on the page (meaning click didn't trigger navigation)
    const stillHere = document.querySelector(
      'button[type="submit"][data-dd-action-name="Continue"], button[type="submit"]._primary_3rdp0_107'
    );
    if (!stillHere) {
      // Page navigated away — redirect should be happening
      log('Step 8: Page navigated, waiting for localhost redirect...');
      break;
    }

    if (clickAttempt < 3) {
      log(`Step 8: Button still visible after click, retrying...`, 'warn');
      // Re-find button in case DOM changed
      continueBtn = stillHere;
    } else {
      log('Step 8: Button still visible after 3 click attempts, redirect may be slow...', 'warn');
    }
  }

  log('Step 8: Waiting for localhost redirect... (background will capture URL)');

  // Don't reportComplete — background handles it via webNavigation listener
}

// ============================================================
// Step 5: Fill Name & Birthday
// ============================================================

async function step5_fillNameBirthday(payload) {
  const { firstName, lastName, year, month, day } = payload;
  if (!firstName || !lastName) throw new Error('No name data provided.');

  const fullName = `${firstName} ${lastName}`;
  log(`Step 5: Filling name: ${fullName}, Birthday: ${year}-${String(month).padStart(2,'0')}-${String(day).padStart(2,'0')}`);

  // Actual DOM structure:
  // - Full name: <input name="name" placeholder="全名" type="text">
  // - Birthday: React Aria DateField with 3 spinbutton divs (year/month/day)
  //   + <input type="hidden" name="birthday" value="2026-04-05">

  // --- Full Name (single field, not first+last) ---
  let nameInput = null;
  try {
    nameInput = await waitForElement(
      'input[name="name"], input[placeholder*="全名"], input[autocomplete="name"]',
      10000
    );
  } catch {
    throw new Error('Could not find name input. URL: ' + location.href);
  }
  await slowType(nameInput, fullName, 80);
  log(`Step 5: Name filled: ${fullName}`);
  await sleep(800);

  // --- Birthday (React Aria DateField with spinbutton segments) ---
  // The date field has three contenteditable divs with role="spinbutton"
  // and data-type="year", data-type="month", data-type="day"
  // There's also a hidden input[name="birthday"] that stores the actual value

  const yearSpinner = document.querySelector('[role="spinbutton"][data-type="year"]');
  const monthSpinner = document.querySelector('[role="spinbutton"][data-type="month"]');
  const daySpinner = document.querySelector('[role="spinbutton"][data-type="day"]');

  if (yearSpinner && monthSpinner && daySpinner) {
    log('Step 5: Found React Aria DateField spinbuttons');

    // Helper to set a spinbutton value via focus + keyboard input
    async function setSpinButton(el, value) {
      el.focus();
      await sleep(100);

      // Select all existing text
      document.execCommand('selectAll', false, null);
      await sleep(50);

      // Type the new value digit by digit
      const valueStr = String(value);
      for (const char of valueStr) {
        el.dispatchEvent(new KeyboardEvent('keydown', { key: char, code: `Digit${char}`, bubbles: true }));
        el.dispatchEvent(new KeyboardEvent('keypress', { key: char, code: `Digit${char}`, bubbles: true }));
        // Also use InputEvent for React Aria
        el.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: char, bubbles: true }));
        el.dispatchEvent(new InputEvent('input', { inputType: 'insertText', data: char, bubbles: true }));
        await sleep(50);
      }

      el.dispatchEvent(new KeyboardEvent('keyup', { key: 'Tab', code: 'Tab', bubbles: true }));
      el.blur();
      await sleep(100);
    }

    await setSpinButton(yearSpinner, year);
    log(`Step 5: Year set: ${year}`);

    await setSpinButton(monthSpinner, String(month).padStart(2, '0'));
    log(`Step 5: Month set: ${month}`);

    await setSpinButton(daySpinner, String(day).padStart(2, '0'));
    log(`Step 5: Day set: ${day}`);

    // Also update the hidden input directly as a safety measure
    await setHiddenBirthdayValue(year, month, day);
  } else {
    const birthdayControls = findBirthdayControls();
    if (birthdayControls?.kind === 'select') {
      log('Step 5: Found birthday dropdown selects');
      await fillBirthdayWithSelects(birthdayControls.controls, year, month, day);
      await setHiddenBirthdayValue(year, month, day);
    } else if (birthdayControls?.kind === 'combobox') {
      log('Step 5: Found birthday combobox controls');
      await fillBirthdayWithComboboxes(birthdayControls.controls, year, month, day);
      await setHiddenBirthdayValue(year, month, day);
    } else if (await setHiddenBirthdayValue(year, month, day, 'Step 5: Birthday set via hidden input')) {
      log('Step 5: Birthday field fallback used hidden input only', 'warn');
    } else {
      log('Step 5: WARNING - Could not find birthday fields. May need to adjust selectors.', 'warn');
    }
  }

  // Click "完成帐户创建" button
  await sleep(500);
  const completeBtn = await findRequiredSubmitButton(
    /完成|create|continue|finish|done|agree/i,
    'Could not find "Finish creating account" button after filling birthday.'
  );
  const enabled = await waitForButtonEnabled(completeBtn, 4000);
  if (!enabled) {
    throw new Error('Finish creating account button stayed disabled after filling birthday. Birthday fields were not applied to the page.');
  }

  // Report complete BEFORE submit (page navigates to add-phone after this)
  log('Step 5: Name & birthday filled, pausing to show result...');
  await sleep(2500);
  reportComplete(5);

  simulateClick(completeBtn);
  log('Step 5: Clicked "完成帐户创建"');
}
