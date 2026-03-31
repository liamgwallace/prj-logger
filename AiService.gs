function callAi(prompt, logOptions) {
  const indent = logOptions?.indent || 0;
  if (!isAiProcessingEnabled()) {
    logFlow(indent, 'AI disabled');
    return buildAiErrorResult_('[AI processing disabled]');
  }

  const providers = buildAiProviders_();
  const failures = [];

  for (const provider of providers) {
    const result = callAiProvider_(provider, prompt, indent);
    if (!result.error) {
      return result.value;
    }

    failures.push(provider.name + ': ' + result.error);
    logFlow(indent, provider.name + ' failed, trying next provider');
  }

  Logger.log('[PI] All AI providers failed: ' + failures.join(' | '));
  return buildAiErrorResult_('[AI providers failed]');
}

function callGemini(prompt, logOptions) {
  return callAi(prompt, logOptions);
}

function getAiProviderApiKeyPropertyName_(providerName) {
  const name = String(providerName || '').trim().toLowerCase();
  if (name === 'gemini') {
    return String(SETTINGS.GEMINI_API_KEY_PROPERTY || '').trim();
  }
  if (name === 'groq') {
    return String(SETTINGS.GROQ_API_KEY_PROPERTY || '').trim();
  }
  return '';
}

function getAiProviderApiKey_(providerName) {
  const propertyName = getAiProviderApiKeyPropertyName_(providerName);
  if (!propertyName) {
    return '';
  }

  return String(PropertiesService.getScriptProperties().getProperty(propertyName) || '').trim();
}

function callAiProviderByName(providerName, prompt, logOptions) {
  const indent = logOptions?.indent || 0;
  const provider = buildAiProviders_().find(item => item.name.toLowerCase() === String(providerName || '').trim().toLowerCase());
  if (!provider) {
    throw new Error('Unknown AI provider: ' + providerName);
  }

  const result = callAiProvider_(provider, prompt, indent);
  if (result.error) {
    throw new Error(result.error);
  }

  return result.value;
}

function buildAiProviders_() {
  return [
    {
      name: 'Gemini',
      apiKey: getAiProviderApiKey_('Gemini'),
      endpoint: SETTINGS.GEMINI_API_BASE_URL + '/models/' + SETTINGS.GEMINI_MODEL + ':generateContent',
      maxAttempts: Math.max(1, Number(SETTINGS.GEMINI_MAX_RETRIES || 1)),
      baseDelayMs: Math.max(250, Number(SETTINGS.GEMINI_RETRY_BASE_DELAY_MS || 1000)),
      requestOptions: function (prompt) {
        return {
          method: 'post',
          contentType: 'application/json',
          headers: { 'x-goog-api-key': this.apiKey },
          payload: JSON.stringify({
            contents: [{ parts: [{ text: prompt }] }],
            generationConfig: {
              temperature: 0.2,
              responseMimeType: 'application/json',
            },
          }),
          muteHttpExceptions: true,
        };
      },
      extractText: function (respText) {
        const json = JSON.parse(respText);
        return json.candidates?.[0]?.content?.parts?.[0]?.text || '{}';
      },
    },
    {
      name: 'Groq',
      apiKey: getAiProviderApiKey_('Groq'),
      endpoint: SETTINGS.GROQ_API_BASE_URL + '/chat/completions',
      maxAttempts: 2,
      baseDelayMs: 750,
      requestOptions: function (prompt) {
        return {
          method: 'post',
          contentType: 'application/json',
          headers: { Authorization: 'Bearer ' + this.apiKey },
          payload: JSON.stringify({
            model: SETTINGS.GROQ_MODEL,
            messages: [
              { role: 'system', content: 'Return only valid JSON.' },
              { role: 'user', content: prompt },
            ],
            temperature: 0.2,
          }),
          muteHttpExceptions: true,
        };
      },
      extractText: function (respText) {
        const json = JSON.parse(respText);
        return json.choices?.[0]?.message?.content || '{}';
      },
    },
  ];
}

function callAiProvider_(provider, prompt, indent) {
  if (!provider.apiKey) {
    return { error: 'API key not configured' };
  }

  for (let attempt = 1; attempt <= provider.maxAttempts; attempt++) {
    try {
      logFlow(indent, provider.name + (attempt === 1 ? ' sent to AI' : ' retrying (' + attempt + '/' + provider.maxAttempts + ')'));
      const resp = UrlFetchApp.fetch(provider.endpoint, provider.requestOptions(prompt));
      const code = resp.getResponseCode();

      if (code === 200) {
        const rawText = provider.extractText(resp.getContentText());
        const jsonText = extractJsonText_(rawText);
        const parsed = normalizeAiResult_(JSON.parse(jsonText), jsonText);
        logFlow(indent, provider.name + ' response: ' + buildAiPreview(parsed, rawText));
        return { value: parsed, error: null };
      }

      const bodyPreview = resp.getContentText().substring(0, 500);
      Logger.log('[PI] ' + provider.name + ' returned HTTP ' + code + ' on attempt ' + attempt + '/' + provider.maxAttempts + ': ' + bodyPreview);
      if (!isRetryableAiStatus_(code) || attempt === provider.maxAttempts) {
        return { error: provider.name + ' HTTP ' + code };
      }

      const retryAfterMs = getRetryAfterMs_(resp);
      if (retryAfterMs > 0) {
        Utilities.sleep(retryAfterMs);
        continue;
      }
    } catch (e) {
      Logger.log('[PI] ' + provider.name + ' call failed on attempt ' + attempt + '/' + provider.maxAttempts + ': ' + e.message);
      if (attempt === provider.maxAttempts) {
        return { error: provider.name + ' failed: ' + e.message };
      }
    }

    Utilities.sleep(provider.baseDelayMs * Math.pow(2, attempt - 1));
  }

  return { error: provider.name + ' retries exhausted' };
}

function extractJsonText_(text) {
  let value = String(text || '').trim();
  if (!value) {
    return '{}';
  }

  const fenceMatch = value.match(/```(?:json)?\s*([\s\S]*?)\s*```/i);
  if (fenceMatch && fenceMatch[1]) {
    value = fenceMatch[1].trim();
  }

  const firstObject = value.indexOf('{');
  const lastObject = value.lastIndexOf('}');
  if (firstObject !== -1 && lastObject !== -1 && lastObject > firstObject) {
    value = value.substring(firstObject, lastObject + 1).trim();
  }

  return value || '{}';
}

function getRetryAfterMs_(response) {
  try {
    const headers = response && response.getAllHeaders ? response.getAllHeaders() : {};
    const retryAfter = headers['Retry-After'] || headers['retry-after'];
    if (!retryAfter) return 0;

    const seconds = Number(retryAfter);
    if (!isNaN(seconds) && seconds > 0) {
      return Math.min(30000, Math.floor(seconds * 1000));
    }

    const dateValue = new Date(retryAfter);
    if (!isNaN(dateValue.getTime())) {
      return Math.max(0, Math.min(30000, dateValue.getTime() - Date.now()));
    }
  } catch (e) {
    Logger.log('[PI] Failed to parse Retry-After header: ' + e.message);
  }

  return 0;
}

function isRetryableAiStatus_(code) {
  return [429, 500, 502, 503, 504].indexOf(code) !== -1;
}

function buildAiErrorResult_(summary) {
  return { summary: summary, decisions: [], actions: [], participants: '' };
}

function normalizeAiResult_(parsed, rawText) {
  const result = parsed && typeof parsed === 'object' ? parsed : {};
  return {
    summary: normalizeAiSummary_(result.summary, rawText),
    decisions: normalizeAiStringArray_(result.decisions),
    actions: normalizeAiActions_(result.actions),
    participants: normalizeAiText_(result.participants),
  };
}

function normalizeAiSummary_(value, fallback) {
  if (Array.isArray(value)) {
    return value
      .map(item => normalizeAiText_(item))
      .filter(Boolean)
      .join('\n');
  }
  return normalizeAiText_(value || fallback || '');
}

function normalizeAiStringArray_(value) {
  if (!Array.isArray(value)) return [];
  return value
    .map(item => normalizeAiText_(item))
    .filter(Boolean);
}

function normalizeAiActions_(value) {
  if (!Array.isArray(value)) return [];
  return value
    .map(item => ({
      action: normalizeAiText_(item?.action),
      owner: normalizeAiText_(item?.owner),
      due_date: normalizeAiText_(item?.due_date),
    }))
    .filter(item => item.action || item.owner || item.due_date);
}

function normalizeAiText_(value) {
  if (value === null || value === undefined) return '';
  if (typeof value === 'string') return value.trim();
  if (Array.isArray(value)) {
    return value
      .map(item => normalizeAiText_(item))
      .filter(Boolean)
      .join('\n');
  }
  if (typeof value === 'object') return JSON.stringify(value);
  return String(value).trim();
}
