"""
LLM-powered title cleaning for the Media Organizer.
Supports: Gemini, OpenAI, and Ollama (local).
Uses only stdlib (urllib + json) — no pip installs required.
"""

import json, os, urllib.request, urllib.error, ssl, time

LLM_CONFIG_FILE = ".media_llm_config.json"

# Environment variables that stand in for the saved config. docker-compose.yml
# has always passed these through, but nothing read them, so in a container
# the key had to be retyped at every prompt.
ENV_KEYS = {
    'openai_key': 'OPENAI_API_KEY',
    'gemini_key': 'GEMINI_API_KEY',
    'ollama_url': 'OLLAMA_URL',
    'ollama_model': 'OLLAMA_MODEL',
}

# Cloud models get retired, after which every request fails. Both can be
# overridden from the environment so that does not need a code change.
def gemini_model():
    return (os.environ.get('GEMINI_MODEL') or '').strip() or "gemini-3.6-flash"


def openai_model():
    return (os.environ.get('OPENAI_MODEL') or '').strip() or "gpt-6-luna"

# ─── Config Caching ──────────────────────────────────────────────────

def llm_config_path():
    """Where the LLM config lives, independent of the current directory.

    Same reasoning as the undo journal: cwd-relative meant a key saved from
    one directory was invisible when the app was launched from another (a
    desktop shortcut, the Windows launcher), so the prompt reappeared every
    run and looked like the feature was broken.
    """
    env = os.environ.get("MEDIAORG_LLM_CONFIG")
    if env:
        return os.path.abspath(os.path.expanduser(env))
    app = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                       LLM_CONFIG_FILE)
    if not os.path.exists(app):
        legacy = os.path.abspath(LLM_CONFIG_FILE)
        if os.path.exists(legacy) and legacy != app:
            return legacy
    return app


def env_value(key):
    """The environment's value for a config key, or None."""
    name = ENV_KEYS.get(key)
    value = (os.environ.get(name) or '').strip() if name else ''
    return value or None


def load_llm_config():
    config = {}
    path = llm_config_path()
    if os.path.exists(path):
        try:
            with open(path, 'r', encoding='utf-8') as f:
                loaded = json.load(f)
            if isinstance(loaded, dict):
                config = loaded
        except Exception as e:
            print(f"   [!] Could not load LLM config: {e}")
    # The environment wins over the saved file: in Docker it is the only way
    # to supply a key, and it lets one be rotated without editing the file.
    # Blank values are ignored so an unset variable cannot wipe a saved key.
    for key in ENV_KEYS:
        value = env_value(key)
        if value:
            config[key] = value
    return config

def strip_env_values(config):
    """Drop entries the environment is currently supplying.

    load_llm_config() overlays every non-empty environment value into the dict
    it returns, so any caller that saves that dict back would copy those values
    into the file. With OPENAI_API_KEY set, configuring Ollama — or typing a
    Gemini key — wrote the OpenAI key to plaintext, which is the opposite of
    the guarantee this module makes.

    Only an exact match is dropped: a value the user chose interactively is
    theirs to keep even when the environment also sets that variable.
    """
    return {k: v for k, v in config.items()
            if not (k in ENV_KEYS and env_value(k) == v)}


def save_llm_config(config):
    # This file holds cloud API keys. Create it 0600 rather than writing it at
    # the default umask and chmod-ing after: that leaves a window where the key
    # is world-readable, and the chmod could race a change of directory. The
    # mode argument is ignored on Windows, where the file inherits directory ACLs.
    #
    # Filtering happens here rather than at the call sites so the guarantee
    # cannot be lost by a future caller that forgets about it.
    try:
        path = llm_config_path()
        fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
        with os.fdopen(fd, 'w', encoding='utf-8') as f:
            json.dump(strip_env_values(config), f, indent=2)
    except Exception as e:
        print(f"   [!] Could not save LLM config: {e}")


# ─── Shared Prompt ────────────────────────────────────────────────────

def build_prompt(filenames):
    """Build a prompt that asks the LLM to clean media filenames."""
    names_list = "\n".join(f"{i+1}. {name}" for i, name in enumerate(filenames))
    return f"""Clean these media filenames. For each one, extract the movie/show title, year, and quality.

IMPORTANT: Return ONLY a JSON array. Do NOT write code. Do NOT explain anything.

Example input: "The.Matrix.1999.1080p.BluRay.x264-GROUP"
Example output: [{{"original": "The.Matrix.1999.1080p.BluRay.x264-GROUP", "title": "The Matrix", "year": "1999", "quality": "1080p"}}]

Rules:
- "original" must be the EXACT input filename unchanged
- "title" is the clean movie/show name in Title Case, no dots/underscores, no codec/source/group junk
- "year" is the 4-digit year if found, otherwise ""
- "quality" is the resolution (1080p, 720p, 4K, 2160p) if found, otherwise ""
- Do NOT include file extensions (.mkv, .mp4) in the title

Filenames to clean:
{names_list}

Return ONLY the JSON array, nothing else:"""


# ─── API Callers ──────────────────────────────────────────────────────

def _make_request(url, data, headers, timeout=60, retries=3):
    """Make an HTTP POST request and return the response body as string with retries."""
    body = json.dumps(data).encode('utf-8')
    
    # Create SSL context that works on Windows/macOS
    ctx = ssl.create_default_context()
    
    last_err = None
    for attempt in range(retries):
        try:
            req = urllib.request.Request(url, data=body, headers=headers, method='POST')
            with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
                return json.loads(resp.read().decode('utf-8'))
        except urllib.error.HTTPError as e:
            error_body = e.read().decode('utf-8') if e.fp else ''
            # If 429 (Too Many Requests), wait and retry
            if e.code == 429:
                wait = (attempt + 1) * 5
                time.sleep(wait)
                continue
            raise Exception(f"HTTP {e.code}: {error_body[:200]}")
        except Exception as e:
            last_err = e
            time.sleep(2)
            continue
            
    raise last_err or Exception("Request failed after retries")


def call_gemini(filenames, api_key, model=None):
    """Call Google Gemini API."""
    url = ("https://generativelanguage.googleapis.com/v1beta/models/"
           f"{model or gemini_model()}:generateContent")
    # No temperature or token limit: Gemini 3 advises against the first, and
    # its thinking counts towards the second, which could cut the answer off.
    data = {
        "contents": [{"parts": [{"text": build_prompt(filenames)}]}],
        "generationConfig": {"responseMimeType": "application/json"},
    }
    # In a header rather than the URL, where it could end up in a proxy log.
    headers = {"Content-Type": "application/json", "x-goog-api-key": api_key}

    resp = _make_request(url, data, headers, timeout=120)
    try:
        text = resp['candidates'][0]['content']['parts'][0]['text']
        return _parse_llm_response(text, filenames)
    except (KeyError, IndexError) as e:
        raise Exception(f"Gemini API format error: {e}")


def call_openai(filenames, api_key, model=None):
    """Call OpenAI API."""
    url = "https://api.openai.com/v1/chat/completions"
    data = {
        "model": model or openai_model(),
        "messages": [
            {"role": "system", "content": "You are a media filename parser. Return only valid JSON: an object with one key, \"results\", holding the array."},
            {"role": "user", "content": build_prompt(filenames)}
        ],
        "response_format": {"type": "json_object"}
    }
    headers = {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {api_key}"
    }
    
    resp = _make_request(url, data, headers, timeout=120)
    try:
        text = resp['choices'][0]['message']['content']
        return _parse_llm_response(text, filenames)
    except (KeyError, IndexError) as e:
        raise Exception(f"OpenAI API format error: {e}")


def list_ollama_models(base_url="http://localhost:11434"):
    """Query local or remote Ollama for installed models. Returns list of model names."""
    try:
        url = f"{base_url}/api/tags"
        req = urllib.request.Request(url, method='GET')
        with urllib.request.urlopen(req, timeout=5) as resp:
            data = json.loads(resp.read().decode('utf-8'))
            models = [m['name'] for m in data.get('models', [])]
            return models
    except Exception:
        return []

def call_ollama(filenames, model="llama3", base_url="http://localhost:11434"):
    """Call local or remote Ollama API using chat endpoint for better results."""
    url = f"{base_url}/api/chat"
    data = {
        "model": model,
        "messages": [
            {"role": "system", "content": "You are a JSON API. You receive media filenames and return a JSON array with clean titles. Never write code. Never explain. Return ONLY valid JSON."},
            {"role": "user", "content": build_prompt(filenames)}
        ],
        "stream": False,
        "format": "json", # Forces JSON output
        "options": {"temperature": 0.1}
    }
    headers = {"Content-Type": "application/json"}
    
    try:
        resp = _make_request(url, data, headers, timeout=300)
        text = resp.get('message', {}).get('content', '')
        return _parse_llm_response(text, filenames)
    except Exception as e:
        raise Exception(f"Ollama API error: {e}")


# ─── Response Parsing ─────────────────────────────────────────────────

def _parse_llm_response(text, original_filenames):
    """Parse the LLM's JSON response into a dict of {original: {title, year, quality}}."""
    if not text or not text.strip():
        return {}
    
    raw_text = text.strip()
    
    # Strip markdown code fences if present
    if raw_text.startswith('```'):
        lines = raw_text.split('\n')
        # Skip the ```json or ``` line
        raw_text = '\n'.join(lines[1:])
        if raw_text.rstrip().endswith('```'):
            raw_text = raw_text.rstrip()[:-3] # type: ignore
        raw_text = raw_text.strip()
    
    # Try direct JSON parse first
    results = None
    try:
        results = json.loads(raw_text)
    except json.JSONDecodeError:
        pass
    
    # If the LLM returned a wrapped object like {"results": [...]}, unwrap it
    if isinstance(results, dict) and len(results) == 1:
        key = next(iter(results))
        if isinstance(results[key], list):
            results = results[key]
    
    # Try to extract JSON array from text if direct parse failed
    if results is None:
        start = raw_text.find('[')
        end = raw_text.rfind(']')
        if start != -1 and end != -1 and end > start:
            json_candidate = raw_text[start:end+1] # type: ignore
            try:
                results = json.loads(json_candidate)
            except json.JSONDecodeError:
                # Try fixing common local model issues
                import re as _re
                fixed = json_candidate.replace("'", '"')
                fixed = _re.sub(r',\s*]', ']', fixed)
                fixed = _re.sub(r',\s*}', '}', fixed)
                try:
                    results = json.loads(fixed)
                except Exception:
                    pass
    
    if results is None:
        return {}
    
    # If it's a single dict instead of a list, wrap it
    if isinstance(results, dict):
        results = [results]
    
    if not isinstance(results, list):
        return {}
    
    # Build lookup dict - be flexible with field names
    cleaned = {}
    for item in results:
        if not isinstance(item, dict):
            continue
            
        # Try multiple possible field names the LLM might use
        original = item.get('original') or item.get('filename') or item.get('input') or item.get('name')
        title = item.get('title') or item.get('clean_title') or item.get('cleaned')
        year = item.get('year') or item.get('release_year')
        quality = item.get('quality') or item.get('resolution')
        
        if original and title:
            cleaned[str(original)] = {
                'title': str(title).strip(),
                'year': str(year).strip() if year else '',
                'quality': str(quality).strip() if quality else ''
            }
    
    return cleaned


# ─── Main Entry Point ─────────────────────────────────────────────────

def clean_titles_with_llm(filenames, provider, api_key=None, model=None, ollama_url=None, pbar=None):
    """
    Clean a list of filenames using the specified LLM provider.
    Returns dict: {original_filename: {title, year, quality}}
    """
    if not filenames:
        return {}
    
    # Process in batches — smaller for local models to avoid context overflow/timeout
    batch_size = 15 if provider == 'ollama' else 40
    all_results = {}
    
    for i in range(0, len(filenames), batch_size):
        batch = filenames[i:i+batch_size] # type: ignore
        
        try:
            if provider == 'gemini':
                results = call_gemini(batch, api_key, model)
            elif provider == 'openai':
                results = call_openai(batch, api_key, model)
            elif provider == 'ollama':
                results = call_ollama(batch, model or "llama3", base_url=ollama_url or "http://localhost:11434")
            else:
                raise Exception(f"Unknown provider: {provider}")
            
            all_results.update(results)
            
            if pbar:
                pbar.update(len(batch))
        except Exception as e:
            if pbar:
                pbar.write(f"   [!] LLM error on batch: {e}")
            else:
                print(f"   [!] LLM error on batch: {e}")
                
    return all_results
