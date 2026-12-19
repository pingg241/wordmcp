import glob, json, os, sys, time

# 盯 pi 的会话：新出现的工具调用、工具结果（报错标出）、模型文字逐条打印；pi.log 里出现 exit= 时结束。
# 用法：python watch.py <artifacts/pi/名字 目录>
run_dir = sys.argv[1]
log = os.path.join(run_dir, 'pi.log')
sessions = os.path.join(os.path.expanduser('~'), '.pi', 'agent', 'sessions')
sys.stdout.reconfigure(encoding='utf-8', line_buffering=True)
while not os.path.exists(os.path.join(run_dir, 'started')):
    time.sleep(0.5)
started = float(open(os.path.join(run_dir, 'started')).read().strip()) - 2
path, offset, last_event, calls = None, 0, time.time(), 0


def show(e):
    global calls
    m = e.get('message') or {}
    role = m.get('role')
    content = m.get('content') if isinstance(m.get('content'), list) else []
    if role == 'assistant':
        for c in content:
            if c.get('type') == 'toolCall':
                calls += 1
                args = json.dumps(c.get('arguments'), ensure_ascii=False)
                print(f"#{calls} CALL {c.get('name', '').replace('mcp__wordmcp__', '')} {args[:260]}")
            elif c.get('type') == 'text' and c.get('text', '').strip():
                print('SAY ' + c['text'].strip().replace('\n', ' | ')[:500])
        if m.get('stopReason') in ('error', 'aborted'):
            print(f"MODEL {m.get('stopReason')}: {str(m.get('errorMessage', ''))[:300]}")
    elif role == 'toolResult':
        if m.get('isError'):
            text = ' '.join(c.get('text', '') for c in content if c.get('type') == 'text').replace('\n', ' | ')
            print(f"  -> ERROR {m.get('toolName', '').replace('mcp__wordmcp__', '')}: {text[:300]}")


while True:
    if path is None:
        # 只认这次运行之后新建的会话（Windows 上 ctime 是创建时间），不会误盯用户自己开着的 pi 会话
        files = [f for f in glob.glob(os.path.join(sessions, '*', '*.jsonl')) if os.path.getctime(f) >= started]
        if files:
            path = min(files, key=os.path.getctime)
            print('session: ' + path)
    if path:
        with open(path, encoding='utf-8') as f:
            f.seek(offset)
            while True:
                line = f.readline()
                if not line or not line.endswith('\n'):
                    break
                offset = f.tell()
                last_event = time.time()
                try:
                    show(json.loads(line))
                except Exception as ex:
                    print(f'(unparsed line: {ex})')
    if os.path.exists(log):
        tail = open(log, encoding='utf-8', errors='replace').read()
        if 'exit=' in tail:
            print(f'PI EXITED ({calls} tool calls): ' + tail.strip().splitlines()[-1])
            break
    if time.time() - last_event > 180:
        print('NO PROGRESS for 3 minutes')
        last_event = time.time()
    time.sleep(1)
