"""Isolated Windows pseudoconsole worker. No Tk or application globals in worker."""
import os, threading, queue, multiprocessing, time

def shell_worker(pipe, shell, columns, rows, cwd=None):
    proc=None
    send_lock=threading.Lock()
    def emit(kind,value):
        with send_lock:pipe.send((kind,value))
    try:
        if os.name!='nt':raise RuntimeError('Local Terminal requires Windows 10/11 or Windows Server with ConPTY support.')
        cwd=validate_start_directory(cwd,shell)
        from winpty import PtyProcess
        root=os.environ.get('SystemRoot',r'C:\Windows')
        argv=[os.path.join(root,'System32','cmd.exe'),'/Q'] if shell=='CMD' else [os.path.join(root,'System32','WindowsPowerShell','v1.0','powershell.exe'),'-NoLogo','-NoProfile']
        proc=PtyProcess.spawn(argv,cwd=cwd,dimensions=(rows,columns))
        emit('connected','Administrator' if is_admin() else 'Standard user')
        def read_output():
            try:
                while True:
                    data=proc.read(8192)
                    if data:emit('data',data.encode('utf-8'))
            except (EOFError,OSError):pass
            except Exception as exc:
                try:emit('error',str(exc))
                except Exception:pass
        threading.Thread(target=read_output,daemon=True).start()
        while proc.isalive():
            if pipe.poll(.1):
                kind,value=pipe.recv()
                if kind=='stop':break
                if kind=='input':proc.write(value)
                elif kind=='resize':proc.setwinsize(value[1],value[0])
    except (EOFError,BrokenPipeError):pass
    except Exception as exc:
        try:emit('error',str(exc))
        except Exception:pass
    finally:
        if proc:
            try:
                # Terminate descendants too, including tools running inside the shell.
                import psutil
                parent=psutil.Process(proc.pid)
                children=parent.children(recursive=True)
                for child in reversed(children):
                    try:child.kill()
                    except psutil.Error:pass
                proc.terminate(force=True)
                proc.close(force=True)
            except Exception:pass
        try:emit('closed','');pipe.close()
        except Exception:pass

class LocalShellTransport:
    def __init__(self,shell,columns,rows,cwd=None):
        self.shell=shell;self.columns=columns;self.rows=rows;self.cwd=cwd
        self.events=queue.Queue(maxsize=256);self.inputs=queue.Queue(maxsize=256)
        self.stop=threading.Event();self.process=None
        self.thread=threading.Thread(target=self.run,daemon=True)
    def start(self):self.thread.start()
    def send(self,value):
        if self.stop.is_set():return False
        try:self.inputs.put_nowait(('input',value));return True
        except queue.Full:return False
    def resize(self,columns,rows):
        try:self.inputs.put_nowait(('resize',(columns,rows)))
        except queue.Full:pass
    def emit(self,event):
        while not self.stop.is_set():
            try:self.events.put(event,timeout=.1);return
            except queue.Full:pass
    def run(self):
        context=multiprocessing.get_context('spawn');parent,child=context.Pipe()
        try:
            self.process=context.Process(target=shell_worker,args=(child,self.shell,self.columns,self.rows,self.cwd),daemon=True)
            self.process.start();child.close()
            while not self.stop.is_set():
                for _ in range(32):
                    try:parent.send(self.inputs.get_nowait())
                    except queue.Empty:break
                if parent.poll(.03):
                    event=parent.recv();self.emit(event)
                    if event[0]=='closed':break
                elif not self.process.is_alive():break
        except (EOFError,BrokenPipeError):pass
        except Exception as exc:self.emit(('error',str(exc)))
        finally:
            try:parent.send(('stop',None))
            except Exception:pass
            if self.process:
                self.process.join(3)
                if self.process.is_alive():self.process.terminate();self.process.join(1)
            parent.close();child.close()
            self.emit(('closed',''))

def validate_start_directory(value,shell):
    value=str(value or '').strip().strip('"')
    value=os.path.expandvars(os.path.expanduser(value or '~'))
    if not os.path.isabs(value):raise ValueError('Choose an absolute folder path.')
    value=os.path.normpath(value)
    if shell=='CMD' and value.startswith('\\\\'):raise ValueError('CMD cannot use a UNC working folder. Choose a mapped drive or use PowerShell.')
    if not os.path.isdir(value):raise ValueError('Start folder does not exist or is not accessible: '+value)
    return value

class ShellPreferences:
    def __init__(self,path,defaults):
        import json
        from pathlib import Path
        self.path=Path(path);self.templates=dict(defaults);self.cwd=''
        if self.path.exists():
            value=json.loads(self.path.read_text(encoding='utf-8'))
            templates=value.get('templates');cwd=value.get('cwd','')
            if not isinstance(templates,dict) or not isinstance(cwd,str):raise ValueError('Invalid terminal preferences')
            for name,command in templates.items():self.validate_template(name,command)
            self.templates=dict(templates);self.cwd=cwd
    @staticmethod
    def validate_template(name,command):
        if not isinstance(name,str) or not name.strip() or len(name)>100:raise ValueError('Enter a template name (1–100 characters).')
        if not isinstance(command,str) or not command.strip() or len(command)>16384:raise ValueError('Enter a command (up to 16384 characters).')
        if any(ord(c)<32 for c in name+command):raise ValueError('Use a single-line command without control characters.')
    def save(self,templates=None,cwd=None):
        import json,tempfile
        data={'templates':dict(self.templates if templates is None else templates),'cwd':self.cwd if cwd is None else cwd}
        for name,command in data['templates'].items():self.validate_template(name,command)
        self.path.parent.mkdir(parents=True,exist_ok=True)
        fd,temp=tempfile.mkstemp(prefix=self.path.name+'.',dir=self.path.parent)
        try:
            with os.fdopen(fd,'w',encoding='utf-8') as f:json.dump(data,f,ensure_ascii=False,indent=2);f.flush();os.fsync(f.fileno())
            os.replace(temp,self.path)
        finally:
            if os.path.exists(temp):os.unlink(temp)
        self.templates=data['templates'];self.cwd=data['cwd']
    def put(self,name,command,old=None):
        self.validate_template(name,command);name=name.strip()
        if name in self.templates and name!=old:raise ValueError('A template with that name already exists.')
        items=dict(self.templates)
        if old is not None:
            if old not in items:raise ValueError('Template no longer exists.')
            del items[old]
        items[name]=command;self.save(templates=items)
    def delete(self,name):
        items=dict(self.templates);del items[name];self.save(templates=items)

class SocketChannel:
    """Length-prefixed JSON only; never deserialize pickle from the elevated channel."""
    def __init__(self,sock):self.sock=sock;self.lock=threading.Lock()
    def send(self,value):
        import json,struct,base64
        kind,data=value
        if isinstance(data,bytes):data={'bytes':base64.b64encode(data).decode('ascii')}
        raw=json.dumps([kind,data]).encode('utf-8')
        if len(raw)>1048576:raise ValueError('Terminal message too large')
        with self.lock:self.sock.sendall(struct.pack('!I',len(raw))+raw)
    def exact(self,n):
        value=b''
        while len(value)<n:
            part=self.sock.recv(n-len(value))
            if not part:raise EOFError('Terminal helper disconnected')
            value+=part
        return value
    def recv(self):
        import struct,json,base64
        size=struct.unpack('!I',self.exact(4))[0]
        if size>1048576:raise ValueError('Terminal message too large')
        kind,value=json.loads(self.exact(size))
        if isinstance(value,dict) and set(value)=={'bytes'}:value=base64.b64decode(value['bytes'],validate=True)
        return kind,value
    def poll(self,timeout=0):
        import select
        return bool(select.select([self.sock],[],[],timeout)[0])
    def close(self):self.sock.close()

def is_admin():
    if os.name!='nt':return False
    import ctypes
    return bool(ctypes.windll.shell32.IsUserAnAdmin())

def elevated_helper(port,token):
    import socket,hmac,hashlib,secrets
    if os.name!='nt' or not is_admin():return 2
    channel=SocketChannel(socket.create_connection(('127.0.0.1',int(port)),timeout=15))
    try:
        nonce=secrets.token_hex(32)
        proof=hmac.new(token.encode(),('client:'+nonce).encode(),hashlib.sha256).hexdigest()
        channel.send(('hello',{'nonce':nonce,'proof':proof}))
        kind,proof=channel.recv()
        expected=hmac.new(token.encode(),('server:'+nonce).encode(),hashlib.sha256).hexdigest()
        if kind!='authenticated' or not isinstance(proof,str) or not hmac.compare_digest(proof,expected):raise ValueError('Terminal parent authentication failed')
        kind,settings=channel.recv()
        if kind!='start' or settings['shell'] not in ('CMD','PowerShell'):raise ValueError('Invalid helper startup')
        # Only the two fixed system shells can be launched; no executable path from IPC.
        cwd=validate_start_directory(settings['cwd'],settings['shell'])
        channel.sock.settimeout(None)
        shell_worker(channel,settings['shell'],int(settings['columns']),int(settings['rows']),cwd)
        return 0
    finally:channel.close()

class ElevatedShellTransport(LocalShellTransport):
    def __init__(self,shell,columns,rows,cwd,entrypoint):
        super().__init__(shell,columns,rows,cwd);self.entrypoint=entrypoint
    def run(self):
        import socket,secrets,hmac,hashlib,sys,subprocess,ctypes
        channel=None
        try:
            if os.name!='nt':raise RuntimeError('Administrator sessions require Windows.')
            with socket.socket() as listener:
                listener.bind(('127.0.0.1',0));listener.listen(2);listener.settimeout(.2)
                token=secrets.token_hex(32)
                args=['--ops-elevated-shell',str(listener.getsockname()[1]),token]
                if not getattr(sys,'frozen',False):args=[os.path.abspath(self.entrypoint)]+args
                launch=ctypes.windll.shell32.ShellExecuteW
                launch.argtypes=[ctypes.c_void_p,ctypes.c_wchar_p,ctypes.c_wchar_p,ctypes.c_wchar_p,ctypes.c_wchar_p,ctypes.c_int]
                launch.restype=ctypes.c_void_p
                result=launch(None,'runas',sys.executable,subprocess.list2cmdline(args),os.path.dirname(os.path.abspath(self.entrypoint)),0)
                if not result or result<=32:raise RuntimeError('Administrator launch cancelled or denied by Windows. No standard session was substituted.')
                deadline=time.monotonic()+120
                while not self.stop.is_set() and time.monotonic()<deadline:
                    try:sock,_=listener.accept()
                    except socket.timeout:continue
                    candidate=SocketChannel(sock);sock.settimeout(3)
                    try:
                        kind,value=candidate.recv()
                        if kind!='hello' or not isinstance(value,dict):raise ValueError('Invalid helper authentication')
                        nonce=value.get('nonce','');proof=value.get('proof','')
                        if not isinstance(nonce,str) or len(nonce)!=64 or not isinstance(proof,str):raise ValueError('Invalid helper authentication')
                        expected=hmac.new(token.encode(),('client:'+nonce).encode(),hashlib.sha256).hexdigest()
                        if not hmac.compare_digest(expected,proof):raise ValueError('Invalid helper authentication')
                        candidate.send(('authenticated',hmac.new(token.encode(),('server:'+nonce).encode(),hashlib.sha256).hexdigest()))
                        channel=candidate;break
                    except Exception:candidate.close()
                if self.stop.is_set():return
                if channel is None:raise TimeoutError('Administrator terminal did not start within 120 seconds.')
                channel.send(('start',dict(shell=self.shell,cwd=self.cwd,columns=self.columns,rows=self.rows)))
                channel.sock.settimeout(5)
            while not self.stop.is_set():
                for _ in range(32):
                    try:channel.send(self.inputs.get_nowait())
                    except queue.Empty:break
                if channel.poll(.03):
                    event=channel.recv();self.emit(event)
                    if event[0]=='closed':break
        except (EOFError,BrokenPipeError):pass
        except Exception as exc:self.emit(('error',str(exc)))
        finally:
            if channel:
                try:channel.send(('stop',None))
                except Exception:pass
                channel.close()
            self.emit(('closed',''))
