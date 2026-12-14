"""Local terminal tests; no UAC prompts and no production connections."""
import unittest,tempfile,os,socket,threading,sys,hmac,hashlib,time
from pathlib import Path
from unittest.mock import patch
from types import SimpleNamespace
import local_shell as s
class Tests(unittest.TestCase):
 def test_template_crud_and_reopen(self):
  with tempfile.TemporaryDirectory() as d:
   path=Path(d)/'settings.json';store=s.ShellPreferences(path,{'Ping':'ping <HOST>'})
   store.put('Custom','echo <TEXT>');store.put('Renamed','echo "<TEXT>"',old='Custom')
   store.save(cwd=d);store=s.ShellPreferences(path,{})
   self.assertEqual(store.cwd,d);self.assertEqual(store.templates['Renamed'],'echo "<TEXT>"')
   with self.assertRaises(ValueError):store.put('Ping','oops')
   store.delete('Ping');self.assertNotIn('Ping',s.ShellPreferences(path,{'Ping':'ping'}).templates)
   before=path.read_bytes()
   with patch.object(s.os,'replace',side_effect=OSError('disk error')):
    with self.assertRaises(OSError):store.put('No save','test')
   self.assertEqual(path.read_bytes(),before);self.assertNotIn('No save',store.templates)
 def test_corrupt_file_preserved(self):
  with tempfile.TemporaryDirectory() as d:
   p=Path(d)/'prefs.json';p.write_text('broken')
   with self.assertRaises(ValueError):s.ShellPreferences(p,{})
   self.assertEqual(p.read_text(),'broken')
 def test_nested_directory_and_invalid(self):
  with tempfile.TemporaryDirectory() as d:
   p=Path(d)/'Folder spaces'/'تست';p.mkdir(parents=True)
   self.assertEqual(s.validate_start_directory('"'+str(p)+'"','CMD'),str(p))
   with self.assertRaises(ValueError):s.validate_start_directory(str(p/'absent'),'PowerShell')
   with self.assertRaises(ValueError):s.validate_start_directory('relative','CMD')
   self.assertEqual(s.validate_start_directory('','CMD'),os.path.expanduser('~'))
 def test_single_line_validation(self):
  for name,cmd in [('', 'echo hello'),('x',''),('x','echo a\necho b'),('a\nb','echo a')]:
   with self.assertRaises(ValueError):s.ShellPreferences.validate_template(name,cmd)
 def test_socket_bytes_and_json(self):
  a,b=socket.socketpair();left=s.SocketChannel(a);right=s.SocketChannel(b)
  try:
   left.send(('data','سلام'.encode()));self.assertTrue(right.poll(.1));self.assertEqual(right.recv(),('data','سلام'.encode()))
   right.send(('resize',[120,40]));self.assertEqual(left.recv(),('resize',[120,40]))
  finally:left.close();right.close()
 def test_elevation_cancel_no_fallback(self):
  import ctypes
  def reject(*a):return 5
  with patch.object(s.os,'name','nt'),patch.object(ctypes,'windll',SimpleNamespace(shell32=SimpleNamespace(ShellExecuteW=reject)),create=True):
   t=s.ElevatedShellTransport('CMD',80,24,'/tmp','/app.py');t.start();t.thread.join(3)
  events=[]
  while not t.events.empty():events.append(t.events.get())
  self.assertFalse(t.thread.is_alive());self.assertIsNone(t.process)
  self.assertTrue(any(k=='error' and 'cancelled or denied' in v for k,v in events))
 def test_elevated_channel_handshake_and_settings(self):
  import ctypes
  received=[];worker_errors=[];workers=[]
  def launch(hwnd,verb,exe,arguments,cwd,show):
   import shlex
   args=shlex.split(arguments);port=int(args[-2]);token=args[-1]
   self.assertEqual(verb,'runas')
   def helper():
    ch=None
    try:
     ch=s.SocketChannel(socket.create_connection(('127.0.0.1',port),timeout=3));nonce='a'*64
     ch.send(('hello',{'nonce':nonce,'proof':hmac.new(token.encode(),('client:'+nonce).encode(),hashlib.sha256).hexdigest()}))
     kind,proof=ch.recv();self.assertEqual(kind,'authenticated')
     self.assertEqual(proof,hmac.new(token.encode(),('server:'+nonce).encode(),hashlib.sha256).hexdigest())
     received.append(ch.recv());ch.send(('connected','Administrator'));ch.send(('data',b'test'))
     received.append(ch.recv());ch.send(('closed',''))
    except Exception as exc:worker_errors.append(exc)
    finally:
     if ch:ch.close()
   w=threading.Thread(target=helper);w.start();workers.append(w);return 33
  with patch.object(s.os,'name','nt'),patch.object(ctypes,'windll',SimpleNamespace(shell32=SimpleNamespace(ShellExecuteW=launch)),create=True):
   t=s.ElevatedShellTransport('PowerShell',100,30,'/folder with spaces','/app.py');t.send('echo test\r');t.start();t.thread.join(5)
   for w in workers:w.join(3)
  self.assertFalse(t.thread.is_alive());self.assertEqual(worker_errors,[])
  self.assertEqual(received[0],('start',dict(shell='PowerShell',cwd='/folder with spaces',columns=100,rows=30)))
  self.assertEqual(received[1],('input','echo test\r'))
if __name__=='__main__':unittest.main()
