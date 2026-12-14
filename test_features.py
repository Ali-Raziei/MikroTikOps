"""Offline regression tests. No connection to production devices is made."""
import os,runpy,tempfile,unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
os.environ['APPDATA']=tempfile.mkdtemp(prefix='networkops-tests-')
m=runpy.run_path(str(Path(__file__).with_name('NetworkOPS-4.1.51.py')),run_name='test')
class Var:
    def __init__(self,value):self.value=value
    def get(self):return self.value
class Tests(unittest.TestCase):
    def test_ip_colors_accept_only_real_addresses(self):
        text='up 192.0.2.1 999.2.3.4 2001:db8::1 10.0.0.0/24 down'
        self.assertEqual([text[a:b] for a,b in m['terminal_ip_spans'](text)],['192.0.2.1','2001:db8::1','10.0.0.0/24'])
    def test_cisco_connection_routes(self):
        calls=[]
        frame=SimpleNamespace(device_vendor=Var('Cisco'),external_client=Var(True),
            open_putty=lambda manual=False:calls.append(('putty',manual)),
            connect_cisco_terminal=lambda no,host:calls.append(('internal',host)))
        m['WinBoxFrame'].connect_selected(frame)
        m['WinBoxFrame'].connect_selected(frame,manual_host='192.0.2.1')
        frame.external_client.value=False
        m['WinBoxFrame'].connect_selected(frame,manual_host='192.0.2.2')
        self.assertEqual(calls,[('putty',False),('putty',True),('internal','192.0.2.2')])
    def test_rdp_external_preserves_selected_profile(self):
        calls=[]
        frame=SimpleNamespace(external_client=Var(True),open_windows_rdp=lambda row,name:calls.append((row,name)))
        row={'ip':'192.0.2.10'}
        m['RDPManagement'].launch(frame,row,'special')
        self.assertEqual(calls,[(row,'special')])
    def test_tab_credential_independence(self):
        app=SimpleNamespace(credential_variable=Var('global'))
        a=SimpleNamespace(application=app,stage_credential=Var('router'))
        b=SimpleNamespace(application=app,stage_credential=Var('Use global credential'))
        self.assertEqual(m['stage_profile_name'](a),'router')
        self.assertEqual(m['stage_profile_name'](b),'global')
        app.credential_variable.value='new global'
        self.assertEqual(m['stage_profile_name'](a),'router')
        self.assertEqual(m['stage_profile_name'](b),'new global')
        a.stage_credential.value='deleted profile'
        self.assertEqual(m['stage_profile_name'](a),'deleted profile') # no silent fallback
    def test_manual_argv_and_validation(self):
        fn=m['diagnostic_commands']
        cmds=fn('server.example.com','443',['Ping','Traceroute','NSLookup','Nmap'],True)
        self.assertEqual(cmds[0][1],['ping','-n','4','server.example.com'])
        self.assertEqual(cmds[3][1][-1],'server.example.com')
        for host in ['-sV','host & whoami','https://example.com','192.0.2.0/24','host;shutdown','']:
            with self.assertRaises(ValueError):fn(host,443,['Ping'],True)
        with self.assertRaises(ValueError):fn('localhost',65536,['Nmap'],True)
        with self.assertRaises(ValueError):fn('localhost',443,[],True)
    def test_rdp_sample_real_importer(self):
        with tempfile.TemporaryDirectory() as root:
            p=Path(root)/'sample.xlsx';m['sample_workbook']('RDP Management',p)
            inv=m['RDPInventory'](Path(root)/'inventory')
            result=inv.import_excel(p,'Example');self.assertIn('Imported: 1',result)
            result=inv.import_excel(p,'Example');self.assertIn('Duplicates: 1',result)
            result=inv.import_excel(p,'Blank');self.assertIn('Imported: 0',result)
    def test_samples_and_destinations(self):
        from openpyxl import load_workbook
        with tempfile.TemporaryDirectory() as root:
            for kind in ['Command Runner','Devices','BackUp','OS','Network Test','Network Discovery','RDP Management']:
                p=Path(root)/(kind+'.xlsx');m['sample_workbook'](kind,p)
                wb=load_workbook(p);self.assertEqual(wb.sheetnames,['Example','Blank','Instructions'])
                rows=list(wb['Example'].values);self.assertTrue(rows[1]);wb.close()
                if kind=='Network Test':
                    for row in rows[1:]:
                        item={k.lower():v for k,v in zip(rows[0],row) if v is not None}
                        self.assertTrue(m['device_targets'](item))
    def test_help_names_and_new_features(self):
        help=m['_ND_HELP'];self.assertIn('Command Runner',help);self.assertIn('Network Test',help)
        self.assertNotIn('Store Test',help)
        for term in ['Templates','Manual Test','Ctrl + mouse wheel','credential','pin']:
            self.assertIn(term,'\n'.join(help.values()))
    def test_rdp_close_is_idempotent(self):
        fake=SimpleNamespace(desktops={})
        m['RDPManagement'].close_desktop(fake,'already closed')
    def test_export_all_preserves_categories_and_commands(self):
        import zipfile,json
        items={'فارسی/a':{'vendor':'Cisco','commands':'show run\n! سلام'},'a?':{'vendor':'MikroTik','category':'Branch','commands':'/system identity print'},'a*':{'vendor':'Cisco','commands':'show clock'}}
        with tempfile.TemporaryDirectory() as root:
            path=Path(root)/'all.zip';m['export_template_archive'](items,path)
            with zipfile.ZipFile(path) as z:
                self.assertEqual(json.loads(z.read('templates.json')),items)
                names=[n for n in z.namelist() if n.endswith('.txt')]
                self.assertEqual(len(names),3);self.assertEqual(len(set(names)),3)
                self.assertTrue(any(n.startswith('Branch/') for n in names))
                self.assertEqual([z.read(n).decode('utf-8') for n in names],[v['commands'] for v in items.values()])
    def test_rdp_partial_filters(self):
        with tempfile.TemporaryDirectory() as root:
            inv=m['RDPInventory'](root)
            with inv.open() as c:
                inv.put(c,{'name':'StoreServer','ip':'192.0.2.1','company':'Ofogh Kourosh','region':'North Tehran'})
                inv.put(c,{'name':'Other','ip':'192.0.2.2','company':'Family','region':'South'})
            self.assertEqual(inv.page('','koU','teH',0)[0],1)
            self.assertEqual(inv.page('server','of','',0)[0],1)
            self.assertEqual(inv.page('','%','',0)[0],0)
            self.assertEqual(inv.page('','','',0)[0],2)
    def test_router_connection_messages(self):
        parse=m['router_connection_state']
        for value in ['Connected','Connected to 192.0.2.1.','\x1b[32mConnected\x1b[0m','Trying 192.0.2.1...\r\nConnected\r\nConnection closed by remote host']:
            self.assertIs(parse(value,'telnet'),True)
        for value in ['Connection refused','failure: not allowed','expected end of command (line 1 column 10)']:
            self.assertIs(parse(value,'telnet'),False)
        for value in ['Trying 192.0.2.1...','Not connected','Disconnected','/system telnet "connected.example" 23']:
            self.assertIsNone(parse(value,'telnet'))
        self.assertIsNone(parse('Connected','ssh'))
        self.assertIs(parse('Connected\nSSH-2.0-OpenSSH_9','ssh'),True)
    def test_router_shell_and_chunked_response(self):
        import threading
        class Channel:
            closed=False
            def __init__(self):self.parts=[b'[admin@router] >'];self.command=''
            def recv_ready(self):return bool(self.parts)
            def recv(self,n):return self.parts.pop(0)
            def sendall(self,value):self.command=value;self.parts=[b'Connec',b'ted\r\n']
            def close(self):self.closed=True
        channel=Channel();client=SimpleNamespace(invoke_shell=lambda **kw:channel)
        ok,raw=m['tcp_from_router'](client,'192.0.2.1',443,'telnet',threading.Event(),timeout=1)
        self.assertTrue(ok);self.assertTrue(channel.closed);self.assertIn('443',channel.command)
    def test_multiple_destinations_report_independently(self):
        import threading
        fn=m['extended_store_test'];reports=[];calls=[]
        def probe(client,host,port,protocol,cancel,timeout):
            calls.append((host,port,timeout));return port!=2,'Connected' if port!=2 else 'Connection refused'
        client=SimpleNamespace(close=lambda:None)
        with patch.dict(fn.__globals__,open_ssh=lambda *a:client,tcp_from_router=probe):
            r=fn('192.0.2.254',{'protocol':'telnet','targets':[{'host':'192.0.2.1','port':i} for i in [1,2,3]],'timeout':7},{'username':'ICT'},threading.Event(),'Router',reports.append)
        self.assertEqual([x['success'] for x in reports],[True,False,True]);self.assertFalse(r['success'])
        self.assertEqual([c[2] for c in calls],[7,7,7])
    def test_plain_console_chunked_prompt(self):
        import threading
        class Channel:
            closed=False
            def __init__(self):self.parts=[b'MikroTik RouterOS 6.49.17\r\n',b'[ICT@FMR - KERMANSHAH',b'] > '];self.sent=[]
            def recv_ready(self):return bool(self.parts)
            def recv(self,n):return self.parts.pop(0)
            def sendall(self,value):self.sent.append(value);self.parts=[b'Connected\r\n']
            def close(self):self.closed=True
        channel=Channel()
        ok,raw=m['tcp_from_router'](SimpleNamespace(invoke_shell=lambda **kw:channel),'192.0.2.1',8580,'telnet',threading.Event(),1)
        self.assertTrue(ok);self.assertEqual(len(channel.sent),1)
        self.assertTrue(channel.sent[0].startswith('/system telnet '))
    def test_test_credentials_are_cloned(self):
        original={'username':'ICT','password':'secret','ssh_port':2222}
        actual=m['network_test_credential'](original)
        self.assertEqual(actual['username'],'ICT+ct200w50h');self.assertEqual(original['username'],'ICT')
        self.assertEqual(actual['ssh_port'],2222)
    def test_eight_bit_control_codes(self):
        raw=b'\x9b36m[ICT@FMR - KERMANSHAH] >\x9b0m'.decode('utf-8','surrogateescape')
        self.assertEqual(m['router_terminal_text'](raw),'[ICT@FMR - KERMANSHAH] >')
    def test_missing_prompt_never_sends_telnet(self):
        import threading
        sent=[]
        channel=SimpleNamespace(closed=True,recv_ready=lambda:False,sendall=sent.append,close=lambda:None)
        with self.assertRaises(m['RouterShellNotReady']):
            m['tcp_from_router'](SimpleNamespace(invoke_shell=lambda **kw:channel),'192.0.2.1',23,'telnet',threading.Event(),1)
        self.assertEqual(sent,[])
    def test_shell_errors_are_not_destination_failures(self):
        import threading
        fn=m['extended_store_test'];reports=[]
        def fail(*a,**kw):raise m['RouterShellNotReady']('Router shell prompt not ready')
        with patch.dict(fn.__globals__,open_ssh=lambda *a:SimpleNamespace(close=lambda:None),tcp_from_router=fail):
            r=fn('192.0.2.254',{'protocol':'telnet','targets':[{'host':'192.0.2.1','port':80}]},{'username':'ICT'},threading.Event(),'Router',reports.append)
        self.assertEqual(r['status'],'ERROR');self.assertEqual(reports[0]['status'],'ERROR')
        self.assertIn('not tested',reports[0]['message'])
    def test_all_router_protocol_routes_and_short_logs(self):
        import threading
        fn=m['extended_store_test']
        outputs={'ping':'sent=2 received=2 packet-loss=0%', 'dns':'192.0.2.10', 'http':'OPS_FETCH_STATUS=finished\nOK','https':'OPS_FETCH_STATUS=finished\nOK'}
        for protocol in ['ping','dns','http','https','telnet','tcp','ssh']:
            reports=[];connection=[]
            def execute(*args,**kwargs):return outputs.get(protocol,'')
            with patch.dict(fn.__globals__,open_ssh=lambda *a:SimpleNamespace(close=lambda:None),execute=execute,tcp_from_router=lambda *a,**kw:(True,'Connected\nSSH-2.0-test\n'+'banner\n'*500)):
                r=fn('192.0.2.254',{'protocol':protocol,'ip':'example.com','port':443},{'username':'ICT'},threading.Event(),'Router',reports.append,lambda *a:connection.append(a))
            self.assertTrue(r['success'],protocol);self.assertEqual(connection,[(True,'SSH connected')])
            self.assertEqual(len(reports),1);self.assertNotIn('\n',reports[0]['message']);self.assertLess(len(reports[0]['message']),120)
    def test_ssh_failure_reports_every_untested_target(self):
        import threading
        fn=m['extended_store_test'];reports=[];connections=[]
        def fail(*a):raise OSError('network down\nraw detail')
        with patch.dict(fn.__globals__,open_ssh=fail):
            r=fn('192.0.2.254',{'protocol':'telnet','targets':[{'host':'192.0.2.1','port':p} for p in (1,2,3)]},{'username':'ICT'},threading.Event(),'Router',reports.append,lambda *a:connections.append(a))
        self.assertEqual(connections,[(False,'SSH connection failed')]);self.assertEqual(len(reports),3)
        self.assertTrue(all(d['status']=='ERROR' for d in reports));self.assertIn('raw detail',r['output'])
    def test_bulk_connection_logs_and_categories(self):
        import queue
        q=queue.Queue();lines=[]
        q.put(('run_start',))
        for source in ['192.0.2.1','192.0.2.2']:
            for category in ['POS','Wallet']:
                q.put(('connection',source,category,'sample',True,'SSH connected'))
                q.put(('destination',source,category,'sample',dict(ip='203.0.113.1',port=443,success=True,message='SUCCESS',status='PASS')))
        frame=SimpleNamespace(message_queue=q,append_log=lambda text,color=None:lines.append(text),after=lambda *a:None,process_messages=lambda:None)
        m['StoreTestFrame'].process_messages(frame)
        self.assertEqual(sum('SSH connected' in s for s in lines),2)
        for source in ['192.0.2.1','192.0.2.2']:
            for category in ['POS','Wallet']:self.assertTrue(any(f'[{source}] {category} | sample |' in s for s in lines))
        q.put(('run_start',));q.put(('connection','192.0.2.1','POS','sample',True,'SSH connected'))
        m['StoreTestFrame'].process_messages(frame)
        self.assertEqual(sum('SSH connected' in s for s in lines),3)
    def test_template_placeholders(self):
        fn=m['next_template_placeholder'];value='Test "<HOST>" -Port <PORT>'
        first=fn(value);second=fn(value,first[1])
        self.assertEqual(value[slice(*first)],'<HOST>');self.assertEqual(value[slice(*second)],'<PORT>')
        self.assertIsNone(fn('ping 192.0.2.1'))
    def test_real_local_tcp_and_ssh_banner(self):
        import socket,threading
        for protocol,banner,expected in [('tcp',b'',True),('telnet',b'',True),('ssh',b'SSH-2.0-test\r\n',True),('ssh',b'HTTP/1.1 200 OK\r\n',False)]:
            with socket.socket() as server:
                server.bind(('127.0.0.1',0));server.listen(1)
                def serve():
                    conn,_=server.accept()
                    with conn:
                        if banner:conn.sendall(banner)
                t=threading.Thread(target=serve);t.start()
                ok,_=m['local_service_probe'](protocol,{'host':'127.0.0.1','port':server.getsockname()[1]},{'timeout':2},threading.Event())
                t.join(3);self.assertEqual(ok,expected)
    def test_real_local_http_content(self):
        import threading
        from http.server import BaseHTTPRequestHandler,HTTPServer
        class Handler(BaseHTTPRequestHandler):
            def do_GET(self):self.send_response(200);self.end_headers();self.wfile.write(b'expected content')
            def log_message(self,*a):pass
        server=HTTPServer(('127.0.0.1',0),Handler);t=threading.Thread(target=server.serve_forever,daemon=True);t.start()
        try:
            for expected,ok in [('expected',True),('missing',False)]:
                result,_=m['local_service_probe']('http',{'host':f'http://127.0.0.1:{server.server_port}','port':server.server_port},{'timeout':2,'expected_text':expected},threading.Event())
                self.assertEqual(result,ok)
        finally:server.shutdown();server.server_close();t.join()

if __name__=='__main__':unittest.main()
