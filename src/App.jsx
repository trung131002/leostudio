import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  LayoutDashboard, CalendarDays, Users, Images, Camera, UserRound, Wallet,
  Receipt, ChartNoAxesCombined, Clock3, MessageSquare, Settings, LogOut,
  Search, Plus, Pencil, Trash2, Download, Upload, FileSpreadsheet,
  ChevronRight, Menu, X, Bell, ArrowUpRight, CircleDollarSign, ClipboardList,
  CheckCircle2, AlertCircle, Sparkles, RefreshCw, ShieldCheck
} from 'lucide-react';
import { auth } from "./firebase";
import { saveWebsiteData, subscribeWebsiteData } from "./firebaseData";
import {
  onAuthStateChanged, signInWithEmailAndPassword, signOut, setPersistence,
  browserLocalPersistence, browserSessionPersistence
} from "firebase/auth";

const STORAGE_KEY = 'leod_studio_excel_data_v1';
const ADMIN_UID = import.meta.env.VITE_FIREBASE_ADMIN_UID;
const ADMIN_KEY = 'leod_studio_admin_session';
const today = new Date().toISOString().slice(0,10);
const seed = {
  customers:[{id:1,name:'Nguyễn Minh Anh',phone:'0901234567',email:'minhanh@email.com',address:'Hà Nội',note:'Khách hàng thân thiết'},{id:2,name:'Trần Hoàng Long',phone:'0912345678',email:'long@email.com',address:'Hà Nội',note:''}],
  bookings:[{id:1,code:'LEO-0001',customer:'Nguyễn Minh Anh',phone:'0901234567',service:'Chụp chân dung',concept:' nàng thơ',date:today,time:'09:00',guests:2,staff:'Leo',total:2500000,deposit:1000000,status:'Đã xác nhận',payment:'Đã cọc',note:''},{id:2,code:'LEO-0002',customer:'Trần Hoàng Long',phone:'0912345678',service:'Ảnh couple',concept:'Film Romance',date:today,time:'14:00',guests:2,staff:'Minh',total:3200000,deposit:0,status:'Chờ xác nhận',payment:'Chưa thanh toán',note:''}],
  concepts:[{id:1,name:'Nàng thơ',slug:'nang-tho',description:'Trong trẻo, nhẹ nhàng và đầy cảm xúc',price:0,status:'Đang hoạt động',image:''},{id:2,name:'Film Romance',slug:'film-romance',description:'Màu film hoài niệm',price:0,status:'Đang hoạt động',image:''}],
  services:[{id:1,name:'Chụp chân dung',price:1800000,duration:'90 phút',description:'01 concept, makeup cơ bản',status:'Đang hoạt động'},{id:2,name:'Ảnh couple',price:2800000,duration:'120 phút',description:'02 người, 01 concept',status:'Đang hoạt động'}],
  staff:[{id:1,name:'Leo',phone:'0988888888',role:'Photographer',salary:8000000,status:'Đang làm'},{id:2,name:'Minh',phone:'0977777777',role:'Makeup Artist',salary:6500000,status:'Đang làm'}],
  payments:[{id:1,bookingCode:'LEO-0001',customer:'Nguyễn Minh Anh',date:today,amount:1000000,method:'Chuyển khoản',status:'Thành công'}],
  expenses:[{id:1,date:today,category:'Vận hành',description:'Mua phụ kiện chụp ảnh',amount:450000,note:''}],
  payroll:[{id:1,staff:'Leo',period:today.slice(0,7),shiftCount:1,guestCount:2,ratePerGuest:200000,amount:840000,note:'Lương ca + công khách'}],
  feedback:[{id:1,customer:'Nguyễn Minh Anh',bookingCode:'LEO-0001',rating:5,content:'Ảnh rất đẹp, ekip nhiệt tình',date:today}],
  timeoff:[], shifts:[{id:1,staff:'Leo',day:'Thứ 2',start:'09:00',end:'18:00',active:true}],
};
const modules = [
  {group:'TỔNG QUAN',items:[['dashboard','Tổng quan',LayoutDashboard]]},
  {group:'VẬN HÀNH',items:[['bookings','Lịch đặt chụp',CalendarDays],['customers','Khách hàng',Users],['concepts','Concept & album',Images],['services','Dịch vụ & bảng giá',Camera],['staff','Nhân viên',UserRound],['shifts','Ca làm việc',Clock3],['timeoff','Nghỉ phép',ClipboardList]]},
  {group:'TÀI CHÍNH',items:[['payments','Thanh toán',Wallet],['expenses','Chi phí',Receipt],['payroll','Bảng lương',CircleDollarSign],['reports','Báo cáo',ChartNoAxesCombined]]},
  {group:'CHĂM SÓC KHÁCH',items:[['feedback','Đánh giá',MessageSquare]]},
  {group:'HỆ THỐNG',items:[['excel','Dữ liệu Excel',FileSpreadsheet]]}
];
const titles={dashboard:'Tổng quan',bookings:'Quản lý lịch đặt chụp',customers:'Quản lý khách hàng',concepts:'Concept & album',services:'Dịch vụ & bảng giá',staff:'Quản lý nhân viên',shifts:'Ca làm việc',timeoff:'Quản lý nghỉ phép',payments:'Quản lý thanh toán',expenses:'Quản lý chi phí',payroll:'Quản lý tiền lương',reports:'Báo cáo kinh doanh',feedback:'Đánh giá khách hàng',excel:'Trung tâm dữ liệu Excel'};
const fields={
 customers:[['name','Tên khách hàng'],['phone','Số điện thoại'],['email','Email'],['address','Địa chỉ'],['note','Ghi chú']],
 bookings:[['customer','Khách hàng'],['phone','Số điện thoại'],['service','Dịch vụ'],['concept','Concept'],['date','Ngày chụp','date'],['time','Giờ chụp','time'],['guests','Số khách','number'],['staff','Nhân viên'],['total','Tổng tiền','number'],['deposit','Đã cọc','number'],['status','Trạng thái','select','Chờ xác nhận|Đã xác nhận|Hoàn thành|Đã hủy'],['payment','Thanh toán','select','Chưa thanh toán|Đã cọc|Đã thanh toán|Đã hoàn tiền'],['note','Ghi chú']],
 concepts:[['name','Tên concept'],['slug','Đường dẫn'],['description','Mô tả'],['price','Giá tham khảo','number'],['image','Link ảnh'],['link','Link Facebook của concept'],['status','Trạng thái','select','Đang hoạt động|Tạm ẩn']],
 services:[['name','Tên dịch vụ'],['price','Giá','number'],['duration','Thời lượng'],['description','Mô tả'],['image','Link ảnh'],['status','Trạng thái','select','Đang hoạt động|Tạm ẩn']],
 staff:[['name','Họ tên'],['phone','Số điện thoại'],['role','Vị trí'],['salary','Lương cơ bản','number'],['status','Trạng thái','select','Đang làm|Tạm nghỉ']],
 payments:[['bookingCode','Mã booking'],['customer','Khách hàng'],['date','Ngày thanh toán','date'],['amount','Số tiền','number'],['method','Phương thức'],['status','Trạng thái','select','Thành công|Đang xử lý|Thất bại|Đã hoàn']],
 expenses:[['date','Ngày chi','date'],['category','Danh mục'],['description','Nội dung'],['amount','Số tiền','number'],['note','Ghi chú']],
 payroll:[['staff','Nhân viên'],['period','Kỳ lương (YYYY-MM)'],['shiftCount','Số ca','number'],['guestCount','Số khách','number'],['ratePerGuest','Tiền/khách','number'],['amount','Tổng tiền','number'],['note','Ghi chú']],
 feedback:[['customer','Khách hàng'],['bookingCode','Mã booking'],['rating','Số sao','number'],['content','Nội dung'],['date','Ngày nhận','date']],
 timeoff:[['staff','Nhân viên'],['from','Từ ngày','date'],['to','Đến ngày','date'],['reason','Lý do'],['status','Trạng thái','select','Chờ duyệt|Đã duyệt|Từ chối']],
 shifts:[['staff','Nhân viên'],['day','Thứ'],['start','Bắt đầu','time'],['end','Kết thúc','time'],['active','Đang áp dụng','select','true|false']]
};
const money=n=>new Intl.NumberFormat('vi-VN',{style:'currency',currency:'VND',maximumFractionDigits:0}).format(Number(n)||0);
const readData=()=>{try{return {...seed,...JSON.parse(localStorage.getItem(STORAGE_KEY)||'{}')}}catch{return seed}};

function App(){
 const [data,setData]=useState(readData); const [active,setActive]=useState('dashboard'); const [query,setQuery]=useState(''); const [modal,setModal]=useState(null); const [draft,setDraft]=useState({}); const [toast,setToast]=useState(''); const [mobile,setMobile]=useState(false); 
const [logged, setLogged] = useState(false);
const [authReady, setAuthReady] = useState(false);
const [isAdminRoute, setIsAdminRoute] = useState(window.location.hash === '#admin');
const [login, setLogin] = useState({ email: '', password: '' });
const [rememberPassword, setRememberPassword] = useState(true);
const [loginLoading, setLoginLoading] = useState(false);
const [cloudReady, setCloudReady] = useState(false);
const fileRef=useRef(null);
 useEffect(()=>{localStorage.setItem(STORAGE_KEY,JSON.stringify(data))},[data]);

 useEffect(() => {
   const unsubscribe = onAuthStateChanged(auth, async user => {
     const allowed = !!user && !!ADMIN_UID && user.uid === ADMIN_UID;
     setLogged(allowed);
     setAuthReady(true);
     if (user && !allowed) {
       await signOut(auth);
       setToast('Tài khoản này không có quyền quản trị LEOD STUDIO.');
     }
   });
   return unsubscribe;
 }, []);

 useEffect(() => {
   const unsubscribe = subscribeWebsiteData(
     cloudData => {
       if (cloudData) setData(current => ({ ...current, ...cloudData }));
       setCloudReady(true);
     },
     error => {
       console.error('Không thể tải dữ liệu Firestore:', error);
       setCloudReady(false);
     }
   );
   return unsubscribe;
 }, []);
 // Theo dõi khi URL chuyển giữa trang chủ và trang Admin
useEffect(() => {
  const syncRoute = () => {
    setIsAdminRoute(window.location.hash === '#admin');
  };

  window.addEventListener('hashchange', syncRoute);

  return () => {
    window.removeEventListener('hashchange', syncRoute);
  };
}, []);
 useEffect(()=>{if(toast){const t=setTimeout(()=>setToast(''),2600);return()=>clearTimeout(t)}},[toast]);
 const rows=data[active]||[]; const filtered=useMemo(()=>rows.filter(row=>Object.values(row).join(' ').toLowerCase().includes(query.toLowerCase())),[rows,query]);
 const allBookings=data.bookings||[]; const revenue=allBookings.filter(b=>b.status!=='Đã hủy').reduce((s,b)=>s+Number(b.deposit||0),0)+(data.payments||[]).filter(p=>p.status==='Thành công').reduce((s,p)=>s+Number(p.amount||0),0);
 const add=()=>{setDraft({});setModal({type:'add',key:active})}; const edit=row=>{setDraft({...row});setModal({type:'edit',key:active})};
 const commitData = async next => {
   if (!auth.currentUser || auth.currentUser.uid !== ADMIN_UID) throw new Error('Phiên Admin Firebase không hợp lệ. Vui lòng đăng nhập lại.');
   await saveWebsiteData(next);
   setData(next);
 };
 const save=async()=>{
   const key=modal.key, current=data[key]||[];
   const item={...draft,id:draft.id||Math.max(0,...current.map(x=>Number(x.id)||0))+1};
   if(key==='bookings'&&!item.code)item.code=`LEO-${String(item.id).padStart(4,'0')}`;
   const next={...data,[key]:draft.id?current.map(x=>x.id===draft.id?item:x):[item,...current]};
   try { await commitData(next); setModal(null); setToast('Đã lưu và đồng bộ Firebase'); }
   catch(e) { console.error(e); alert(e.message||'Không thể lưu dữ liệu lên Firebase.'); }
 };
 const remove=async row=>{
   if(!confirm('Bạn chắc chắn muốn xóa dữ liệu này?'))return;
   const next={...data,[active]:(data[active]||[]).filter(x=>x.id!==row.id)};
   try { await commitData(next); setToast('Đã xóa và đồng bộ Firebase'); }
   catch(e) { console.error(e); alert(e.message||'Không thể xóa dữ liệu trên Firebase.'); }
 };
 const exportExcel=()=>{const wb=XLSX.utils.book_new();Object.entries(data).forEach(([key,items])=>{const ws=XLSX.utils.json_to_sheet(items);XLSX.utils.book_append_sheet(wb,ws,key.slice(0,31))});const ws=XLSX.utils.aoa_to_sheet([['LEOD STUDIO — DATA BACKUP'],['Ngày xuất',new Date().toLocaleString('vi-VN')],['Lưu ý','Không đổi tên các sheet để nhập lại tự động']]);XLSX.utils.book_append_sheet(wb,ws,'HuongDan');XLSX.writeFile(wb,`LeoD_Studio_Data_${today}.xlsx`);setToast('Đã xuất toàn bộ dữ liệu ra Excel')};
 const importExcel=async file=>{
    try {
      const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
      const next = { ...data };
      let count = 0;

      Object.keys(next).forEach(key => {
        const sheet = wb.Sheets[key];
        if (sheet) {
          const parsed = XLSX.utils.sheet_to_json(sheet, { defval: '' });
          next[key] = parsed.map((r, i) => ({ ...r, id: Number(r.id) || i + 1 }));
          count += parsed.length;
        }
      });

      if (!count) {
        throw new Error('Không tìm thấy sheet dữ liệu hợp lệ. Hãy dùng file Excel mẫu được xuất từ website.');
      }

      // Tải bản sao lưu Excel trước khi thay thế dữ liệu.
      exportExcel();
      await commitData(next);
      setToast(`Đã sao lưu, nhập ${count} dòng và đồng bộ lên Firebase`);
    } catch (e) {
      console.error('Lỗi nhập Excel / đồng bộ Firebase:', e);
      alert(e.message || 'Không thể đọc file Excel hoặc đồng bộ Firebase.');
    } finally {
      if (fileRef.current) fileRef.current.value = '';
    }
  };
 const reset=async()=>{if(confirm('Khôi phục dữ liệu mẫu? Dữ liệu hiện tại sẽ bị thay thế trên tất cả thiết bị.')){try{await commitData(seed);setToast('Đã khôi phục dữ liệu mẫu trên Firebase')}catch(e){alert(e.message||'Không thể khôi phục dữ liệu')}}};
 // Đăng xuất và quay về trang chủ
const logout = async () => {
  try { await signOut(auth); } catch (e) { console.error('Lỗi đăng xuất Firebase:', e); }
  localStorage.removeItem(ADMIN_KEY);
  setLogged(false);
  window.location.hash = '';
  setIsAdminRoute(false);
};

// Nếu không có #admin thì hiển thị trang khách hàng
if (!isAdminRoute) {
  return (
    <PublicSite
      data={data}
      setData={async updater => {
        const next = typeof updater === 'function' ? updater(data) : updater;
        setData(next);
        if (auth.currentUser?.uid === ADMIN_UID) {
          try { await saveWebsiteData(next); }
          catch (e) { console.error('Lỗi đồng bộ thay đổi:', e); }
        }
      }}
      onAdmin={() => {
        window.location.hash = 'admin';
        setIsAdminRoute(true);
      }}
    />
  );
}
// Chờ Firebase xác định phiên đăng nhập trước khi hiển thị form.
if (!authReady) {
  return <div className="leo-login"><div className="login-card"><p>Đang kiểm tra phiên đăng nhập Firebase...</p></div></div>;
}

// Nếu đang ở trang Admin nhưng chưa đăng nhập
if (!logged) {
  return (
    <div className="leo-login">
      <div className="login-card">

        <button
          className="public-back-link"
          onClick={() => {
            window.location.hash = '';
            setIsAdminRoute(false);
          }}
        >
          ← Quay lại website
        </button>

        <div className="leo-mark">L</div>
        <div className="eyebrow">PHOTOGRAPHY MANAGEMENT</div>

        <h1>LEOD <i>STUDIO</i></h1>
        <p>Đăng nhập hệ thống quản trị studio</p>

        <label>Email quản trị</label>
        <input
          type="email"
          placeholder="Nhập email quản trị"
          autoComplete="username"
          value={login.email}
          onChange={e =>
            setLogin({ ...login, email: e.target.value })
          }
        />

        <label>Mật khẩu</label>
        <input
          type="password"
          placeholder="Nhập mật khẩu"
          autoComplete="current-password"
          value={login.password}
          onChange={e =>
            setLogin({ ...login, password: e.target.value })
          }
        />

        <label className="remember-password">
          <input type="checkbox" checked={rememberPassword} onChange={e => setRememberPassword(e.target.checked)} />
          <span>Duy trì đăng nhập trên trình duyệt này</span>
        </label>

        <button className="leo-primary full" disabled={loginLoading} onClick={async () => {
          if (!login.email.trim() || !login.password) {
            alert('Vui lòng nhập đầy đủ email và mật khẩu'); return;
          }
          if (!ADMIN_UID) {
            alert('Thiếu VITE_FIREBASE_ADMIN_UID trong file .env. Hãy cấu hình UID Admin trước.'); return;
          }
          setLoginLoading(true);
          try {
            await setPersistence(auth, rememberPassword ? browserLocalPersistence : browserSessionPersistence);
            const credential = await signInWithEmailAndPassword(auth, login.email.trim(), login.password);
            if (credential.user.uid !== ADMIN_UID) {
              await signOut(auth);
              throw new Error('Tài khoản này không phải Admin được cấp quyền.');
            }
            setLogin({ email: '', password: '' });
          } catch (e) {
            console.error('Firebase login error:', e);
            alert(e.code === 'auth/invalid-credential' ? 'Email hoặc mật khẩu không chính xác.' : (e.message || 'Đăng nhập Firebase thất bại.'));
          } finally { setLoginLoading(false); }
        }}>
          {loginLoading ? 'Đang đăng nhập...' : 'Đăng nhập hệ thống'}
          <ChevronRight size={16} />
        </button>

      </div>
    </div>
  );
}

 return <div className="leo-app"><aside className={`leo-sidebar ${mobile?'open':''}`}><div className="leo-brand"><div className="leo-mark">L</div><div><b>LEOD STUDIO</b><small>CREATIVE MANAGEMENT</small></div><button className="mobile-close" onClick={()=>setMobile(false)}><X/></button></div><div className="nav-scroll">{modules.map(group=><section key={group.group}><p className="nav-group-title">{group.group}</p>{group.items.map(([key,label,Icon])=><button key={key} className={`leo-nav ${active===key?'selected':''}`} onClick={()=>{setActive(key);setQuery('');setMobile(false)}}><Icon size={17}/><span>{label}</span>{key==='excel'&&<span className="nav-tag">XLSX</span>}</button>)}</section>)}</div><div className="sidebar-profile"><div className="profile-avatar">L</div><div><b>Administrator</b><small>Quản trị viên</small></div><button title="Đăng xuất" onClick={logout}><LogOut size={16}/></button></div></aside>
 <main className="leo-main"><header className="leo-topbar"><button className="mobile-toggle" onClick={()=>setMobile(true)}><Menu/></button><div><span>LEOD STUDIO / MANAGEMENT</span><b>{titles[active]}</b></div><div className="top-actions"><span className="system-live"><i/> {cloudReady ? 'Đã kết nối Firebase realtime' : 'Đang kết nối Firebase...'}</span><button className="top-icon" title="Làm mới" onClick={()=>window.location.reload()}><RefreshCw size={17}/></button><div className="top-avatar">AD</div></div></header>
 <div className="leo-content">{active==='dashboard'?<Dashboard data={data} revenue={revenue} setActive={setActive}/>:active==='reports'?<Reports data={data}/>:active==='excel'?<ExcelCenter exportExcel={exportExcel} fileRef={fileRef} importExcel={importExcel} reset={reset} data={data}/>:<>
 <div className="leo-page-head"><div><div className="eyebrow">LEOD STUDIO / WORKSPACE</div><h1>{titles[active]}</h1><p>Quản lý và cập nhật dữ liệu studio tập trung.</p></div><button className="leo-primary" onClick={add}><Plus size={16}/> Thêm mới</button></div>
 {active==='payroll'&&<div className="info-banner"><Sparkles size={17}/> Công theo khách đang tính theo đơn giá từng dòng. Mặc định có thể đặt 200.000đ/khách và điều chỉnh theo nhân viên.</div>}
 <div className="leo-toolbar"><div className="leo-search"><Search size={17}/><input placeholder="Tìm kiếm dữ liệu..." value={query} onChange={e=>setQuery(e.target.value)}/></div><div className="toolbar-actions"><button className="leo-outline" onClick={exportExcel}><Download size={15}/> Xuất Excel</button><button className="leo-outline" onClick={()=>fileRef.current?.click()}><Upload size={15}/> Nhập Excel</button><input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" hidden onChange={e=>e.target.files?.[0]&&importExcel(e.target.files[0])}/></div></div>
 <DataTable active={active} rows={filtered} edit={edit} remove={remove}/>
 </>}
 <footer className="leo-footer"><span>© {new Date().getFullYear()} LEOD STUDIO</span><span><ShieldCheck size={13}/> Frontend độc lập · Excel Import / Export</span></footer></div></main>
 {modal&&<div className="leo-modal-backdrop" onMouseDown={e=>e.target===e.currentTarget&&setModal(null)}><div className="leo-modal"><style>{`.concept-service-tags{grid-column:1/-1;border-top:1px solid #e7e7e7;padding-top:18px}.concept-service-tags>b{display:block;margin-bottom:5px}.concept-service-tags>p{margin:0 0 12px;color:#777;font-size:13px}.concept-service-tag-options{display:flex;flex-wrap:wrap;gap:10px}.concept-service-tag-options label{display:flex;align-items:center;gap:8px;border:1px solid #ddd;padding:10px 12px;cursor:pointer}.concept-service-tag-options input{width:16px;height:16px}`}</style><div className="modal-head"><div><span className="eyebrow">{modal.type==='add'?'CREATE NEW':'UPDATE RECORD'}</span><h2>{modal.type==='add'?'Thêm dữ liệu':'Chỉnh sửa dữ liệu'}</h2></div><button onClick={()=>setModal(null)}><X/></button></div><div className="modal-fields">{(fields[modal.key]||[]).map(([name,label,type,options])=><label key={name}>{label}{type==='select'?<select value={draft[name]??(options.split('|')[0])} onChange={e=>setDraft({...draft,[name]:e.target.value})}>{options.split('|').map(v=><option key={v} value={v}>{v==='true'?'Có':v==='false'?'Không':v}</option>)}</select>:<input type={type||'text'} value={draft[name]??''} onChange={e=>setDraft({...draft,[name]:type==='number'?Number(e.target.value):e.target.value})}/>}</label>)}{modal.key==='concepts'&&<div className="concept-service-tags"><b>Tag dịch vụ áp dụng</b><p>Chọn một hoặc nhiều dịch vụ mà concept này thuộc về.</p><div className="concept-service-tag-options">{(data.services||[]).map(service=><label key={service.id}><input type="checkbox" checked={(draft.serviceTags||[]).some(id=>String(id)===String(service.id))} onChange={e=>{const current=draft.serviceTags||[];setDraft({...draft,serviceTags:e.target.checked?[...current.filter(id=>String(id)!==String(service.id)),service.id]:current.filter(id=>String(id)!==String(service.id))})}}/><span>{service.name}</span></label>)}</div></div>}</div><div className="modal-actions"><button className="leo-outline" onClick={()=>setModal(null)}>Hủy</button><button className="leo-primary" onClick={save}>Lưu dữ liệu</button></div></div></div>}
 {toast&&<div className="leo-toast"><CheckCircle2 size={17}/>{toast}</div>}
 </div>;
}

function PublicSite({data,setData,onAdmin}){
 const [slide,setSlide]=useState(0);
 const [selectedService,setSelectedService]=useState(null);
 const [booking,setBooking]=useState({customer:'',phone:'',email:'',service:'',concept:'',date:'',time:'',guests:1,note:''});
 const [sent,setSent]=useState(false);
 const concepts=(data.concepts||[]).filter(x=>x.status!=='Tạm ẩn');
 const services=(data.services||[]).filter(x=>x.status!=='Tạm ẩn');
 const serviceConcepts=selectedService?(data.concepts||[]).filter(concept=>(concept.serviceTags||[]).some(tag=>String(tag)===String(selectedService.id)||String(tag)===String(selectedService.name))&&concept.status!=='Tạm ẩn'):[];
 const fallbackConcepts=[
  'https://images.unsplash.com/photo-1534528741775-53994a69daeb?w=1000&q=85',
  'https://images.unsplash.com/photo-1524504388940-b1c1722653e1?w=1000&q=85',
  'https://images.unsplash.com/photo-1529139574466-a303027c1d8b?w=1000&q=85',
  'https://images.unsplash.com/photo-1515886657613-9f3515b0c78f?w=1000&q=85'
 ];
 const fallbackServices=[
  'https://images.unsplash.com/photo-1531123897727-8f129e1688ce?w=900&q=85',
  'https://images.unsplash.com/photo-1517841905240-472988babdf9?w=900&q=85',
  'https://images.unsplash.com/photo-1529626455594-4ff0802cfb7e?w=900&q=85'
 ];
 const activeConcept=concepts.length?concepts[slide%concepts.length]:null;
 const moneyPublic=n=>new Intl.NumberFormat('vi-VN',{style:'currency',currency:'VND',maximumFractionDigits:0}).format(Number(n)||0);
 const submitBooking=e=>{
  e.preventDefault();
  if(!booking.customer.trim()||!booking.phone.trim()||!booking.service||!booking.date||!booking.time){alert('Vui lòng điền họ tên, số điện thoại, dịch vụ, ngày và giờ chụp.');return}
  const id=Math.max(0,...(data.bookings||[]).map(x=>Number(x.id)||0))+1;
  const customerId=Math.max(0,...(data.customers||[]).map(x=>Number(x.id)||0))+1;
  const customerExists=(data.customers||[]).some(x=>x.phone===booking.phone);
  const item={id,code:`LEO-${String(id).padStart(4,'0')}`,customer:booking.customer,phone:booking.phone,email:booking.email,service:booking.service,concept:booking.concept,date:booking.date,time:booking.time,guests:Number(booking.guests)||1,staff:'Chưa phân công',total:Number(services.find(x=>x.name===booking.service)?.price)||0,deposit:0,status:'Chờ xác nhận',payment:'Chưa thanh toán',note:booking.note,createdAt:new Date().toISOString()};
  setData(prev=>({...prev,customers:customerExists?prev.customers:[{id:customerId,name:booking.customer,phone:booking.phone,email:booking.email||'',address:'',note:'Đăng ký từ website'},...(prev.customers||[])],bookings:[item,...(prev.bookings||[])]}));
  setSent(true);
  setBooking({customer:'',phone:'',email:'',service:'',concept:'',date:'',time:'',guests:1,note:''});
 };
 const changeSlide=dir=>setSlide(v=>(v+dir+Math.max(concepts.length,1))%Math.max(concepts.length,1));
 return <div className="leod-public">
  <style>{`
   .lp-service-card{cursor:pointer;transition:transform .25s ease,box-shadow .25s ease}
   .lp-service-card:hover{transform:translateY(-5px)}
   .lp-service-card:focus-visible{outline:2px solid currentColor;outline-offset:4px}
   .service-concept-overlay{position:fixed;inset:0;z-index:9999;background:rgba(12,12,12,.72);backdrop-filter:blur(5px);display:flex;align-items:center;justify-content:center;padding:24px}
   .service-concept-modal{width:min(1080px,100%);max-height:88vh;overflow:auto;background:#f8f7f4;color:#24221f;padding:38px}
   .service-concept-modal-head{display:flex;justify-content:space-between;gap:24px;align-items:flex-start;margin-bottom:28px}
   .service-concept-modal-head h2{font-size:clamp(27px,4vw,42px);font-weight:400;margin:10px 0}
   .service-concept-modal-head h2 em{font-family:Georgia,serif}
   .service-concept-modal-head p{color:#777;margin:0}
   .service-concept-close{border:1px solid #bbb;background:transparent;width:42px;height:42px;font-size:28px;line-height:1;cursor:pointer;flex:none}
   .service-concept-modal-grid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:22px}
   .service-concept-modal-card{background:#fff;min-width:0}.service-concept-modal-card.has-facebook-link{cursor:pointer}.service-concept-modal-card.has-facebook-link:hover{box-shadow:0 12px 32px rgba(0,0,0,.12)}.concept-facebook-hint{display:block;margin:8px 0;color:#555;font-size:11px;letter-spacing:.04em;text-transform:uppercase}
   .service-concept-modal-image{aspect-ratio:3/4;overflow:hidden;background:#e8e6e1}
   .service-concept-modal-image img{width:100%;height:100%;display:block;object-fit:cover;transition:transform .5s ease}
   .service-concept-modal-card:hover img{transform:scale(1.04)}
   .service-concept-modal-copy{padding:18px}
   .service-concept-modal-copy h3{font-size:20px;margin:0 0 8px}
   .service-concept-modal-copy p{font-size:13px;line-height:1.6;color:#777;min-height:40px}
   .service-concept-modal-copy>b{display:block;margin:10px 0}
   .service-concept-modal-copy button{border:0;background:#24221f;color:white;padding:12px 16px;margin-top:8px;cursor:pointer}
   .service-concept-empty{text-align:center;padding:55px 20px;color:#555;line-height:2}
   .concept-service-tags{grid-column:1/-1;border-top:1px solid #e7e7e7;padding-top:18px}
   .concept-service-tags>b{display:block;margin-bottom:5px}
   .concept-service-tags>p{margin:0 0 12px;color:#777;font-size:13px}
   .concept-service-tag-options{display:flex;flex-wrap:wrap;gap:10px}
   .concept-service-tag-options label{display:flex;align-items:center;gap:8px;border:1px solid #ddd;padding:10px 12px;cursor:pointer}
   .concept-service-tag-options input{width:16px;height:16px}
   @media(max-width:700px){.service-concept-overlay{padding:10px}.service-concept-modal{padding:22px 16px;max-height:94vh}.service-concept-modal-grid{grid-template-columns:repeat(2,minmax(0,1fr));gap:12px}.service-concept-modal-copy{padding:12px}.service-concept-modal-copy h3{font-size:16px}.service-concept-modal-copy button{font-size:11px;padding:10px}}
  `}</style>
  <header className="lp-nav"><a href="#home" className="lp-brand"><span className="lp-monogram">L</span><span>LEOD <i>STUDIO</i><small>PHOTOGRAPHY & CREATIVE</small></span></a><nav><a href="#home">TRANG CHỦ</a><a href="#concepts">CONCEPT</a><a href="#services">DỊCH VỤ</a><a href="#about">VỀ CHÚNG TÔI</a><a href="#booking">ĐẶT LỊCH</a></nav><button className="lp-admin" onClick={onAdmin}>QUẢN TRỊ <span>↗</span></button></header>
  <main>
   <section className="lp-hero" id="home"><div className="lp-hero-copy"><span className="lp-kicker">CAPTURE YOUR MOMENTS · EST. 2020</span><h1>Vẻ đẹp của bạn,<br/><em>theo cách riêng.</em></h1><p>Không chỉ lưu giữ một bức ảnh. Chúng tôi kể câu chuyện, cảm xúc và cá tính của bạn qua từng khung hình.</p><div className="lp-hero-actions"><a className="lp-button-dark" href="#concepts">KHÁM PHÁ CONCEPT <span>↗</span></a><a className="lp-text-link" href="#booking">Đặt lịch chụp ngay</a></div><div className="lp-hero-meta"><b>01</b><span>PORTRAIT · COUPLE · CREATIVE</span><i/></div></div><div className="lp-hero-photo"><img src={activeConcept?.image||fallbackConcepts[0]} alt={activeConcept?.name||'LEOD Studio portrait'}/><div className="lp-photo-caption"><span>LEOD STUDIO</span><b>{activeConcept?.name||'A STORY IN EVERY FRAME'}</b></div><span className="lp-vertical">ART DIRECTION · PHOTOGRAPHY · RETOUCH</span></div></section>
   <section className="lp-services" id="services"><div className="lp-section-head light"><div><span className="lp-kicker">OUR SERVICES</span><h2>Dịch vụ <em>của chúng tôi</em></h2></div><p>Từ buổi chụp đầu tiên đến sản phẩm cuối cùng, mọi chi tiết đều được chăm chút.</p></div><div className="lp-service-grid">{services.map((s,i)=><article className="lp-service-card" key={s.id} role="button" tabIndex={0} onClick={()=>setSelectedService(s)} onKeyDown={e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();setSelectedService(s)}}}><div className="lp-service-image"><img src={s.image||fallbackServices[i%fallbackServices.length]} alt={s.name}/><span>0{i+1}</span></div><div className="lp-service-info"><div><h3>{s.name}</h3><p>{s.description||'Trải nghiệm chụp ảnh được cá nhân hóa theo phong cách của bạn.'}</p></div><div className="lp-service-bottom"><b>{moneyPublic(s.price)}</b><span>{s.duration||'Theo lịch hẹn'}</span></div><a href="#booking" onClick={e=>e.stopPropagation()}>TÌM HIỂU & ĐẶT LỊCH ↗</a></div></article>)}{!services.length&&<div className="lp-empty">Dịch vụ đang được cập nhật.</div>}</div></section>
   <section className="lp-concepts" id="concepts"><div className="lp-section-head"><div><span className="lp-kicker">THE CREATIVE COLLECTION</span><h2>Concept <em>nổi bật</em></h2></div><p>Mỗi concept là một thế giới riêng, được thiết kế để tôn lên màu sắc và cá tính của bạn.</p></div>
    {activeConcept?<div className="lp-featured-concept"><div className="lp-feature-image"><img src={activeConcept.image||fallbackConcepts[slide%fallbackConcepts.length]} alt={activeConcept.name}/><span>0{slide+1} / 0{concepts.length}</span></div><div className="lp-feature-copy"><span className="lp-kicker">FEATURED CONCEPT</span><h3>{activeConcept.name}</h3><p>{activeConcept.description||'Một concept được đội ngũ LEOD STUDIO chăm chút từ ý tưởng, ánh sáng đến màu sắc hậu kỳ.'}</p><a
  href="https://www.facebook.com/profile.php?id=61568182727269"
  target="_blank"
  rel="noopener noreferrer"
  className="concept-contact"
>
  Liên hệ để tư vấn
</a><div className="lp-carousel-controls"><button onClick={()=>changeSlide(-1)} aria-label="Concept trước">←</button><button onClick={()=>changeSlide(1)} aria-label="Concept tiếp theo">→</button></div></div></div>:<div className="lp-empty">Concept đang được cập nhật. Hãy quay lại sau nhé.</div>}
    <div className="lp-concept-list">{concepts.map((c,i)=><button key={c.id} className={i===slide?'active':''} onClick={()=>setSlide(i)}><span>0{i+1}</span>{c.name}<i>↗</i></button>)}</div>
   </section>
   
   <section className="lp-about" id="about"><div className="lp-about-image"><img src="https://images.unsplash.com/photo-1492691527719-9d1e07e534b4?w=1200&q=85" alt="Studio photography"/></div><div className="lp-about-copy"><span className="lp-kicker">BEHIND THE LENS</span><h2>Chúng tôi tin rằng<br/><em>mỗi người đều có</em><br/>một vẻ đẹp riêng.</h2><p>LEOD STUDIO tạo nên không gian để bạn tự tin thể hiện bản thân. Từ ý tưởng, trang phục, makeup đến ánh sáng và hậu kỳ, chúng tôi đồng hành cùng bạn trong từng khoảnh khắc.</p><a href="#booking" className="lp-text-link">BẮT ĐẦU CÂU CHUYỆN CỦA BẠN ↗</a></div></section>
   {/* <section className="lp-booking" id="booking"><div className="lp-booking-heading"><span className="lp-kicker">LET'S MAKE SOMETHING BEAUTIFUL</span><h2>Đặt lịch <em>chụp ảnh</em></h2><p>Để lại thông tin, LEOD STUDIO sẽ liên hệ xác nhận lịch hẹn với bạn.</p></div>{sent&&<div className="lp-success">✓ Đã gửi yêu cầu đặt lịch! Studio sẽ liên hệ xác nhận với bạn sớm nhất.</div>}<form className="lp-booking-form" onSubmit={submitBooking}><label>Họ và tên *<input required value={booking.customer} onChange={e=>setBooking({...booking,customer:e.target.value})} placeholder="Tên của bạn"/></label><label>Số điện thoại *<input required value={booking.phone} onChange={e=>setBooking({...booking,phone:e.target.value})} placeholder="09xx xxx xxx"/></label><label>Email<input type="email" value={booking.email} onChange={e=>setBooking({...booking,email:e.target.value})} placeholder="email@example.com"/></label><label>Dịch vụ *<select required value={booking.service} onChange={e=>setBooking({...booking,service:e.target.value})}><option value="">Chọn dịch vụ</option>{services.map(s=><option key={s.id} value={s.name}>{s.name} — {moneyPublic(s.price)}</option>)}</select></label><label>Concept mong muốn<select value={booking.concept} onChange={e=>setBooking({...booking,concept:e.target.value})}><option value="">Chọn concept</option>{concepts.map(c=><option key={c.id} value={c.name}>{c.name}</option>)}</select></label><label>Ngày chụp *<input required type="date" min={new Date().toISOString().slice(0,10)} value={booking.date} onChange={e=>setBooking({...booking,date:e.target.value})}/></label><label>Giờ mong muốn *<input required type="time" value={booking.time} onChange={e=>setBooking({...booking,time:e.target.value})}/></label><label>Số người<input type="number" min="1" max="20" value={booking.guests} onChange={e=>setBooking({...booking,guests:e.target.value})}/></label><label className="lp-full">Ghi chú<textarea rows="3" value={booking.note} onChange={e=>setBooking({...booking,note:e.target.value})} placeholder="Phong cách bạn yêu thích, yêu cầu đặc biệt..."/></label><button className="lp-button-dark lp-submit" type="submit">GỬI YÊU CẦU ĐẶT LỊCH <span>↗</span></button></form></section> */}
  </main>
  {selectedService&&<div className="service-concept-overlay" onMouseDown={e=>{if(e.target===e.currentTarget)setSelectedService(null)}}><section className="service-concept-modal" role="dialog" aria-modal="true" aria-label={`Concept thuộc dịch vụ ${selectedService.name}`}><div className="service-concept-modal-head"><div><span className="lp-kicker">CONCEPT COLLECTION</span><h2>Concept dành cho <em>{selectedService.name}</em></h2><p>{selectedService.description||'Khám phá những concept phù hợp với dịch vụ này.'}</p></div><button type="button" className="service-concept-close" onClick={()=>setSelectedService(null)} aria-label="Đóng cửa sổ">×</button></div>{serviceConcepts.length?<div className="service-concept-modal-grid">{serviceConcepts.map(concept=><article className={`service-concept-modal-card ${concept.link?'has-facebook-link':''}`} key={concept.id} onClick={()=>{if(concept.link)window.open(concept.link,'_blank','noopener,noreferrer')}} onKeyDown={e=>{if(concept.link&&(e.key==='Enter'||e.key===' ')){e.preventDefault();window.open(concept.link,'_blank','noopener,noreferrer')}}} role={concept.link?'link':undefined} tabIndex={concept.link?0:undefined} title={concept.link?'Mở concept trên Facebook':''}><div className="service-concept-modal-image"><img src={concept.image||fallbackConcepts[0]} alt={concept.name}/></div><div className="service-concept-modal-copy"><h3>{concept.name}</h3><p>{concept.description||'Concept được thiết kế riêng tại LEOD STUDIO.'}</p>{Number(concept.price)>0&&<b>{moneyPublic(concept.price)}</b>}{concept.link&&<small className="concept-facebook-hint">Xem concept trên Facebook ↗</small>}<button type="button" onClick={e=>{e.stopPropagation();setBooking(prev=>({...prev,service:selectedService.name,concept:concept.name}));setSelectedService(null);document.getElementById('booking')?.scrollIntoView({behavior:'smooth'})}}>Chọn concept này ↗</button></div></article>)}</div>:<div className="service-concept-empty">Chưa có concept nào được gắn tag cho dịch vụ này.<br/><small>Hãy vào Quản trị → Concept & album để thêm tag dịch vụ.</small></div>}</section></div>}
  <footer className="lp-footer"><div className="lp-brand"><span className="lp-monogram">L</span><span>LEOD <i>STUDIO</i><small>PHOTOGRAPHY & CREATIVE</small></span></div><p>© {new Date().getFullYear()} LEOD STUDIO. ALL RIGHTS RESERVED.</p><a href="#home">BACK TO TOP ↑</a></footer>
 </div>
}

function Dashboard({data,revenue,setActive}){const count=k=>(data[k]||[]).length;const paid=(data.payments||[]).filter(x=>x.status==='Thành công').reduce((s,x)=>s+Number(x.amount||0),0);const pending=(data.bookings||[]).filter(x=>x.status==='Chờ xác nhận').length;const cards=[['Lịch chụp',count('bookings'),CalendarDays],['Khách hàng',count('customers'),Users],['Concept',count('concepts'),Images],['Nhân sự',count('staff'),UserRound]];return <><div className="leo-page-head"><div><div className="eyebrow">WEDNESDAY · STUDIO OVERVIEW</div><h1>Chào mừng trở lại.</h1><p>Tổng quan hoạt động kinh doanh của LEOD STUDIO.</p></div><div className="today-pill"><Sparkles size={15}/> {new Date().toLocaleDateString('vi-VN',{weekday:'long',day:'2-digit',month:'long',year:'numeric'})}</div></div><div className="overview-cards">{cards.map(([label,value,Icon])=><div className="overview-card" key={label}><div className="overview-icon"><Icon size={19}/></div><span>{label}</span><strong>{value}</strong><small>Đang được quản lý</small></div>)}</div><div className="overview-grid"><div className="overview-panel"><div className="panel-title"><div><span className="eyebrow">FINANCIAL SNAPSHOT</span><h3>Tổng quan tài chính</h3></div><button className="leo-text-btn" onClick={()=>setActive('reports')}>Xem báo cáo <ArrowUpRight size={14}/></button></div><div className="finance-highlight"><span>Tổng tiền đã ghi nhận</span><b>{money(paid+revenue)}</b><small>Đã thanh toán + tiền cọc booking</small></div><div className="finance-mini"><div><span>Khoản chi</span><b>{money((data.expenses||[]).reduce((s,x)=>s+Number(x.amount||0),0))}</b></div><div><span>Thanh toán thành công</span><b>{money(paid)}</b></div></div></div><div className="overview-panel"><div className="panel-title"><div><span className="eyebrow">NEEDS ATTENTION</span><h3>Cần xử lý</h3></div><Bell size={18}/></div><button className="attention-row" onClick={()=>setActive('bookings')}><span className="attention-icon"><CalendarDays size={17}/></span><span><b>{pending} booking</b><small>Đang chờ xác nhận</small></span><ChevronRight size={16}/></button><button className="attention-row" onClick={()=>setActive('excel')}><span className="attention-icon"><FileSpreadsheet size={17}/></span><span><b>Sao lưu dữ liệu</b><small>Xuất file Excel định kỳ</small></span><ChevronRight size={16}/></button></div></div><div className="overview-panel latest-panel"><div className="panel-title"><div><span className="eyebrow">LATEST BOOKINGS</span><h3>Lịch đặt chụp gần đây</h3></div><button className="leo-text-btn" onClick={()=>setActive('bookings')}>Tất cả booking <ArrowUpRight size={14}/></button></div><DataTable active="bookings" rows={[...(data.bookings||[])].slice(0,5)} compact/></div></>}
function DataTable({active,rows,edit,remove,compact}){const cols={customers:[['name','Khách hàng'],['phone','Điện thoại'],['email','Email'],['address','Địa chỉ']],bookings:[['code','Mã booking'],['customer','Khách hàng'],['date','Ngày chụp'],['time','Giờ'],['service','Dịch vụ'],['total','Tổng tiền'],['status','Trạng thái'],['payment','Thanh toán']],concepts:[['name','Concept'],['slug','Slug'],['description','Mô tả'],['price','Giá'],['link','Link Facebook'],['status','Trạng thái']],services:[['name','Dịch vụ'],['price','Giá'],['duration','Thời lượng'],['description','Mô tả'],['status','Trạng thái']],staff:[['name','Nhân viên'],['phone','Điện thoại'],['role','Vị trí'],['salary','Lương cơ bản'],['status','Trạng thái']],payments:[['bookingCode','Booking'],['customer','Khách hàng'],['date','Ngày'],['amount','Số tiền'],['method','Phương thức'],['status','Trạng thái']],expenses:[['date','Ngày'],['category','Danh mục'],['description','Nội dung'],['amount','Số tiền']],payroll:[['staff','Nhân viên'],['period','Kỳ lương'],['shiftCount','Số ca'],['guestCount','Số khách'],['ratePerGuest','Tiền/khách'],['amount','Tổng tiền']],feedback:[['customer','Khách hàng'],['bookingCode','Booking'],['rating','Số sao'],['content','Nội dung'],['date','Ngày']],timeoff:[['staff','Nhân viên'],['from','Từ ngày'],['to','Đến ngày'],['reason','Lý do'],['status','Trạng thái']],shifts:[['staff','Nhân viên'],['day','Thứ'],['start','Bắt đầu'],['end','Kết thúc'],['active','Áp dụng']]};const columns=cols[active]||[];return <div className="leo-table-wrap"><table className="leo-table"><thead><tr>{columns.map(([key,label])=><th key={key}>{label}</th>)}{!compact&&<th className="action-col">THAO TÁC</th>}</tr></thead><tbody>{rows.map(row=><tr key={row.id}>{columns.map(([key])=><td key={key}>{key==='total'||key==='deposit'||key==='amount'||key==='price'||key==='salary'||key==='ratePerGuest'?money(row[key]):key==='status'||key==='payment'?<span className={`leo-status ${String(row[key]).includes('Hoàn thành')||String(row[key]).includes('Thành công')||String(row[key]).includes('Đã xác nhận')?'good':String(row[key]).includes('Chờ')?'wait':''}`}>{row[key]||'—'}</span>:key==='rating'?`${row[key]||0}/5`:String(row[key]??'—')}</td>)}{!compact&&<td><div className="row-actions"><button title="Sửa" onClick={()=>edit(row)}><Pencil size={15}/></button><button title="Xóa" onClick={()=>remove(row)}><Trash2 size={15}/></button></div></td>}</tr>)}{!rows.length&&<tr><td colSpan={columns.length+(!compact?1:0)} className="empty-table"><ClipboardList size={25}/><b>Chưa có dữ liệu</b><span>Thêm mới hoặc nhập dữ liệu từ Excel để bắt đầu.</span></td></tr>}</tbody></table></div>}
function ExcelCenter({exportExcel,fileRef,importExcel,reset,data}){const total=Object.values(data).reduce((s,v)=>s+v.length,0);return <><div className="leo-page-head"><div><div className="eyebrow">IMPORT · EXPORT · BACKUP</div><h1>Trung tâm dữ liệu Excel</h1><p>Nhập dữ liệu từ Excel và xuất toàn bộ hệ thống thành một workbook.</p></div><div className="excel-badge"><FileSpreadsheet size={22}/> XLSX WORKSPACE</div></div><div className="excel-hero"><div className="excel-hero-copy"><span className="eyebrow">YOUR DATA, YOUR CONTROL</span><h2>Mọi dữ liệu studio<br/><i>trong một bảng tính.</i></h2><p>Dữ liệu được lưu trên Firebase và đồng bộ giữa các thiết bị. Bạn vẫn có thể nhập / xuất Excel để sao lưu.</p><div className="excel-buttons"><button className="leo-primary" onClick={exportExcel}><Download size={16}/> Xuất toàn bộ Excel</button><button className="leo-light-btn" onClick={()=>fileRef.current?.click()}><Upload size={16}/> Nhập file Excel</button><input ref={fileRef} hidden type="file" accept=".xlsx,.xls,.csv" onChange={e=>e.target.files?.[0]&&importExcel(e.target.files[0])}/></div></div><div className="excel-graphic"><div className="sheet-card"><div className="sheet-top"><span/><span/><span/></div><div className="sheet-symbol"><FileSpreadsheet size={58}/></div><b>LEOD_STUDIO_DATA.xlsx</b><small>ALL WORKSPACE DATA</small><div className="sheet-lines"><i/><i/><i/><i/></div></div></div></div><div className="excel-stats"><div><span>Tổng bản ghi</span><b>{total}</b></div><div><span>Nhóm dữ liệu</span><b>{Object.keys(data).length}</b></div><div><span>Trạng thái lưu</span><b className="saved-state"><CheckCircle2 size={16}/> Firebase Cloud</b></div></div><div className="excel-instructions"><div><span className="step-no">01</span><h3>Xuất dữ liệu</h3><p>Tải workbook gồm các sheet khách hàng, booking, concept, dịch vụ, nhân viên, thanh toán, chi phí, lương, đánh giá và lịch làm.</p></div><div><span className="step-no">02</span><h3>Chỉnh sửa trong Excel</h3><p>Giữ nguyên tên sheet và tên cột. Có thể thêm, sửa hoặc xóa dòng dữ liệu trực tiếp trong Excel.</p></div><div><span className="step-no">03</span><h3>Nhập lại website</h3><p>Chọn file đã chỉnh sửa. Các sheet tương ứng sẽ được cập nhật vào dữ liệu đang lưu trong trình duyệt.</p></div></div><div className="excel-warning"><AlertCircle size={18}/><div><b>Lưu ý về lưu trữ</b><p>Dữ liệu chính được lưu trên Firestore và đồng bộ giữa các thiết bị. Mỗi lần nhập Excel, website tự tải một file sao lưu trước khi thay thế dữ liệu.</p></div></div><button className="reset-data" onClick={reset}>Khôi phục dữ liệu mẫu</button></>}
function Reports({data}){const bookings=data.bookings||[];const total=bookings.filter(x=>x.status!=='Đã hủy').reduce((s,x)=>s+Number(x.total||0),0);const paid=(data.payments||[]).filter(x=>x.status==='Thành công').reduce((s,x)=>s+Number(x.amount||0),0);const deposits=bookings.reduce((s,x)=>s+Number(x.deposit||0),0);const expenses=(data.expenses||[]).reduce((s,x)=>s+Number(x.amount||0),0);const payroll=(data.payroll||[]).reduce((s,x)=>s+Number(x.amount||0),0);return <><div className="leo-page-head"><div><div className="eyebrow">BUSINESS INTELLIGENCE</div><h1>Báo cáo kinh doanh</h1><p>Tổng hợp nhanh doanh thu, dòng tiền và chi phí từ dữ liệu hiện có.</p></div></div><div className="report-grid">{[['Giá trị booking',money(total)],['Đã thu thanh toán',money(paid+deposits)],['Tổng chi phí',money(expenses)],['Tổng lương',money(payroll)],['Lợi nhuận tạm tính',money(paid+deposits-expenses-payroll)],['Số booking',bookings.length]].map(([k,v])=><div className="report-card" key={k}><span>{k}</span><b>{v}</b></div>)}</div><div className="overview-panel"><div className="panel-title"><div><span className="eyebrow">REPORT DATA</span><h3>Chi tiết theo nhóm</h3></div></div><div className="report-lines">{[['Booking',bookings.length],['Khách hàng',(data.customers||[]).length],['Concept',(data.concepts||[]).length],['Dịch vụ',(data.services||[]).length],['Nhân viên',(data.staff||[]).length],['Giao dịch',(data.payments||[]).length]].map(([k,v])=><div key={k}><span>{k}</span><b>{v}</b></div>)}</div></div><p className="report-note">Báo cáo được tính từ dữ liệu đang lưu trên trình duyệt. Doanh thu booking và tiền đã thu là hai chỉ số khác nhau; cần đối soát cọc / thanh toán để tránh cộng trùng.</p></>}
export default App;
