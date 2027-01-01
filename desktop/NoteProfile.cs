using System;
using System.IO;
using System.Text;
using System.Security.Cryptography;
using System.Windows.Forms;
using NillyShellAI;
using NillyHub;

namespace NillyNotePro
{
    internal sealed partial class MainForm
    {
        private readonly FileStream _lease;
        private readonly string _owner="";
        private bool _unreadable;
        internal bool ReloadProfile { get; private set; }

        private bool Member {
            get {
                if(_owner=="" || _lease==null || !AccountScope.CanPersist || _owner!=AccountScope.Key) return false;
                string current;
                return HubIdentity.Load(out current)!="" && current==_owner;
            }
        }
        private string ThemePath {
            get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"NillyHub","profiles",_owner,"suite.theme"); }
        }
        private void ChangeTheme() {
            _darkMode=!_darkMode;
            ApplyTheme();
            if(!Member) return;
            try {
                Directory.CreateDirectory(Path.GetDirectoryName(ThemePath));
                WriteAtomic(ThemePath,Encoding.ASCII.GetBytes(_darkMode ? "dark" : "light"));
            } catch(IOException) {} catch(UnauthorizedAccessException) {}
        }
        private static void WriteAtomic(string file, byte[] data) {
            string tmp=Path.Combine(Path.GetDirectoryName(file),Guid.NewGuid().ToString("N")+".tmp");
            try {
                File.WriteAllBytes(tmp,data);
                if(File.Exists(file)) File.Replace(tmp,file,null);
                else File.Move(tmp,file);
            } finally { if(File.Exists(tmp))File.Delete(tmp); }
        }
        private byte[] Entropy(string path) {
            return Encoding.UTF8.GetBytes("NillyNotePro|"+_owner+"|"+Path.GetFileName(path));
        }
        private void WritePrivate(string path,byte[] plain) {
            try {
                if(!Member)throw new UnauthorizedAccessException();
                WriteAtomic(path, ProtectedData.Protect(plain,Entropy(path),DataProtectionScope.CurrentUser));
            } finally { Array.Clear(plain,0,plain.Length); }
        }
        private byte[] ReadPrivate(string path) {
            if(!Member)throw new UnauthorizedAccessException();
            return ProtectedData.Unprotect(File.ReadAllBytes(path),Entropy(path),DataProtectionScope.CurrentUser);
        }
        private string ReadPrivateText(string path) {
            byte[] data=ReadPrivate(path);
            try {return Encoding.UTF8.GetString(data);}finally{Array.Clear(data,0,data.Length);}
        }
        private bool ConfirmUnsaved() {
            for(int i=0;i<_tabs.Count;i++) {
                if(!_tabs[i].IsDirty)continue;
                SwitchToTab(i);
                var result=MessageBox.Show(this,"Θέλεις να αποθηκεύσεις τις αλλαγές στο «"+_tabs[i].DisplayTitle+"»;","NillyNote Pro",MessageBoxButtons.YesNoCancel,MessageBoxIcon.Question);
                if(result==DialogResult.Cancel || (result==DialogResult.Yes && !SaveActiveTab(false)))return false;
            }
            return true;
        }
        private void ManageAccount() {
            SyncActiveTabFromEditor();
            if(Member && !SaveSession()) {
                MessageBox.Show(this,"Δεν αποθηκεύτηκαν τα πρόχειρα. Αποθήκευσε τα έγγραφα σε αρχεία πριν αλλάξεις λογαριασμό.","NillyNote Pro");
                if(!ConfirmUnsaved())return;
            } else if(!Member && !ConfirmUnsaved())return;
            if(_lease==null) {
                MessageBox.Show(this,"Ο λογαριασμός δεν είναι διαθέσιμος. Άνοιξε ξανά την εφαρμογή αφού κλείσεις το παράθυρο σύνδεσης της σουίτας.","NillyNote Pro");
                return;
            }
            bool available=false;
            _autoSaveTimer.Stop();
            try {
                available=AccountScope.Change(_lease,delegate {
                    using(var dialog=new AccountDialog(_darkMode,1f,HubIdentity.Load(),delegate(string value,string scope){
                        if(value=="")HubIdentity.Forget();else HubIdentity.Remember(value,scope);
                    },HubIdentity.Post)) dialog.ShowDialog(this);
                    return true;
                });
            } catch(IOException){} catch(UnauthorizedAccessException){}
            string next;
            HubIdentity.Load(out next);
            if(next!=_owner || (next!="" && !Member) ) {
                ReloadProfile=true;
                _suppressExitSave=true;
                Close();
                return;
            }
            _autoSaveTimer.Start();
            if(!available) MessageBox.Show(this,"Κλείσε τις άλλες εφαρμογές της σουίτας που χρησιμοποιούν τον λογαριασμό και δοκίμασε ξανά.","NillyNote Pro");
        }
    }
}