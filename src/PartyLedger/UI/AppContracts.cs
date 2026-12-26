using System;
using System.Windows.Forms;

namespace PartyLedger.UI
{
    public enum PageKey
    {
        Home = 0,
        Members = 1,
        Committee = 2,
        Activities = 3,
        Dues = 4,
        Funds = 5,
        Settings = 6
    }

    public enum WordExportLayout
    {
        Table = 0,
        Narrative = 1
    }

    public interface INavigator
    {
        void Navigate(PageKey page);
        void GoMember(long memberId);
        void GoDues(long memberId, string yearMonth);
        void GoActivity(long activityId);
        void RefreshAll();
        void RefreshCurrentPage();
    }

    public interface IAppPage
    {
        PageKey Key { get; }
        void OnActivated();
        void HandleShortcutNew();
    }

    public interface IMemberTarget
    {
        void FocusMember(long memberId);
    }

    public interface IDuesTarget
    {
        void FocusMemberMonth(long memberId, string yearMonth);
    }

    public interface IActivityTarget
    {
        void FocusActivity(long activityId);
    }

    public abstract class AppPageBase : UserControl, IAppPage
    {
        public INavigator Navigator { get; private set; }
        public abstract PageKey Key { get; }

        protected AppPageBase(INavigator navigator)
        {
            Navigator = navigator;
            Dock = DockStyle.Fill;
            Font = Theme.BaseFont;
            BackColor = Theme.WindowBack;
            ForeColor = Theme.TextMain;
            Margin = Padding.Empty;
        }

        public virtual void OnActivated() { }
        public virtual void HandleShortcutNew() { }
        protected void Toast(string message, string title = "提示")
        {
            MessageBox.Show(FindForm(), message, title, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        protected void Alert(string message, string title = "提示")
        {
            MessageBox.Show(FindForm(), message, title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}
