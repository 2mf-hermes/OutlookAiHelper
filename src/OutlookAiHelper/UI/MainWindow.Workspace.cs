using System;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Win32;
using OutlookAiHelper.Application;
using OutlookAiHelper.Localization;
using OutlookAiHelper.Core.Abstractions;
using OutlookAiHelper.Adapters.Outlook;
using OutlookAiHelper.Adapters.Com;

namespace OutlookAiHelper.UI
{
    internal sealed class MailRows : ListBox
    {
        internal Func<MailListRow,FrameworkElement> Render;
        internal MailRows()
        {
            ScrollViewer.SetCanContentScroll(this,true);
            VirtualizingStackPanel.SetIsVirtualizing(this,true);
            VirtualizingStackPanel.SetVirtualizationMode(this,VirtualizationMode.Recycling);
            ItemsPanel = new ItemsPanelTemplate(new FrameworkElementFactory(typeof(VirtualizingStackPanel)));
        }
        protected override void PrepareContainerForItemOverride(DependencyObject element,object item)
        {
            base.PrepareContainerForItemOverride(element,item);
            var container=(ListBoxItem)element;
            container.Content=new Border { Child=Render((MailListRow)item),BorderThickness=new Thickness(0,0,0,1),BorderBrush=new SolidColorBrush(Theme.Separator) };
            System.Windows.Automation.AutomationProperties.SetName(container,((MailListRow)item).Head.Mail.Subject ?? "");
        }
        protected override void ClearContainerForItemOverride(DependencyObject element,object item)
        {
            ((ListBoxItem)element).ClearValue(ContentControl.ContentProperty);
            base.ClearContainerForItemOverride(element,item);
        }
    }
    public partial class MainWindow
    {
        private Grid _pages;
        private ComboBox _appearance;
        private bool _narrow;
        private Point? _touchStart;
        private FrameworkElement AppearanceControl()
        {
            _appearance=new ComboBox {MinHeight=44,ItemsSource=new[]{"跟隨系統 / System","淺色 / Light","深色 / Dark"},SelectedIndex=_settings.Appearance=="Light"?1:_settings.Appearance=="Dark"?2:0};
            return SettingsGroup("外觀 / Appearance",SettingsRow("模式 / Mode",_appearance));
        }
        private void FitDetail(bool open)
        {
            var width=ActualWidth>0?ActualWidth:Width;
            var single=open && width-(_sidebarOpen?168:0)<780;
            _pages.Visibility=single?Visibility.Collapsed:Visibility.Visible;
            _rightCol.Width=new GridLength(!open||single?0:Math.Min(490,Math.Max(360,width*.35)));
            Grid.SetColumn(_detailHost,single?1:2);
            _detailHost.Width=double.NaN;
            _detailHost.HorizontalAlignment=HorizontalAlignment.Stretch;
        }
        private void SetupWorkspace()
        {
            Loaded+=(s,e)=>PaintWorkspace();
            SizeChanged+=(s,e)=>{
                bool compact=ActualWidth<960;
                if(compact!=_narrow){_narrow=compact;_sidebarOpen=!compact;_navHost.Visibility=compact?Visibility.Collapsed:Visibility.Visible;}
                UpdatePanelWidths();
            };
            SystemEvents.UserPreferenceChanged+=PreferenceChanged;
            Closed+=(s,e)=>SystemEvents.UserPreferenceChanged-=PreferenceChanged;
            ScrollViewer.SetPanningMode(_mailList,PanningMode.VerticalOnly);
            ScrollViewer.SetPanningMode(_todoList,PanningMode.VerticalOnly);
            PreviewTouchDown+=(s,e)=>_touchStart=e.GetTouchPoint(this).Position;
            PreviewTouchUp+=(s,e)=>{
                if(!_touchStart.HasValue)return;
                var d=e.GetTouchPoint(this).Position-_touchStart.Value;
                _touchStart=null;
                if(Math.Abs(d.X)<80 || Math.Abs(d.Y)>35)return;
                if(d.X>0 && _detailHost.IsVisible)HideDetail();
                else if(_narrow){_sidebarOpen=d.X>0;_navHost.Visibility=_sidebarOpen?Visibility.Visible:Visibility.Collapsed;UpdatePanelWidths();}
            };
            KeyDown+=async (s,e)=>{
                if(e.Handled||e.Key==Key.ImeProcessed)return;
                if(e.Key==Key.F && Keyboard.Modifiers==ModifierKeys.Control){
                    var box=_todoPage.IsVisible?_todoSearch:_mailSearch;
                    if(box!=null&&box.IsVisible){box.Focus();box.SelectAll();e.Handled=true;}
                }else if(e.Key==Key.F5){e.Handled=true;await RunScanAsync();}
                else if(e.Key==Key.Escape&&_detailHost.IsVisible){HideDetail();(_todoPage.IsVisible?_todoList:_mailList).Focus();e.Handled=true;}
                else if(e.Key==Key.Enter&&_mailList.IsKeyboardFocusWithin&&!(Keyboard.FocusedElement is Button)){OnMailSelected();e.Handled=true;}
            };
        }
        private void PreferenceChanged(object sender,UserPreferenceChangedEventArgs e)
        {
            if(!Dispatcher.HasShutdownStarted)Dispatcher.BeginInvoke(new Action(PaintWorkspace));
        }
        private void PaintWorkspace()
        {
            bool dark=_settings.Appearance=="Dark";
            if(_settings.Appearance!="Dark"&&_settings.Appearance!="Light"){
                try{dark=Convert.ToInt32(Registry.GetValue(@"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize","AppsUseLightTheme",1))==0;}catch(Exception){dark=false;}
            }
            Theme.SetMode(dark);
            Background=Theme.SurfaceBrush;
            Foreground=Theme.InkBrush;
            if(Content!=null)Repaint((DependencyObject)Content);
        }
        private static void Repaint(DependencyObject node)
        {
            var panel=node as Panel;
            var border=node as Border;
            var text=node as TextBlock;
            var control=node as Control;
            if(panel!=null&&panel.Background!=null&&panel.Background!=Brushes.Transparent)panel.Background=Theme.SurfaceBrush;
            if(border!=null&&border.Background!=null&&border.Background!=Brushes.Transparent)border.Background=Theme.SurfaceBrush;
            if(text!=null)text.Foreground=Theme.InkBrush;
            if(control!=null&&!(control is Button)) {control.Foreground=Theme.InkBrush;control.Background=Theme.SurfaceBrush;}
            for(int i=0;i<VisualTreeHelper.GetChildrenCount(node);i++)Repaint(VisualTreeHelper.GetChild(node,i));
        }
        private void ShowAssistant()
        {
            if(_selected==null||_selected.Mail==null)return;
            var mail=_selected.Mail;
            var ai=BuildAi();
            var profile=_settings.GetSelectedProvider();
            Uri endpoint;
            if(!_settings.AiEnabled||!ai.IsEnabled||!Uri.TryCreate(profile==null?_settings.AiBaseUrl:profile.BaseUrl,UriKind.Absolute,out endpoint)||endpoint.UserInfo.Length!=0||endpoint.Query.Length!=0||endpoint.Fragment.Length!=0||!(endpoint.Scheme=="https"||(endpoint.Scheme=="http"&&endpoint.IsLoopback))){
                MessageBox.Show(this,Strings.T(_settings.AiEnabled?"ai.incomplete":"ai.disabled"));return;
            }
            if(!(_reader is OutlookComMailReader)){MessageBox.Show(this,"目前僅支援本機 Outlook 正文。");return;}
            var sheet=new Window{Owner=this,Title="AI 輔助",Width=Math.Min(580,ActualWidth),Height=Math.Min(625,ActualHeight),WindowStartupLocation=WindowStartupLocation.CenterOwner,Background=Theme.SurfaceBrush,Foreground=Theme.InkBrush};
            var host=new DockPanel{Margin=new Thickness(20)};
            var top=new StackPanel();DockPanel.SetDock(top,Dock.Top);host.Children.Add(top);
            var mode=new ComboBox{ItemsSource=new[]{"摘要","提取重點","辨識待辦","判斷重要性並說明理由","撰寫回覆草稿","翻譯","找出待回覆問題","整理對話串","提取日期與期限","調整草稿語氣","自訂提問"},SelectedIndex=0,Height=44};
            var input=new TextBox{MinHeight=42,TextWrapping=TextWrapping.Wrap,MaxLength=3000};
            var status=new TextBlock{TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,10,0,10),Text="已就緒 · "+endpoint.AbsoluteUri};
            top.Children.Add(mode);top.Children.Add(new TextBlock{Text="補充要求、翻譯語言、原草稿或問題",Margin=new Thickness(0,8,0,4)});top.Children.Add(input);top.Children.Add(status);
            var actions=new WrapPanel();DockPanel.SetDock(actions,Dock.Bottom);host.Children.Add(actions);
            var result=new TextBox{AcceptsReturn=true,TextWrapping=TextWrapping.Wrap,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,Padding=new Thickness(10)};host.Children.Add(result);
            var run=new Button{Content="分析",MinWidth=84,Height=44};var cancel=new Button{Content="取消",MinWidth=84,Height=44,IsEnabled=false};var use=new Button{Content="使用結果",MinWidth=144,Height=44,IsEnabled=false};
            actions.Children.Add(run);actions.Children.Add(cancel);actions.Children.Add(use);
            CancellationTokenSource pending=null;
            cancel.Click+=(s,e)=>{if(pending!=null)pending.Cancel();};
            sheet.Closed+=(s,e)=>{if(pending!=null)pending.Cancel();};
            mode.SelectionChanged+=(s,e)=>{result.Clear();use.IsEnabled=false;};
            run.Click+=async (s,e)=>{
                var index=mode.SelectedIndex;
                var key=MailThreads.KeyOf(mail);
                var group=index==7&&!string.IsNullOrEmpty(key)?_items.Select(x=>x.Mail).Where(x=>x.StoreId==mail.StoreId&&MailThreads.KeyOf(x)==key).OrderByDescending(x=>x.ReceivedOn).ToArray():new[]{mail};
                if(group.Length==0||group.Length>20){status.Text="請選擇含 1 至 20 封郵件的對話。";return;}
                var consent="傳送主旨、正文（合計最多 24,000 字）及補充要求至：\n"+endpoint.AbsoluteUri+"\n不含附件。正文可能包含引文。\n"+group.Length+" 封：\n"+string.Join("\n",group.Select(x=>x.ReceivedOn.ToString("g")+"  "+x.Subject));
                if(MessageBox.Show(sheet,consent,"確認送出",MessageBoxButton.YesNo,MessageBoxImage.Question,MessageBoxResult.No)!=MessageBoxResult.Yes)return;
                var cts=pending=new CancellationTokenSource();var token=cts.Token;
                mode.IsEnabled=input.IsEnabled=run.IsEnabled=use.IsEnabled=false;cancel.IsEnabled=true;result.Clear();status.Text="讀取郵件…";
                try{
                    string body=await Task.Run(()=>ComSta.Run(()=>{
                        var parts=new System.Text.StringBuilder();
                        foreach(var x in group){token.ThrowIfCancellationRequested();var raw=OutlookComMailReader.ReadOrDraft(x,null);if(string.IsNullOrWhiteSpace(raw))throw new InvalidOperationException();int limit=24000/group.Length;parts.AppendLine(raw.Length>limit?raw.Substring(0,limit)+" [截斷]":raw);}
                        return parts.ToString();}));
                    token.ThrowIfCancellationRequested();status.Text="處理中…";
                    var req=new AiRequest{Subject=mail.Subject,Body=body,Instruction=mode.SelectedItem+"。以 "+_settings.Language+" 回答，指定翻譯語言時依指定語言。"+input.Text,Cancellation=token};
                    var answer=await Task.Run(()=>ai.Suggest(req));token.ThrowIfCancellationRequested();
                    if(!answer.Success){status.Text=answer.ErrorKey=="ai.auth"?"認證失敗，請檢查金鑰。":answer.ErrorKey=="ai.rate"?"服務流量受限，請稍後再試。":Strings.T(answer.ErrorKey);return;}
                    result.Text=answer.Text;status.Text=body.Contains("[截斷]")?"已完成，部分正文因長度限制截斷。":"已完成，請核對結果。";
                    use.Content=index==2?"編輯待辦":index==4||index==9?"在 Outlook 編輯":"複製";use.IsEnabled=true;
                }catch(OperationCanceledException){status.Text="已取消";}catch(Exception){status.Text=token.IsCancellationRequested?"已取消":"無法讀取原信或取得回應，請重試。";}
                finally{pending=null;cts.Dispose();mode.IsEnabled=input.IsEnabled=run.IsEnabled=true;cancel.IsEnabled=false;}
            };
            use.Click+=async (s,e)=>{
                var value=result.Text.Trim();if(value.Length==0)return;
                if(mode.SelectedIndex==2){sheet.Close();OpenTodoComposer(value,mail);return;}
                try{
                    if(mode.SelectedIndex!=4&&mode.SelectedIndex!=9){Clipboard.SetText(value);return;}
                    if(MessageBox.Show(sheet,"開啟 Outlook 回覆編輯器？請自行確認收件者和內容後寄出。","回覆草稿",MessageBoxButton.YesNo,MessageBoxImage.Question,MessageBoxResult.No)!=MessageBoxResult.Yes)return;
                    use.IsEnabled=false;await Task.Run(()=>ComSta.Run(()=>OutlookComMailReader.ReadOrDraft(mail,value)));status.Text="已開啟草稿，尚未寄出。";
                }catch(Exception){status.Text="操作失敗，請手動複製文字。";}finally{use.IsEnabled=true;}
            };
            sheet.Content=host;sheet.ShowDialog();
        }
    }
}
