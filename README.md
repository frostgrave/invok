## Формулы Excel

```excel
="INSERT INTO Product_name (product_name) VALUES (N'"&B3&"');"
="INSERT INTO НазваниеТаблицы (столбец1, столбец2, столбец3) VALUES (N'" & A2 & "', " & B2 & ", '" & ТЕКСТ(C2; "ДД.ММ.ГГГГ") & "');"
=ИНДЕКС($A$2:$A$10; ПОИСКПОЗ(E2; $B$2:$B$10; 0))
```

## Фрагмент C# — авторизация

```csharp
        private void BTNLogin_Click(object sender, RoutedEventArgs e)
        {
            string ClkLog = TXTLogin.Text.Trim();
            if (string.IsNullOrEmpty(ClkLog))
            {
                MessageBox.Show("ddd");
                return;
            }
            try
            {
                using (var db = new MAGAZIN_OBEntities2())
                {
                    var User = db.User.FirstOrDefault(u => u.login == ClkLog);
                    if (User != null)
                    {
                        MainWindow main = new MainWindow();
                        main.Show();
                        this.Close();
                    }
                    else
                    {
                        MessageBox.Show("Пользователь с таким логином не найден");
                        return;
                    }
                }
            }
            catch(Exception ex) {
                {
                    MessageBox.Show("Ошибка при подключении к БД");
                }
private void Button_Click(object sender, RoutedEventArgs e) { SecondWindow secondWindow = new SecondWindow(); secondWindow.Show(); this.Close(); }
```

## 1. MainWindow.xaml

Полный XAML главного окна: авторизация, каталог, корзина и вкладка заказов. Вставить целиком в MainWindow.xaml.

```xml
<Window x:Class="ChudoObuv.MainWindow"
        xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Чудо Обувь" Height="820" Width="1280"
        MinHeight="700" MinWidth="1050"
        WindowStartupLocation="CenterScreen"
        Background="#F4F8F5"
        Loaded="Window_Loaded">
 
    <Window.Resources>
        <Style TargetType="Button">
            <Setter Property="Padding" Value="12,7"/>
            <Setter Property="Margin" Value="4"/>
            <Setter Property="Background" Value="#168C83"/>
            <Setter Property="Foreground" Value="White"/>
            <Setter Property="BorderBrush" Value="#168C83"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="Cursor" Value="Hand"/>
        </Style>
        <Style TargetType="TextBox">
            <Setter Property="Padding" Value="7,5"/>
            <Setter Property="Margin" Value="4"/>
            <Setter Property="MinHeight" Value="30"/>
        </Style>
        <Style TargetType="ComboBox">
            <Setter Property="Padding" Value="6,4"/>
            <Setter Property="Margin" Value="4"/>
            <Setter Property="MinHeight" Value="30"/>
        </Style>
        <Style TargetType="DataGrid">
            <Setter Property="AutoGenerateColumns" Value="False"/>
            <Setter Property="CanUserAddRows" Value="False"/>
            <Setter Property="IsReadOnly" Value="True"/>
            <Setter Property="HeadersVisibility" Value="Column"/>
            <Setter Property="GridLinesVisibility" Value="Horizontal"/>
            <Setter Property="AlternatingRowBackground" Value="#F0F7F4"/>
            <Setter Property="RowBackground" Value="White"/>
            <Setter Property="BorderBrush" Value="#D8E5DE"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Margin" Value="4"/>
        </Style>
    </Window.Resources>
 
    <Grid>
        <Grid.RowDefinitions>
            <RowDefinition Height="66"/>
            <RowDefinition Height="*"/>
        </Grid.RowDefinitions>
 
        <!-- Верхняя панель и авторизация -->
        <Border Grid.Row="0" Background="#DDF1E8" BorderBrush="#C5DED2" BorderThickness="0,0,0,1">
            <Grid Margin="12,5">
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
                    <TextBlock Text="ЧУДО ОБУВЬ" FontSize="23" FontWeight="Bold" Foreground="#176B62" VerticalAlignment="Center"/>
                    <TextBlock Text="  |  каталог и заказы" FontSize="14" Foreground="#4F766C" VerticalAlignment="Center"/>
                </StackPanel>
 
                <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center" x:Name="LoginPanel">
                    <TextBlock Text="Логин:" VerticalAlignment="Center" Margin="4"/>
                    <TextBox x:Name="LoginBox" Width="170" ToolTip="Введите логин из таблицы User"/>
                    <Button Content="Войти" Click="LoginButton_Click"/>
                    <Button Content="Гость" Background="#647B75" BorderBrush="#647B75" Click="GuestButton_Click"/>
                </StackPanel>
 
                <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center" x:Name="CurrentUserPanel" Visibility="Collapsed">
                    <TextBlock x:Name="CurrentUserText" FontWeight="SemiBold" Foreground="#176B62" VerticalAlignment="Center" Margin="6"/>
                    <Button Content="Выйти" Background="#647B75" BorderBrush="#647B75" Click="LogoutButton_Click"/>
                </StackPanel>
            </Grid>
        </Border>
 
        <TabControl Grid.Row="1" x:Name="MainTabs" Margin="8">
            <!-- КАТАЛОГ -->
            <TabItem Header="Каталог" x:Name="CatalogTab">
                <Grid Margin="8">
                    <Grid.RowDefinitions>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="*"/>
                        <RowDefinition Height="165"/>
                        <RowDefinition Height="Auto"/>
                    </Grid.RowDefinitions>
 
                    <Border Grid.Row="0" Background="#EAF4EF" CornerRadius="5" Padding="6" Margin="3">
                        <WrapPanel VerticalAlignment="Center">
                            <TextBlock Text="Поиск:" VerticalAlignment="Center" Margin="5"/>
                            <TextBox x:Name="SearchBox" Width="250" ToolTip="Название, описание или производство"/>
                            <TextBlock Text="Категория:" VerticalAlignment="Center" Margin="5"/>
                            <ComboBox x:Name="CategoryComboBox" Width="180" DisplayMemberPath="Name" SelectedValuePath="Id" SelectionChanged="Filter_Changed"/>
                            <TextBlock Text="Сортировка:" VerticalAlignment="Center" Margin="5"/>
                            <ComboBox x:Name="SortComboBox" Width="175" SelectionChanged="Filter_Changed">
                                <ComboBoxItem Content="По названию" Tag="name" IsSelected="True"/>
                                <ComboBoxItem Content="Цена: сначала дешевле" Tag="priceAsc"/>
                                <ComboBoxItem Content="Цена: сначала дороже" Tag="priceDesc"/>
                            </ComboBox>
                            <Button Content="Найти" Click="SearchButton_Click"/>
                            <Button Content="Сбросить" Background="#647B75" BorderBrush="#647B75" Click="ResetFiltersButton_Click"/>
                        </WrapPanel>
                    </Border>
 
                    <Grid Grid.Row="1" Margin="2">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="2.1*"/>
                            <ColumnDefinition Width="1.1*"/>
                        </Grid.ColumnDefinitions>
                        <DataGrid x:Name="ProductGrid" Grid.Column="0" SelectionChanged="ProductGrid_SelectionChanged">
                            <DataGrid.Columns>
                                <DataGridTextColumn Header="Модель" Binding="{Binding ProductName}" Width="2.2*"/>
                                <DataGridTextColumn Header="Категория" Binding="{Binding Category}" Width="*"/>
                                <DataGridTextColumn Header="Подкатегория" Binding="{Binding SubCategory}" Width="*"/>
                                <DataGridTextColumn Header="Производство" Binding="{Binding Production}" Width="*"/>
                                <DataGridTextColumn Header="Цена, руб." Binding="{Binding Price}" Width="85"/>
                                <DataGridTextColumn Header="Остаток" Binding="{Binding TotalAvailable}" Width="75"/>
                            </DataGrid.Columns>
                        </DataGrid>
 
                        <Border Grid.Column="1" Background="White" BorderBrush="#D8E5DE" BorderThickness="1" CornerRadius="5" Margin="4" Padding="10">
                            <ScrollViewer VerticalScrollBarVisibility="Auto">
                                <StackPanel>
                                    <TextBlock Text="Информация о товаре" FontSize="17" FontWeight="Bold" Foreground="#176B62" Margin="3,0,3,7"/>
                                    <Image x:Name="ProductImage" Height="125" Stretch="Uniform" Margin="3"/>
                                    <TextBlock x:Name="ProductNameText" FontSize="15" FontWeight="Bold" TextWrapping="Wrap" Margin="3"/>
                                    <TextBlock x:Name="ProductDescriptionText" TextWrapping="Wrap" Margin="3" Foreground="#4D5B55"/>
                                    <TextBlock x:Name="ProductCompoundText" TextWrapping="Wrap" Margin="3" Foreground="#4D5B55"/>
                                    <TextBlock x:Name="ProductPriceText" FontSize="15" FontWeight="Bold" Foreground="#176B62" Margin="3"/>
                                    <TextBlock Text="Размер:" Margin="3,8,3,0"/>
                                    <ComboBox x:Name="ProductSizeComboBox" DisplayMemberPath="Display" SelectedValuePath="Id"/>
                                    <TextBlock Text="Количество:" Margin="3,4,3,0"/>
                                    <TextBox x:Name="ProductQuantityBox" Text="1" Width="80" HorizontalAlignment="Left"/>
                                    <Button x:Name="AddToCartButton" Content="Добавить в корзину" Click="AddToCartButton_Click"/>
                                    <TextBlock x:Name="StockHintText" Foreground="#B54B43" TextWrapping="Wrap" Margin="4"/>
                                </StackPanel>
                            </ScrollViewer>
                        </Border>
                    </Grid>
 
                    <GroupBox Grid.Row="2" Header="Корзина" Margin="3" Padding="4">
                        <Grid>
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="*"/>
                                <ColumnDefinition Width="Auto"/>
                            </Grid.ColumnDefinitions>
                            <DataGrid x:Name="CartGrid" Grid.Column="0" SelectionChanged="CartGrid_SelectionChanged">
                                <DataGrid.Columns>
                                    <DataGridTextColumn Header="Модель" Binding="{Binding ProductName}" Width="2*"/>
                                    <DataGridTextColumn Header="Размер" Binding="{Binding Size}" Width="80"/>
                                    <DataGridTextColumn Header="Количество" Binding="{Binding Quantity}" Width="100"/>
                                    <DataGridTextColumn Header="Цена, руб." Binding="{Binding UnitPrice}" Width="100"/>
                                    <DataGridTextColumn Header="Сумма, руб." Binding="{Binding LineTotal}" Width="120"/>
                                </DataGrid.Columns>
                            </DataGrid>
                            <StackPanel Grid.Column="1" Width="175" VerticalAlignment="Center">
                                <TextBlock Text="Количество выбранной позиции:" TextWrapping="Wrap" Margin="4"/>
                                <TextBox x:Name="CartQuantityBox" Text="1"/>
                                <Button Content="Изменить количество" Click="UpdateCartButton_Click"/>
                                <Button Content="Удалить из корзины" Background="#A94F49" BorderBrush="#A94F49" Click="RemoveCartButton_Click"/>
                                <TextBlock x:Name="CartTotalText" FontWeight="Bold" FontSize="15" Foreground="#176B62" Margin="5" Text="Итого: 0 руб."/>
                            </StackPanel>
                        </Grid>
                    </GroupBox>
 
                    <Border Grid.Row="3" Background="#EAF4EF" CornerRadius="5" Padding="5" Margin="3">
                        <Grid>
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="Auto"/>
                                <ColumnDefinition Width="*"/>
                                <ColumnDefinition Width="Auto"/>
                                <ColumnDefinition Width="*"/>
                                <ColumnDefinition Width="Auto"/>
                                <ColumnDefinition Width="*"/>
                                <ColumnDefinition Width="Auto"/>
                            </Grid.ColumnDefinitions>
                            <TextBlock Text="Клиент:" VerticalAlignment="Center" Margin="4"/>
                            <TextBox x:Name="CustomerSurnameBox" Grid.Column="1" ToolTip="Фамилия клиента"/>
                            <TextBox x:Name="CustomerNameBox" Grid.Column="3" ToolTip="Имя клиента"/>
                            <TextBlock Grid.Column="2" Text="Имя:" VerticalAlignment="Center" Margin="4"/>
                            <TextBlock Grid.Column="4" Text="Отчество:" VerticalAlignment="Center" Margin="4"/>
                            <TextBox x:Name="CustomerMiddleNameBox" Grid.Column="5" ToolTip="Отчество клиента"/>
                            <Button x:Name="PlaceOrderButton" Grid.Column="6" Content="Оформить заказ" Click="PlaceOrderButton_Click"/>
                        </Grid>
                    </Border>
                </Grid>
            </TabItem>
 
            <!-- ЗАКАЗЫ: доступ только менеджеру и администратору -->
            <TabItem Header="Заказы" x:Name="OrdersTab" Visibility="Collapsed">
                <Grid Margin="8">
                    <Grid.RowDefinitions>
                        <RowDefinition Height="2*"/>
                        <RowDefinition Height="1.2*"/>
                        <RowDefinition Height="Auto"/>
                    </Grid.RowDefinitions>
                    <Grid Grid.Row="0">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="1.05*"/>
                            <ColumnDefinition Width="1.35*"/>
                        </Grid.ColumnDefinitions>
                        <GroupBox Header="Список заказов" Margin="3">
                            <DataGrid x:Name="OrderGrid" SelectionChanged="OrderGrid_SelectionChanged">
                                <DataGrid.Columns>
                                    <DataGridTextColumn Header="№" Binding="{Binding OrderNumber}" Width="55"/>
                                    <DataGridTextColumn Header="Дата" Binding="{Binding OrderDate, StringFormat={}{0:dd.MM.yyyy}}" Width="100"/>
                                    <DataGridTextColumn Header="ФИО клиента" Binding="{Binding CustomerFullName}" Width="*"/>
                                    <DataGridTextColumn Header="Пар" Binding="{Binding PairCount}" Width="60"/>
                                    <DataGridTextColumn Header="Сумма, руб." Binding="{Binding Total}" Width="110"/>
                                </DataGrid.Columns>
                            </DataGrid>
                        </GroupBox>
                        <GroupBox Grid.Column="1" Header="Состав выбранного заказа" Margin="3">
                            <DataGrid x:Name="OrderLinesGrid" SelectionChanged="OrderLinesGrid_SelectionChanged">
                                <DataGrid.Columns>
                                    <DataGridTextColumn Header="Модель" Binding="{Binding ProductName}" Width="2*"/>
                                    <DataGridTextColumn Header="Размер" Binding="{Binding Size}" Width="75"/>
                                    <DataGridTextColumn Header="Количество" Binding="{Binding Quantity}" Width="95"/>
                                    <DataGridTextColumn Header="Цена за пару" Binding="{Binding UnitPrice}" Width="105"/>
                                    <DataGridTextColumn Header="Сумма" Binding="{Binding LineTotal}" Width="105"/>
                                </DataGrid.Columns>
                            </DataGrid>
                        </GroupBox>
                    </Grid>
 
                    <Border Grid.Row="1" Background="#EAF4EF" BorderBrush="#D1E4D9" BorderThickness="1" CornerRadius="5" Margin="3" Padding="8" x:Name="OrderEditPanel" Visibility="Collapsed">
                        <Grid>
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="1.2*"/>
                                <ColumnDefinition Width="1.8*"/>
                            </Grid.ColumnDefinitions>
                            <StackPanel Grid.Column="0">
                                <TextBlock Text="Редактирование заказа (администратор)" FontWeight="Bold" FontSize="15" Foreground="#176B62" Margin="4"/>
                                <WrapPanel>
                                    <TextBlock Text="Дата:" VerticalAlignment="Center" Margin="4"/>
                                    <DatePicker x:Name="EditOrderDatePicker" Width="140" Margin="4"/>
                                </WrapPanel>
                                <WrapPanel>
                                    <TextBox x:Name="EditSurnameBox" Width="145" ToolTip="Фамилия клиента"/>
                                    <TextBox x:Name="EditNameBox" Width="130" ToolTip="Имя клиента"/>
                                    <TextBox x:Name="EditMiddleNameBox" Width="145" ToolTip="Отчество клиента"/>
                                </WrapPanel>
                                <Button Content="Сохранить данные заказа" Click="SaveOrderHeaderButton_Click" HorizontalAlignment="Left"/>
                            </StackPanel>
                            <StackPanel Grid.Column="1">
                                <TextBlock Text="Изменить выбранную позицию заказа" FontWeight="Bold" FontSize="15" Foreground="#176B62" Margin="4"/>
                                <WrapPanel>
                                    <TextBlock Text="Количество:" VerticalAlignment="Center" Margin="4"/>
                                    <TextBox x:Name="EditLineQuantityBox" Width="75"/>
                                    <TextBlock Text="Цена за пару:" VerticalAlignment="Center" Margin="4"/>
                                    <TextBox x:Name="EditLinePriceBox" Width="100"/>
                                    <Button Content="Сохранить позицию" Click="SaveOrderLineButton_Click"/>
                                    <Button Content="Удалить позицию" Background="#A94F49" BorderBrush="#A94F49" Click="DeleteOrderLineButton_Click"/>
                                </WrapPanel>
                                <TextBlock Text="При увеличении количества проверяется и уменьшается складской остаток; при уменьшении или удалении позиции товар возвращается на склад." TextWrapping="Wrap" Foreground="#53665D" Margin="5"/>
                            </StackPanel>
                        </Grid>
                    </Border>
 
                    <StackPanel Grid.Row="2" Orientation="Horizontal" HorizontalAlignment="Right">
                        <Button Content="Обновить список" Background="#647B75" BorderBrush="#647B75" Click="RefreshOrdersButton_Click"/>
                        <Button x:Name="DeleteOrderButton" Content="Удалить выбранный заказ" Background="#A94F49" BorderBrush="#A94F49" Click="DeleteOrderButton_Click"/>
                    </StackPanel>
                </Grid>
            </TabItem>
        </TabControl>
    </Grid>
</Window>
```

## 2. MainWindow.xaml.cs

Полный C# code-behind: работа с SQL Server, логин и роли, каталог, корзина, оформление и управление заказами. Вставить целиком в MainWindow.xaml.cs.

```csharp
using System;
using System.Collections.ObjectModel;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media.Imaging;
 
namespace ChudoObuv
{
    public partial class MainWindow : Window
    {
        // ВАЖНО: если SQL Server установлен как SQLEXPRESS, замените Data Source=.
        // на Data Source=.\SQLEXPRESS. Для LocalDB используйте строку из инструкции в Word.
        private const string ConnectionString =
            @"Data Source=.;Initial Catalog=MAGAZIN_OB;Integrated Security=True;TrustServerCertificate=True;";
 
        private readonly ObservableCollection<CartItem> _cart = new ObservableCollection<CartItem>();
        private UserInfo _currentUser;
        private ProductInfo _selectedProduct;
        private bool _initializing;
 
        private bool IsAdministrator
        {
            get { return _currentUser != null && _currentUser.Role.IndexOf("Администратор", StringComparison.OrdinalIgnoreCase) >= 0; }
        }
 
        private bool IsManager
        {
            get { return _currentUser != null && _currentUser.Role.IndexOf("Менеджер", StringComparison.OrdinalIgnoreCase) >= 0; }
        }
 
        private bool CanManageOrders
        {
            get { return IsAdministrator || IsManager; }
        }
 
        public MainWindow()
        {
            InitializeComponent();
            CartGrid.ItemsSource = _cart;
        }
 
        private SqlConnection CreateConnection()
        {
            return new SqlConnection(ConnectionString);
        }
 
        private void Window_Loaded(object sender, RoutedEventArgs e)
        {
            try
            {
                _initializing = true;
                LoadCategories();
                CategoryComboBox.SelectedIndex = 0;
                SortComboBox.SelectedIndex = 0;
                _initializing = false;
 
                EnterGuestMode();
                LoadCatalog();
            }
            catch (Exception ex)
            {
                _initializing = false;
                MessageBox.Show(
                    "Не удалось подключиться к базе MAGAZIN_OB.\n\n" + ex.Message +
                    "\n\nПроверьте, что SQL Server запущен, база создана и строка подключения в MainWindow.xaml.cs указана правильно.",
                    "Ошибка подключения", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
 
        // -------------------- ВХОД И РОЛИ --------------------
 
        private void LoginButton_Click(object sender, RoutedEventArgs e)
        {
            string login = LoginBox.Text.Trim();
            if (string.IsNullOrWhiteSpace(login))
            {
                MessageBox.Show("Введите логин из таблицы пользователей.", "Авторизация",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
 
            const string sql = @"
SELECT u.id_user, u.[login], u.surname, u.[name], u.middle_name, r.[role]
FROM [User] AS u
INNER JOIN [Role] AS r ON r.id_role = u.id_role
WHERE u.[login] = @login;";
 
            try
            {
                using (SqlConnection connection = CreateConnection())
                using (SqlCommand command = new SqlCommand(sql, connection))
                {
                    command.Parameters.Add("@login", SqlDbType.NVarChar, 100).Value = login;
                    connection.Open();
 
                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        if (!reader.Read())
                        {
                            MessageBox.Show("Пользователь с таким логином не найден в базе данных.",
                                "Авторизация", MessageBoxButton.OK, MessageBoxImage.Warning);
                            return;
                        }
 
                        _currentUser = new UserInfo
                        {
                            Id = Convert.ToInt32(reader["id_user"]),
                            Login = Convert.ToString(reader["login"]),
                            Surname = Convert.ToString(reader["surname"]),
                            Name = Convert.ToString(reader["name"]),
                            MiddleName = reader["middle_name"] == DBNull.Value ? "" : Convert.ToString(reader["middle_name"]),
                            Role = Convert.ToString(reader["role"])
                        };
                    }
                }
 
                ApplyRoleInterface();
                LoadCatalog();
                if (CanManageOrders)
                    LoadOrders();
 
                MessageBox.Show("Вход выполнен. Ваша роль: " + _currentUser.Role,
                    "Авторизация", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка входа: " + ex.Message, "Ошибка",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
 
        private void GuestButton_Click(object sender, RoutedEventArgs e)
        {
            EnterGuestMode();
            LoadCatalog();
        }
 
        private void LogoutButton_Click(object sender, RoutedEventArgs e)
        {
            EnterGuestMode();
            LoadCatalog();
        }
 
        private void EnterGuestMode()
        {
            _currentUser = null;
            LoginPanel.Visibility = Visibility.Visible;
            CurrentUserPanel.Visibility = Visibility.Collapsed;
            LoginBox.Clear();
 
            // При выходе возвращаем полный каталог, а не последний фильтр предыдущего пользователя.
            _initializing = true;
            SearchBox.Clear();
            if (CategoryComboBox.Items.Count > 0)
                CategoryComboBox.SelectedIndex = 0;
            if (SortComboBox.Items.Count > 0)
                SortComboBox.SelectedIndex = 0;
            _initializing = false;
            MainTabs.SelectedItem = CatalogTab;
 
            ApplyRoleInterface();
            _cart.Clear();
            RefreshCartTotal();
            CustomerSurnameBox.Clear();
            CustomerNameBox.Clear();
            CustomerMiddleNameBox.Clear();
            OrderGrid.ItemsSource = null;
            OrderLinesGrid.ItemsSource = null;
        }
 
        private void ApplyRoleInterface()
        {
            bool signedIn = _currentUser != null;
            bool staff = CanManageOrders;
 
            SearchBox.IsEnabled = signedIn;
            CategoryComboBox.IsEnabled = signedIn;
            SortComboBox.IsEnabled = signedIn;
            AddToCartButton.IsEnabled = signedIn;
            ProductSizeComboBox.IsEnabled = signedIn;
            ProductQuantityBox.IsEnabled = signedIn;
            PlaceOrderButton.IsEnabled = signedIn;
 
            OrdersTab.Visibility = staff ? Visibility.Visible : Visibility.Collapsed;
            DeleteOrderButton.Visibility = staff ? Visibility.Visible : Visibility.Collapsed;
            OrderEditPanel.Visibility = IsAdministrator ? Visibility.Visible : Visibility.Collapsed;
 
            if (signedIn)
            {
                LoginPanel.Visibility = Visibility.Collapsed;
                CurrentUserPanel.Visibility = Visibility.Visible;
                CurrentUserText.Text = _currentUser.Surname + " " + _currentUser.Name + " — " + _currentUser.Role;
 
                CustomerSurnameBox.Text = _currentUser.Surname;
                CustomerNameBox.Text = _currentUser.Name;
                CustomerMiddleNameBox.Text = _currentUser.MiddleName;
 
                // Обычный авторизованный пользователь оформляет заказ от своего имени.
                // Менеджер и администратор могут указывать другого клиента.
                bool customerCanBeChanged = staff;
                CustomerSurnameBox.IsReadOnly = !customerCanBeChanged;
                CustomerNameBox.IsReadOnly = !customerCanBeChanged;
                CustomerMiddleNameBox.IsReadOnly = !customerCanBeChanged;
            }
            else
            {
                LoginPanel.Visibility = Visibility.Visible;
                CurrentUserPanel.Visibility = Visibility.Collapsed;
                CustomerSurnameBox.IsReadOnly = true;
                CustomerNameBox.IsReadOnly = true;
                CustomerMiddleNameBox.IsReadOnly = true;
            }
        }
 
        // -------------------- СПРАВОЧНИКИ И КАТАЛОГ --------------------
 
        private void LoadCategories()
        {
            ObservableCollection<CategoryOption> categories = new ObservableCollection<CategoryOption>();
            categories.Add(new CategoryOption { Id = 0, Name = "Все категории" });
 
            using (SqlConnection connection = CreateConnection())
            using (SqlCommand command = new SqlCommand(
                "SELECT id_category, category FROM Category ORDER BY category;", connection))
            {
                connection.Open();
                using (SqlDataReader reader = command.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        categories.Add(new CategoryOption
                        {
                            Id = Convert.ToInt32(reader["id_category"]),
                            Name = Convert.ToString(reader["category"])
                        });
                    }
                }
            }
 
            CategoryComboBox.ItemsSource = categories;
        }
 
        private void Filter_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (!_initializing && IsLoaded)
                LoadCatalog();
        }
 
        private void SearchButton_Click(object sender, RoutedEventArgs e)
        {
            LoadCatalog();
        }
 
        private void ResetFiltersButton_Click(object sender, RoutedEventArgs e)
        {
            SearchBox.Clear();
            if (CategoryComboBox.Items.Count > 0)
                CategoryComboBox.SelectedIndex = 0;
            SortComboBox.SelectedIndex = 0;
            LoadCatalog();
        }
 
        private void LoadCatalog()
        {
            const string sql = @"
SELECT
    p.id_product_name,
    pn.product_name,
    c.category,
    sc.subcategory,
    pr.production,
    p.images,
    p.[description],
    p.compound,
    p.price,
    COALESCE(SUM(si.count_to_order), 0) AS total_available
FROM Products AS p
INNER JOIN Product_name AS pn ON pn.id_product_name = p.id_product_name
INNER JOIN Category AS c ON c.id_category = p.id_category
INNER JOIN SubCategory AS sc ON sc.id_subcategory = p.id_subcategory
INNER JOIN Production AS pr ON pr.id_production = p.id_production
LEFT JOIN StockItem AS si ON si.id_product_name = p.id_product_name
WHERE
    (@search = N'' OR pn.product_name LIKE @pattern OR p.[description] LIKE @pattern OR pr.production LIKE @pattern)
    AND (@categoryId = 0 OR p.id_category = @categoryId)
GROUP BY p.id_product_name, pn.product_name, c.category, sc.subcategory,
         pr.production, p.images, p.[description], p.compound, p.price
ORDER BY ";
 
            string sort = "pn.product_name ASC";
            ComboBoxItem sortItem = SortComboBox.SelectedItem as ComboBoxItem;
            if (sortItem != null)
            {
                string tag = Convert.ToString(sortItem.Tag);
                if (tag == "priceAsc") sort = "p.price ASC, pn.product_name ASC";
                else if (tag == "priceDesc") sort = "p.price DESC, pn.product_name ASC";
            }
 
            string search = SearchBox.IsEnabled ? SearchBox.Text.Trim() : "";
            int categoryId = 0;
            if (CategoryComboBox.SelectedValue != null)
                int.TryParse(CategoryComboBox.SelectedValue.ToString(), out categoryId);
 
            ObservableCollection<ProductInfo> products = new ObservableCollection<ProductInfo>();
            try
            {
                using (SqlConnection connection = CreateConnection())
                using (SqlCommand command = new SqlCommand(sql + sort + ";", connection))
                {
                    command.Parameters.Add("@search", SqlDbType.NVarChar, 200).Value = search;
                    command.Parameters.Add("@pattern", SqlDbType.NVarChar, 202).Value = "%" + search + "%";
                    command.Parameters.Add("@categoryId", SqlDbType.Int).Value = categoryId;
                    connection.Open();
 
                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            products.Add(new ProductInfo
                            {
                                Id = Convert.ToInt32(reader["id_product_name"]),
                                ProductName = Convert.ToString(reader["product_name"]),
                                Category = Convert.ToString(reader["category"]),
                                SubCategory = Convert.ToString(reader["subcategory"]),
                                Production = Convert.ToString(reader["production"]),
                                ImageFile = Convert.ToString(reader["images"]),
                                Description = Convert.ToString(reader["description"]),
                                Compound = Convert.ToString(reader["compound"]),
                                Price = Convert.ToInt32(reader["price"]),
                                TotalAvailable = Convert.ToInt32(reader["total_available"])
                            });
                        }
                    }
                }
 
                ProductGrid.ItemsSource = products;
                ClearProductDetails();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Не удалось загрузить каталог: " + ex.Message,
                    "Ошибка базы данных", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
 
        private void ProductGrid_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            _selectedProduct = ProductGrid.SelectedItem as ProductInfo;
            if (_selectedProduct == null)
            {
                ClearProductDetails();
                return;
            }
 
            ProductNameText.Text = _selectedProduct.ProductName;
            ProductDescriptionText.Text = _selectedProduct.Description;
            ProductCompoundText.Text = "Состав: " + _selectedProduct.Compound;
            ProductPriceText.Text = "Цена: " + _selectedProduct.Price.ToString("N0", CultureInfo.GetCultureInfo("ru-RU")) + " руб.";
            StockHintText.Text = "Всего доступно пар: " + _selectedProduct.TotalAvailable;
            ProductQuantityBox.Text = "1";
            LoadProductImage(_selectedProduct.ImageFile);
            LoadSizes(_selectedProduct.Id);
        }
 
        private void ClearProductDetails()
        {
            _selectedProduct = null;
            ProductNameText.Text = "Выберите модель в каталоге";
            ProductDescriptionText.Text = "";
            ProductCompoundText.Text = "";
            ProductPriceText.Text = "";
            StockHintText.Text = "";
            ProductImage.Source = null;
            ProductSizeComboBox.ItemsSource = null;
        }
 
        private void LoadProductImage(string imageFile)
        {
            ProductImage.Source = null;
            if (string.IsNullOrWhiteSpace(imageFile))
                return;
 
            string baseFolder = AppDomain.CurrentDomain.BaseDirectory;
            string[] candidates = new string[]
            {
                Path.Combine(baseFolder, "Images", imageFile),
                Path.Combine(baseFolder, "assets", "products", imageFile),
                Path.Combine(baseFolder, imageFile)
            };
 
            foreach (string path in candidates)
            {
                if (!File.Exists(path))
                    continue;
 
                BitmapImage bitmap = new BitmapImage();
                bitmap.BeginInit();
                bitmap.CacheOption = BitmapCacheOption.OnLoad;
                bitmap.UriSource = new Uri(path, UriKind.Absolute);
                bitmap.EndInit();
                ProductImage.Source = bitmap;
                return;
            }
 
            StockHintText.Text = "Файл изображения не найден. Проверьте папку Images.";
        }
 
        private void LoadSizes(int productId)
        {
            ObservableCollection<StockSize> sizes = new ObservableCollection<StockSize>();
            const string sql = @"
SELECT s.id_size, s.[size], si.count_to_order
FROM StockItem AS si
INNER JOIN [Size] AS s ON s.id_size = si.id_size
WHERE si.id_product_name = @productId AND si.count_to_order > 0
ORDER BY s.[size];";
 
            using (SqlConnection connection = CreateConnection())
            using (SqlCommand command = new SqlCommand(sql, connection))
            {
                command.Parameters.Add("@productId", SqlDbType.Int).Value = productId;
                connection.Open();
                using (SqlDataReader reader = command.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        decimal size = Convert.ToDecimal(reader["size"]);
                        sizes.Add(new StockSize
                        {
                            Id = Convert.ToInt32(reader["id_size"]),
                            Size = size,
                            Available = Convert.ToInt32(reader["count_to_order"]),
                            Display = size.ToString("0.##", CultureInfo.GetCultureInfo("ru-RU")) +
                                      " (в наличии: " + Convert.ToInt32(reader["count_to_order"]) + ")"
                        });
                    }
                }
            }
 
            ProductSizeComboBox.ItemsSource = sizes;
            if (sizes.Count > 0)
                ProductSizeComboBox.SelectedIndex = 0;
            else
                StockHintText.Text = "Нет доступных размеров этой модели.";
        }
 
        // -------------------- КОРЗИНА И ОФОРМЛЕНИЕ --------------------
 
        private void AddToCartButton_Click(object sender, RoutedEventArgs e)
        {
            if (_currentUser == null)
            {
                MessageBox.Show("Чтобы оформить заказ, войдите по логину.", "Корзина",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
 
            if (_selectedProduct == null)
            {
                MessageBox.Show("Сначала выберите модель обуви.", "Корзина",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
 
            StockSize size = ProductSizeComboBox.SelectedItem as StockSize;
            if (size == null)
            {
                MessageBox.Show("У выбранной модели нет доступных размеров.", "Корзина",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
 
            int quantity;
            if (!int.TryParse(ProductQuantityBox.Text, out quantity) || quantity <= 0)
            {
                MessageBox.Show("Введите количество — целое число больше нуля.", "Корзина",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
 
            CartItem existing = FindCartItem(_selectedProduct.Id, size.Id);
            int currentQuantity = existing == null ? 0 : existing.Quantity;
            if (currentQuantity + quantity > size.Available)
            {
                MessageBox.Show("На складе доступно только " + size.Available + " пар этого размера.",
                    "Недостаточно товара", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
 
            if (existing == null)
            {
                _cart.Add(new CartItem
                {
                    ProductId = _selectedProduct.Id,
                    ProductName = _selectedProduct.ProductName,
                    CategoryId = GetProductCategoryId(_selectedProduct.Id),
                    ProductionId = GetProductProductionId(_selectedProduct.Id),
                    SizeId = size.Id,
                    Size = size.Size,
                    Quantity = quantity,
                    Available = size.Available,
                    UnitPrice = _selectedProduct.Price
                });
            }
            else
            {
                existing.Quantity += quantity;
                CartGrid.Items.Refresh();
            }
 
            RefreshCartTotal();
        }
 
        private CartItem FindCartItem(int productId, int sizeId)
        {
            foreach (CartItem item in _cart)
            {
                if (item.ProductId == productId && item.SizeId == sizeId)
                    return item;
            }
            return null;
        }
 
        private int GetProductCategoryId(int productId)
        {
            const string sql = "SELECT id_category FROM Products WHERE id_product_name = @id;";
            using (SqlConnection connection = CreateConnection())
            using (SqlCommand command = new SqlCommand(sql, connection))
            {
                command.Parameters.Add("@id", SqlDbType.Int).Value = productId;
                connection.Open();
                return Convert.ToInt32(command.ExecuteScalar());
            }
        }
 
        private int GetProductProductionId(int productId)
        {
            const string sql = "SELECT id_production FROM Products WHERE id_product_name = @id;";
            using (SqlConnection connection = CreateConnection())
            using (SqlCommand command = new SqlCommand(sql, connection))
            {
                command.Parameters.Add("@id", SqlDbType.Int).Value = productId;
                connection.Open();
                return Convert.ToInt32(command.ExecuteScalar());
            }
        }
 
        private void CartGrid_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            CartItem item = CartGrid.SelectedItem as CartItem;
            if (item != null)
                CartQuantityBox.Text = item.Quantity.ToString();
        }
 
        private void UpdateCartButton_Click(object sender, RoutedEventArgs e)
        {
            CartItem item = CartGrid.SelectedItem as CartItem;
            if (item == null)
            {
                MessageBox.Show("Выберите позицию в корзине.", "Корзина",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
 
            int quantity;
            if (!int.TryParse(CartQuantityBox.Text, out quantity) || quantity <= 0)
            {
                MessageBox.Show("Количество должно быть целым числом больше нуля.", "Корзина",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
 
            if (quantity > item.Available)
            {
                MessageBox.Show("На складе доступно только " + item.Available + " пар.", "Корзина",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
 
            item.Quantity = quantity;
            CartGrid.Items.Refresh();
            RefreshCartTotal();
        }
 
        private void RemoveCartButton_Click(object sender, RoutedEventArgs e)
        {
            CartItem item = CartGrid.SelectedItem as CartItem;
            if (item == null)
            {
                MessageBox.Show("Выберите позицию, которую нужно удалить.", "Корзина",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
 
            _cart.Remove(item);
            RefreshCartTotal();
        }
 
        private void RefreshCartTotal()
        {
            decimal total = 0;
            foreach (CartItem item in _cart)
                total += item.LineTotal;
 
            CartTotalText.Text = "Итого: " + total.ToString("N0", CultureInfo.GetCultureInfo("ru-RU")) + " руб.";
        }
 
        private void PlaceOrderButton_Click(object sender, RoutedEventArgs e)
        {
            if (_currentUser == null)
            {
                MessageBox.Show("Войдите в систему, чтобы оформить заказ.", "Заказ",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
 
            if (_cart.Count == 0)
            {
                MessageBox.Show("Корзина пуста.", "Заказ", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
 
            string surname = CustomerSurnameBox.Text.Trim();
            string name = CustomerNameBox.Text.Trim();
            string middleName = CustomerMiddleNameBox.Text.Trim();
            if (surname.Length == 0 || name.Length == 0)
            {
                MessageBox.Show("Укажите фамилию и имя клиента.", "Заказ",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
 
            int newOrderNumber = 0;
            using (SqlConnection connection = CreateConnection())
            {
                connection.Open();
                SqlTransaction transaction = connection.BeginTransaction(IsolationLevel.Serializable);
                try
                {
                    using (SqlCommand numberCommand = new SqlCommand(
                        "SELECT ISNULL(MAX(order_number), 0) + 1 FROM Orders WITH (UPDLOCK, HOLDLOCK);",
                        connection, transaction))
                    {
                        newOrderNumber = Convert.ToInt32(numberCommand.ExecuteScalar());
                    }
 
                    foreach (CartItem item in _cart)
                    {
                        const string updateStockSql = @"
UPDATE StockItem
SET count_to_order = count_to_order - @quantity
WHERE id_product_name = @productId
  AND id_size = @sizeId
  AND count_to_order >= @quantity;";
 
                        using (SqlCommand stockCommand = new SqlCommand(updateStockSql, connection, transaction))
                        {
                            stockCommand.Parameters.Add("@quantity", SqlDbType.Int).Value = item.Quantity;
                            stockCommand.Parameters.Add("@productId", SqlDbType.Int).Value = item.ProductId;
                            stockCommand.Parameters.Add("@sizeId", SqlDbType.Int).Value = item.SizeId;
                            int affected = stockCommand.ExecuteNonQuery();
                            if (affected != 1)
                                throw new InvalidOperationException("Недостаточно остатка для модели «" + item.ProductName +
                                    ", размер " + item.Size + ". Обновите каталог и проверьте корзину.");
                        }
 
                        const string insertOrderSql = @"
INSERT INTO Orders
(order_number, order_date, surname, [name], middle_name, id_category,
 id_product_name, id_production, id_size, [count], price_to_one)
VALUES
(@orderNumber, @orderDate, @surname, @name, @middleName, @categoryId,
 @productId, @productionId, @sizeId, @quantity, @price);";
 
                        using (SqlCommand insertCommand = new SqlCommand(insertOrderSql, connection, transaction))
                        {
                            insertCommand.Parameters.Add("@orderNumber", SqlDbType.Int).Value = newOrderNumber;
                            insertCommand.Parameters.Add("@orderDate", SqlDbType.Date).Value = DateTime.Today;
                            insertCommand.Parameters.Add("@surname", SqlDbType.NVarChar, 100).Value = surname;
                            insertCommand.Parameters.Add("@name", SqlDbType.NVarChar, 100).Value = name;
                            insertCommand.Parameters.Add("@middleName", SqlDbType.NVarChar, 100).Value =
                                string.IsNullOrWhiteSpace(middleName) ? (object)DBNull.Value : middleName;
                            insertCommand.Parameters.Add("@categoryId", SqlDbType.Int).Value = item.CategoryId;
                            insertCommand.Parameters.Add("@productId", SqlDbType.Int).Value = item.ProductId;
                            insertCommand.Parameters.Add("@productionId", SqlDbType.Int).Value = item.ProductionId;
                            insertCommand.Parameters.Add("@sizeId", SqlDbType.Int).Value = item.SizeId;
                            insertCommand.Parameters.Add("@quantity", SqlDbType.Int).Value = item.Quantity;
                            insertCommand.Parameters.Add("@price", SqlDbType.Int).Value = item.UnitPrice;
                            insertCommand.ExecuteNonQuery();
                        }
                    }
 
                    transaction.Commit();
                }
                catch
                {
                    transaction.Rollback();
                    throw;
                }
            }
 
            _cart.Clear();
            RefreshCartTotal();
            LoadCatalog();
            if (CanManageOrders)
                LoadOrders();
 
            MessageBox.Show("Заказ №" + newOrderNumber + " успешно оформлен.", "Заказ создан",
                MessageBoxButton.OK, MessageBoxImage.Information);
        }
 
        // -------------------- ПРОСМОТР ЗАКАЗОВ --------------------
 
        private void LoadOrders()
        {
            if (!CanManageOrders)
                return;
 
            const string sql = @"
SELECT
    order_number,
    MIN(order_date) AS order_date,
    MAX(surname) AS surname,
    MAX([name]) AS customer_name,
    MAX(middle_name) AS middle_name,
    SUM([count]) AS pair_count,
    SUM([count] * price_to_one) AS total
FROM Orders
GROUP BY order_number
ORDER BY MIN(order_date) DESC, order_number DESC;";
 
            ObservableCollection<OrderSummary> orders = new ObservableCollection<OrderSummary>();
            using (SqlConnection connection = CreateConnection())
            using (SqlCommand command = new SqlCommand(sql, connection))
            {
                connection.Open();
                using (SqlDataReader reader = command.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        orders.Add(new OrderSummary
                        {
                            OrderNumber = Convert.ToInt32(reader["order_number"]),
                            OrderDate = Convert.ToDateTime(reader["order_date"]),
                            Surname = Convert.ToString(reader["surname"]),
                            Name = Convert.ToString(reader["customer_name"]),
                            MiddleName = reader["middle_name"] == DBNull.Value ? "" : Convert.ToString(reader["middle_name"]),
                            PairCount = Convert.ToInt32(reader["pair_count"]),
                            Total = Convert.ToDecimal(reader["total"])
                        });
                    }
                }
            }
 
            OrderGrid.ItemsSource = orders;
            OrderLinesGrid.ItemsSource = null;
            ClearOrderEditor();
        }
 
        private void RefreshOrdersButton_Click(object sender, RoutedEventArgs e)
        {
            LoadOrders();
        }
 
        private void OrderGrid_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            OrderSummary order = OrderGrid.SelectedItem as OrderSummary;
            if (order == null)
            {
                OrderLinesGrid.ItemsSource = null;
                ClearOrderEditor();
                return;
            }
 
            LoadOrderLines(order.OrderNumber);
            if (IsAdministrator)
            {
                EditOrderDatePicker.SelectedDate = order.OrderDate;
                EditSurnameBox.Text = order.Surname;
                EditNameBox.Text = order.Name;
                EditMiddleNameBox.Text = order.MiddleName;
            }
        }
 
        private void LoadOrderLines(int orderNumber)
        {
            const string sql = @"
SELECT o.id_product_name, o.id_size, pn.product_name, s.[size],
       o.[count], o.price_to_one
FROM Orders AS o
INNER JOIN Product_name AS pn ON pn.id_product_name = o.id_product_name
INNER JOIN [Size] AS s ON s.id_size = o.id_size
WHERE o.order_number = @orderNumber
ORDER BY pn.product_name, s.[size];";
 
            ObservableCollection<OrderLine> lines = new ObservableCollection<OrderLine>();
            using (SqlConnection connection = CreateConnection())
            using (SqlCommand command = new SqlCommand(sql, connection))
            {
                command.Parameters.Add("@orderNumber", SqlDbType.Int).Value = orderNumber;
                connection.Open();
                using (SqlDataReader reader = command.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        lines.Add(new OrderLine
                        {
                            ProductId = Convert.ToInt32(reader["id_product_name"]),
                            SizeId = Convert.ToInt32(reader["id_size"]),
                            ProductName = Convert.ToString(reader["product_name"]),
                            Size = Convert.ToDecimal(reader["size"]),
                            Quantity = Convert.ToInt32(reader["count"]),
                            UnitPrice = Convert.ToInt32(reader["price_to_one"])
                        });
                    }
                }
            }
 
            OrderLinesGrid.ItemsSource = lines;
            OrderLinesGrid.SelectedIndex = -1;
        }
 
        private void OrderLinesGrid_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            OrderLine line = OrderLinesGrid.SelectedItem as OrderLine;
            if (line != null && IsAdministrator)
            {
                EditLineQuantityBox.Text = line.Quantity.ToString();
                EditLinePriceBox.Text = line.UnitPrice.ToString();
            }
            else
            {
                EditLineQuantityBox.Clear();
                EditLinePriceBox.Clear();
            }
        }
 
        // -------------------- УПРАВЛЕНИЕ ЗАКАЗАМИ: МЕНЕДЖЕР / АДМИНИСТРАТОР --------------------
 
        private void DeleteOrderButton_Click(object sender, RoutedEventArgs e)
        {
            if (!CanManageOrders)
                return;
 
            OrderSummary order = OrderGrid.SelectedItem as OrderSummary;
            if (order == null)
            {
                MessageBox.Show("Выберите заказ для удаления.", "Заказы",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
 
            MessageBoxResult answer = MessageBox.Show(
                "Удалить заказ №" + order.OrderNumber + "? Количество по его позициям будет возвращено на склад.",
                "Подтверждение удаления", MessageBoxButton.YesNo, MessageBoxImage.Question);
            if (answer != MessageBoxResult.Yes)
                return;
 
            using (SqlConnection connection = CreateConnection())
            {
                connection.Open();
                SqlTransaction transaction = connection.BeginTransaction();
                try
                {
                    const string getLinesSql = @"
SELECT id_product_name, id_size, [count]
FROM Orders WHERE order_number = @orderNumber;";
                    ObservableCollection<StockReturnLine> returnLines = new ObservableCollection<StockReturnLine>();
                    using (SqlCommand getCommand = new SqlCommand(getLinesSql, connection, transaction))
                    {
                        getCommand.Parameters.Add("@orderNumber", SqlDbType.Int).Value = order.OrderNumber;
                        using (SqlDataReader reader = getCommand.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                returnLines.Add(new StockReturnLine
                                {
                                    ProductId = Convert.ToInt32(reader["id_product_name"]),
                                    SizeId = Convert.ToInt32(reader["id_size"]),
                                    Quantity = Convert.ToInt32(reader["count"])
                                });
                            }
                        }
                    }
 
                    foreach (StockReturnLine line in returnLines)
                        ReturnStock(connection, transaction, line.ProductId, line.SizeId, line.Quantity);
 
                    using (SqlCommand deleteCommand = new SqlCommand(
                        "DELETE FROM Orders WHERE order_number = @orderNumber;", connection, transaction))
                    {
                        deleteCommand.Parameters.Add("@orderNumber", SqlDbType.Int).Value = order.OrderNumber;
                        deleteCommand.ExecuteNonQuery();
                    }
 
                    transaction.Commit();
                }
                catch
                {
                    transaction.Rollback();
                    throw;
                }
            }
 
            LoadOrders();
            LoadCatalog();
            MessageBox.Show("Заказ удалён. Товар возвращён на склад.", "Заказы",
                MessageBoxButton.OK, MessageBoxImage.Information);
        }
 
        private void SaveOrderHeaderButton_Click(object sender, RoutedEventArgs e)
        {
            if (!IsAdministrator)
                return;
 
            OrderSummary order = OrderGrid.SelectedItem as OrderSummary;
            if (order == null)
            {
                MessageBox.Show("Выберите заказ.", "Редактирование",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
 
            if (!EditOrderDatePicker.SelectedDate.HasValue ||
                string.IsNullOrWhiteSpace(EditSurnameBox.Text) ||
                string.IsNullOrWhiteSpace(EditNameBox.Text))
            {
                MessageBox.Show("Укажите дату, фамилию и имя клиента.", "Редактирование",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
 
            const string sql = @"
UPDATE Orders
SET order_date = @date,
    surname = @surname,
    [name] = @name,
    middle_name = @middleName
WHERE order_number = @orderNumber;";
 
            using (SqlConnection connection = CreateConnection())
            using (SqlCommand command = new SqlCommand(sql, connection))
            {
                command.Parameters.Add("@date", SqlDbType.Date).Value = EditOrderDatePicker.SelectedDate.Value.Date;
                command.Parameters.Add("@surname", SqlDbType.NVarChar, 100).Value = EditSurnameBox.Text.Trim();
                command.Parameters.Add("@name", SqlDbType.NVarChar, 100).Value = EditNameBox.Text.Trim();
                command.Parameters.Add("@middleName", SqlDbType.NVarChar, 100).Value =
                    string.IsNullOrWhiteSpace(EditMiddleNameBox.Text) ? (object)DBNull.Value : EditMiddleNameBox.Text.Trim();
                command.Parameters.Add("@orderNumber", SqlDbType.Int).Value = order.OrderNumber;
                connection.Open();
                command.ExecuteNonQuery();
            }
 
            LoadOrders();
            SelectOrderInGrid(order.OrderNumber);
            MessageBox.Show("Данные заказа обновлены.", "Редактирование",
                MessageBoxButton.OK, MessageBoxImage.Information);
        }
 
        private void SaveOrderLineButton_Click(object sender, RoutedEventArgs e)
        {
            if (!IsAdministrator)
                return;
 
            OrderSummary order = OrderGrid.SelectedItem as OrderSummary;
            OrderLine line = OrderLinesGrid.SelectedItem as OrderLine;
            if (order == null || line == null)
            {
                MessageBox.Show("Выберите заказ и позицию в его составе.", "Редактирование",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
 
            int newQuantity;
            int newPrice;
            if (!int.TryParse(EditLineQuantityBox.Text, out newQuantity) || newQuantity <= 0 ||
                !int.TryParse(EditLinePriceBox.Text, out newPrice) || newPrice <= 0)
            {
                MessageBox.Show("Количество и цена должны быть целыми числами больше нуля.", "Редактирование",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
 
            int difference = newQuantity - line.Quantity;
            using (SqlConnection connection = CreateConnection())
            {
                connection.Open();
                SqlTransaction transaction = connection.BeginTransaction();
                try
                {
                    if (difference > 0)
                    {
                        const string takeSql = @"
UPDATE StockItem
SET count_to_order = count_to_order - @difference
WHERE id_product_name = @productId AND id_size = @sizeId
  AND count_to_order >= @difference;";
                        using (SqlCommand command = new SqlCommand(takeSql, connection, transaction))
                        {
                            command.Parameters.Add("@difference", SqlDbType.Int).Value = difference;
                            command.Parameters.Add("@productId", SqlDbType.Int).Value = line.ProductId;
                            command.Parameters.Add("@sizeId", SqlDbType.Int).Value = line.SizeId;
                            if (command.ExecuteNonQuery() != 1)
                                throw new InvalidOperationException("На складе недостаточно пар для увеличения количества.");
                        }
                    }
                    else if (difference < 0)
                    {
                        ReturnStock(connection, transaction, line.ProductId, line.SizeId, -difference);
                    }
 
                    const string updateLineSql = @"
UPDATE Orders
SET [count] = @quantity, price_to_one = @price
WHERE order_number = @orderNumber
  AND id_product_name = @productId
  AND id_size = @sizeId;";
                    using (SqlCommand command = new SqlCommand(updateLineSql, connection, transaction))
                    {
                        command.Parameters.Add("@quantity", SqlDbType.Int).Value = newQuantity;
                        command.Parameters.Add("@price", SqlDbType.Int).Value = newPrice;
                        command.Parameters.Add("@orderNumber", SqlDbType.Int).Value = order.OrderNumber;
                        command.Parameters.Add("@productId", SqlDbType.Int).Value = line.ProductId;
                        command.Parameters.Add("@sizeId", SqlDbType.Int).Value = line.SizeId;
                        if (command.ExecuteNonQuery() != 1)
                            throw new InvalidOperationException("Не удалось обновить позицию заказа.");
                    }
 
                    transaction.Commit();
                }
                catch
                {
                    transaction.Rollback();
                    throw;
                }
            }
 
            LoadOrders();
            SelectOrderInGrid(order.OrderNumber);
            LoadCatalog();
            MessageBox.Show("Позиция заказа обновлена.", "Редактирование",
                MessageBoxButton.OK, MessageBoxImage.Information);
        }
 
        private void DeleteOrderLineButton_Click(object sender, RoutedEventArgs e)
        {
            if (!IsAdministrator)
                return;
 
            OrderSummary order = OrderGrid.SelectedItem as OrderSummary;
            OrderLine line = OrderLinesGrid.SelectedItem as OrderLine;
            if (order == null || line == null)
            {
                MessageBox.Show("Выберите позицию заказа для удаления.", "Редактирование",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
 
            MessageBoxResult answer = MessageBox.Show("Удалить выбранную позицию из заказа?",
                "Подтверждение", MessageBoxButton.YesNo, MessageBoxImage.Question);
            if (answer != MessageBoxResult.Yes)
                return;
 
            using (SqlConnection connection = CreateConnection())
            {
                connection.Open();
                SqlTransaction transaction = connection.BeginTransaction();
                try
                {
                    ReturnStock(connection, transaction, line.ProductId, line.SizeId, line.Quantity);
                    const string deleteSql = @"
DELETE FROM Orders
WHERE order_number = @orderNumber AND id_product_name = @productId AND id_size = @sizeId;";
                    using (SqlCommand command = new SqlCommand(deleteSql, connection, transaction))
                    {
                        command.Parameters.Add("@orderNumber", SqlDbType.Int).Value = order.OrderNumber;
                        command.Parameters.Add("@productId", SqlDbType.Int).Value = line.ProductId;
                        command.Parameters.Add("@sizeId", SqlDbType.Int).Value = line.SizeId;
                        command.ExecuteNonQuery();
                    }
                    transaction.Commit();
                }
                catch
                {
                    transaction.Rollback();
                    throw;
                }
            }
 
            LoadOrders();
            SelectOrderInGrid(order.OrderNumber);
            LoadCatalog();
        }
 
        private void ReturnStock(SqlConnection connection, SqlTransaction transaction,
            int productId, int sizeId, int quantity)
        {
            const string updateSql = @"
UPDATE StockItem
SET count_to_order = count_to_order + @quantity
WHERE id_product_name = @productId AND id_size = @sizeId;";
 
            using (SqlCommand command = new SqlCommand(updateSql, connection, transaction))
            {
                command.Parameters.Add("@quantity", SqlDbType.Int).Value = quantity;
                command.Parameters.Add("@productId", SqlDbType.Int).Value = productId;
                command.Parameters.Add("@sizeId", SqlDbType.Int).Value = sizeId;
                int affected = command.ExecuteNonQuery();
                if (affected == 0)
                {
                    const string insertSql = @"
INSERT INTO StockItem (id_product_name, id_size, count_to_order)
VALUES (@productId, @sizeId, @quantity);";
                    using (SqlCommand insert = new SqlCommand(insertSql, connection, transaction))
                    {
                        insert.Parameters.Add("@productId", SqlDbType.Int).Value = productId;
                        insert.Parameters.Add("@sizeId", SqlDbType.Int).Value = sizeId;
                        insert.Parameters.Add("@quantity", SqlDbType.Int).Value = quantity;
                        insert.ExecuteNonQuery();
                    }
                }
            }
        }
 
        private void SelectOrderInGrid(int orderNumber)
        {
            foreach (object item in OrderGrid.Items)
            {
                OrderSummary summary = item as OrderSummary;
                if (summary != null && summary.OrderNumber == orderNumber)
                {
                    OrderGrid.SelectedItem = summary;
                    OrderGrid.ScrollIntoView(summary);
                    break;
                }
            }
        }
 
        private void ClearOrderEditor()
        {
            if (!IsAdministrator)
                return;
            EditOrderDatePicker.SelectedDate = null;
            EditSurnameBox.Clear();
            EditNameBox.Clear();
            EditMiddleNameBox.Clear();
            EditLineQuantityBox.Clear();
            EditLinePriceBox.Clear();
        }
    }
 
    // -------------------- КЛАССЫ ДАННЫХ --------------------
 
    public class UserInfo
    {
        public int Id { get; set; }
        public string Login { get; set; }
        public string Surname { get; set; }
        public string Name { get; set; }
        public string MiddleName { get; set; }
        public string Role { get; set; }
    }
 
    public class CategoryOption
    {
        public int Id { get; set; }
        public string Name { get; set; }
    }
 
    public class ProductInfo
    {
        public int Id { get; set; }
        public string ProductName { get; set; }
        public string Category { get; set; }
        public string SubCategory { get; set; }
        public string Production { get; set; }
        public string ImageFile { get; set; }
        public string Description { get; set; }
        public string Compound { get; set; }
        public int Price { get; set; }
        public int TotalAvailable { get; set; }
    }
 
    public class StockSize
    {
        public int Id { get; set; }
        public decimal Size { get; set; }
        public int Available { get; set; }
        public string Display { get; set; }
    }
 
    public class CartItem
    {
        public int ProductId { get; set; }
        public string ProductName { get; set; }
        public int CategoryId { get; set; }
        public int ProductionId { get; set; }
        public int SizeId { get; set; }
        public decimal Size { get; set; }
        public int Quantity { get; set; }
        public int Available { get; set; }
        public int UnitPrice { get; set; }
        public decimal LineTotal { get { return Quantity * UnitPrice; } }
    }
 
    public class OrderSummary
    {
        public int OrderNumber { get; set; }
        public DateTime OrderDate { get; set; }
        public string Surname { get; set; }
        public string Name { get; set; }
        public string MiddleName { get; set; }
        public int PairCount { get; set; }
        public decimal Total { get; set; }
        public string CustomerFullName
        {
            get { return (Surname + " " + Name + " " + MiddleName).Trim(); }
        }
    }
 
    public class OrderLine
    {
        public int ProductId { get; set; }
        public int SizeId { get; set; }
        public string ProductName { get; set; }
        public decimal Size { get; set; }
        public int Quantity { get; set; }
        public int UnitPrice { get; set; }
        public decimal LineTotal { get { return Quantity * UnitPrice; } }
    }
 
    public class StockReturnLine
    {
        public int ProductId { get; set; }
        public int SizeId { get; set; }
        public int Quantity { get; set; }
    }
}
```
