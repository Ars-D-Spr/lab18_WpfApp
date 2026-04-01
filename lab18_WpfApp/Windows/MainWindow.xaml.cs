using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
// Для FolderBrowserDialog нужно в "Ссылках" добавить System.Windows.Forms
using System.Windows.Forms;
using lab18_WpfApp.FolderModel;

namespace lab18_WpfApp
{
    public partial class MainWindow : Window
    {
        // Поля для хранения данных из базы данных
        private ModelEF model;

        // Списки всех пользователей
        private List<Users> users;

        // Списки всех автомобилей
        private List<Auto> autos;

        // Конструктор формы окна
        public MainWindow()
        {
            // Инициализация компонентов окна
            InitializeComponent();

            // Создаем новый экземпляр контекста базы данных
            model = new ModelEF();

            // Извлекаем списки пользователей и автомобилей из базы данных
            users = model.Users.ToList();
            autos = model.Auto.ToList();
        }

        // Метод для обновления элементов в комбобоксах и списках
        private void ComboLoadData()
        {
            // Очищает элементы combobox'а с пользователями
            comboBoxUsers.Items.Clear();

            // Заполняет список пользователей данными из базы данных
            users = model.Users.ToList();

            // Добавляет данные о каждом пользователе в combobox
            foreach (var item in users)
                comboBoxUsers.Items.Add($"{item.FullName} {item.PSeria} {item.PNumber}");
            // Проверяем, что в списке пользователей есть хотя бы один человек
            if (users.Count > 0)
            {
                // Устанавливает первый элемент как выбранный
                comboBoxUsers.SelectedIndex = 0;

                // Получает автомобили текущего выбранного пользователя
                autos = users[comboBoxUsers.SelectedIndex].Auto.ToList();

                // Очищает элементы combobox'а с автомобилями
                comboBoxAutos.Items.Clear();

                // Добавляет данные об автомобилях в combobox
                foreach (var item in autos)
                    comboBoxAutos.Items.Add($"{item.Model} {item.YearOfRelease.Value.Year} {item.VIN} ");

                // Устанавливает первый автомобиль как выбранный
                comboBoxAutos.SelectedIndex = 0;
            }
        }

        // Метод вызывается при загрузке окна
        private void Window_Loaded(object sender, RoutedEventArgs e)
        {
            // Загружаем данные в комбобоксы
            ComboLoadData();
        }

        // Метод вызывается при смене выбранного элемента в комбобоксе пользователей
        private void comboBoxUsers_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            // Получает автомобили нового выбранного пользователя
            autos = users[comboBoxUsers.SelectedIndex].Auto.ToList();

            // Очищает элементы combobox'а с автомобилями
            comboBoxAutos.Items.Clear();

            // Добавляет данные об автомобилях в combobox
            foreach (var item in autos)
                comboBoxAutos.Items.Add($"{item.Model} {item.YearOfRelease.Value.Year} {item.VIN} ");

            // Устанавливает первый автомобиль как выбранный
            comboBoxAutos.SelectedIndex = 0;
        }

        // Метод обработки нажатия кнопки генерации документа
        private void SaveDocument_Click(object sender, RoutedEventArgs e)
        {
            // Создаем диалоговое окно для выбора папки
            FolderBrowserDialog fbd = new FolderBrowserDialog();

            // Описание для окна выбора папки
            fbd.Description = "Выберите место сохранения";

            // Открываем диалоговое окно и проверяем результат
            if (fbd.ShowDialog() == System.Windows.Forms.DialogResult.OK)
            {
                // Получаем выбранного пользователя
                Users user = users[comboBoxUsers.SelectedIndex];

                // Получаем выбранный автомобиль
                Auto selectedAuto = autos[comboBoxAutos.SelectedIndex];

                // Создаем документ в указанном месте для выбранных данных
                CreateDocument(fbd.SelectedPath, user, selectedAuto);

                // Выводим сообщение об успешном сохранении
                System.Windows.MessageBox.Show("Файл сохранен!");
            }
        }

        // Метод создания документа в выбранной папке пользователя и автомобиля

        private void CreateDocument(string directoryPath, Users users, Auto auto)
        {
            // Получаем текущую дату
            var today = DateTime.Now.ToShortDateString();

            // Задаем путь к файлу в выбранной папке
            string path = $"{directoryPath}\\ContractAuto.docx";

            // Создаем объект для работы с документом Word
            WordHelper word = new WordHelper("ContractSale.docx");

            // Словарь замен для поиска тегов в документе и вставки данных
            var items = new Dictionary<string, string>
            {
                 // Замена ключевого слова <Today> на текущую дату
                {"<Today>", today },

                // Данные пользователя (В точности как на вашем фото)
                {"<FullName>", users.FullName },
                {"<DateOfBirth>", users.DateOfBirth.Value.ToShortDateString() },
                {"<Adress>", users.Adress },
                {"<PSeria>", users.PSeria.ToString() },
                {"<PNumber>", users.PNumber.ToString() },
                {"<PVidan>", users.PVidan },

                // Данные автомобиля (В точности как на вашем фото)
                {"<ModelV>", auto.Model },
                {"<CategoryV>", auto.Category },
                {"<TypeV>", auto.TypeV },
                {"<VIN>", auto.VIN },
                {"<RegistrationMark>", auto.RegistrationMark },
                {"<YearV>", auto.YearOfRelease.Value.Year.ToString() },
                {"<EngineV>", auto.EngineNumber },
                {"<ChassisV>", auto.Chassis },
                {"<BodyworkV>", auto.Bodywork },
                {"<ColourV>", auto.Color },
                {"<SeriaPV>", auto.SeriaPasport },
                {"<NumberPV>", auto.NumbePasport },
                {"<VidanPV>", auto.VidanPasport }
            };

            // Вызываем процесс открытия документа и вставки данных через метод Word
            word.Process(items, path);
        }
    }
}
