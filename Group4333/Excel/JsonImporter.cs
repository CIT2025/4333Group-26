using Group4333.Models;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Text;
using System.Threading.Tasks;

namespace Group4333.Excel
{
    class JsonImporter
    {
        private static readonly JsonSerializerOptions _jsonOptions = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true, // Не учитывать регистр
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase // Поддержка camelCase (name, type, price)
        };

        public List<Service> ImportFromFile(string filePath)
        {
            List<Service> services = new List<Service>();
            int idCounter = 1;

            if (!File.Exists(filePath))
            {
                throw new FileNotFoundException("JSON файл не найден", filePath);
            }

            try
            {
                // Читаем JSON файл
                string jsonContent = File.ReadAllText(filePath);

                // Десериализуем в список объектов JsonService
                var jsonServices = JsonSerializer.Deserialize<List<JsonService>>(jsonContent, _jsonOptions);

                if (jsonServices == null)
                {
                    throw new Exception("Не удалось десериализовать JSON файл");
                }

                foreach (var jsonService in jsonServices)
                {
                    Service service = new Service
                    {
                        Id = idCounter++,
                        Name = jsonService.Name ?? "",
                        Type = jsonService.Type ?? "Другое",
                        Price = jsonService.Price
                    };
                    services.Add(service);
                }
            }
            catch (JsonException ex)
            {
                throw new Exception($"Ошибка формата JSON: {ex.Message}");
            }

            return services;
        }

        // Вспомогательный класс для десериализации JSON
        private class JsonService
        {
            public string Name { get; set; }
            public string Type { get; set; }
            public decimal Price { get; set; }
        }

        public Dictionary<string, List<Service>> GroupByType(List<Service> services)
        {
            var grouped = new Dictionary<string, List<Service>>();

            foreach (var service in services)
            {
                if (!grouped.ContainsKey(service.Type))
                {
                    grouped[service.Type] = new List<Service>();
                }
                grouped[service.Type].Add(service);
            }

            // Сортируем каждую группу по возрастанию цены
            foreach (var type in grouped.Keys)
            {
                grouped[type] = grouped[type].OrderBy(s => s.Price).ToList();
            }

            return grouped;
        }
    }
}
