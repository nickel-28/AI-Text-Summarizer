using Azure;
using Azure.AI.DocumentIntelligence;
using Azure.AI.OpenAI;
using Azure.AI.TextAnalytics;
using DocumentFormat.OpenXml.EMMA;
using DocumentFormat.OpenXml.Office.SpreadSheetML.Y2023.MsForms;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Extensions.Configuration;
using OpenAI;
using OpenAI.Chat;
using System;
using System.ClientModel;
using System.Collections.Generic;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using Xceed.Words.NET;
using Text = DocumentFormat.OpenXml.Wordprocessing.Text;


namespace TextSummarizerService
{
    public class Summarizer
    {
        private static AzureKeyCredential _credentials;
        private static Uri _endpoint, _openAIendpoint;
        private static AzureKeyCredential _openAICredentials;
        private static string _deploymentName;

        public Summarizer()
        {

        }

        public async Task<CombinedResponse> GetSummary(string filePath, int sentanceCount, string query, ResponseType responseType)
        {

            switch (responseType)
            {
                case ResponseType.Abstractive:
                    var absFileTextContent = ReadFileAsTextStream(filePath);
                    var response = await GetAbstractiveSummaryAsync(absFileTextContent);
                    return new CombinedResponse() { ExtractiveSummary = response, RankedExtractiveSummary = new List<(string, double)>() };
                    

                case ResponseType.Extractive:
                    var extFileTextContent = ReadFileAsTextStream(filePath);
                    var respExtractive = await GetExtractiveSummaryAsync(extFileTextContent, query, sentanceCount);
                    return respExtractive;
            }
            throw new ArgumentOutOfRangeException(nameof(responseType), responseType, "Unsupported response type");

        }


        public async Task<CombinedResponse> GetSummary(Stream fileStream, int sentanceCount, string query, ResponseType responseType)
        {
            switch (responseType)
            {
                case ResponseType.Abstractive:
                    var absFileTextContent = ReadFileAsTextStream(fileStream);
                    var response = await GetAbstractiveSummaryAsync(absFileTextContent);
                    return new CombinedResponse() { ExtractiveSummary = response, RankedExtractiveSummary = new List<(string, double)>() };


                case ResponseType.Extractive:

                    var extFileTextContent = ReadFileAsTextStream(fileStream);
                    var respExtractive = await GetExtractiveSummaryAsync(extFileTextContent, query, sentanceCount);
                    return respExtractive;
            }
            throw new ArgumentOutOfRangeException(nameof(responseType), responseType, "Unsupported response type");
        }

        // File Path:
        public static string ReadFileAsTextStream(string filepath)
        {
            if (string.IsNullOrWhiteSpace(filepath) || !File.Exists(filepath))
                throw new FileNotFoundException("File not found", filepath);

            string extension = Path.GetExtension(filepath).ToLowerInvariant();
            StringBuilder textBuilder = new StringBuilder();

            switch (extension)
            {
                case ".docx":
                    using (WordprocessingDocument wordDoc = WordprocessingDocument.Open(filepath, false))
                    {
                        var body = wordDoc.MainDocumentPart.Document.Body;
                        foreach (var text in body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>())
                        {
                            textBuilder.Append(text.Text);
                        }
                    }
                    break;

                case ".txt":
                    textBuilder.Append(File.ReadAllText(filepath));
                    break;

                default:
                    throw new NotSupportedException($"File type '{extension}' is not supported.");
            }


            //using (WordprocessingDocument wordDoc = WordprocessingDocument.Open(filepath, false))
            //{
            //    var body = wordDoc.MainDocumentPart.Document.Body;
            //    foreach (var text in body.Descendants<Text>())
            //    {
            //        textBuilder.Append(text.Text);
            //    }
            

            return textBuilder.ToString();
        }

        // File Stream:
        public static string ReadFileAsTextStream(Stream fileStream)
        {
            StringBuilder textBuilder = new StringBuilder();

            using (WordprocessingDocument wordDoc = WordprocessingDocument.Open(fileStream, false))
            {
                var body = wordDoc.MainDocumentPart.Document.Body;
                foreach (var text in body.Descendants<Text>())
                {
                    textBuilder.Append(text.Text);
                }
            }
           
            return textBuilder.ToString();
        }

        private static string FilterInterest(string rawText, string query)
        {
            //string filteredText = string.Empty;
            var sentences = rawText.Split(new[] { '.', '?', '!', '\n' }, StringSplitOptions.RemoveEmptyEntries).Select(s => s.Trim()).Where(s => !string.IsNullOrWhiteSpace(s)).ToList();

            var interests = query.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                         .Select(i => i.Trim())
                         .Where(i => !string.IsNullOrWhiteSpace(i))
                         .ToList();


            var filteredSentences = new List<string>();
            foreach (var interest in interests)
            {
                var matches = sentences
                    .Where(s => s.IndexOf(interest, StringComparison.OrdinalIgnoreCase) >= 0)
                    .ToList();

                filteredSentences.AddRange(matches);
            }

            if (filteredSentences.Count == 0)
                return $"No content found related to '{query}'.";
            var filteredText = string.Join(". ", filteredSentences);

            return filteredText;

        }

        private async Task<string> GetAbstractiveSummaryAsync(string inputText)
        {
            var client = new TextAnalyticsClient(_endpoint, _credentials);
            
            var documents = new List<string> { inputText };
            var options = new AbstractiveSummarizeOptions();
            AbstractiveSummarizeOperation operation = await client.AbstractiveSummarizeAsync(
                WaitUntil.Completed,
                documents,
                language: "en",
                options
            );

            var summaryText = "";

            await foreach (AbstractiveSummarizeResultCollection resultCollection in operation.Value)
            {
                foreach (AbstractiveSummarizeResult result in resultCollection)
                {
                    foreach (AbstractiveSummary summary in result.Summaries)
                    {
                        summaryText += summary.Text + "\n";
                    }
                }
            }

            return summaryText.Trim();
        }


        private static async Task<CombinedResponse> GetExtractiveSummaryAsync(string inputText, string query, int sentenceCount = 5)
        {
            var client = new TextAnalyticsClient(_endpoint, _credentials);
            var openAiClient = new AzureOpenAIClient(_openAIendpoint, _openAICredentials);

            
            var batchInput = new List<string> { inputText };
            var actions = new TextAnalyticsActions
            {
                ExtractiveSummarizeActions = new List<ExtractiveSummarizeAction> { new ExtractiveSummarizeAction() { MaxSentenceCount = sentenceCount } }
            };

            var operation = await client.StartAnalyzeActionsAsync(batchInput, actions);
            await operation.WaitForCompletionAsync();

            var sentences = new List<string>();
            await foreach (var result in operation.Value)
            {
                foreach (var summaryResult in result.ExtractiveSummarizeResults)
                {
                    foreach (var docResult in summaryResult.DocumentsResults)
                    {
                        sentences.AddRange(docResult.Sentences.Select(s => s.Text));
                    }
                }
            }
            //Console.WriteLine("*************ExtractiveNoQuery*********************");
            //Console.WriteLine(string.Join("\n", sentences));
            //Console.WriteLine("*************");
            
            var rankedSentences = await RankSentencesByQuery(openAiClient, sentences, query);
            var combinedResponse = new CombinedResponse()
            {
                ExtractiveSummary = string.Join("\n", sentences),
                RankedExtractiveSummary = rankedSentences
            };
            return combinedResponse;
        }

        public string GetConceptualSummary()
            //public string GetConceptualSummary(string inputText, string userQuestion)
        {
            var deploymentName = "summarizer-gpt-4o";
            AzureOpenAIClient azureClient = new(_openAIendpoint, _openAICredentials);
            ChatClient chatClient = azureClient.GetChatClient(deploymentName);

            var requestOptions = new ChatCompletionOptions()
            {
                MaxOutputTokenCount = 4096,
                Temperature = 1.0f,
                TopP = 1.0f,

            };
            List<ChatMessage> messages = new List<ChatMessage>()
            {
                new SystemChatMessage("You are a helpful assistant."),
                new UserChatMessage("Engineering starts from 2020 and ends in 2024, I did B.Tech in Information Science Engineering. " +
                "My sgpa in 1st sem-8.71, in 2nd sem-8.35, 3rd sem-8.33, 4th sem-8.95, 5th sem-7.76, 6th sem-8.25, 7th sem-8.11, 8th sem-8.41" +
                "Now tell me how much year I took for engineering, and which degree I was persuing, and what was my total cgpa?" ),
                //new UserChatMessage($"Context:\n{inputText}\n\nQuestion:\n{userQuestion}")

            };

            var response = chatClient.CompleteChatStreaming(messages);

            foreach (StreamingChatCompletionUpdate update in response)
            {
                foreach (ChatMessageContentPart updatePart in update.ContentUpdate)
                {
                    System.Console.Write(updatePart.Text);
                }
            }
            System.Console.WriteLine("");

            return "Response given successfully!!";
        }

        static async Task<List<(string, double)>> RankSentencesByQuery(AzureOpenAIClient client, List<string> sentences, string query)
        {
            var queryEmbedding = await GetEmbedding(client, _deploymentName, query);
            var ranked = new List<(string, double)>();

            foreach (var sentence in sentences)
            {
                var sentenceEmbedding = await GetEmbedding(client, _deploymentName, sentence);
                double score = CosineSimilarity(queryEmbedding, sentenceEmbedding);
                ranked.Add((sentence, score));
            }

            return ranked.OrderByDescending(x => x.Item2).ToList();
        }

        static async Task<IReadOnlyList<float>> GetEmbedding(AzureOpenAIClient client, string deploymentName, string text)
        {
            var embeddingClient = client.GetEmbeddingClient(deploymentName);
            
            var response = await embeddingClient.GenerateEmbeddingsAsync(new List<string> { text });
            var embedding = response.Value[0];

            ReadOnlyMemory<float> embeddingMemory = embedding.ToFloats();
            IReadOnlyList<float> embeddingList = embeddingMemory.ToArray();
            return embeddingList;

        }


        static double CosineSimilarity(IReadOnlyList<float> vec1, IReadOnlyList<float> vec2)
        {
            double dot = 0.0, normA = 0.0, normB = 0.0;
            for (int i = 0; i < vec1.Count; i++)
            {
                dot += vec1[i] * vec2[i];
                normA += Math.Pow(vec1[i], 2);
                normB += Math.Pow(vec2[i], 2);
            }
            return dot / (Math.Sqrt(normA) * Math.Sqrt(normB));
        }



    }

    public enum ResponseType
    {
        Abstractive = 1,
        Extractive = 2
    }

    public class CombinedResponse
    {
        public string ExtractiveSummary { get; set; }

        public List<(string,double)> RankedExtractiveSummary { get; set; }


    }


}


