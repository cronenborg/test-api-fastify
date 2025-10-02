// installa axios prima: npm install axios
const axios = require("axios");

const API_HOST = "https://gateway-api-staging.azure-api.net/dev/v2/registry/backoffice/customers";
const API_TOKEN = "Bearer eyJhbGciOiJFUzM4NCIsInR5cCI6ImF0K2p3dCIsImtpZCI6IjJBd3Q0U05iQk93MWVFMkVKeDVZM2x6aTZSajVaN20yVEc5bHJ3QWJfYWsifQ.eyJqdGkiOiJmV0xtV3VEMFo0a1lXUW04d2xwNEciLCJraW5kIjoiQWNjZXNzVG9rZW4iLCJjbGllbnRJZCI6ImU5ZDltOGowc2RkMjVzNWhkYnExeCIsImd0eSI6ImF1dGhvcml6YXRpb25fY29kZSByZWZyZXNoX3Rva2VuIiwiZ3JhbnRJZCI6Ii1PQ25VSWViWXE4bldERnFETURzNEZXWVpGQ0RJMVZQNGVmSmc3S1FtWUoiLCJzZXNzaW9uVWlkIjoiV1lEb01XODFjM25PeHBXUUxxZ3I5IiwiYWNjb3VudElkIjoiamwxbXo3d3R5dHdzIiwiYXVkIjoiaHR0cHM6Ly9nYXRld2F5LWFwaS1zdGFnaW5nLmF6dXJlLWFwaS5uZXQvZGV2L2Zyb250LW9mZmljZS9hdXRoIiwic2NvcGUiOiIiLCJwcmltYXJ5RW1haWwiOiJib19zdXBlcmFkbWluMUBiaGJsYXN0ZWQuY29tIiwicm9sZXMiOlt7Im5hbWUiOiJTdXBlckFkbWluIiwic2NvcGVzIjpbXX1dLCJvcmdhbml6YXRpb25zIjpbInZtcmpnZjV4Y3NlYiJdLCJvcmdhbml6YXRpb25Sb2xlcyI6W10sInN1YiI6ImpsMW16N3d0eXR3cyIsImlhdCI6MTc1ODE4ODM4MiwiZXhwIjoxNzU4MTg4OTgyLCJjbGllbnRfaWQiOiJlOWQ5bThqMHNkZDI1czVoZGJxMXgiLCJpc3MiOiJodHRwczovLzhoZGFpNy5sb2d0by5hcHAvb2lkYyJ9.KayPWQi_QnHZ7pus6dVqd4VXwD8LK0037WG6EQXAqVyc1asbJi0T9rB3IivNbme5grmEGBZv4gG1iQIyTo3zmcxXuVoG3MEL2NoLngCxAyB94q-HK4dnv9QnWP27bmut";

async function createCustomer() {
  try {
    const url = API_HOST;

    const headers = {
      "sec-ch-ua-platform": '"Windows"',
      "Authorization": API_TOKEN, 
      "Referer": "",
      "sec-ch-ua": '"Chromium";v="140", "Not=A?Brand";v="24", "Google Chrome";v="140"',
      "sec-ch-ua-mobile": "?0",
      "Ocp-Apim-Subscription-Key": "70e273cba0fb40558b3dd6bc6f47e7ce",
      "Accept": "application/json, text/plain, */*",
      "Content-Type": "application/json",
      "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/140.0.0.0 Safari/537.36",
    };

    const data = {
      "name": "TEST gIANP 2",
      "email": "cliente68745765@adtucon.com",
      "language": "EN",
      "is_trusted": false,
      "data_consent": true,
      "type": "B2C_PRIVATE",
      "status": "ACTIVE",
      "tenant_id": 1,
      "sales_acquisition_id": "salvatore.p@whitelist.pro",
      "sales_retention_id": "salvatore.p@whitelist.pro",
      "team": {
        "name": "TEAM TEST GIANP 2",
        "social": "META",
        "ad_accounts_requests_limit": 0,
        "currency": "USD",
        "adv_percentage": "0",
        "exchange_percentage": "0",
        "hat_id": 1,
        "is_sheet": true,
        "type": "STANDARD",
        "low_alert_percentage": 0,
        "high_alert_percentage": 0
      },
      "signed_with_id": 2,
      "company_name": "COMPANY TEST GIANP 2",
      "vat_number": "948377254545",
      "plan": {
        "required": false,
        "tier": 1
      },
      "billing_address": {
        "company_name": "COMPANY TEST GIANP 2",
        "company_email": "cliente68745765@adtucon.com",
        "company_address": "aaaaaaa",
        "company_city": "aaaaaaa",
        "company_state": "aaaaaaa",
        "company_zip_code": "aaaaaaa",
        "country_id": 103,
        "vat_number": "948377254545",
        "automatic_quote": false
      }
    };

    const response = await axios.post(url, data, { headers });

    console.log("Risposta API:", response.data);
  } catch (err) {
    console.error("Errore:", err.response?.data || err.message);
  }
}

createCustomer();
