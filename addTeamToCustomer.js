// installa prima axios: npm install axios

const axios = require("axios");
const XLSX = require("xlsx");
require("dotenv").config();
const fs = require("fs");
const path = require("path");

// ---- Config da ENV (non hardcodare segreti in codice)
const API_META_URL = process.env.API_META_URL;
const API_BEARER = process.env.API_BEARER;
const API_SUBSCRIPTION_KEY = process.env.API_SUBSCRIPTION_KEY;

const url = API_META_URL+"/backoffice/teams";

async function createTeam() {

  const data = {
    name: "GRO GH SHEET USD",
    ad_accounts_requests_limit: 0,
    currency: "USD",
    customer_id: 571,
    tenant_id: 1,
    adv_percentage: 2,
    exchange_percentage: 10,
    hat_id: 2,
    is_sheet: true,
    type: "STANDARD",
    low_alert_percentage: 0,
    high_alert_percentage: 0
  };

  try {
    const response = await axios.post(url, data, {
      headers: {
        "Accept": "application/json, text/plain, */*",
        "Authorization": API_BEARER,
        "Content-Type": "application/json",
        "Ocp-Apim-Subscription-Key": API_SUBSCRIPTION_KEY,
      }
    });

    console.log("Team creato con successo:", response.res);
  } catch (error) {
    if (error.response) {
      console.error("Errore API:", error.response.status, error.response.data);
    } else {
      console.error("Errore generico:", error.message);
    }
  }
}

createTeam();
