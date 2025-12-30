const { CardFactory } = require('botbuilder');

function createSalesforceCard(sfData) {
    // Salesforce data structure varies based on how you send it (Outbound Message vs Flow)
    // Here we assume a generic structure for an Opportunity or Case.
    const record = sfData.record || {};
    const name = record.Name || record.Subject || 'New Salesforce Item';
    const type = record.Attributes?.type || 'Record';
    const status = record.Status || record.StageName || 'Open';
    const amount = record.Amount ? `$${record.Amount}` : 'N/A';
    const url = record.Id ? `https://your-instance.lightning.force.com/lightning/r/${type}/${record.Id}/view` : '#';

    const adaptiveCard = {
        "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
        "type": "AdaptiveCard",
        "version": "1.4",
        "body": [
            {
                "type": "TextBlock",
                "text": `Salesforce Notification: ${type}`,
                "weight": "Bolder",
                "color": "Accent",
                "size": "Medium"
            },
            {
                "type": "TextBlock",
                "text": `**${name}**`,
                "wrap": true
            },
            {
                "type": "FactSet",
                "facts": [
                    { "title": "Status", "value": status },
                    { "title": "Details", "value": amount === 'N/A' ? 'Check details in Salesforce' : `Amount: ${amount}` }
                ]
            }
        ],
        "actions": [
            {
                "type": "Action.OpenUrl",
                "title": "Open in Salesforce",
                "url": url
            }
        ]
    };

    return CardFactory.adaptiveCard(adaptiveCard);
}

module.exports = { createSalesforceCard };
