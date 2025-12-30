const { CardFactory } = require('botbuilder');

function createJiraCard(jiraData) {
    const issue = jiraData.issue || {};
    const summary = issue.fields?.summary || 'No Summary';
    const description = issue.fields?.description || 'No Description';
    const status = issue.fields?.status?.name || 'Unknown';
    const url = `https://${jiraData.issue?.self?.split('/')[2]}/browse/${issue.key}`;

    const adaptiveCard = {
        "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
        "type": "AdaptiveCard",
        "version": "1.4",
        "body": [
            {
                "type": "TextBlock",
                "text": `Jira Update: ${issue.key}`,
                "weight": "Bolder",
                "size": "Medium"
            },
            {
                "type": "TextBlock",
                "text": summary,
                "wrap": true
            },
            {
                "type": "FactSet",
                "facts": [
                    { "title": "Status", "value": status },
                    { "title": "Priority", "value": issue.fields?.priority?.name || 'N/A' }
                ]
            }
        ],
        "actions": [
            {
                "type": "Action.OpenUrl",
                "title": "View in Jira",
                "url": url
            }
        ]
    };

    return CardFactory.adaptiveCard(adaptiveCard);
}

module.exports = { createJiraCard };
