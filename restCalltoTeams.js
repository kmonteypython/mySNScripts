(function execute(inputs, outputs) {
    var message_obj = {
        "body": {
            "contentType": "html",
            "content": "<attachment id=\"1\"></attachment>"
        },
        "attachments": [
            {
                "id": "1",
                "contentType": "application/vnd.microsoft.card.adaptive",
                "content": {
                    "type": "AdaptiveCard",
                    "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
                    "version": "1.4",
                    "body": [
                        {
                            "type": "ColumnSet",
                            "columns": [
                                {
                                    "type": "Column",
                                    "items": [
                                        {
                                            "type": "Image",
                                            "style": "default",
                                            "url": gs.getProperty('x_jni_chatops_bot.icon_url'),
                                            "size": "small"
                                        }
                                    ],
                                    "width": "auto"
                                },{
                                    "type": "Column",
                                    "items": [
                                        {
                                            "type": "TextBlock",
                                            "weight": "bolder",
                                            "size": "medium",
                                            "text": inputs.title
                                        }
                                    ],
                                    "width": "auto"
                                }
                            ]
                        },{
                            "type": "Container",
                            "items": []
                        }
                    ],
                    //"actions": []
                }
            }
        ]
    };

    if( inputs.subtitle ){
        var subtitle = {
            "type": "TextBlock",
            "wrap": true,
            "text": inputs.subtitle
        };
        message_obj.attachments[0].content.body[1].items.push(subtitle);
    }

    for( var variable in inputs.variables ){
        var var_obj = {}
        for( var key in inputs.variables[variable] ){
            if( inputs.variables[variable][key] != "" && inputs.variables[variable][key] != "false" && inputs.variables[variable][key] != null ){
                if( key == "choices" ){
                    var_obj[key] = JSON.parse(inputs.variables[variable][key]);
                    var_obj["style"] = "compact";
                }else if( inputs.variables[variable][key] == "true" ){
                    var_obj[key] = true;
                }else{
                    var_obj[key] = inputs.variables[variable][key];
                }
            }            
        }
        message_obj.attachments[0].content.body[1].items.push(var_obj);
    }

    if( inputs.icon_url ){
        message_obj.attachments[0].content.body[0].columns[0].items[0].url = inputs.icon_url
    }

    if( inputs.actions[0].id != "" ){
        var parent_action_obj = {
            "type": "ActionSet",
            "actions": []
        };
        var actions = inputs.actions;
        for( var action in actions ){
            var action_obj = {
                "type": "Action.Submit",
                "title": actions[action].title,
                "data":{
                    "action": actions[action].id
                }
            }
            if( actions[action].type == "submit" ){
                action_obj.style = "positive";
            }
            /*else if( actions[action].type == "cancel" ){
                action_obj.style = "destructive";
            }*/
            parent_action_obj.actions.push(action_obj);
        }
        message_obj.attachments[0].content.body.push(parent_action_obj);

    }

    var show_kb_article = gs.getProperty('x_jni_chatops_bot.show_hide.kb_article');

    if( show_kb_article ){
        var kb_article = {
            "type": "TextBlock",
            "wrap": true,
            "size": "small",
            "italic": true,
            "text": "[Learn more about NowBot functionality](" + gs.getProperty('x_jni_chatops_bot.kb_article.link') + ")"
        };
        message_obj.attachments[0].content.body.push(kb_article);
    }

    // Ensure attachment content is a string for Graph API
    var cardPayload = message_obj.attachments[0].content;
    message_obj.attachments[0].content = JSON.stringify(cardPayload);
    outputs.message = JSON.stringify(message_obj);
    
})(inputs, outputs);
