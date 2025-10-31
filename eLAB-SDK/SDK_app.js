/*
@rootVar: Testaddon
@name: Test add-on
@version: 1.0.0 
@description: Test
@requiredElabVersion: 2.35.0
@author: Selenium 3 user
@class: YourClass 
@extends: your-extended-class-name 
@capabilities: 
@defaultConfiguration: 
@consentMessage: 
@requiredDependencies: 

@example
  var element = new Element(); 
  element.render({ 
    content: <div>This content overrules the defaultConfig content</div>, 
  });
*/

console.log('add-on is loaded');

 var Testaddon = {}; 
 (function (namespace) { 
    namespace.YourClass = new Class({ 
        Implements: [Options, Events],
        options:{ 
           content: 'data that will be logged to the console' 
       }, 
       initialize: function (config) {
            var defaultConfig = {
                content: 'content' 
           };
            config = $.extend(true, defaultConfig, config);
            this.setOptions(config);			
        },
        /** 
       * @function render - returns an element 
       * @param {object} config 
       * @param {int} config.content 
       */ 
       render: function (config) { 
           var content;
           if(config != undefined){ 
               content = config.content;
           } else{
               content = this.options.content;
           }
		 
           Dialog.show({
              width: '450',
               title: 'Add-on loaded',
               content:('Congratulations, this SDK add-on stored on your local computer was succesfully loaded in this environment.  ' + 
 '     You can now start with extending the functionality of the eLab platform by developing custom add-ons for marketplace. Proceed as follows: <br></br/> ' + 
 '     <ul> ' + 
 '      <li>Review the <a href="https://www.elabjournal.com/docs/eLABSDK/" target="_blank"> eLab SDK documentation</a> for examples</li> ' + 
 '      <li>Use the API calls our documentation <a href="https://www.elabjournal.com/docs/API/" target="_blank"> eLab API</a></li> ' + 
 '      <li>In case of questions, contact <a href="https://elabjournal.zendesk.com/hc/en-us" target="_blank"> Support</a></li> ' + 
 '     </ul><br/> ' + 
 '     <div style="background-color:#fff;padding:5px;margin-top:10px;"> Content to render:<br/> ' + content + '</div>'),
               btnOkLabel: 'Close',
               btnCancel: false
           }); 
       }, 
       destroy: function(){ 
           Dialog.close();
       }
   }); 
 })(Testaddon); 
 
 $( document ).ready(function() {
 var output = new Testaddon.YourClass({content:'<div style="background-color:#fff;padding:10px">The first example output of your add-on!</div>'}).render();
 });