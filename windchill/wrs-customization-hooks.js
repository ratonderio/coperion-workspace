// Windchill REST Services (WRS) server-side customization hooks: PTC's jsdoc source, cleaned of HTML.
// Origin: /Windchill/netmarkets/html/wrs/jsdoc/symbols/src/src_CustomizationHooks.js.html
// Only relevant when writing server-side Java/JS hooks for the OData services. The VBA tools
// in ww-tools/ are API clients and do not need this. Do not read it whole; grep for a hook name.
/**
  * @desc The framework calls this hook when the client sends a GET request to an entity
  * instance. The hook is used to read the backing object from the store. The backing
  * entity is converted to an object and returned to the client.
  * The framework layer of Windchill REST Services provides a default implementation that uses Windchill APIs to
  * read the persistable object from Windchill. If the hook is not implemented, then
  * framework layer uses the default implementation to read the pesistable object.
  * When the hook is implemented, it returns the backing persistable object for the
  * entity to the framework. If the hook sets the continueProcessing flag to
  * true in processorData, the object returned by the hook to the framework is
  * ignored. In this case, the framework continues reading the backing object using the default implementation.<br>
  * <b>When to implement javascript hook:</b> For basic REST entities, domain authors must provide implementation of this
  * hook. The framework does not provide implementation of this hook in its default
  * processing. For Windchill entities, the hook is optional.
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
  * object used for creating, reading, updating, and deleting entities. 
  * @returns [Object] - The Windchill object requested by the ID.
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  * @see [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityIDUtils.html" target="_blank">EntityIDUtils</a>]
  * [<a href="../../../../../wt/clients/library/api/com/ptc/odata/windchill/entity/WcEntityConfig.html" target="_blank">WcEntityConfig</a>]
  * [<a href="../../../../../wt/clients/library/api/com/ptc/netmarkets/model/NmOid.html" target="_blank">NmOid</a>]
  * [<a href="../../jsdoc/symbols/_global_.html#isValidEntityKey">isValidEntityKey</a>]
  */
function readEntityData(processorData) {
    var EntityIDUtils = Java.type('com.ptc.odata.core.entity.processor.EntityIDUtils');
    var WcEntityConfig = Java.type('com.ptc.odata.windchill.entity.WcEntityConfig');
    var NmOid = Java.type('com.ptc.netmarkets.model.NmOid');
    var id = EntityIDUtils.getInstance().getRequestedId(processorData);
   
    if(processorData.getEntityConfig() instanceof WcEntityConfig && id != null && isValidEntityKey(id, processorData)){
        var oid = NmOid.newNmOid(id);
        var object = oid.getRefObject();
        if(oid != null) {
            processorData.setContinueProcessing(false);
            return object;
        }
    }
    
    processorData.setContinueProcessing(true);
    return null;
}

/** 
  * @desc The framework calls this hook when the client sends a GET request to an entity
  * set. The hook is used to read the collection of backing objects that belong to an
  * entity set. The collection of backing objects is converted to an entity set and returned to the client.
  * In its default implementation, the framework uses Windchill search
  * APIs to search for objects in the entity set while honouring the $filter, $top,
  * $skip parameters and server generated paging.
  * If you override the hook, you must provide performant implementation that
  * honours the OData query parameters $filter, $top, $skip and server
  * generated paging. When the hook is implemented it returns a collection of backing
  * persistable objects. If no objects are found, the hook returns NULL.
  * If the hook sets the continueProcessing flag to true in
  * processorData, the object collection returned by the hook is ignored. In this
  * case, the framework uses the default implementation to read backing persistables,
  * which belong to the entity set. It converts the persistable collection to an entity set,
  * and returns the entity set to the client. <br>
  * <b>When to implement javascript hook:</b> For basic entities, domain authors must provide implementation of this hook. The
  * framework does not provide implementation of this hook in its default processing.
  * For Windchill entities, it is recommended not to override this hook as the
  * framework provides a default implementation, which is optimized for features and performance. 
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
  * object used for creating, reading, updating, and deleting entities. 
  * @returns [Collection<Object>] - Collection of Windchill objects requested by EntityProcessorData.
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  * @see [<a href="../../../../../wt/clients/library/api/com/ptc/odata/windchill/entity/WcEntityConfig.html" target="_blank">WcEntityConfig</a>]
  */
function readEntitySetData(processorData) {
    var WcEntityConfig = Java.type('com.ptc.odata.windchill.entity.WcEntityConfig');
    if(!(processorData.getEntityConfig() instanceof WcEntityConfig)){
        return Collections.emptyList(); //For basic entities this example is just returning an empty list.
    }
    processorData.setContinueProcessing(true);
}

/**
  * @desc Gets a set of related Entities for a given entity using navigation criteria.
  * The framework calls this hook while navigating from source to target entities.
  * You must use Windchill service APIs to perform the navigation between persistables. It is recommended
  * not to use the lower level persistence APIs. When you use the service APIs, it
  * ensures that the business rules implemented in Windchill are honoured.
  * When the hook is implemented, it returns a map. The keys of the map are the
  * source objects. The value of each key is a collection of target backing objects,
  * which are persistable objects for Windchill that are obtained by navigating from the source.<br>
  * <b>When to implement javascript hook:</b> For both the basic REST and Windchill entities, this hook must be implemented
  * for the navigation properties, which are explicitly specified in navigations
  * section of the JSON configuration file of an entity.
  * @param navigationData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/navigation/NavigationProcessorData.html" target="_blank">NavigationProcessorData</a>] - Parameter object used for navigation entity
  * associations. 
  * @returns [Map<Object, Collection<Object>>] - Map of Windchill source objects to collection of related objects.
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  */
function getRelatedEntityCollection(navigationData) {
    var HashMap = Java.type('java.util.HashMap');
    var HashSet = Java.type('java.util.HashSet');
    var ArrayList = Java.type('java.util.ArrayList');
    var WTArrayList = Java.type('wt.fc.collections.WTArrayList');
    var sourceParts = new WTArrayList(navigationData.getSourceObjects());
    var targetName = navigationData.getTargetSetName();
    //If the navigation is Uses it returns part usage links for the source parts.
    if ("Uses".equals(targetName)) {
        var WTPartUsageLink = Java.type('wt.part.WTPartUsageLink');
        var PersistenceHelper = Java.type('wt.fc.PersistenceHelper');
        var map = new HashMap();
        var links = new WTArrayList(PersistenceHelper.navigate(sourceParts, "uses", WTPartUsageLink.class, false));
        
        for (var i = 0, l = links.size(); i < l; i++) {
            var link = links.getPersistable(i);
            var sourcePart = link.getUsedBy();
            var sourcePartLinks = map.get(sourcePart);
            
            if (sourcePartLinks == null) {
                sourcePartLinks = new ArrayList();
                map.put(sourcePart, sourcePartLinks);
            }
            sourcePartLinks.add(link);
        }
        return map;
    }
    return new HashMap();
}

/**
  * @desc There are several javascript hooks available to customize behavior at various
  * steps of the creation process. They are (in the order they are called): operationPreProcess, storeNewObject, operationPostProcess.
  * This hook contains the complete logic for storing a persistable object in the data
  * store. The storage begins with the entity that is sent to Windchill REST Services
  * in the body of a POST request.
  * Windchil REST Services provides a default implementation of the hook which:<br>
  * 1. Converts the entity that is passed in the body of the POST request to a persistable object<br>
  * 2. Stores the persistable object in Windchill<br>
  * 3. Retrieves the object from Windchill<br>
  * 4. Converts the object to an entity<br>
  * 5. Returns the entity representation to the caller<br>
  * During the create process, the default implementation provides more granular
  * hooks such as, operationPreProcess, storeNewObject, and
  * operationPostProcess. Customizers should implement these granular
  * hooks instead of the createEntityData hook, which represents the overall create process.
  * If the hook is implemented, it returns the entity that was created back to the
  * framework. If the hook sets the continueProcessing flag to true, the
  * entity returned by the hook is ignored. In this case, Windchill REST Services
  * continues with the default processing as if the hook was never implemented.<br>
  * <b>When to implement javascript hook:</b> For basic entities, domain authors must provide implementation of this hook. 
  * The framework does not provide implementation of this hook in its default processing.
  * For Windchill entities, the hook must not be implemented.
  * @param entityToCreate [org.apache.olingo.commons.api.data.Entity] - Entity to create.
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
  * object used for creating, reading, updating, and deleting entities. 
  * @returns [org.apache.olingo.commons.api.data.Entity] - Entity created using data in EntityProcessorData.
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  * @see [<a href="../../jsdoc/symbols/_global_.html#operationPreProcess">operationPreProcess</a>]
  * [<a href="../../jsdoc/symbols/_global_.html#operationPostProcess">operationPostProcess</a>]
  * [<a href="../../jsdoc/symbols/_global_.html#storeNewObject">storeNewObject</a>]
  */
function createEntityData(entityToCreate, processorData) {
    /**During the create process, the default implementation provides more granular
    * hooks such as, operationPreProcess, storeNewObject, and
    * operationPostProcess. Customizers should implement these granular
    * hooks instead of the createEntityData hook, which represents the overall create process.
    * For basic entities, domain authors must provide implementation of this hook.
    */
 }
 
/**
  * @desc There are several javascript hooks available to customize behavior at various
  * steps of the update process.  They are (in the order they are called): operationPreProcess, saveObject, operationPostProcess.
  * This hook contains the complete logic for updating a persistable object in the data
  * store. The update begins with the entity that is sent to Windchill REST Services in
  * the body of a PATCH request.
  * Windchil REST Services provides a default implementation of the hook which:<br>
  * 1. Reads the backing persistable object for the entity being updated<br>
  * 2. Changes those properties that are specified in the PATCH request<br>
  * 3. Stores the persistable object in Windchill<br>
  * 4. Retrieves the newly saved object from Windchill<br>
  * 5. Converts the object to an entity<br>
  * 6. Returns the entity representation to the caller<br>
  * During the update process, the default implementation provides more granular
  * hooks such as, operationPreProcess, saveObject, and
  * operationPostProcess. Customizers should implement these granular
  * hooks instead of the updateEntityData hook, which represents the overall update process.
  * If the hook is implemented, it returns the entity that was updated back to the
  * framework. If the hook sets the continueProcessing flag to true, the
  * entity returned by the hook is ignored. In this case, Windchill REST Services
  * continues with the default processing as if the hook was never implemented.<br>
  * <b>When to implement javascript hook:</b> For basic entities, domain authors must provide implementation of this hook. The
  * framework does not provide implementation of this hook in its default processing.
  * For Windchill entities, the hook must not be implemented.
  * @param entityToUpdate [org.apache.olingo.commons.api.data.Entity] - Entity to update.
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
  * object used for creating, reading, updating, and deleting entities.
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  * @returns [org.apache.olingo.commons.api.data.Entity]- Entity updated using data in EntityProcessorData.
  * @see [<a href="../../jsdoc/symbols/_global_.html#operationPreProcess">operationPreProcess</a>]
  * [<a href="../../jsdoc/symbols/_global_.html#operationPostProcess">operationPostProcess</a>]
  * [<a href="../../jsdoc/symbols/_global_.html#saveObject">saveObject</a>]
  */
function updateEntityData(entityToUpdate, processorData) {
    /**During the update process, the default implementation provides more granular
    * hooks such as, operationPreProcess, saveObject, and
    * operationPostProcess. Customizers should implement these granular
    * hooks instead of the updateEntityData hook, which represents the overall update process.
    * For basic entities, domain authors must provide implementation of this hook.
   */
}

/**
  * @desc 
  * This hook contains the complete logic for deleting an entity. The logic includes
  * finding and deleting the corresponding backing object in the data store for the
  * entity being deleted.
  * Windchil REST Services provides a default implementation of the hook which calls other more
  * granular hooks, such as, deleteObject,
  * operationPostProcess, and so on, when an entity is deleted. Customizers
  * should implement these granular hooks instead of the deleteEntityData hook.
  * When the hook is implemented, it does not return anything back to the framework.
  * If the hook sets the continueProcessing flag to true, Windchill REST
  * Services continues the default processing as if the hook was never implemented.<br>
  * <b>When to implement javascript hook:</b>  For basic entities, domain authors must provide implementation of this hook. The
  * framework does not provide implementation of this hook in its default processing.
  * For Windchill entities, the hook must not be implemented.
  * @param entityToDelete [org.apache.olingo.commons.api.data.Entity] - Entity to delete.
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter object used for creating, reading, updating
  * and deleting entities.
  * @returns [void]
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  * @see [<a href="../../jsdoc/symbols/_global_.html#operationPostProcess">operationPostProcess</a>]
  * [<a href="../../jsdoc/symbols/_global_.html#deleteObject">deleteObject</a>]
  */
function deleteEntityData(entityToDelete, processorData) {
    /**Windchil REST Services provides a default implementation of the hook which calls other more
    * granular hooks, such as, deleteObject,
    * operationPostProcess, and so on, when an entity is deleted. Customizers
    * should implement these granular hooks instead of the deleteEntityData hook.
    * For basic entities, domain authors must provide implementation of this hook.
    */
}


/**
 * @desc
 * This hook contains the complete logic for deleting a collection of entities. The logic includes
 * finding and deleting the corresponding backing objects in the data store for the
 * entities being deleted.
 * Windchil REST Services provides a default implementation of the hook which calls other more
 * granular hooks, such as, multiOperationPreProcess, deleteObjects,
 * multiOperationPostProcess, and so on, when entities are deleted. Customizers
 * should implement these granular hooks instead of the deleteEntityCollection hook.
 * When the hook is implemented, it does not return anything back to the framework.
 * If the hook sets the continueProcessing flag to true, Windchill REST
 * Services continues the default processing as if the hook was never implemented.<br>
 * <b>When to implement javascript hook:</b>  For basic entities, domain authors must provide implementation of this hook. The
 * framework does not provide implementation of this hook in its default processing.
 * For Windchill entities, the hook must not be implemented.
 * @param entitiesToDelete [Map<org.apache.olingo.commons.api.data.Entity, Object>] - Map of entities being deleted, with the corresponding backing objects.
 * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter object used for creating, reading, updating
 * and deleting entities.
 * @returns [void]
 * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
 * returned to the caller.
 * @see [<a href="../../jsdoc/symbols/_global_.html#multiOperationPreProcess">multiOperationPreProcess</a>]
 * [<a href="../../jsdoc/symbols/_global_.html#multiOperationPostProcess">multiOperationPostProcess</a>]
 * [<a href="../../jsdoc/symbols/_global_.html#deleteObjects">deleteObjects</a>]
 */
function deleteEntityCollection(entitiesToDelete, processorData) {
    // Values in entitiesToDelete will be the backing objects to delete
}


/**
  * @desc The framework calls this hook when it is converting entities to backing objects.
  * Can be overridden to set additional attributes on Windchill objects.
  * For example, when clients create, update, delete, navigate, or expand entities.
  * The implementation uses the information from the request payload to construct the
  * objects in memory. When the hook is implemented, it returns a map. The keys of
  * the map are entities, and the value for each key is the backing object that
  * corresponds to the key entity. If the hook sets the continueProcessing flag
  * to true in processorData, the map returned by the hook is ignored. In this
  * case, Windchill REST Services continues with the default processing as if the hook was never implemented.<br>
  * <b>When to implement javascript hook:</b> For basic entities, domain authors must provide implementation of this hook. The
  * framework does not provide implementation of this hook in its default processing.
  * For Windchill entities, the framework provides a default implementation.
  * @param entities [org.apache.olingo.commons.api.data.EntityCollection] - Collection of Entities.
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
  * object used for creating, reading, updating, and deleting entities.
  * @returns [Map<Entity, Object>] - Map of entities to Windchill backing objects they represent. 
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  * @see [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityOperation.html" target="_blank">EntityOperation</a>]
  */
function toObjects(entities, processorData) {
    var EntityOperation = Java.type('com.ptc.odata.core.entity.processor.EntityOperation');
    var ReferenceFactory = Java.type('wt.fc.ReferenceFactory');

    if (processorData.getOperation() == EntityOperation.UPDATE) {
        var entity = entities.getEntities().get(0);
        var properties = entity.getProperties();
        var name = entity.getProperty("Name");

        if (name != null && name.getValue() != null) {
            var oid = entity.getProperty("ID").getValue();
            var folder = new ReferenceFactory().getReference(oid).getObject();
          
            if(name.getValue().toString() != folder.getName()) {
                //Set additional attributes on folder object 
            }
        }
    }

    processorData.setContinueProcessing(true);
    return null;
}

/**
 * @desc The framework calls this hook when it is converting backing objects to entities.
 *  Can be overridden to customize setting entity properties from any source.
 * For example, during the read, create, and update requests, navigations or expansions.
 * The implementation uses the information in the entity configuration to construct the
 * entities from the objects.
 * When the hook is implemented it can set the value of a property in an Entity from any source inside or outside of Windchill.
 * <b>When to implement javascript hook:</b> If there is a need to set the value of properties from outside the default property population.
 * @param objects [Collection<Object>] - Collection of Objects to convert. 
 * @param existingEntityElements [List<com.ptc.odata.windchill.entity.property.EntityElement>] - List of EntityElements for the Collection of Objects.
 * @param attributeProperties [List<com.ptc.odata.core.entity.property.EntityProperty>] - List of EntityProperty on the Entity.
 * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter object used for creating, reading, updating
 * and deleting entities.
 * @returns [void]
 * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
 * returned to the caller.
 */
function readAdditionalProperties(objects, entityAttributes, existingEntityElements, processorData) {
    var EntityTypeUtils = Java.type('com.ptc.odata.core.entity.processor.EntityTypeUtils');
    var EntityAttribute = Java.type('com.ptc.odata.core.entity.property.EntityAttribute');
    var PropertyValueType = Java.type('com.ptc.odata.core.entity.property.PropertyValueType');

    var attributeProperties = EntityTypeUtils.getInstance().getEntityPropertiesForEntityTypesByName(processorData,
            true, true);

    for (var i = 0, l = existingEntityElements.size(); i < l; i++) {
        var entityElement = existingEntityElements.get(i);
        var entity = entityElement.getEntity();
        var part = entityElement.getBackingObject();

        var entityProperty = attributeProperties.get("AdditionalAttr");
        if (entityProperty != null) {
            var attribute = new EntityAttribute(entityProperty.getType(), entityProperty.getName(),
                    PropertyValueType.PRIMITIVE, "AdditionalAttr Value for Part "
                            + part.getDisplayIdentifier().getLocalizedMessage(processorData.getLocale()));
            entity.addProperty(attribute);
        }
    }
}

/**
  * @desc The framework calls this hook when it is converting backing objects to entities.
  *  Can be overridden to customize setting entity properties from Windchill objects.
  * For example, during the read, create, and update requests, navigations or expansions.
  * The implementation uses the information in the entity configuration to construct the
  * entities from the objects.
  * When the hook is implemented, it returns a map. The keys of the map are objects,
  * and the value for each key is the entity that corresponds to the key object.
  * If the hook sets the continueProcessing flag to true in
  * processorData, the map returned by the hook is ignored. In this case,
  * Windchill REST Services continues with the default processing as if the hook was never implemented.<br>
  * <b>When to implement javascript hook:</b> For basic entities, domain authors must provide implementation of this hook. The
  * framework does not provide implementation of this hook in its default processing. 
  * For Windchill entities, the framework provides a default implementation.
  * @param objects [Collection<Object>] - Collection of Objects to convert. 
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter object used for creating, reading, updating
  * and deleting entities.
  * @returns [Map<Object, Entity>] - Map of Windchill objects to fully populated entity representations.
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  */
function toEntities(objects, processorData) {
   
    if(processorData == null || objects == null) {
       return null;
    }
    var objectToEntityMap = processorData.getProcessor().toEntities(objects, processorData)
    var entities = new ArrayList(objectToEntityMap.values());
    
    for (var i = 0; i < entities.size(); i++) {
        var entity = entities.get(i);
        if (entity.getProperty("Name").getValue() == null) {
            entity.addProperty(new Property(null, "Name", ValueType.PRIMITIVE, "SomeName"));
        }
    }
    return objectToEntityMap;     
 }
 
/**
  * @desc The framework calls this hook to validate the key (generally the property ID) of
  * the entity. It is called during read, update or delete operations of an entity.
  * If the hook sets the continueProcessing flag to true in
  * processorData, the value returned by the hook is ignored. In this case,
  * Windchill REST Services continues with the default processing as if the hook was never implemented. <br>
  * <b>When to implement javascript hook:</b> For basic entities, the implementation of the hook is optional. 
  * If the hook is not implemented, any key is considered valid.
  * For Windchill entities, there is default implementation provided in case the hook is not implemented.
  * @param entityKey [String] - Key(generally the property ID).
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
  * object used for creating, reading, updating, and deleting entities.
  * @returns [Boolean] - Determines whether key represents a Windchill object.  The OID is the key.
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  * @see [<a href="../../../../../wt/clients/library/api/com/ptc/netmarkets/model/NmOid.html" target="_blank">NmOid</a>]
  * [<a href="../../../../../wt/clients/library/api/wt/type/ClientTypedUtility.html" target="_blank">ClientTypedUtility</a>]
  * [<a href="../../../../../wt/clients/library/api/com/ptc/odata/windchill/entity/WcEntityConfig.html" target="_blank">WcEntityConfig</a>]
  * [<a href="../../../../../wt/clients/library/api/com/ptc/odata/windchill/entity/processor/PersistableEntityProcessor.html" target="_blank">PersistableEntityProcessor</a>]
  */
function isValidEntityKey(entityKey, processorData) {
    var WcEntityConfig = Java.type('com.ptc.odata.windchill.entity.WcEntityConfig');
    var NmOid = Java.type('com.ptc.netmarkets.model.NmOid');
    var Cabinet = Java.type('wt.folder.Cabinet');
    var PersistableEntityProcessor = Java.type('com.ptc.odata.windchill.entity.processor.PersistableEntityProcessor');
    var ClientTypedUtility = Java.type('wt.type.ClientTypedUtility');

    if (processorData.getEntityConfig() instanceof WcEntityConfig) {
        var entityConfig = processorData.getEntityConfig();
        var nmOid = NmOid.newNmOid(entityKey);
        var refObject = nmOid.getRefObject();

        if (refObject instanceof Cabinet) {
            return PersistableEntityProcessor.isValidObject(ClientTypedUtility
                    .getTypeIdentifier("wt.folder.SubFolder"), entityConfig);
        } else {
            processorData.setContinueProcessing(true);
        }
    }
}

/**
  * @desc The framework calls this hook when navigating from source to target entities. The
  * implementation of this hook should check if the navigation from a source object to
  * a target is valid. The implementation returns:<br>
  * • true if the navigation is valid<br>
  * • false if the navigation is invalid<br>
  * • null if the navigation is not defined in the JSON file<br>
  * If the hook sets the continueProcessing flag to true in
  * processorData, the value returned by the hook is ignored. In this case,
  * Windchill REST Services continues with the default processing as if the hook was never implemented.<br>
  * <b>When to implement javascript hook:</b> Must be implemented for all navigations defined in JSON entity configurations.
  * The javascript hook must return true or false for any navigation defined in the entity configuration, and null otherwise.
  * For basic entities, domain authors must provide implementation of this hook. The
  * framework does not provide implementation of this hook in its default processing.
  * For Windchill entities, this hook must be implemented for any navigation property
  * specified in the entity JSON file.
  * @param navName [String] - Navigation name.
  * @param sourceObject [Object] - Source Object.
  * @param targetObjectId [String] - Target Object Id.
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
  * object used for creating, reading, updating, and deleting entities.
  * @returns [Boolean] - Returns true if the navigation is valid, otherwise false.
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  * @see [<a href="../../../../../wt/clients/library/api/com/ptc/netmarkets/model/NmOid.html" target="_blank">NmOid</a>]
  */
function isValidNavigation(navName, sourceObject, targetObjectId, processorData) {
    var WTPart = Java.type('wt.part.WTPart');
    var WTPartUsageLink = Java.type('wt.part.WTPartUsageLink');
    var NmOid = Java.type('com.ptc.netmarkets.model.NmOid');   
    var ObjectReference = Java.type('wt.fc.ObjectReference');
    
    if  (sourceObject == null || targetObjectId == null || !(sourceObject instanceof WTPart)) {
        return false;
    }
    
    var sourcePart = sourceObject;

    if ("Uses".equals(navName)) {

        var targetNmOid = NmOid.newNmOid(targetObjectId);
        if (targetNmOid == null) {
            return false;
        }
        
        var usageLink = targetNmOid.getRefObject();
        if (usageLink == null || !(usageLink instanceof WTPartUsageLink)) {
            return false;         
        }

        var usedByPartRef = usageLink.getRoleAObjectRef();
        
        var sourcePartRef = ObjectReference.newObjectReference(sourcePart);

        if (usedByPartRef == null || sourcePartRef == null || !usedByPartRef.equals(sourcePartRef)) {
            return false;
        }

        // All tests passed.
        return true;
    }
    // Must return null if navigation is not yours.
    return null;
}

/**
  * @desc This hook is called by the framework when it has built a persistable and has not
  * committed it to the database. The hook allows customizers to add and change
  * attribute values on the persistable before committing it.
  * Called during create and update, called to set any additional driver attributes. 
  * For example, an inheritable delegate may set the container reference or org id. <br>
  * <b>When to implement javascript hook:</b> To set properties not in entity configuration (linking fields, for example).
  * @param entity [org.apache.olingo.commons.api.data.Entity] - Entity.
  * @param object [Object] - The existing stored object before any attributes have been updated.
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
  * object used for creating, reading, updating, and deleting entities.
  * @return [Collection<<a href="../../../../../wt/clients/library/api/com/ptc/odata/windchill/entity/processor/AttributeData.html" target="_blank">AttributeData</a>>] - Collection of Attribute Data. 
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  * @see [<a href="../../../../../wt/clients/library/api/com/ptc/netmarkets/model/NmOid.html" target="_blank">NmOid</a>]
  * [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityIDUtils.html" target="_blank">EntityIDUtils</a>]
  * [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityOperation.html" target="_blank">EntityOperation</a>]
  */
function processAdditionalAttributes(entity, object, processorData) {
    var ArrayList = Java.type('java.util.ArrayList');
    var AttributeData = Java.type('com.ptc.odata.windchill.entity.processor.AttributeData');
    var EntityOperation = Java.type('com.ptc.odata.core.entity.processor.EntityOperation');

    var attributes = new ArrayList(2);
    if (data.getOperation() == EntityOperation.CREATE) {
        var parentLink = data.getSourceObjects().iterator().next();
        var part = parentLink.getRoleAObject();
        attributes.add(new AttributeData("linkReference", parentLink));
        attributes.add(new AttributeData("contextReference", part));
    }

    return attributes;
}

/**
  * @desc The framework calls this hook during the create or update operation of an entity.
  * The hook is called when the entity is converted to an object just before the create
  * or update operation is performed on the object. The hook contains preprocessing
  * logic for the object before the actual operation takes place. If the hook
  * implementation throws the exception OdataApplicationException, the
  * operation is aborted, and an error is returned to the caller.
  * When the hook is implemented, it returns the object that must be used to execute
  * the operation. If the hook returns a null value, the operation is aborted, and an
  * error is returned to the caller.<br>
  * <b>When to implement javascript hook:</b>The implementation of the hook is optional. If you want to change the preprocessing logic for 
  * the object before the actual operation takes place then you should implement this hook.
  * @param object [Object] - object
  * @param entity [org.apache.olingo.commons.api.data.Entity] - entity
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
  * object used for creating, reading, updating, and deleting entities.
  * @param processor [<a href="../../../../../wt/clients/library/api/com/ptc/odata/windchill/entity/processor/PersistableEntityProcessor.html" target="_blank">PersistableEntityProcessor</a>] - Processor 
  * for performing creating, updating, and deleting Persistable type objects.
  * @returns [Object] - The entity to create as a new Persistable. The Persistable is not yet stored.
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  * @see [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityIDUtils.html" target="_blank">EntityIDUtils</a>]
  */
function operationPreProcess(object, entity, processorData, processor) {
    var WTPart = Java.type('wt.part.WTPart');
    var EntityIDUtils = Java.type('com.ptc.odata.core.entity.processor.EntityIDUtils');
    //Sets the GatheringPart value on the part.
    var gatheringPartProperty = entity.getProperty('GatheringPart');
    if (object instanceof WTPart && gatheringPartProperty != null && gatheringPartProperty.getValue() != null) {
        object.setHidePartInStructure(gatheringPartProperty.getValue());
    }
    return object;
}

/**
  * @desc The framework calls this hook during the create or update operation of an entity,
  * after the operation is complete. The hook contains postprocessing logic. This logic
  * is called in the same transaction as the operation itself. If the hook implementation
  * throws the exception OdataApplicationException, the transaction is
  * rolled back, the operation is aborted, and an error is returned to the caller.<br>
  * <b>When to implement javascript hook:</b> The implementation of the hook is optional. If you want to change the postprocessing logic for 
  * the object after the actual operation takes place then you should implement this hook.
  * @param newObject [Object] - New object.
  * @param createdEntity [org.apache.olingo.commons.api.data.Entity] - Created entity.
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
  * object used for creating, reading, updating, and deleting entities.
  * @param processor [<a href="../../../../../wt/clients/library/api/com/ptc/odata/windchill/entity/processor/PersistableEntityProcessor.html" target="_blank">PersistableEntityProcessor</a>] - Processor 
  * for performing creating, updating, and deleting Persistable type objects.
  * @return [void]
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  * @see [<a href="../../../../../wt/clients/library/api/wt/vc/wip/WorkInProgressHelper.html" target="_blank">WorkInProgressHelper</a>]
  */
function operationPostProcess(newObject, createdEntity, processorData, processor){
    var WTPart = Java.type('wt.part.WTPart');
    if(newObject instanceof WTPart) {
        WorkInProgressHelper.service.checkout(newObject, WorkInProgressHelper.service.getCheckoutFolder(), null, true).getWorkingCopy(); 
    }
}
   
/**
  * @desc This hook is called during the create operation of a new entity. It is called to store
  * the new object to the data store after the entity has been converted to a backing object.
  * The default implementation uses persistence manager to store the object
  * to the data store. If you want use Windchill APIs to store the object to the data
  * store, the hook must be implemented to override the default processing logic.<br>
  * <b>When to implement javascript hook:</b> For basic entities, domain authors must provide implementation of this hook. 
  * The framework does not provide implementation of this hook in its default processing.
  * For Windchill entities, if this hook is not implemented, the default implementation is used.
  * @param newObject [Object] - New object.
  * @param createdEntity [org.apache.olingo.commons.api.data.Entity] - Created entity.
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
  * object used for creating, reading, updating,and deleting entities.
  * @returns [Object] - Returns the newly created object.
  * @see [<a href="../../../../../wt/clients/library/api/wt/fc/PersistenceHelper.html" target="_blank">PersistenceHelper</a>]
  */
function storeNewObject(newObject, createdEntity, processorData) {
    var PersistenceHelper = Java.type('wt.fc.PersistenceHelper');
    var WTArrayList = Java.type('wt.fc.collections.WTArrayList');
    var WTPart = Java.type('wt.part.WTPart');
        if (newObject instanceof WTPart) {
            newObject.setEndItem(true);
        }
    return PersistenceHelper.manager.store(newObject);
}

/**
  * @desc This hook is called during the update operation of an entity. It is called to save the
  * object to the data store after the entity has been converted to a backing object.
  * The default implementation uses persistence manager to save the object to
  * the data store. If you want use Windchill APIs to store the object to the data store,
  * the hook must be implemented to override the default processing logic.
  * If the hook implementation throws the exception
  * OdataApplicationException, the operation is aborted, and an error is returned to the caller. 
  * If the hook sets the continueProcessing flag to true in processorData, the value returned by the hook is ignored. In this case,
  * Windchill REST Services continues with the default processing as if the hook was never implemented.<br>
  * <b>When to implement javascript hook:</b> For basic entities, domain authors must provide implementation of this hook. The
  * framework does not provide implementation of this hook in its default processing.
  * For Windchill entities, if this hook is not implemented, the default implementation is used.
  * @param objectToSave [Object] - Object to save.
  * @param entity [org.apache.olingo.commons.api.data.Entity] - entity
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
  * object used for creating, reading, updating, and deleting entities.
  * @returns [Object] - The updated object.
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  * @see [<a href="../../../../../wt/clients/library/api/wt/fc/PersistenceHelper.html" target="_blank">PersistenceHelper</a>]
  */
function saveObject(objectToSave, entity, processorData) {
    var PersistenceHelper = Java.type('wt.fc.PersistenceHelper');
    var WTArrayList = Java.type('wt.fc.collections.WTArrayList');
    var WTPart = Java.type('wt.part.WTPart');
    if (objectToSave instanceof WTPart) {
        objectToSave.setHidePartInStructure(true);
    }

    return PersistenceHelper.manager.save(objectToSave);
}

/** 
  * @desc This hook is called during the multiple create operation of new entities. It is called
  * to store the new objects to the data store after the entities are converted to backing objects. 
  * The default implementation uses the persistence manager to store the
  * objects to the data store. If you want to use other Windchill APIs to store the
  * objects to the data store, the hook must be implemented to override the default processing logic.
  * If the hook implementation throws the ODataApplicationExceptionexception, the operation stops, and an error message is returned to the caller.
  * If the hook sets the continueProcessing flag to true in
  * processorData, the value returned by the hook is ignored. In this case,
  * Windchill REST Services continues with the default processing as if the hook was never implemented.<br>
  * <b>When to implement javascript hook:</b> For basic entities, domain authors must provide implementation of this hook. The
  * framework does not provide implementation of this hook in its default processing.
  * For Windchill entities, if this hook is not implemented, the default implementation is used.
  * @param entitiesToObjects [Map<Entity, Collection<Object>>] - Map of entities to objects. 
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
  * object used for creating, reading, updating, and deleting entities.
  * @returns [Collection<Object>] - The newly created objects.
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  * @see [<a href="../../../../../wt/clients/library/api/wt/fc/PersistenceHelper.html" target="_blank">PersistenceHelper</a>]
  */
function storeNewObjects(entitiesToObjects, processorData) {
    var PersistenceHelper = Java.type('wt.fc.PersistenceHelper');
    var WTArrayList = Java.type('wt.fc.collections.WTArrayList');
    var WTPart = Java.type('wt.part.WTPart');
    var newObjs = new WTArrayList();
    for each (var value in  entitiesToObjects.values()) {
        if (value instanceof WTPart) {
            value.setEndItem(true);
            newObjs.add(value);
        }
    }
    return PersistenceHelper.manager.store(newObjs);
}

/**
  * @desc This hook is called during the multiple update operation of entities. It is called to
  * save the objects to the data store after the entities are converted to backing objects.
  * The default implementation uses persistence manager to save the objects
  * to the data store. If you want to use other Windchill APIs to store the objects to
  * the data store, the hook must be implemented to override the default processing logic.
  * If the hook implementation throws the ODataApplicationException
  * exception, the operation stops, and an error message is returned to the caller.
  * If the hook sets the continueProcessing flag to true in
  * processorData, the value returned by the hook is ignored. In this case,
  * Windchill REST Services continues with the default processing as if the hook was never implemented.<br>
  * <b>When to implement javascript hook:</b>For basic entities, domain authors must provide implementation of this hook. The
  * framework does not provide implementation of this hook in its default processing.
  * For Windchill entities, if this hook is not implemented, the default implementation is used.
  * @param entitiesToObjects [Map<Entity, Collection<Object>>] - Map of entities and objects.
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter object used for creating, reading, updating
  * and deleting entities.
  * @returns [Collection<Object>] - Updated object.
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  * @see [<a href="../../../../../wt/clients/library/api/wt/fc/PersistenceHelper.html" target="_blank">PersistenceHelper</a>]
  */
function saveObjects(entitiesToObjects, processorData) {
    var PersistenceHelper = Java.type('wt.fc.PersistenceHelper');
    var WTArrayList = Java.type('wt.fc.collections.WTArrayList');
    var WTPart = Java.type('wt.part.WTPart');
    var newObjs = new WTArrayList();
    for each (var value in  entitiesToObjects.values()) {
        if (value instanceof WTPart) {
            value.setHidePartInStructure(true);
            newObjs.add(value);
        }
    }
    return PersistenceHelper.manager.save(newObjs);
}

/** 
  * @desc The framework calls this hook during the multiple create or update operation of
  * entities. The hook is called when the entities are converted to objects just before
  * the multiple create or update operation is performed on the objects. The hook
  * contains preprocessing logic for the object before the actual operation takes place.
  * If the hook implementation throws the ODataApplicationException
  * exception, the operation is stopped, and an error message is returned to the caller.
  * When the hook is implemented, it
  * returns the objects that must be used to execute the operation. If the hook returns a
  * null value, the operation stops, and an error message is returned to the caller.<br>
  * <b>When to implement javascript hook:</b> The implementation of the hook is optional. 
  * @param entitiesToObjects [Map<Entity, Collection<Object>>] - Map of entities to objects.
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
  * object used for creating, reading, updating, and deleting entities.
  * @param processor [<a href="../../../../../wt/clients/library/api/com/ptc/odata/windchill/entity/processor/PersistableEntityProcessor.html" target="_blank">PersistableEntityProcessor</a>] - Processor 
  * for performing creating, updating, and deleting Persistable type objects.
  * @returns [Map<Entity, Collection<Object>>] - The objects to create or update.
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  * @see [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityOperation.html" target="_blank">EntityOperation</a>]
  */
function multiOperationPreProcess(entitiesToObjects, processorData, processor) {
    var WTPart = Java.type('wt.part.WTPart');
    var EntityOperation = Java.type('com.ptc.odata.core.entity.processor.EntityOperation');
    for each (var value in entitiesToObjects.values()) {
        if (value instanceof WTPart) {
            if (processorData.getOperation() == EntityOperation.CREATE) {
                value.setName("TestPartName");                 
            } else if (processorData.getOperation() == EntityOperation.UPDATE) {
                value.setPhantom(true);                 
            }
        }
    }
    return entitiesToObjects;
}

/**
  * @desc The framework calls this hook during multiple create and update operation of entities, after
  * the operation is complete. The hook contains post processing logic. This logic is
  * called in the same transaction as the operation itself. If the hook implementation
  * throws an exception, the transaction is rolled back, the operation is aborted, and an
  * error is returned to the caller.
  * When the hook is implemented, it does not return anything back to the framework.<br>
  * <b>When to implement javascript hook:</b> The implementation of the hook is optional. 
  * @param objects [List<<a href="../../../../../wt/clients/library/api/wt/fc/Persistable.html" target="_blank">Persistable</a>>] - List of objects. 
  * @param entities [org.apache.olingo.commons.api.data.EntityCollection] - Collection of entities.
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
  * object used for creating, reading, updating,and deleting entities.
  * @param processor [<a href="../../../../../wt/clients/library/api/com/ptc/odata/windchill/entity/processor/PersistableEntityProcessor.html" target="_blank">PersistableEntityProcessor</a>] - Processor 
  * for performing creating, updating, and deleting Persistable type objects.
  * @returns [void]
  * @throws [org.apache.olingo.server.api.ODataApplicationException] - If thrown, the operation is aborted, and an error is
  * returned to the caller.
  * @see [<a href="../../../../../wt/clients/library/api/wt/vc/wip/WorkInProgressHelper.html" target="_blank">WorkInProgressHelper</a>]
  */
function multiOperationPostProcess(objects, entities, processorData, processor) {
    var WTArrayList = Java.type('wt.fc.collections.WTArrayList');
    var WTPart = Java.type('wt.part.WTPart');
    var newObjs = new WTArrayList();
    for each (var value in  objects.values()) {
        if (value instanceof WTPart) {
            newObjs.add(value);
        }
    }
    if(newObjs != null) {
        WorkInProgressHelper.service.checkout(newObjs, WorkInProgressHelper.service.getCheckoutFolder(), null); 
    }
}

/**
  * @desc Finds and deletes the corresponding backing objects in the data store for the entities being deleted.
  * This hook contains the complete logic to delete multiple entities. The logic
  * includes finding and deleting the corresponding backing objects in the data store
  * for the entities being deleted.
  * The default implementation uses the delete API of persistence manager to
  * delete the objects from the data store. If you want to use other Windchill service
  * APIs to delete multiple objects from the data store, the hook must be implemented
  * to override the default processing logic. When the hook is implemented, it does
  * not return anything back to the framework.<br>
  * <b>When to implement javascript hook:</b>For basic entities, domain authors must provide implementation of this hook. The
  * framework does not provide implementation of this hook in its default processing.
  * For Windchill entities, if this hook is not implemented, the default implementation is used.
  * @param objectsToDelete [List<<a href="../../../../../wt/clients/library/api/wt/fc/Persistable.html" target="_blank">Persistable</a>>] - List of objects to delete. 
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/operation/OperationProcessorData.html" target="_blank">OperationProcessorData</a>] - 
  * Initializes processor data for the given requested entity action or function.
  * @returns [void] 
  * @see [<a href="../../../../../wt/clients/library/api/wt/fc/PersistenceHelper.html" target="_blank">PersistenceHelper</a>]
  */
function deleteEntities(objects, processorData){
    var PersistenceHelper = Java.type('wt.fc.PersistenceHelper');
    var ArrayList = Java.type('java.util.ArrayList');
    var WTPart = Java.type('wt.part.WTPart');
    var newObjs = new WTArrayList();
    for each (var value in  objects.values()) {
        if (value instanceof WTPart) {
            newObjs.add(value);
        }
    }
    if(newObjs != null) {
        PersistenceHelper.manager.delete(newObjs);
    } 
}
/**
  * Finds and deletes the corresponding backing object in the data store for the entity being deleted.
  * This hook contains the complete logic to delete the given entity. The logic
  * includes finding and deleting the corresponding backing object in the data store
  * for the entity being deleted.
  * The default implementation uses the delete API of persistence manager to
  * delete the object from the data store. If you want to use other Windchill service
  * APIs to delete the object from the data store, the hook must be implemented
  * to override the default processing logic. When the hook is implemented, it does
  * not return anything back to the framework.<br>
  * <b>When to implement javascript hook:</b>For basic entities, domain authors must provide implementation of this hook. The
  * framework does not provide implementation of this hook in its default processing.
  * For Windchill entities, if this hook is not implemented, the default implementation is used.
  * @param objectToDelete [Object] - Object to delete.
  * @param entity [org.apache.olingo.commons.api.data.Entity] - entity
  * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
  * object used for creating, reading, updating, and deleting entities.
 * @returns [void]
 * @see [<a href="../../../../../wt/clients/library/api/wt/fc/PersistenceHelper.html" target="_blank">PersistenceHelper</a>]
 */
function deleteObject(objectToDelete, entity, processorData) {
    var PersistenceHelper = Java.type('wt.fc.PersistenceHelper');
    var WTArrayList = Java.type('wt.fc.collections.WTArrayList');
    var WTPart = Java.type('wt.part.WTPart');
        if (objectToDelete instanceof WTPart) {
            PersistenceHelper.manager.delete(objectsToDelete);
        }
}


/**
 * Finds and deletes the corresponding backing objects in the data store for the entities being deleted.
 * This hook contains the complete logic to delete the given entities. The logic
 * includes finding and deleting the corresponding backing objects in the data store
 * for the entities being deleted.
 * The default implementation uses the delete API of persistence manager to
 * delete the objects from the data store. If you want to use other Windchill service
 * APIs to delete the objects from the data store, the hook must be implemented
 * to override the default processing logic. When the hook is implemented, it does
 * not return anything back to the framework.<br>
 * <b>When to implement javascript hook:</b>For basic entities, domain authors must provide implementation of this hook. The
 * framework does not provide implementation of this hook in its default processing.
 * For Windchill entities, if this hook is not implemented, the default implementation is used.
 * @param entitiesToObjects [Map<org.apache.olingo.commons.api.data.Entity, Object>] - Map of the entities being deleted and their corresponding backing object.
 * @param processorData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/EntityProcessorData.html" target="_blank">EntityProcessorData</a>] - Parameter 
 * object used for creating, reading, updating, and deleting entities.
 * @returns [void]
 */
function deleteObjects(entitiesToObjects, processorData) {
    // Values of entitiesToObjects map will be the backing objects to delete
}


/**
 * @desc Example action that creates Entity and adds entity properties.
 * @param data [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/action/ActionProcessorData.html" target="_blank">ActionProcessorData</a>] - Data for processing an action request.
 * @param params [Map] - Map of input parameter names and values provided by the client when invoking the action.
 * @returns [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/ActionResult.html" target="_blank">ActionResult</a>] - The ActionResult containing the new entity.
 */
function action_createEntityWithProperties(data, params) {
    var ActionResult = Java.type("com.ptc.odata.core.entity.processor.ActionResult");
    var Entity = Java.type("org.apache.olingo.commons.api.data.Entity");
    var ValueType = Java.type('org.apache.olingo.commons.api.data.ValueType');
    var Property = Java.type("org.apache.olingo.commons.api.data.Property");

    var result = new ActionResult();
    var entity = new Entity();
    entity.setType("PTC.DocMgmt.Document");
    entity.addProperty(new Property("Edm.String", "ID", ValueType.PRIMITIVE, "123"));
    entity.addProperty(new Property("Edm.String", "Number", ValueType.PRIMITIVE, "TestDocNumber"));
    entity.addProperty(new Property("Edm.String", "Name", ValueType.PRIMITIVE, "TestDocName"));
    result.setReturnedObject(entity);
    return result;
}

/**
 * @desc Example action that creates EntityCollection.
 * @param data [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/action/ActionProcessorData.html" target="_blank">ActionProcessorData</a>] - Data for processing an action request.
 * @param params [Map] - Map of input parameter names and values provided by the client when invoking the action.
 * @returns [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/ActionResult.html" target="_blank">ActionResult</a>] - The ActionResult containing the collection of new entities.
 */
function action_createEntityCollection(data, params) {
    var ActionResult = Java.type("com.ptc.odata.core.entity.processor.ActionResult");
    var Entity = Java.type("org.apache.olingo.commons.api.data.Entity");
    var ValueType = Java.type('org.apache.olingo.commons.api.data.ValueType');
    var Property = Java.type("org.apache.olingo.commons.api.data.Property");
    var EntityCollection = Java.type("org.apache.olingo.commons.api.data.EntityCollection");

    var result = new ActionResult();
    var entityCollection = new EntityCollection();
    var entities = entityCollection.getEntities();

    var entityOne = new Entity();
    entityOne.setType("PTC.DocMgmt.Document");
    entityOne.addProperty(new Property("Edm.String", "ID", ValueType.PRIMITIVE, "123"));
    entityOne.addProperty(new Property("Edm.String", "Number", ValueType.PRIMITIVE, "TestDoc1Number"));
    entityOne.addProperty(new Property("Edm.String", "Name", ValueType.PRIMITIVE, "TestDoc1Name"));
    entities.add(entityOne);

    var entityTwo = new Entity();
    entityTwo.setType("PTC.DocMgmt.Document");
    entityTwo.addProperty(new Property("Edm.String", "ID", ValueType.PRIMITIVE, "1234"));
    entityTwo.addProperty(new Property("Edm.String", "Number", ValueType.PRIMITIVE, "TestDoc2Number"));
    entityTwo.addProperty(new Property("Edm.String", "Name", ValueType.PRIMITIVE, "TestDoc2Name"));
    entities.add(entityTwo);

    result.setReturnedObject(entityCollection);
    return result;
}

/**
 * @desc Example action that creates simple EntityAttribute.
 * @param data [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/action/ActionProcessorData.html" target="_blank">ActionProcessorData</a>] - Data for processing an action request.
 * @param params [Map] - Map of input parameter names and values provided by the client when invoking the action.
 * @returns [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/ActionResult.html" target="_blank">ActionResult</a>]- The ActionResult containing the new property.
 * @see [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/property/PropertyValueType.html" target="_blank">PropertyValueType</a>]
 */
function action_createSimpleProperty(data, params) {
    var ActionResult = Java.type("com.ptc.odata.core.entity.processor.ActionResult");
    var PropertyValueType = Java.type('com.ptc.odata.core.entity.property.PropertyValueType');
    var EntityAttribute = Java.type('com.ptc.odata.core.entity.property.EntityAttribute');

    var result = new ActionResult();
    result.setReturnedObject(new EntityAttribute(null, "Edm.String", PropertyValueType.PRIMITIVE, "High"));
    return result;
}

/**
 * @desc Example action that creates complex property.
 * @param data [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/action/ActionProcessorData.html" target="_blank">ActionProcessorData</a>] - Data for processing an action request.
 * @param params [Map] - Map of input parameter names and values provided by the client when invoking the action.
 * @returns [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/ActionResult.html" target="_blank">ActionResult</a>] - The ActionResult containing the new complex property.
 * @see [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/property/PropertyValueType.html" target="_blank">PropertyValueType</a>]
 */
function action_createComplexProperty(data, params) {
    var ActionResult = Java.type("com.ptc.odata.core.entity.processor.ActionResult");
    var ComplexValue = Java.type("org.apache.olingo.commons.api.data.ComplexValue");
    var Property = Java.type("org.apache.olingo.commons.api.data.Property");
    var ValueType = Java.type('org.apache.olingo.commons.api.data.ValueType');
    var PropertyValueType = Java.type('com.ptc.odata.core.entity.property.PropertyValueType');
    var EntityAttribute = Java.type('com.ptc.odata.core.entity.property.EntityAttribute');

    var lifeCycleStateComplextValues = new ComplexValue();
    lifeCycleStateComplextValues.setTypeName("PTC.EnumType")
    var values = lifeCycleStateComplextValues.getValue();

    var stateValueProperty = new Property("Edm.String", "Value", ValueType.PRIMITIVE, "INWORK");
    values.add(stateValueProperty);

    var stateDisplayProperty = new Property("Edm.String", "Display", ValueType.PRIMITIVE, "In Work");
    values.add(stateDisplayProperty);

    var result = new ActionResult();
    result.setReturnedObject(new EntityAttribute(null, "PTC.EnumType", PropertyValueType.COMPLEX,
            lifeCycleStateComplextValues));
    return result;
}

/**
 * @desc Example function that creates Entity and adds entity properties.
 * @param data [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/function/FunctionProcessorData.html" target="_blank">FunctionProcessorData</a>] - Data for processing the function request.
 * @param params [Map] - Map of input parameter names and values provided by the client when invoking the function.
 * @returns [org.apache.olingo.commons.api.data.Entity] - The new entity.
 */
function function_createEntityWithProperties(data, params) {
    var Entity = Java.type("org.apache.olingo.commons.api.data.Entity");
    var ValueType = Java.type('org.apache.olingo.commons.api.data.ValueType');
    var Property = Java.type("org.apache.olingo.commons.api.data.Property");

    var entity = new Entity();
    entity.setType("PTC.DocMgmt.Document");
    entity.addProperty(new Property("Edm.String", "ID", ValueType.PRIMITIVE, "123"));
    entity.addProperty(new Property("Edm.String", "Number", ValueType.PRIMITIVE, "TestDocNumber"));
    entity.addProperty(new Property("Edm.String", "Name", ValueType.PRIMITIVE, "TestDocName"));
    return entity;
}

/**
 * @desc Example function that creates EntityCollection.
 * @param data [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/function/FunctionProcessorData.html" target="_blank">FunctionProcessorData</a>] - Data for processing the function request.
 * @param params [Map] - Map of input parameter names and values provided by the client when invoking the function.
 * @returns [org.apache.olingo.commons.api.data.EntityCollection] - The collection of new entities.
 */
function function_createEntityCollection(data, params) {
    var Entity = Java.type("org.apache.olingo.commons.api.data.Entity");
    var ValueType = Java.type('org.apache.olingo.commons.api.data.ValueType');
    var Property = Java.type("org.apache.olingo.commons.api.data.Property");
    var EntityCollection = Java.type("org.apache.olingo.commons.api.data.EntityCollection");

    var entityCollection = new EntityCollection();
    var entities = entityCollection.getEntities();

    var entityOne = new Entity();
    entityOne.setType("PTC.DocMgmt.Document");
    entityOne.addProperty(new Property("Edm.String", "ID", ValueType.PRIMITIVE, "123"));
    entityOne.addProperty(new Property("Edm.String", "Number", ValueType.PRIMITIVE, "TestDoc1Number"));
    entityOne.addProperty(new Property("Edm.String", "Name", ValueType.PRIMITIVE, "TestDoc1Name"));
    entities.add(entityOne);

    var entityTwo = new Entity();
    entityTwo.setType("PTC.DocMgmt.Document");
    entityTwo.addProperty(new Property("Edm.String", "ID", ValueType.PRIMITIVE, "1234"));
    entityTwo.addProperty(new Property("Edm.String", "Number", ValueType.PRIMITIVE, "TestDoc2Number"));
    entityTwo.addProperty(new Property("Edm.String", "Name", ValueType.PRIMITIVE, "TestDoc2Name"));
    entities.add(entityTwo);

    return entityCollection;
}

/**
 * @desc Example function that creates simple EntityAttribute.
 * @param data [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/function/FunctionProcessorData.html" target="_blank">FunctionProcessorData</a>] - Data for processing the function request.
 * @param params [Map] - Map of input parameter names and values provided by the client when invoking the function.
 * @returns [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/property/EntityAttribute.html" target="_blank">EntityAttribute</a>] - The new property.
 * @see [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/property/PropertyValueType.html" target="_blank">PropertyValueType</a>]
 */
function function_createSimpleProperty(data, params) {
    var PropertyValueType = Java.type('com.ptc.odata.core.entity.property.PropertyValueType');
    var EntityAttribute = Java.type('com.ptc.odata.core.entity.property.EntityAttribute');

    return new EntityAttribute(null, "Edm.String", PropertyValueType.PRIMITIVE, "High");
}

/**
 * @desc Example function that creates complex property.
 * @param data [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/function/FunctionProcessorData.html" target="_blank">FunctionProcessorData</a>] - Data for processing the function request.
 * @param params [Map] - Map of input parameter names and values provided by the client when invoking the function.
 * @returns [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/processor/ActionResult.html" target="_blank">ActionResult</a>] - The ActionResult containing the new complex property.
 * @see [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/property/PropertyValueType.html" target="_blank">PropertyValueType</a>]
 */
function function_createComplexProperty(data, params) {
    var ComplexValue = Java.type("org.apache.olingo.commons.api.data.ComplexValue");
    var Property = Java.type("org.apache.olingo.commons.api.data.Property");
    var ValueType = Java.type('org.apache.olingo.commons.api.data.ValueType');
    var PropertyValueType = Java.type('com.ptc.odata.core.entity.property.PropertyValueType');
    var EntityAttribute = Java.type('com.ptc.odata.core.entity.property.EntityAttribute');

    var lifeCycleStateComplextValues = new ComplexValue();
    lifeCycleStateComplextValues.setTypeName("PTC.EnumType")
    var values = lifeCycleStateComplextValues.getValue();

    var stateValueProperty = new Property("Edm.String", "Value", ValueType.PRIMITIVE, "INWORK");
    values.add(stateValueProperty);

    var stateDisplayProperty = new Property("Edm.String", "Display", ValueType.PRIMITIVE, "In Work");
    values.add(stateDisplayProperty);

    return new EntityAttribute(null, "PTC.EnumType", PropertyValueType.COMPLEX, lifeCycleStateComplextValues);
}


/**
 * @desc Called to create an association between two entities in the context of a navigation.  The navigation processor data source objects will contain the object which is a member of the navigation and is one side
 * of the association.  The entity being added to the navigation will be returned by the getAssociationObjects() method in the processor data instance.  The hook may be called even when the entity is already
 * associated to the navigation, so hooks should not assume the entity is not already associated.  Returning true will denote association was handled (whether or not it was actually created or already associated).
 * The uriResource segement value on the processor data instance can be used to determine which navigation the request is for.
 * @param navigationData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/navigation/NavigationProcessorData.html" target="_blank">NavigationProcessorData</a>] - Parameter object used for navigation entity associations. 
 * @returns [boolean] - true if hook processed the association operation; false if not
 */
function addEntityAssociation(navigationData) {
   if ("AffectedObjects".equals(navData.getTargetSetName())) {

      // Get the source object
      var changeIssue = navData.getSourceObjects().iterator().next();

      // Get the entity being added
      var changeable = navData.getAssociationObjects().iterator().next();

      // Create link (...you should check to see if changeable is already associated...)
      var PersistenceHelper = Java.type('wt.fc.PersistenceHelper');
      var ReportedAgainst = Java.type('wt.change2.ReportedAgainst');
      PersistenceHelper.manager.store(ReportedAgainst.newReportedAgainst(changeable, changeIssue));

      return true;
   }

   return false;
}


/**
 * @desc Called to update the associated entities in the context of a navigation.  Currently, the hook is only called when updating a single-value navigation property; in the future, the hook may be called when
 * updating multi-value navivation associations.  The navigation processor data source objects will contain the navigation backing object.  The entity being assigned to the navigation will be returned by the
 * getAssociationObjects() method in the processor data instance.  The hook may be called even when the entity is already associated to the navigation, so the hook should not assume the entity is not already
 * associated.  Returning true will denote association was handled (whether or not it was actually created or already associated).  The uriResource segement value on the processor data instance can be used to
 * determine which navigation the request is for.
 * @param navigationData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/navigation/NavigationProcessorData.html" target="_blank">NavigationProcessorData</a>] - Parameter object used for navigation entity associations. 
 * @returns [boolean] - true if hook processed the association operation; false if not
 */
function updateEntityAssociations(navigationData) {
   if ("VarianceOwners".equals(navData.getTargetSetName())) {

      // Get the source object
      var WTVariance = Java.type('wt.change2.WTVariance');
      var variance = navData.getSourceObjects().iterator().next();

      // Get the entity being added
      var WTUser = Java.type('wt.org.WTUser');
      var user = navData.getAssociationObjects().iterator().next();

      // Associate (if not already associated)
      var WTPrincipalReference = Java.type('wt.org.WTPrincipalReference');
      var userRef = WTPrincipalReference.newWTPrincipalReference(user);
      if (! userRef.equals(variance.getVarianceOwner())) {
         variance.setVarianceOwner(userRef);
         var ChangeHelper2 = Java.type('wt.change2.ChangeHelper2');
         ChangeHelper2.service.saveChangeIssue(variance);
      }
      return true;
   }

   return false;
}


/**
 * @desc Called to delete an association between two entities in the context of a navigation.  The navigation processor data source objects will contain the object which is a member of the navigation and is one side
 * of the association.  The entity being removed from the navigation will be returned by the getAssociationObjects() method in the processor data instance.  The hook may be called even when the entity is not already
 * associated to the navigation, so hooks should not assume the entity is not already disassociated.  Returning true will denote association was handled (whether or not it was actually removed or already disassociated).
 * The uriResource segement value on the processor data instance can be used to determine which navigation the request is for.
 * @param navigationData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/navigation/NavigationProcessorData.html" target="_blank">NavigationProcessorData</a>] - Parameter object used for navigation entity associations. 
 * @returns [boolean] - true if hook processed the association operation; false if not
 */
function deleteEntityAssociation(navigationData) {
   if ("AffectedObjects".equals(navData.getTargetSetName())) {

      // Get the source object
      var changeIssue = navData.getSourceObjects().iterator().next();

      // Get the entity being removed
      var changeable = navData.getAssociationObjects().iterator().next();

      // Remove link (...you should check to see if changeable is already associated...)
      var PersistenceHelper = Java.type('wt.fc.PersistenceHelper');
      var ReportedAgainst = Java.type('wt.change2.ReportedAgainst');
      var linkToDelete = null;
      var qryResult = PersistenceHelper.manager.navigate(changeIssue, "theChangeable2", ReportedAgainst.class, false);
      while (qryResult.hasMoreElements()) {
         var thisReportedAgainst = qryResult.nextElement();
         if (changeable.equals(thisReportedAgainst.getChangeable2())) {
            linkToDelete = thisReportedAgainst;
            break;
         }
      }

      if (linkToDelete != null)
         PersistenceHelper.manager.delete(linkToDelete);

      return true;

   }

   return false;
}


/**
 * @desc Called to remove the assocation(s) from either a single or multi-value navigation.  The navigation processor data source objects will contain the object which is a member of the navigation and for which all
 * associations should be removed.  The getAssociationObjects() and getAssociationParams() methods will be empty.  The hook may be called even when no existing associations exist, so the hook should not assume any 
 * entities are currently associated.  Returning true will denote association operation was handled (whether or not any entities were actually disassociated).  The uriResource segement value on the processor data
 * instance can be used to determine which navigation the request is for.
 * @param navigationData [<a href="../../../../../wt/clients/library/api/com/ptc/odata/core/entity/navigation/NavigationProcessorData.html" target="_blank">NavigationProcessorData</a>] - Parameter object used for navigation entity associations. 
 * @returns [boolean] - true if hook processed the association operation; false if not
 */
function deleteEntityAssociations(navigationData) {
   if ("AffectedObjects".equals(navData.getTargetSetName())) {

      // Get the source object
      var changeIssue = navData.getSourceObjects().iterator().next();

      // Remove all reported against links for source change issue
      var WTSet = Java.type('wt.fc.collections.WTSet');
      var WTHashSet = Java.type('wt.fc.collections.WTHashSet');
      var ReportedAgainst = Java.type('wt.change2.ReportedAgainst');
      var PersistenceHelper = Java.type('wt.fc.PersistenceHelper');

      var linksToDelete = new WTHashSet();
      var qryResult = PersistenceHelper.manager.navigate(changeIssue, "theChangeable2", ReportedAgainst.class, false);
      while (qryResult.hasMoreElements()) {
         linksToDelete.add(qryResult.nextElement());
      }

      if (! linksToDelete.isEmpty())
         PersistenceHelper.manager.delete(linksToDelete);

      return true;
   }

   return false;
}
